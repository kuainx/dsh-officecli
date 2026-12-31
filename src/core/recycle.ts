/** Windows 回收站适配器：仅调用系统回收站，绝不退化为永久删除。 */
import { spawn } from 'node:child_process';
import { realpath, stat } from 'node:fs/promises';
import path from 'node:path';
import { StringDecoder } from 'node:string_decoder';
import { fail } from './errors.js';
import { sha256File } from './paths.js';

/** 卷与回收站原始能力信息；任何无法核实的能力用 null/false 表示并在删除前保守拒绝。 */
export interface RecycleVolumeInfo {
  driveType: number | null;
  fileSystem: string | null;
  volumeGuid: string | null;
  driveLetter: string | null;
  /** GetVolumePathNameW 返回的文件实际卷根，用于拒绝挂载点与请求盘符根不一致。 */
  volumeRoot: string | null;
  userNoRecycleFiles: boolean | null;
  systemNoRecycleFiles: boolean | null;
  nukeOnDelete: boolean | null;
  capacityBytes: number | null;
  freeBytes: number | null;
  recycleBinMaxBytes: number | null;
  recycleBinUsedBytes: number | null;
  binQueryOk: boolean;
}

export interface RecycleBinRecord {
  /** Shell 项 Path，即回收站内部路径，作为回收记录的唯一身份。 */
  internalPath: string;
  /** ExtendedProperty('System.Recycle.DeletedFrom')，原目录。 */
  deletedFrom: string;
  /** Shell 显示名；扩展名可能被隐藏。 */
  name: string;
}

/** 可注入的系统边界，供测试用合成数据验证真实判定逻辑。 */
export interface RecycleSystem {
  platform: NodeJS.Platform;
  realpath(filePath: string): Promise<string>;
  statFile(filePath: string): Promise<{ isFile: boolean; size: number }>;
  hashFile(filePath: string): Promise<string>;
  volumeInfo(filePath: string): Promise<RecycleVolumeInfo>;
  listBin(): Promise<RecycleBinRecord[]>;
  deleteToRecycle(filePath: string, expectedHash: string): Promise<void>;
}

export interface RecycleOptions {
  /** 审批前已复核的原件哈希；缺失时拒绝回收。 */
  expectedHash?: string;
  /** 仅测试/适配层注入；生产默认调用 PowerShell 系统边界。 */
  system?: RecycleSystem;
}

const VOLUME_SCRIPT = `
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[System.Text.Encoding]::UTF8
try {
  $p=$env:DSH_OFFICECLI_RECYCLE_PATH
  $root=[System.IO.Path]::GetPathRoot($p)
  if ([string]::IsNullOrEmpty($root)) { throw 'no-root' }
  Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class DshRecycleBinInfo {
  [StructLayout(LayoutKind.Sequential)]
  public struct SHQUERYRBINFO { public uint cbSize; public long i64Size; public long i64NumItems; }
  [DllImport("shell32.dll", CharSet=CharSet.Unicode)]
  public static extern int SHQueryRecycleBin(string pszRootPath, ref SHQUERYRBINFO pSHQueryRBInfo);
  [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
  public static extern bool GetVolumePathName(string lpszFileName, System.Text.StringBuilder lpszVolumePathName, uint cchBufferLength);
}
'@
  $volRoot=$null
  $sb=New-Object System.Text.StringBuilder -ArgumentList 1024
  if ([DshRecycleBinInfo]::GetVolumePathName($p,$sb,1024)) { $volRoot=$sb.ToString() }
  $drive=$root.TrimEnd('\\')
  $vol=Get-WmiObject -Class Win32_Volume -Filter ("DriveLetter='{0}'" -f $drive) -ErrorAction Stop | Select-Object -First 1
  if ($null -eq $vol) { throw 'no-volume' }
  $deviceId=[string]$vol.DeviceID
  $guid=$null
  if ($deviceId -match 'Volume\\{([0-9a-fA-F-]+)\\}') { $guid='{' + $Matches[1] + '}' }
  if ($null -eq $guid) { throw 'no-guid' }
  function Read-RegValue([string]$keyPath,[string]$valueName) {
    try { $key=Get-Item -LiteralPath $keyPath -ErrorAction Stop } catch [System.Management.Automation.ItemNotFoundException] { return $null }
    return $key.GetValue($valueName,$null)
  }
  function As-Bool($value) { if ($null -eq $value) { return $false }; return ([int64]$value -ne 0) }
  $userNo=As-Bool (Read-RegValue 'HKCU:\\Software\\Microsoft\\Windows\\CurrentVersion\\Policies\\Explorer' 'NoRecycleFiles')
  $sysNo=As-Bool (Read-RegValue 'HKLM:\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\Policies\\Explorer' 'NoRecycleFiles')
  $bbUser='HKCU:\\Software\\Microsoft\\Windows\\CurrentVersion\\Explorer\\BitBucket\\Volume\\' + $guid
  $bbSys='HKLM:\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\Explorer\\BitBucket\\Volume\\' + $guid
  $nuke=((As-Bool (Read-RegValue $bbUser 'NukeOnDelete')) -or (As-Bool (Read-RegValue $bbSys 'NukeOnDelete')))
  $max=Read-RegValue $bbUser 'MaxCapacity'
  if ($null -eq $max) { $max=Read-RegValue $bbSys 'MaxCapacity' }
  $maxBytes=$null
  if ($null -ne $max) { $maxBytes=[int64]$max * 1048576 }
  $driveType=$null; if ($null -ne $vol.DriveType) { $driveType=[int]$vol.DriveType }
  $capacity=$null; if ($null -ne $vol.Capacity) { $capacity=[int64]$vol.Capacity }
  $free=$null; if ($null -ne $vol.FreeSpace) { $free=[int64]$vol.FreeSpace }
  $info=New-Object 'DshRecycleBinInfo+SHQUERYRBINFO'
  $info.cbSize=[uint32][System.Runtime.InteropServices.Marshal]::SizeOf($info)
  $hr=[DshRecycleBinInfo]::SHQueryRecycleBin($root,[ref]$info)
  $binOk=($hr -eq 0)
  $used=$null; $count=$null
  if ($binOk) { $used=[int64]$info.i64Size; $count=[int64]$info.i64NumItems }
  $out=@{
    ok=$true
    driveType=$driveType
    fileSystem=[string]$vol.FileSystem
    volumeGuid=$guid
    driveLetter=$drive
    volumeRoot=$volRoot
    capacityBytes=$capacity
    freeBytes=$free
    userNoRecycleFiles=[bool]$userNo
    systemNoRecycleFiles=[bool]$sysNo
    nukeOnDelete=[bool]$nuke
    recycleBinMaxBytes=$maxBytes
    recycleBinUsedBytes=$used
    binQueryOk=[bool]$binOk
  }
  Write-Output ($out | ConvertTo-Json -Compress)
} catch {
  Write-Output (@{ok=$false; error=$_.Exception.Message} | ConvertTo-Json -Compress)
  exit 1
}
`;

const LIST_BIN_SCRIPT = `
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[System.Text.Encoding]::UTF8
try {
  $shell=New-Object -ComObject Shell.Application
  $folder=$shell.Namespace(10)
  if ($null -eq $folder) { throw 'no-recycle-bin' }
  $items=@()
  foreach ($item in $folder.Items()) {
    $deletedFrom=''
    try { $deletedFrom=[string]$item.ExtendedProperty('System.Recycle.DeletedFrom') } catch { $deletedFrom='' }
    $items += [pscustomobject]@{ internalPath=[string]$item.Path; deletedFrom=$deletedFrom; name=[string]$item.Name }
  }
  Write-Output ([pscustomobject]@{ ok=$true; items=@($items) } | ConvertTo-Json -Compress -Depth 4)
} catch {
  Write-Output (@{ok=$false; error=$_.Exception.Message} | ConvertTo-Json -Compress)
  exit 1
}
`;

export const DELETE_SCRIPT = `
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[System.Text.Encoding]::UTF8
try {
  $p=$env:DSH_OFFICECLI_RECYCLE_PATH
  $expected=$env:DSH_OFFICECLI_RECYCLE_HASH
  if ([string]::IsNullOrEmpty($p)) { Write-Output '{"ok":false,"error":"missing-path"}'; exit 2 }
  if ([string]::IsNullOrEmpty($expected)) { Write-Output '{"ok":false,"error":"missing-hash"}'; exit 2 }
  Add-Type -AssemblyName Microsoft.VisualBasic
  $full=[System.IO.Path]::GetFullPath($p)
  if ($full -ne $p) { Write-Output '{"ok":false,"error":"path-changed"}'; exit 4 }
  if (-not (Test-Path -LiteralPath $full -PathType Leaf)) { Write-Output '{"ok":false,"error":"missing"}'; exit 2 }
  $hash=$null
  $hashAttempts=0
  $hashFailure=$null
  for ($i=1; $i -le 3; $i++) {
    $hashAttempts=$i
    $sha=$null
    $stream=$null
    try {
      $sha=[System.Security.Cryptography.SHA256]::Create()
      $stream=[System.IO.File]::OpenRead($full)
      $hash=([System.BitConverter]::ToString($sha.ComputeHash($stream))).Replace('-','').ToLowerInvariant()
      $hashFailure=$null
      break
    } catch {
      $hash=$null
      $hashFailure=$_
    } finally {
      if ($null -ne $stream) { $stream.Dispose() }
      if ($null -ne $sha) { $sha.Dispose() }
    }
  }
  if ($null -eq $hash) {
    $detail=if ($null -ne $hashFailure) { $hashFailure.Exception.Message } else { 'unknown' }
    Write-Output (@{ok=$false; error=('hash-read-failed after ' + $hashAttempts + ' attempts: ' + $detail)} | ConvertTo-Json -Compress)
    exit 6
  }
  if ($hash -ne $expected.ToLowerInvariant()) { Write-Output '{"ok":false,"error":"hash-changed"}'; exit 5 }
  [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($full,'OnlyErrorDialogs','SendToRecycleBin')
  if (Test-Path -LiteralPath $full) { Write-Output '{"ok":false,"error":"still-exists"}'; exit 3 }
  Write-Output '{"ok":true}'
} catch {
  Write-Output (@{ok=$false; error=$_.Exception.Message} | ConvertTo-Json -Compress)
  exit 1
}
`;

function runPowerShell(
  script: string,
  envVars: Record<string, string>,
  timeoutMessage: string,
): Promise<{ code: number | null; stdout: string; stderr: string }> {
  return new Promise((resolve, reject) => {
    let stdout = '';
    let stderr = '';
    const env: NodeJS.ProcessEnv = { ...process.env };
    Object.assign(env, envVars);
    const child = spawn(
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-Command', script],
      {
        shell: false,
        windowsHide: true,
        env,
        stdio: ['ignore', 'pipe', 'pipe'],
      },
    );
    const timer = setTimeout(() => {
      try {
        child.kill();
      } catch {
        // ignore
      }
      reject(fail('recycle-unavailable', timeoutMessage));
    }, 30_000);
    const stdoutDecoder = new StringDecoder('utf8');
    const stderrDecoder = new StringDecoder('utf8');
    child.stdout?.on('data', (c: Buffer) => (stdout += stdoutDecoder.write(c)));
    child.stderr?.on('data', (c: Buffer) => (stderr += stderrDecoder.write(c)));
    child.on('error', (err) => {
      clearTimeout(timer);
      reject(fail('recycle-unavailable', `无法调用 Windows 回收站：${err.message}`));
    });
    child.on('close', (code) => {
      clearTimeout(timer);
      stdout += stdoutDecoder.end();
      stderr += stderrDecoder.end();
      resolve({ code, stdout: stdout.trim(), stderr: stderr.trim() });
    });
  });
}

function parseLastJson(stdout: string): unknown {
  const line = stdout.split(/\r?\n/).filter(Boolean).pop();
  if (line === undefined) return undefined;
  try {
    return JSON.parse(line) as unknown;
  } catch {
    return undefined;
  }
}

function asRecord(value: unknown): Record<string, unknown> | undefined {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
    ? (value as Record<string, unknown>)
    : undefined;
}

function numberOrNull(value: unknown): number | null {
  return typeof value === 'number' && Number.isFinite(value) ? value : null;
}

function boolOrNull(value: unknown): boolean | null {
  return typeof value === 'boolean' ? value : null;
}

function createSystemRecycle(): RecycleSystem {
  return {
    platform: process.platform,
    realpath: (filePath) => realpath(filePath),
    async statFile(filePath) {
      const info = await stat(filePath);
      return { isFile: info.isFile(), size: info.size };
    },
    hashFile: (filePath) => sha256File(filePath),
    async volumeInfo(filePath) {
      const res = await runPowerShell(
        VOLUME_SCRIPT,
        { DSH_OFFICECLI_RECYCLE_PATH: filePath },
        '读取卷与回收站信息超时，未执行删除；请改用 officecli_deliver 另存',
      );
      const parsed = asRecord(parseLastJson(res.stdout));
      if (res.code !== 0 || parsed?.ok !== true) {
        const detail =
          typeof parsed?.error === 'string'
            ? parsed.error
            : res.stderr.slice(0, 300) || `退出码 ${String(res.code)}`;
        throw fail('recycle-unavailable', `无法核实卷与回收站能力（未执行删除）：${detail}`);
      }
      return {
        driveType: numberOrNull(parsed.driveType),
        fileSystem:
          typeof parsed.fileSystem === 'string' && parsed.fileSystem !== ''
            ? parsed.fileSystem
            : null,
        volumeGuid:
          typeof parsed.volumeGuid === 'string' && parsed.volumeGuid !== ''
            ? parsed.volumeGuid
            : null,
        driveLetter:
          typeof parsed.driveLetter === 'string' && parsed.driveLetter !== ''
            ? parsed.driveLetter
            : null,
        volumeRoot:
          typeof parsed.volumeRoot === 'string' && parsed.volumeRoot !== ''
            ? parsed.volumeRoot
            : null,
        userNoRecycleFiles: boolOrNull(parsed.userNoRecycleFiles),
        systemNoRecycleFiles: boolOrNull(parsed.systemNoRecycleFiles),
        nukeOnDelete: boolOrNull(parsed.nukeOnDelete),
        capacityBytes: numberOrNull(parsed.capacityBytes),
        freeBytes: numberOrNull(parsed.freeBytes),
        recycleBinMaxBytes: numberOrNull(parsed.recycleBinMaxBytes),
        recycleBinUsedBytes: numberOrNull(parsed.recycleBinUsedBytes),
        binQueryOk: parsed.binQueryOk === true,
      };
    },
    async listBin() {
      const res = await runPowerShell(LIST_BIN_SCRIPT, {}, '读取回收站记录超时');
      const parsed = asRecord(parseLastJson(res.stdout));
      if (res.code !== 0 || parsed?.ok !== true) {
        const detail =
          typeof parsed?.error === 'string'
            ? parsed.error
            : res.stderr.slice(0, 300) || `退出码 ${String(res.code)}`;
        throw fail('recycle-unavailable', `无法读取回收站记录：${detail}`);
      }
      return parsed.items as RecycleBinRecord[];
    },
    async deleteToRecycle(filePath, expectedHash) {
      const res = await runPowerShell(
        DELETE_SCRIPT,
        { DSH_OFFICECLI_RECYCLE_PATH: filePath, DSH_OFFICECLI_RECYCLE_HASH: expectedHash },
        '调用系统回收站超时，无法确认原件是否已进入回收站；请人工核对回收站并保留恢复备份',
      );
      const parsed = asRecord(parseLastJson(res.stdout));
      if (res.code !== 0 || parsed?.ok !== true) {
        const detail =
          typeof parsed?.error === 'string'
            ? parsed.error
            : res.stderr.slice(0, 300) || `退出码 ${String(res.code)}`;
        throw fail(
          'recycle-unavailable',
          `无法确认原件是否已进入回收站（请人工核对回收站并保留恢复备份）：${detail}`,
        );
      }
    },
  };
}

function normalizeWinPath(value: string): string {
  return path.resolve(value).toLowerCase();
}

function normalizeDir(value: string): string {
  return path
    .resolve(value)
    .replace(/[\\/]+$/, '')
    .toLowerCase();
}

function identityKey(internalPath: string): string {
  return path.resolve(internalPath).toLowerCase();
}

function validateRecords(records: RecycleBinRecord[], stage: 'before' | 'after'): void {
  const valid =
    Array.isArray(records) &&
    records.every(
      (record) =>
        record !== null &&
        typeof record === 'object' &&
        typeof record.internalPath === 'string' &&
        record.internalPath !== '' &&
        path.isAbsolute(record.internalPath) &&
        typeof record.deletedFrom === 'string' &&
        record.deletedFrom !== '' &&
        path.isAbsolute(record.deletedFrom) &&
        typeof record.name === 'string',
    );
  if (!valid) {
    throw fail(
      stage === 'before' ? 'recycle-unavailable' : 'recycle-unverified',
      stage === 'before'
        ? '无法确认回收站现有记录，未执行删除；请改用 officecli_deliver 另存'
        : '回收站记录格式异常，无法确认本次回收；请人工核对回收站并保留备份',
    );
  }
}

function preflightVolume(info: RecycleVolumeInfo, sourcePath: string, fileSize: number): void {
  const deny = (reason: string): never => {
    throw fail('recycle-unavailable', `${reason}；未执行删除，请改用 officecli_deliver 另存`);
  };
  const requireNumber = (value: number | null, reason: string): number => {
    if (typeof value !== 'number' || !Number.isFinite(value)) {
      throw fail('recycle-unavailable', `${reason}；未执行删除，请改用 officecli_deliver 另存`);
    }
    return value;
  };
  if (info.driveType !== 3) deny('目标卷不是本机固定磁盘');
  if (typeof info.fileSystem !== 'string' || info.fileSystem.toLowerCase() !== 'ntfs') {
    deny('目标卷文件系统不是 NTFS，不支持回收站');
  }
  if (typeof info.volumeGuid !== 'string' || !/^\{[0-9a-f-]+\}$/i.test(info.volumeGuid)) {
    deny('无法核实目标卷 GUID');
  }
  const root = path.parse(sourcePath).root;
  if (
    typeof info.driveLetter !== 'string' ||
    info.driveLetter.toLowerCase() !== root.replace(/[\\/]+$/, '').toLowerCase()
  ) {
    deny('目标路径盘符与卷信息不一致');
  }
  if (
    typeof info.volumeRoot !== 'string' ||
    info.volumeRoot === '' ||
    !path.isAbsolute(info.volumeRoot) ||
    normalizeDir(info.volumeRoot) !== normalizeDir(root)
  ) {
    deny('文件实际挂载卷根与请求盘符根不一致');
  }
  if (info.userNoRecycleFiles !== false) deny('用户策略禁用了回收站或无法核实');
  if (info.systemNoRecycleFiles !== false) deny('系统策略禁用了回收站或无法核实');
  if (info.nukeOnDelete !== false) deny('目标卷配置为不进入回收站（NukeOnDelete）或无法核实');
  if (info.binQueryOk !== true) deny('无法查询目标卷回收站');
  const capacity = requireNumber(info.capacityBytes, '无法核实卷容量');
  const free = requireNumber(info.freeBytes, '无法核实卷可用空间');
  const max = requireNumber(info.recycleBinMaxBytes, '无法核实回收站容量上限');
  const used = requireNumber(info.recycleBinUsedBytes, '无法核实回收站已用容量');
  if (capacity <= 0) deny('无法核实卷容量');
  if (free < 0) deny('无法核实卷可用空间');
  if (max <= 0) deny('无法核实回收站容量上限');
  if (used < 0) deny('无法核实回收站已用容量');
  if (fileSize > max) deny('原件超过回收站容量上限');
  if (used + fileSize > max) deny('回收站剩余容量不足');
  if (fileSize > free) deny('目标卷可用空间不足');
}

/** 将本地文件移入 Windows 回收站，并按新增记录身份确认；失败绝不回退到永久删除。 */
export async function recycle(filePath: string, options: RecycleOptions = {}): Promise<void> {
  return recycleWithSystem(filePath, options, options.system ?? createSystemRecycle());
}

/** 可注入系统边界的回收实现；测试用合成数据验证与生产相同的判定逻辑。 */
export async function recycleWithSystem(
  filePath: string,
  options: RecycleOptions,
  system: RecycleSystem,
): Promise<void> {
  if (system.platform !== 'win32') {
    throw fail(
      'recycle-unavailable',
      '当前平台不支持 Windows 回收站，请改用 officecli_deliver 另存',
    );
  }
  if (typeof filePath !== 'string' || !path.isAbsolute(filePath) || filePath.includes('\0')) {
    throw fail('recycle-unavailable', '回收站仅接受绝对本地路径');
  }
  if (filePath.startsWith('\\\\') || filePath.startsWith('//')) {
    throw fail(
      'recycle-unavailable',
      '回收站仅接受本机盘符路径，拒绝 UNC/设备路径；请改用 officecli_deliver 另存',
    );
  }
  const expectedHash = options?.expectedHash;
  if (typeof expectedHash !== 'string' || !/^[0-9a-f]{64}$/i.test(expectedHash)) {
    throw fail(
      'recycle-unavailable',
      '缺少待回收原件的哈希，无法确认原件身份；请改用 officecli_deliver 另存',
    );
  }
  const sourcePath = path.resolve(filePath);
  let real: string;
  try {
    real = await system.realpath(sourcePath);
  } catch {
    throw fail(
      'recycle-unavailable',
      `无法确认原件真实路径，未执行删除；请改用 officecli_deliver 另存：${sourcePath}`,
    );
  }
  if (normalizeWinPath(real) !== sourcePath.toLowerCase()) {
    throw fail(
      'recycle-unavailable',
      `路径经符号链接/目录联接或映射重定向，拒绝回收；请改用 officecli_deliver 另存：${sourcePath}`,
    );
  }
  let fileInfo: { isFile: boolean; size: number };
  try {
    fileInfo = await system.statFile(sourcePath);
  } catch {
    throw fail(
      'recycle-unavailable',
      `无法读取原件信息，未执行删除；请改用 officecli_deliver 另存：${sourcePath}`,
    );
  }
  if (!fileInfo.isFile || !Number.isFinite(fileInfo.size) || fileInfo.size < 0) {
    throw fail(
      'recycle-unavailable',
      `只能回收常规文件，未执行删除；请改用 officecli_deliver 另存：${sourcePath}`,
    );
  }
  let volume: RecycleVolumeInfo;
  try {
    volume = await system.volumeInfo(sourcePath);
  } catch (err) {
    const detail = err instanceof Error ? err.message : String(err);
    throw fail(
      'recycle-unavailable',
      `无法核实卷与回收站能力，未执行删除；请改用 officecli_deliver 另存：${detail}`,
    );
  }
  preflightVolume(volume, sourcePath, fileInfo.size);

  let before: RecycleBinRecord[];
  try {
    before = await system.listBin();
  } catch (err) {
    const detail = err instanceof Error ? err.message : String(err);
    throw fail(
      'recycle-unavailable',
      `无法读取回收站现有记录，未执行删除；请改用 officecli_deliver 另存：${detail}`,
    );
  }
  validateRecords(before, 'before');
  const beforeKeys = new Set(before.map((record) => identityKey(record.internalPath)));

  // 紧贴删除前复核原件哈希，防止审批/预检后原件被换稿。
  let currentHash: string;
  try {
    currentHash = await system.hashFile(sourcePath);
  } catch {
    throw fail('source-changed', '删除前无法读取原件哈希，已中止回收');
  }
  if (currentHash.toLowerCase() !== expectedHash.toLowerCase()) {
    throw fail('source-changed', '删除前原件内容已变化，拒绝回收');
  }

  await system.deleteToRecycle(sourcePath, expectedHash);

  let afterStat: { isFile: boolean; size: number } | undefined;
  try {
    afterStat = await system.statFile(sourcePath);
  } catch (err) {
    const code = (err as NodeJS.ErrnoException | undefined)?.code;
    if (code !== 'ENOENT') {
      throw fail(
        'recycle-unverified',
        `无法确认原件是否已离开原路径（${code ?? '未知错误'}）；请人工核对回收站并保留恢复备份：${sourcePath}`,
      );
    }
  }
  if (afterStat !== undefined) {
    throw fail(
      'recycle-unverified',
      `原件仍存在于原路径，未确认进入回收站；请人工核对回收站并保留恢复备份：${sourcePath}`,
    );
  }

  let after: RecycleBinRecord[];
  try {
    after = await system.listBin();
  } catch (err) {
    const detail = err instanceof Error ? err.message : String(err);
    throw fail(
      'recycle-unverified',
      `原件可能已离开原路径，但无法读取回收站记录核对本次回收；请人工核对回收站并保留备份：${detail}`,
    );
  }
  validateRecords(after, 'after');

  const dirNorm = normalizeDir(path.dirname(sourcePath));
  const baseName = path.basename(sourcePath);
  const baseLower = baseName.toLowerCase();
  const ext = path.extname(baseName);
  const originalExt = ext.toLowerCase();
  const stemLower = (ext === '' ? baseName : baseName.slice(0, -ext.length)).toLowerCase();
  const matches: RecycleBinRecord[] = [];
  for (const record of after) {
    if (beforeKeys.has(identityKey(record.internalPath))) continue;
    if (normalizeDir(record.deletedFrom) !== dirNorm) continue;
    if (path.extname(record.internalPath).toLowerCase() !== originalExt) continue;
    const recordName = record.name.toLowerCase();
    if (recordName !== baseLower && recordName !== stemLower) continue;
    let recordHash: string | null = null;
    try {
      recordHash = await system.hashFile(record.internalPath);
    } catch {
      recordHash = null;
    }
    if (recordHash === null || recordHash.toLowerCase() !== expectedHash.toLowerCase()) continue;
    matches.push(record);
  }
  if (matches.length === 0) {
    throw fail(
      'recycle-unverified',
      '原件已离开原路径但无法确认本次新增回收记录（原目录、文件名与内容均需匹配），请人工核对回收站并保留备份',
    );
  }
  if (matches.length > 1) {
    throw fail(
      'recycle-unverified',
      '回收站出现多个候选记录，无法确认本次回收归属，请人工核对回收站并保留备份',
    );
  }
}
