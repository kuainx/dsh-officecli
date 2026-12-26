/** Windows 回收站适配器：仅调用系统回收站，绝不退化为永久删除。 */
import { spawn } from 'node:child_process';
import path from 'node:path';
import { fail } from './errors.js';

const PS_SCRIPT = [
  "$ErrorActionPreference='Stop'",
  "[Console]::OutputEncoding=[System.Text.Encoding]::UTF8",
  '$p=$env:DSH_OFFICECLI_RECYCLE_PATH',
  "if (-not (Test-Path -LiteralPath $p -PathType Leaf)) { Write-Output '{\"ok\":false,\"error\":\"missing\"}'; exit 2 }",
  "Add-Type -AssemblyName Microsoft.VisualBasic",
  '$name=[System.IO.Path]::GetFileName($p)',
  "[Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($p,'OnlyErrorDialogs','SendToRecycleBin')",
  "if (Test-Path -LiteralPath $p) { Write-Output '{\"ok\":false,\"error\":\"still-exists\"}'; exit 3 }",
  '$found=$false',
  'try {',
  '  $shell=New-Object -ComObject Shell.Application',
  '  foreach ($item in $shell.Namespace(10).Items()) { if ($item.Name -eq $name) { $found=$true; break } }',
  '} catch {}',
  'Write-Output (@{ok=$true;found=$found} | ConvertTo-Json -Compress)',
].join('; ');

function runPowerShell(script: string, filePath: string): Promise<{ code: number | null; stdout: string; stderr: string }> {
  return new Promise((resolve, reject) => {
    let stdout = '';
    let stderr = '';
    const child = spawn('powershell.exe', ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-Command', script], {
      shell: false,
      windowsHide: true,
      env: { ...process.env, DSH_OFFICECLI_RECYCLE_PATH: filePath },
      stdio: ['ignore', 'pipe', 'pipe'],
    });
    const timer = setTimeout(() => {
      try {
        child.kill();
      } catch {
        // ignore
      }
      reject(fail('recycle-unavailable', '调用系统回收站超时，原件未被删除'));
    }, 30_000);
    child.stdout?.on('data', (c: Buffer) => (stdout += c.toString('utf8')));
    child.stderr?.on('data', (c: Buffer) => (stderr += c.toString('utf8')));
    child.on('error', (err) => {
      clearTimeout(timer);
      reject(fail('recycle-unavailable', `无法调用 Windows 回收站：${err.message}`));
    });
    child.on('close', (code) => {
      clearTimeout(timer);
      resolve({ code, stdout: stdout.trim(), stderr: stderr.trim() });
    });
  });
}

/** 将本地文件移入 Windows 回收站并确认已进入回收站命名空间；失败绝不回退到永久删除。 */
export async function recycle(filePath: string): Promise<void> {
  if (process.platform !== 'win32') {
    throw fail('recycle-unavailable', '当前平台不支持 Windows 回收站，请改用 officecli_deliver 另存');
  }
  if (typeof filePath !== 'string' || !path.isAbsolute(filePath) || filePath.includes('\0')) {
    throw fail('recycle-unavailable', '回收站仅接受绝对本地路径');
  }
  const res = await runPowerShell(PS_SCRIPT, filePath);
  let parsed: { ok?: boolean; found?: boolean; error?: string } | undefined;
  try {
    parsed = JSON.parse(res.stdout.split(/\r?\n/).filter(Boolean).pop() ?? '') as typeof parsed;
  } catch {
    parsed = undefined;
  }
  if (res.code !== 0 || parsed?.ok !== true) {
    const detail = parsed?.error ?? res.stderr.slice(0, 300) ?? `退出码 ${String(res.code)}`;
    throw fail('recycle-unavailable', `无法把原件移入回收站（未执行永久删除）：${detail}`);
  }
  if (parsed.found !== true) {
    throw fail('recycle-unverified', '原件已离开原路径但无法在回收站中确认记录，请人工核对回收站并保留备份');
  }
}
