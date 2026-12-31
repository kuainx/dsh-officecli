/**
 * OfficeCLI 私有运行时管理（设计稿 §4.1 / §9.2）。
 *
 * 安全边界：
 * - 安装/更新只在用户主动触发时联网；status/resolve 不发起任何网络请求。
 * - 只使用注入的纯 HTTP 下载器结果（已完成 SHA256/魔数校验），本模块再做冒烟与持久化。
 * - 安装失败不破坏已通过校验的旧版本；不删除旧版本目录。
 * - 显式路径/系统 PATH 优先级仅在允许时生效：DSH 入口绝不自动使用 PATH 中的 officecli。
 */
import { spawn } from 'node:child_process';
import { constants as fsConstants } from 'node:fs';
import {
  access,
  mkdir,
  open,
  readFile,
  readdir,
  realpath,
  rename,
  rmdir,
  stat,
  unlink,
  writeFile,
} from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { setTimeout as wait } from 'node:timers/promises';
import { assetFor, compareVersions, detectLibc } from './release.js';
import {
  createDownloader,
  createPauseSource,
  normalizeSource,
  type Downloader,
  type PauseSource,
} from './download.js';
import { OfficeCliError, fail } from './errors.js';
import { sha256File } from './hash.js';
import { samePath } from './paths.js';

export const BASELINE_VERSION = '1.0.166';
export const SMOKE_TIMEOUT_MS = 5000;
/** 同版跨进程安装锁的有界等待与轮询间隔。 */
const INSTALL_LOCK_WAIT_MS = 120_000;
const INSTALL_LOCK_POLL_MS = 50;
export const SETTINGS_KEYS = [
  'runtimeVersion',
  'cleanupMode',
  'previewBackend',
  'binarySource',
] as const;

export type CleanupMode = 'off' | 'auto' | 'on';
export type PreviewBackend = 'auto' | 'word-com' | 'libreoffice' | 'html';

export interface Settings {
  runtimeVersion: string;
  cleanupMode: CleanupMode;
  previewBackend: PreviewBackend;
  binarySource: string;
}

export interface Binary {
  path: string;
  version: string;
  asset: string;
}

export interface Manifest {
  version: string;
  asset: string;
  source: string;
  sha256: string;
  size: number;
  installedAt: string;
}

export interface RuntimeStatus {
  settings: Settings;
  installed: Array<Manifest & { path: string }>;
  effective: Binary | null;
  source: string;
  progress: InstallProgress | null;
  lastCheck: string | null;
  guide: string;
}

/** 正在进行的安装进度：paused 表示用户已暂停下载，pausable 表示当前阶段允许暂停。 */
export interface InstallProgress {
  version: string;
  active: boolean;
  paused: boolean;
  pausable: boolean;
  /** 已写入临时文件的字节数（下载完成后为资产完整大小）。 */
  downloaded: number;
  /** 资产总字节数；响应头未提供总长度时为 null。 */
  total: number | null;
  /** 最近约 3 秒的平均下载速度（字节/秒）；暂停、校验阶段或样本不足时为 null。 */
  bytesPerSecond: number | null;
}

export interface RuntimeDeps {
  downloader?: Downloader;
  platform?: NodeJS.Platform;
  arch?: string;
  libc?: 'glibc' | 'musl';
  env?: Record<string, string | undefined>;
  now?: () => Date;
  /** 单调时钟（毫秒），仅用于计算下载速度；默认 performance.now。 */
  clock?: () => number;
  runVersion?: (bin: string, expectedVersion?: string) => Promise<{ ok: boolean; output: string }>;
  smokeTimeoutMs?: number;
  homedir?: string;
}

export interface ControlResult {
  ok: boolean;
  text: string;
  data?: unknown;
}

export interface Runtime {
  readonly home: string;
  bundleDir(version: string): string;
  install(version?: string, signal?: AbortSignal): Promise<Binary>;
  /** 暂停当前下载中的安装并保留已下载进度；无进行中下载或已过下载阶段时报错。 */
  pauseInstall(): Promise<{ version: string; changed: boolean }>;
  /** 恢复已暂停的下载（Range 断点续传）。 */
  resumeInstall(): Promise<{ version: string }>;
  /** 取消当前安装：中止下载、清理临时文件与新目录，不触碰已装旧版本；等待清理完成。 */
  cancelInstall(): Promise<{ version: string; completed: boolean }>;
  check(): Promise<string>;
  rollback(version: string): Promise<Binary>;
  resolve(entry: 'dsh' | 'mcp', explicit?: string): Promise<Binary>;
  status(): Promise<RuntimeStatus>;
  /** 只读取 settings.json；不枚举版本目录、不校验已装二进制。 */
  readSettings?(): Promise<Settings>;
  configure(patch: Partial<Settings>): Promise<Settings>;
}

/** 兼容只实现了 status() 的旧运行时适配器。 */
export async function readRuntimeSettings(runtime: Runtime): Promise<Settings> {
  if (runtime.readSettings) return runtime.readSettings();
  return (await runtime.status()).settings;
}

interface InstallTask {
  readonly version: string;
  readonly controller: AbortController;
  readonly pauseSource: PauseSource;
  phase: 'downloading' | 'activating';
  completed: boolean;
  promise: Promise<Binary>;
  downloaded: number;
  total: number | null;
  samples: Array<{ at: number; bytes: number }>;
}

/** 下载速度取最近窗口内的平均字节速率。 */
const SPEED_WINDOW_MS = 3000;

const DEFAULT_SETTINGS: Settings = {
  runtimeVersion: '',
  cleanupMode: 'auto',
  previewBackend: 'auto',
  binarySource: '',
};

const VERSION_RE = /^\d+\.\d+\.\d+(?:[-+][0-9A-Za-z.-]+)?$/;

function abortedError(): OfficeCliError {
  const canceled = fail('aborted', '安装已取消');
  canceled.name = 'AbortError';
  return canceled;
}

/** 轻量原生可执行文件魔数核验；不依赖下载器的内部函数。 */
async function checkNativeFile(file: string): Promise<void> {
  const fh = await open(file, 'r');
  let header: Buffer;
  try {
    header = Buffer.alloc(4096);
    const { bytesRead } = await fh.read(header, 0, header.length, 0);
    header = header.subarray(0, bytesRead);
  } finally {
    await fh.close();
  }
  const isPe = header.length >= 0x40 && header[0] === 0x4d && header[1] === 0x5a;
  const isElf =
    header.length >= 20 &&
    header[0] === 0x7f &&
    header[1] === 0x45 &&
    header[2] === 0x4c &&
    header[3] === 0x46;
  const isMach =
    header.length >= 8 &&
    ((header[0] === 0xcf && header[1] === 0xfa && header[2] === 0xed && header[3] === 0xfe) ||
      (header[0] === 0xfe && header[1] === 0xed && header[2] === 0xfa && header[3] === 0xcf));
  if (!isPe && !isElf && !isMach) {
    throw fail('invalid-binary', `不是受支持的原生可执行文件（拒绝脚本或 npm shim）：${file}`);
  }
}

async function resolveRealNoRedirect(
  file: string,
  code = 'path-redirected',
): Promise<{ real: string; info: Awaited<ReturnType<typeof stat>> }> {
  const abs = path.resolve(file);
  let real: string;
  try {
    real = await realpath(abs);
  } catch (err) {
    if ((err as NodeJS.ErrnoException)?.code === 'ENOENT') {
      throw fail('not-found', `找不到文件：${abs}`);
    }
    throw fail('path-invalid', `无法读取真实路径：${abs}`);
  }
  if (!samePath(real, abs)) {
    throw fail(code, `路径经符号链接/目录联接指向别处，拒绝处理：${abs} -> ${real}`);
  }
  const info = await stat(abs);
  if (!info.isFile()) throw fail('not-a-file', `不是常规文件：${abs}`);
  return { real, info };
}

function makeDefaultRunVersion(timeoutMs: number) {
  return async (
    bin: string,
    expectedVersion?: string,
  ): Promise<{ ok: boolean; output: string }> => {
    return await new Promise((resolve) => {
      let stdout = '';
      let stderr = '';
      let settled = false;
      const child = spawn(bin, ['--version'], {
        shell: false,
        windowsHide: true,
        timeout: timeoutMs,
        env: {
          ...process.env,
          OFFICECLI_SKIP_UPDATE: '1',
          OFFICECLI_NO_AUTO_RESIDENT: '1',
          OFFICECLI_NO_AUTO_INSTALL: '1',
        },
        stdio: ['ignore', 'pipe', 'pipe'],
      });
      const finish = (ok: boolean) => {
        if (settled) return;
        settled = true;
        const output = `${stdout}\n${stderr}`.trim();
        if (
          ok &&
          expectedVersion &&
          !new RegExp(
            `(^|\\D)${expectedVersion.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(\\D|$)`,
          ).test(output)
        ) {
          resolve({ ok: false, output });
          return;
        }
        resolve({ ok: ok && child.exitCode === 0, output });
      };
      const timer = setTimeout(() => {
        try {
          child.kill();
        } catch {
          // ignore
        }
        finish(false);
      }, timeoutMs);
      child.stdout?.on('data', (c: Buffer) => {
        stdout += c.toString('utf8');
        if (stdout.length > 64 * 1024) child.kill();
      });
      child.stderr?.on('data', (c: Buffer) => {
        stderr += c.toString('utf8');
        if (stderr.length > 64 * 1024) child.kill();
      });
      child.on('error', () => {
        clearTimeout(timer);
        finish(false);
      });
      child.on('close', (code) => {
        clearTimeout(timer);
        if (code === 0 && !settled) finish(true);
        else finish(false);
      });
    });
  };
}

/**
 * 独立 MCP 入口的数据根解析：优先 DSH_HOME/officecli，其次已有 ~/.dsh/officecli，
 * 否则回退 ~/.dsh-officecli。DSH 宿主直接传入 dshHome()/officecli。
 */
export async function defaultDataHome(
  env: Record<string, string | undefined> = process.env,
): Promise<string> {
  const dshHome = env.DSH_HOME?.trim();
  if (dshHome) return path.join(dshHome, 'officecli');
  const home = env.USERPROFILE || env.HOME || os.homedir();
  const legacyDsh = path.join(home, '.dsh', 'officecli');
  try {
    await access(legacyDsh);
    return legacyDsh;
  } catch {
    // continue
  }
  return path.join(home, '.dsh-officecli');
}

export function createRuntime(home: string, deps: RuntimeDeps = {}): Runtime {
  const root = path.resolve(home);
  const platform = deps.platform ?? process.platform;
  const arch = deps.arch ?? process.arch;
  const env = deps.env ?? process.env;
  const now = deps.now ?? (() => new Date());
  const clock = deps.clock ?? (() => performance.now());
  const downloader = deps.downloader ?? createDownloader();
  const timeoutMs = deps.smokeTimeoutMs ?? SMOKE_TIMEOUT_MS;
  const runVersion = deps.runVersion ?? makeDefaultRunVersion(timeoutMs);
  const settingsPath = path.join(root, 'settings.json');
  const runtimeRoot = path.join(root, 'runtime');
  const inflight = new Map<string, Promise<Binary>>();
  const tasks = new Set<InstallTask>();
  let lastCheck: string | null = null;

  /** 当前可被暂停/取消的安装任务（最新创建且未结束者）。 */
  function currentTask(): InstallTask | null {
    let latest: InstallTask | null = null;
    for (const task of tasks) latest = task;
    return latest;
  }

  /** 清空速度样本：暂停、恢复、重下或进入校验时避免跨阶段产出失真速率。 */
  function resetSpeed(task: InstallTask): void {
    task.samples = [];
  }

  function recordProgress(task: InstallTask, downloaded: number, total: number | null): void {
    task.downloaded = downloaded;
    task.total = total;
    const at = clock();
    const samples = task.samples;
    const last = samples[samples.length - 1];
    // Range 重启或服务端重下导致进度回退：丢弃旧样本，避免出现负速率
    if (last && downloaded < last.bytes) samples.length = 0;
    const tail = samples[samples.length - 1];
    if (!tail || downloaded > tail.bytes) samples.push({ at, bytes: downloaded });
    const cutoff = at - SPEED_WINDOW_MS;
    while (samples.length > 2 && (samples[1]?.at ?? at) < cutoff) samples.shift();
  }

  function currentSpeedBps(task: InstallTask): number | null {
    if (task.phase !== 'downloading' || task.pauseSource.isPaused()) return null;
    const samples = task.samples;
    if (samples.length < 2) return null;
    const current = clock();
    const first = samples[0];
    const last = samples[samples.length - 1];
    if (!first || !last) return null;
    if (current - first.at > SPEED_WINDOW_MS) {
      while (samples.length > 1 && current - (samples[0]?.at ?? current) > SPEED_WINDOW_MS) {
        samples.shift();
      }
    }
    if (samples.length < 2) return null;
    const head = samples[0];
    const tail = samples[samples.length - 1];
    if (!head || !tail) return null;
    const elapsedMs = current - head.at;
    const bytes = tail.bytes - head.bytes;
    if (elapsedMs <= 0 || bytes <= 0) return null;
    return Math.round((bytes * 1000) / elapsedMs);
  }

  async function readSettings(): Promise<Settings> {
    try {
      const raw = JSON.parse(await readFile(settingsPath, 'utf8')) as Partial<Settings>;
      return {
        runtimeVersion: typeof raw.runtimeVersion === 'string' ? raw.runtimeVersion : '',
        cleanupMode:
          raw.cleanupMode === 'off' || raw.cleanupMode === 'on' || raw.cleanupMode === 'auto'
            ? raw.cleanupMode
            : 'auto',
        previewBackend:
          raw.previewBackend === 'word-com' ||
          raw.previewBackend === 'libreoffice' ||
          raw.previewBackend === 'html' ||
          raw.previewBackend === 'auto'
            ? raw.previewBackend
            : 'auto',
        binarySource: typeof raw.binarySource === 'string' ? raw.binarySource : '',
      };
    } catch {
      return { ...DEFAULT_SETTINGS };
    }
  }

  async function writeJsonAtomic(file: string, value: unknown): Promise<void> {
    await mkdir(path.dirname(file), { recursive: true });
    const tmp = `${file}.tmp.${process.pid}.${Math.random().toString(16).slice(2)}`;
    try {
      await writeFile(tmp, `${JSON.stringify(value, null, 2)}\n`, 'utf8');
      await rename(tmp, file);
    } catch (err) {
      await unlink(tmp).catch(() => undefined);
      throw err;
    }
  }

  async function writeSettings(next: Settings): Promise<void> {
    // 只持久化四个已知字段，避免把宿主 volatile 覆盖项写入 settings.json。
    const clean: Settings = {
      runtimeVersion: next.runtimeVersion,
      cleanupMode: next.cleanupMode,
      previewBackend: next.previewBackend,
      binarySource: next.binarySource,
    };
    await writeJsonAtomic(settingsPath, clean);
  }

  async function resolveAsset(): Promise<string> {
    if (platform === 'linux') {
      const libc = deps.libc ?? (await detectLibc());
      return assetFor('linux', arch, libc);
    }
    return assetFor(platform, arch);
  }

  function binaryPath(version: string): string {
    return path.join(runtimeRoot, version, platform === 'win32' ? 'officecli.exe' : 'officecli');
  }

  function bundleDir(version: string): string {
    return path.join(runtimeRoot, version);
  }

  async function verifyInstalled(
    version: string,
    signal?: AbortSignal,
  ): Promise<{ binary: Binary; manifest: Manifest }> {
    if (!VERSION_RE.test(version))
      throw fail('invalid-version', `无效的版本号：${JSON.stringify(version)}`);
    const dir = bundleDir(version);
    let manifest: Manifest;
    try {
      manifest = JSON.parse(await readFile(path.join(dir, 'manifest.json'), 'utf8')) as Manifest;
    } catch {
      throw fail('not-installed', `未安装 OfficeCLI 版本 ${version}`);
    }
    const expectedAsset = await resolveAsset();
    if (manifest.version !== version || manifest.asset !== expectedAsset) {
      throw fail('manifest-mismatch', `已装版本 ${version} 的清单与当前平台/版本不符`);
    }
    const bin = binaryPath(version);
    let info: Awaited<ReturnType<typeof stat>>;
    try {
      info = await stat(bin);
    } catch {
      throw fail('binary-missing', `OfficeCLI ${version} 二进制缺失：${bin}`);
    }
    if (!info.isFile() || info.size !== manifest.size) {
      throw fail(
        'manifest-mismatch',
        `OfficeCLI ${version} 二进制体积与安装清单不符，可能被篡改，校验拒绝执行`,
      );
    }
    const actual = await sha256File(bin, signal);
    if (actual.toLowerCase() !== String(manifest.sha256).toLowerCase()) {
      throw fail('checksum-mismatch', `OfficeCLI ${version} 二进制哈希被篡改或损坏，拒绝执行`);
    }
    return { binary: { path: bin, version, asset: expectedAsset }, manifest };
  }

  async function installVersion(version: string, signal?: AbortSignal): Promise<Binary> {
    if (!VERSION_RE.test(version))
      throw fail('invalid-version', `无效的版本号：${JSON.stringify(version)}`);
    const controller = new AbortController();
    const pauseSource = createPauseSource();
    const onExternalAbort = (): void => controller.abort();
    if (signal !== undefined) {
      if (signal.aborted) controller.abort();
      else signal.addEventListener('abort', onExternalAbort, { once: true });
    }
    const bin = binaryPath(version);
    const dir = bundleDir(version);
    const checkAborted = (): void => {
      if (controller.signal.aborted) throw abortedError();
    };
    /** 两条安装路径共用激活步骤：读 settings 后、写入前复核取消。 */
    const activate = async (binary: Binary, onlyIfNeeded: boolean): Promise<Binary> => {
      const current = await readSettings();
      checkAborted();
      if (!onlyIfNeeded || current.runtimeVersion !== version) {
        await writeSettings({ ...current, runtimeVersion: version });
      }
      task.completed = true;
      return binary;
    };

    const run = async (): Promise<Binary> => {
      let lockPath: string | undefined;
      let tempPath: string | undefined;
      let publishedBin = false;
      let createdDir = false;
      try {
        checkAborted();
        // 同根同版的跨进程独占锁：版本目录旁的 mkdir 原子锁，不抢锁，仅在持有者 finally 释放。
        const lockDir = path.join(runtimeRoot, `.lock-${version}`);
        await mkdir(runtimeRoot, { recursive: true });
        // shortcut: 固定 2 分钟有界等待；异常中断遗留的锁目录需确认无安装运行后手动清理，不自动抢锁。
        let waited = 0;
        for (;;) {
          checkAborted();
          try {
            await mkdir(lockDir);
            lockPath = lockDir;
            break;
          } catch (err) {
            if ((err as NodeJS.ErrnoException)?.code !== 'EEXIST') throw err;
          }
          if (waited >= INSTALL_LOCK_WAIT_MS) {
            throw fail(
              'install-locked',
              `版本 ${version} 正由另一个进程安装，等待超时；请先确认没有同版本安装仍在运行，再删除锁目录：${lockDir}`,
            );
          }
          await wait(INSTALL_LOCK_POLL_MS);
          waited += INSTALL_LOCK_POLL_MS;
        }
        checkAborted();

        // 锁内重验：仅未安装/二进制缺失才转下载；校验意外或哈希错误不得吞，写 settings 失败不重下。
        let existing: { binary: Binary; manifest: Manifest } | undefined;
        try {
          existing = await verifyInstalled(version, controller.signal);
        } catch (err) {
          if (
            !(err instanceof OfficeCliError) ||
            (err.code !== 'not-installed' && err.code !== 'binary-missing')
          ) {
            throw err;
          }
        }
        if (existing) return await activate(existing.binary, true);

        const asset = await resolveAsset();
        const source = (await readSettings()).binarySource;
        createdDir = (await mkdir(dir, { recursive: true })) !== undefined;

        const dl = await downloader.download(
          source,
          version,
          asset,
          dir,
          controller.signal,
          pauseSource.token,
          (progress) => {
            recordProgress(task, progress.downloaded, progress.total);
          },
        );
        tempPath = dl.tempPath;
        // 下载已完成，不再可暂停；清掉可能同时落下的暂停标记并定格完整大小。
        pauseSource.resume();
        task.downloaded = dl.size;
        task.total = dl.size;
        resetSpeed(task);
        task.phase = 'activating';
        checkAborted();
        if (platform !== 'win32') {
          const fh = await open(tempPath, 'r');
          await fh.close().catch(() => undefined);
          await import('node:fs/promises').then((fs) => fs.chmod(tempPath!, 0o755));
        }
        // 同目录原子改名；旧版本目录不会被触碰。
        await rename(tempPath, bin);
        tempPath = undefined;
        publishedBin = true;
        let smokeTimer: ReturnType<typeof setTimeout> | undefined;
        const smoke = await Promise.race([
          runVersion(bin, version),
          new Promise<{ ok: boolean; output: string }>((resolve) => {
            smokeTimer = setTimeout(
              () => resolve({ ok: false, output: '冒烟检查超时' }),
              timeoutMs + 100,
            );
          }),
        ]);
        if (smokeTimer) clearTimeout(smokeTimer);
        checkAborted();
        if (!smoke.ok) {
          throw fail(
            'smoke-failed',
            `OfficeCLI ${version} 冒烟检查失败（--version 输出异常或超时）：${smoke.output.slice(0, 200)}`,
          );
        }
        const manifest: Manifest = {
          version,
          asset,
          source: dl.source,
          sha256: dl.sha256,
          size: dl.size,
          installedAt: now().toISOString(),
        };
        await writeJsonAtomic(path.join(dir, 'manifest.json'), manifest);
        // manifest 已落盘：本次产物视为已安装，失败不再删除 bin。
        publishedBin = false;
        return await activate({ path: bin, version, asset }, false);
      } catch (err) {
        if (tempPath) await unlink(tempPath).catch(() => undefined);
        // 仅清理本次发布的文件与本次新建且已空的目录，绝不递归删共享版本目录。
        if (publishedBin) await unlink(bin).catch(() => undefined);
        if (createdDir) await rmdir(dir).catch(() => undefined);
        // 取消信号触发的失败统一归一为 aborted（即便注入的下载器只抛普通 AbortError）。
        if (controller.signal.aborted) throw abortedError();
        throw err;
      } finally {
        if (lockPath) await rmdir(lockPath).catch(() => undefined);
      }
    };

    const task: InstallTask = {
      version,
      controller,
      pauseSource,
      phase: 'downloading',
      completed: false,
      promise: undefined as unknown as Promise<Binary>,
      downloaded: 0,
      total: null,
      samples: [],
    };
    // 先注册任务再启动流程：等待锁与校验阶段也能被取消并反映在状态中。
    tasks.add(task);
    const promise = run();
    task.promise = promise;
    try {
      return await promise;
    } finally {
      tasks.delete(task);
      signal?.removeEventListener('abort', onExternalAbort);
    }
  }

  async function resolveExplicit(explicit: string): Promise<Binary> {
    const abs = path.resolve(explicit);
    const { real, info } = await resolveRealNoRedirect(abs);
    try {
      await access(real, fsConstants.X_OK);
    } catch {
      // Windows 上 X_OK 语义较弱；只要存在常规文件即可继续，仍会做魔数检查。
    }
    if (info.size < 1024)
      throw fail('invalid-binary', `显式指定的 officecli 文件过小，拒绝执行：${real}`);
    await checkNativeFile(real);
    const probe = await runVersion(real);
    const m = /(\d+\.\d+\.\d+)/.exec(probe.output);
    return {
      path: abs,
      version: m?.[1] ?? 'unknown',
      asset: assetFor(platform, arch, platform === 'linux' ? (deps.libc ?? 'glibc') : undefined),
    };
  }

  async function resolveFromPath(): Promise<Binary> {
    const rawPath = env.PATH ?? env.Path ?? env.path ?? '';
    const exe = platform === 'win32' ? 'officecli.exe' : 'officecli';
    for (const part of rawPath.split(path.delimiter)) {
      if (!part) continue;
      const candidate = path.join(part, exe);
      try {
        const { real, info } = await resolveRealNoRedirect(candidate);
        if (info.size < 1024) continue;
        await checkNativeFile(real);
        const probe = await runVersion(real);
        if (!probe.ok && !/\d+\.\d+\.\d+/.test(probe.output)) continue;
        const m = /(\d+\.\d+\.\d+)/.exec(probe.output);
        return { path: candidate, version: m?.[1] ?? 'unknown', asset: await resolveAsset() };
      } catch {
        // 尝试下一个 PATH 项。
      }
    }
    throw fail('runtime-missing', 'PATH 中未找到可用的原生 officecli 二进制（拒绝 npm JS shim）');
  }

  async function status(): Promise<RuntimeStatus> {
    const settings = await readSettings();
    const installed: Array<Manifest & { path: string }> = [];
    let entries: string[] = [];
    try {
      entries = await readdir(runtimeRoot);
    } catch {
      entries = [];
    }
    // 配置版本仍在最后校验；记下它在已装列表中的位置，避免重复读取二进制。
    let selectedIndex = -1;
    for (const v of entries.sort()) {
      if (v === settings.runtimeVersion) {
        selectedIndex = installed.length;
        continue;
      }
      const result = await verifyInstalled(v).catch(() => null);
      if (result) installed.push({ ...result.manifest, path: result.binary.path });
    }
    // 枚举失败时仍可直接核实配置版本，但不凭配置补造目录条目。
    const selected = settings.runtimeVersion
      ? await verifyInstalled(settings.runtimeVersion).catch(() => null)
      : null;
    const effective = selected?.binary ?? null;
    if (selected && selectedIndex >= 0) {
      installed.splice(selectedIndex, 0, { ...selected.manifest, path: selected.binary.path });
    }
    let guide: string;
    if (effective === null) {
      guide = settings.runtimeVersion
        ? `配置版本 ${settings.runtimeVersion} 不可用，文件缺失或校验未通过。请检查安装，或回退到已通过校验的版本。`
        : '尚未安装受管 OfficeCLI 运行时。请执行 `dsh-officecli runtime install`，或在 DSH 中使用 `/officecli 安装` / 配置卡片安装。';
    } else if (compareVersions(effective.version, BASELINE_VERSION) === -1) {
      guide = `当前版本 ${effective.version} 低于验证基线 ${BASELINE_VERSION}，建议升级：执行 \`dsh-officecli runtime update\` 或 /officecli 更新。`;
    } else {
      guide = `已就绪：OfficeCLI ${effective.version}（${effective.asset}）。`;
    }
    const activeTask = currentTask();
    return {
      settings,
      installed,
      effective,
      source:
        settings.binarySource === '' ? '默认（官方镜像优先，GitHub 兜底）' : settings.binarySource,
      progress: activeTask
        ? {
            version: activeTask.version,
            active: true,
            paused: activeTask.pauseSource.isPaused(),
            pausable: activeTask.phase === 'downloading',
            downloaded: activeTask.downloaded,
            total: activeTask.total,
            bytesPerSecond: currentSpeedBps(activeTask),
          }
        : null,
      lastCheck,
      guide,
    };
  }

  return {
    home: root,
    bundleDir,
    async install(version?: string, signal?: AbortSignal): Promise<Binary> {
      let target: string;
      if (version !== undefined) {
        if (!VERSION_RE.test(version))
          throw fail('invalid-version', `无效的版本号：${JSON.stringify(version)}`);
        target = version;
      } else {
        const settings = await readSettings();
        target = await downloader.latest(settings.binarySource);
        lastCheck = now().toISOString();
      }
      const key = `${root}\u0000${target}`;
      const existing = inflight.get(key);
      if (existing) return existing;
      const p = installVersion(target, signal);
      inflight.set(key, p);
      try {
        return await p;
      } finally {
        inflight.delete(key);
      }
    },

    async pauseInstall(): Promise<{ version: string; changed: boolean }> {
      const task = currentTask();
      if (!task) throw fail('no-active-install', '当前没有正在进行的 OfficeCLI 下载，无法暂停');
      if (task.phase !== 'downloading') {
        throw fail(
          'not-pausable',
          `OfficeCLI ${task.version} 正在校验或启用，无法暂停；请等待完成或直接取消安装`,
        );
      }
      const changed = task.pauseSource.pause();
      if (changed) resetSpeed(task);
      return { version: task.version, changed };
    },

    async resumeInstall(): Promise<{ version: string }> {
      const task = currentTask();
      if (!task) throw fail('no-active-install', '当前没有已暂停的 OfficeCLI 下载，无法继续');
      if (task.phase !== 'downloading' || !task.pauseSource.isPaused()) {
        throw fail('not-paused', `OfficeCLI ${task.version} 当前未处于暂停状态`);
      }
      task.pauseSource.resume();
      resetSpeed(task);
      return { version: task.version };
    },

    async cancelInstall(): Promise<{ version: string; completed: boolean }> {
      const task = currentTask();
      if (!task) throw fail('no-active-install', '当前没有正在进行的 OfficeCLI 安装，无法取消');
      task.controller.abort();
      task.pauseSource.resume();
      // 等待安装流程完成清理（临时 .part 与新目录）；预期以 aborted 拒绝。
      await task.promise.then(
        () => undefined,
        () => undefined,
      );
      return { version: task.version, completed: task.completed };
    },

    async check(): Promise<string> {
      const settings = await readSettings();
      const latest = await downloader.latest(settings.binarySource);
      lastCheck = now().toISOString();
      return latest;
    },

    async rollback(version: string): Promise<Binary> {
      if (!VERSION_RE.test(version))
        throw fail('invalid-version', `无效的版本号：${JSON.stringify(version)}`);
      const { binary } = await verifyInstalled(version);
      const smoke = await runVersion(binary.path, version);
      if (!smoke.ok)
        throw fail(
          'smoke-failed',
          `回退目标 ${version} 冒烟检查失败：${smoke.output.slice(0, 200)}`,
        );
      const current = await readSettings();
      await writeSettings({ ...current, runtimeVersion: version });
      return binary;
    },

    async resolve(entry: 'dsh' | 'mcp', explicit?: string): Promise<Binary> {
      if (explicit !== undefined) return resolveExplicit(explicit);
      const settings = await readSettings();
      if (settings.runtimeVersion) {
        const { binary } = await verifyInstalled(settings.runtimeVersion);
        return binary;
      }
      if (entry === 'mcp') return resolveFromPath();
      throw fail(
        'runtime-missing',
        'DSH 模式尚未安装受管 OfficeCLI 运行时，且不会自动使用系统 PATH；请在配置卡片或 /officecli 安装。',
        'dsh-officecli runtime install',
      );
    },

    status,
    readSettings,

    async configure(patch: Partial<Settings>): Promise<Settings> {
      for (const key of Object.keys(patch)) {
        if (!(SETTINGS_KEYS as readonly string[]).includes(key)) {
          throw fail('invalid-setting', `不允许通过配置接口修改字段：${key}`);
        }
      }
      const cur = await readSettings();
      const next: Settings = { ...cur };
      if (patch.cleanupMode !== undefined) {
        if (!['off', 'auto', 'on'].includes(patch.cleanupMode))
          throw fail('invalid-setting', 'cleanupMode 只能是 off/auto/on');
        next.cleanupMode = patch.cleanupMode;
      }
      if (patch.previewBackend !== undefined) {
        if (!['auto', 'word-com', 'libreoffice', 'html'].includes(patch.previewBackend)) {
          throw fail('invalid-setting', 'previewBackend 只能是 auto/word-com/libreoffice/html');
        }
        next.previewBackend = patch.previewBackend;
      }
      if (patch.binarySource !== undefined) {
        if (typeof patch.binarySource !== 'string')
          throw fail('invalid-setting', 'binarySource 必须是字符串');
        next.binarySource = patch.binarySource === '' ? '' : normalizeSource(patch.binarySource);
      }
      if (patch.runtimeVersion !== undefined) {
        if (typeof patch.runtimeVersion !== 'string')
          throw fail('invalid-setting', 'runtimeVersion 必须是字符串');
        next.runtimeVersion = patch.runtimeVersion;
      }
      await writeSettings(next);
      return next;
    },
  };
}
