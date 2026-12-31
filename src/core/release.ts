/**
 * OfficeCLI 原生运行时资产映射与发布标签（设计稿 §4.1）。
 *
 * 约定与边界：
 * - 资产表严格对齐官方 install-binary.js 的 8 种组合：
 *   win32 → officecli-win-{x64|arm64}.exe
 *   darwin → officecli-mac-{x64|arm64}
 *   linux(glibc) → officecli-linux-{x64|arm64}
 *   linux(musl/Alpine) → officecli-linux-alpine-{x64|arm64}
 * - 未知架构、未知系统、无法确认的 libc 一律不猜测，直接抛出带中文说明的 Error。
 * - assetFor 是同步函数，内部无法 await detectLibc()；Linux 调用方必须先
 *   `const libc = await detectLibc()` 再把 libc 显式传入 assetFor。
 * - 发布标签只接受完整语义化版本 X.Y.Z（可选 -预发布 / +构建 后缀），
 *   校验通过后重新拼接数字三段为 `vX.Y.Z`，不直接截取输入字符串。
 */
import { execFile } from 'node:child_process';
import { readFile } from 'node:fs/promises';

/** Linux 下 Node 使用的 C 运行库类型。 */
export type Libc = 'glibc' | 'musl';

/**
 * libc 探测输入（纯数据，便于单测注入模拟值）。
 * 三个字段对应三条证据，均缺失或无法识别时不做猜测。
 */
export interface LibcProbe {
  /** process.report.getReport().header.glibcVersionRuntime；仅 glibc 构建的 Node 才有值。 */
  readonly glibcVersionRuntime?: string | undefined;
  /** /etc/alpine-release 文件内容；Alpine 环境存在该文件。 */
  readonly alpineRelease?: string | undefined;
  /** `ldd --version` 的合并输出（stdout + stderr）；命令失败或输出为空则视为无证据。 */
  readonly lddOutput?: string | undefined;
}

/** detectLibc 的可注入探测依赖；单测通过它隔离文件系统与子进程。 */
export interface LibcDetectDeps {
  /** 返回 glibcVersionRuntime；拿不到时返回 undefined（或抛错，由 detectLibc 兜底）。 */
  readonly readGlibcVersionRuntime: () => string | undefined;
  /** 读取 /etc/alpine-release；不存在或不可读时返回 undefined（或抛错）。 */
  readonly readAlpineRelease: () => Promise<string | undefined>;
  /** 读取 `ldd --version` 输出；不可用时返回 undefined（或抛错）。 */
  readonly readLddVersion: () => Promise<string | undefined>;
}

/**
 * 语义化版本完整校验（semver.org 官方正则）：
 * 数字三段不接受前导零；预发布标识与构建标识仅允许有限字符集。
 * 因此 `../`、反斜杠、空格、换行、控制字符、`v` 前缀、四段版本等都会被拒绝。
 */
const SEMVER_RE =
  /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-((?:0|[1-9]\d*|\d*[a-zA-Z-][0-9a-zA-Z-]*)(?:\.(?:0|[1-9]\d*|\d*[a-zA-Z-][0-9a-zA-Z-]*))*))?(?:\+([0-9a-zA-Z-]+(?:\.[0-9a-zA-Z-]+)*))?$/;

/**
 * 按数字段比较版本：忽略 -预发布 / +构建 后缀，缺段补 0，段数不限。
 * 任一版本含非数字段时返回 null（调用方不得据此猜测顺序）。
 */
export function compareVersions(a: string, b: string): -1 | 0 | 1 | null {
  const parse = (value: string): number[] | null => {
    const parts = (value.split(/[+-]/, 1)[0] ?? '').split('.');
    return parts.every((part) => /^\d+$/.test(part)) ? parts.map(Number) : null;
  };
  const pa = parse(a);
  const pb = parse(b);
  if (!pa || !pb) return null;
  const length = Math.max(pa.length, pb.length);
  for (let i = 0; i < length; i += 1) {
    const diff = (pa[i] ?? 0) - (pb[i] ?? 0);
    if (diff !== 0) return diff > 0 ? 1 : -1;
  }
  return 0;
}

/** 将版本号规范化为发布标签 `vX.Y.Z`（剥离 `-` 预发布与 `+` 构建后缀）。 */
export function releaseTag(version: string): string {
  if (typeof version !== 'string' || version.length === 0) {
    throw new Error('无效的 OfficeCLI 版本号：必须是非空的完整语义化版本（如 1.0.166）');
  }
  const match = SEMVER_RE.exec(version);
  if (match === null) {
    throw new Error(
      `无效的 OfficeCLI 版本号：需要完整的 X.Y.Z 数字三段（可带 -预发布 与 +构建 后缀），不允许路径字符、空格、控制字符或 v 前缀：${JSON.stringify(version)}`,
    );
  }
  const major = match[1];
  const minor = match[2];
  const patch = match[3];
  // 正则的三个捕获组必然存在；显式收窄以满足 noUncheckedIndexedAccess。
  if (major === undefined || minor === undefined || patch === undefined) {
    throw new Error(`无效的 OfficeCLI 版本号：${JSON.stringify(version)}`);
  }
  return `v${major}.${minor}.${patch}`;
}

/**
 * 按 §4.1 映射原生资产文件名。
 *
 * @param os `process.platform` 取值，仅支持 win32 / darwin / linux
 * @param arch `process.arch` 取值，仅支持 x64 / arm64
 * @param libc 仅 linux 必填（glibc 或 musl）；win32 / darwin 不得传入。
 *             Linux 调用方须先 `await detectLibc()`，再显式传入，本函数不猜测。
 */
export function assetFor(os: string, arch: string, libc?: Libc): string {
  if (os !== 'win32' && os !== 'darwin' && os !== 'linux') {
    throw new Error(`不支持的操作系统：${JSON.stringify(os)}；仅支持 win32、darwin、linux`);
  }
  if (arch !== 'x64' && arch !== 'arm64') {
    throw new Error(`不支持的 CPU 架构：${JSON.stringify(arch)}；仅支持 x64、arm64`);
  }
  if (libc !== undefined && libc !== 'glibc' && libc !== 'musl') {
    throw new Error(`无效的 libc 取值：${JSON.stringify(libc)}；仅支持 glibc 或 musl`);
  }

  switch (os) {
    case 'win32':
      if (libc !== undefined) {
        throw new Error('win32 平台不适用 libc 参数，请省略该参数');
      }
      return `officecli-win-${arch}.exe`;
    case 'darwin':
      if (libc !== undefined) {
        throw new Error('darwin 平台不适用 libc 参数，请省略该参数');
      }
      return `officecli-mac-${arch}`;
    case 'linux':
      if (libc === undefined) {
        throw new Error(
          'linux 平台必须显式传入 libc（glibc 或 musl）：请先 await detectLibc()，再调用 assetFor；不会自行猜测 libc',
        );
      }
      return libc === 'musl' ? `officecli-linux-alpine-${arch}` : `officecli-linux-${arch}`;
  }
}

/** 无法确认 libc 时的统一中文错误（不猜测，交给调用方显式处理）。 */
const LIBC_UNDETERMINED_MESSAGE =
  '无法确认 Linux C 运行库类型（glibc/musl）：process.report 无 glibcVersionRuntime，未发现 /etc/alpine-release，ldd --version 输出也不含 musl。为避免下载错误资产，不会猜测 libc；请检查系统环境，或显式向 assetFor 传入 libc。';

/**
 * 纯函数：根据三条探测证据判定 libc，判定顺序与 §4.1 一致：
 * 1. glibcVersionRuntime 有非空值 → glibc；
 * 2. 否则 /etc/alpine-release 有内容 → musl；
 * 3. 否则 `ldd --version` 输出含 musl → musl；
 * 4. 其余（含仅看到 GNU ldd 输出等无法按上述规则确认的情况）一律抛错，不猜测。
 */
export function decideLibc(probe: LibcProbe): Libc {
  const glibcVersionRuntime =
    typeof probe.glibcVersionRuntime === 'string' ? probe.glibcVersionRuntime.trim() : '';
  if (glibcVersionRuntime.length > 0) {
    return 'glibc';
  }
  const alpineRelease = typeof probe.alpineRelease === 'string' ? probe.alpineRelease.trim() : '';
  if (alpineRelease.length > 0) {
    return 'musl';
  }
  const lddOutput = typeof probe.lddOutput === 'string' ? probe.lddOutput : '';
  if (/musl/i.test(lddOutput)) {
    return 'musl';
  }
  throw new Error(LIBC_UNDETERMINED_MESSAGE);
}

/** 仅保留非空白字符串作为有效证据；其余（含非字符串）归一为 undefined。 */
function normalizeProbeValue(value: unknown): string | undefined {
  if (typeof value !== 'string') {
    return undefined;
  }
  const trimmed = value.trim();
  return trimmed.length > 0 ? trimmed : undefined;
}

/** 同步执行探测回调：抛错或返回非字符串都视为该证据不可用。 */
function safeReadSync(read: (() => string | undefined) | undefined): string | undefined {
  if (typeof read !== 'function') {
    return undefined;
  }
  try {
    return normalizeProbeValue(read());
  } catch {
    return undefined;
  }
}

/** 异步执行探测回调：拒绝或返回非字符串都视为该证据不可用。 */
async function safeReadAsync(
  read: (() => Promise<string | undefined>) | undefined,
): Promise<string | undefined> {
  if (typeof read !== 'function') {
    return undefined;
  }
  try {
    return normalizeProbeValue(await read());
  } catch {
    return undefined;
  }
}

/** 默认证据 1：读取当前 Node 进程报告中的 glibcVersionRuntime（仅 glibc 构建的 Node 提供）。 */
function readDefaultGlibcVersionRuntime(): string | undefined {
  try {
    // @types/node 将 getReport() 声明为 object，这里按 unknown 逐层收窄，避免依赖具体类型声明。
    const report: unknown = process.report?.getReport();
    const header: unknown =
      typeof report === 'object' && report !== null
        ? (report as { header?: unknown }).header
        : undefined;
    if (typeof header === 'object' && header !== null) {
      const value = (header as Record<string, unknown>)['glibcVersionRuntime'];
      if (typeof value === 'string' && value.trim().length > 0) {
        return value;
      }
    }
  } catch {
    // process.report 不可用或已禁用时视作无证据。
  }
  return undefined;
}

/** 默认证据 2：读取 /etc/alpine-release（非 Linux 不探测，避免误读宿主文件）。 */
async function readDefaultAlpineRelease(): Promise<string | undefined> {
  if (process.platform !== 'linux') {
    return undefined;
  }
  try {
    const text = await readFile('/etc/alpine-release', 'utf8');
    return text.trim().length > 0 ? text : undefined;
  } catch {
    return undefined;
  }
}

/** 默认证据 3：执行 `ldd --version` 并合并 stdout/stderr；不经过 shell。 */
function readDefaultLddVersion(): Promise<string | undefined> {
  if (process.platform !== 'linux') {
    return Promise.resolve(undefined);
  }
  return new Promise((resolve) => {
    execFile(
      'ldd',
      ['--version'],
      { timeout: 3000, maxBuffer: 64 * 1024, encoding: 'utf8', windowsHide: true },
      (_error, stdout, stderr) => {
        // 部分环境（如 musl）可能把版本信息写到 stderr 或返回非零退出码，只要输出有内容就作为证据交判定。
        const merged = `${stdout ?? ''}\n${stderr ?? ''}`.trim();
        resolve(merged.length > 0 ? merged : undefined);
      },
    );
  });
}

/** 默认探测依赖集合。 */
const DEFAULT_LIBC_DEPS: LibcDetectDeps = {
  readGlibcVersionRuntime: readDefaultGlibcVersionRuntime,
  readAlpineRelease: readDefaultAlpineRelease,
  readLddVersion: readDefaultLddVersion,
};

/**
 * 探测 Linux C 运行库类型（只在 Linux 上调用；非 Linux 平台默认探测恒无证据，会抛错）。
 *
 * 按 §4.1 优先级短路探测：先看 glibcVersionRuntime；无值再读 /etc/alpine-release；
 * 再执行 `ldd --version` 并在输出中查找 musl；任一步确认即返回，不运行多余探测。
 * 所有探测都无法确认时抛中文 Error，绝不猜测。
 *
 * @param deps 可选注入的探测依赖（单测使用，避免真实读取系统文件或执行外部 ldd）。
 */
export async function detectLibc(deps: Partial<LibcDetectDeps> = {}): Promise<Libc> {
  const reader: LibcDetectDeps = { ...DEFAULT_LIBC_DEPS, ...deps };
  const probe: { glibcVersionRuntime?: string; alpineRelease?: string; lddOutput?: string } = {};

  // 1) process.report 的 glibcVersionRuntime 有值即认定 glibc，不再探测后续证据。
  probe.glibcVersionRuntime = safeReadSync(reader.readGlibcVersionRuntime);
  if (probe.glibcVersionRuntime !== undefined) {
    return decideLibc(probe);
  }

  // 2) /etc/alpine-release 存在且有内容即认定 musl（Alpine 环境），不再执行 ldd。
  probe.alpineRelease = await safeReadAsync(reader.readAlpineRelease);
  if (probe.alpineRelease !== undefined) {
    return decideLibc(probe);
  }

  // 3) ldd --version 输出含 musl 才认定 musl；否则 decideLibc 抛出中文错误。
  probe.lddOutput = await safeReadAsync(reader.readLddVersion);
  return decideLibc(probe);
}
