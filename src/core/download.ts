/**
 * OfficeCLI 版本探测、不可变路径下载与硬校验门禁（设计稿 §4.1 第 2、4 点）。
 *
 * 信任边界：
 * - SHA256SUMS 与二进制来自同一源，用于防止传输截断、CDN 缓存错版或损坏，
 *   不能单独证明发布者身份；指定源只使用该源，自定义源由用户配置而非文档/工具注入。
 * - 固定版本下载严格走 `/releases/download/{tag}/...` 不可变路径，绝不请求 `/releases/latest/download/`。
 * - 默认源顺序重试仅限网络层不可达/超时等故障；HTTP 状态错误、清单缺失/歧义、
 *   checksum-mismatch、体积或魔数校验失败一律直接报错终止，不换源掩盖。
 * - 代理只作用于本模块创建的 EnvHttpProxyAgent / 传入的 dispatcher，绝不修改 process.env
 *   或调用 setGlobalDispatcher 改变进程全局代理。
 */
import { randomBytes } from 'node:crypto';
import { mkdir, open, unlink } from 'node:fs/promises';
import type { FileHandle } from 'node:fs/promises';
import path from 'node:path';
import { EnvHttpProxyAgent, fetch as undiciFetch } from 'undici';
import { sha256File } from './hash.js';
import { releaseTag } from './release.js';

/** 默认源顺序（空 source 时使用）。 */
export const DEFAULT_SOURCES: readonly string[] = [
  'https://d.officecli.ai',
  'https://github.com/iOfficeAI/OfficeCLI',
];

/** 最小合法二进制体积（1 MiB），低于该体积视为截断/错误页。 */
export const MIN_BINARY_SIZE = 1024 * 1024;

/** latest 单次探测默认超时（8 秒）。 */
export const DEFAULT_PROBE_TIMEOUT_MS = 8000;

const MAX_REDIRECTS = 10;
const REDIRECT_STATUSES = new Set([301, 302, 303, 307, 308]);
const HEAD_FALLBACK_STATUSES = new Set([400, 403, 405, 501]);
const SENSITIVE_HEADERS = ['authorization', 'cookie', 'proxy-authorization'];
const MAX_MANIFEST_BYTES = 4 * 1024 * 1024;
const PREFIX_CAPTURE_BYTES = 8192;
/** 断点续传遇到 Range 异常（服务端忽略/416/Content-Range 不符）时最多从头重启次数。 */
const MAX_RANGE_RESTARTS = 2;

/** 8 种官方原生资产文件名白名单（同时满足 officecli- 前缀且排除 /、\、..、空白与控制字符）。 */
const ASSET_RE =
  /^officecli-(?:win-(?:x64|arm64)\.exe|mac-(?:x64|arm64)|linux(?:-alpine)?-(?:x64|arm64))$/;

/** 探测成功后的待安装临时产物；tempPath 已下载并校验通过、尚未执行，由调用方接管。 */
export interface Download {
  /** dir 内已校验通过的临时文件绝对路径（失败/取消时必被清理）。 */
  tempPath: string;
  /** 实际成功使用的下载源（规范化去掉末尾 / 后的 base URL）。 */
  source: string;
  /** 资产文件名。 */
  asset: string;
  /** 实际流式计算并核对通过的 SHA256（小写 64 位 hex）。 */
  sha256: string;
  /** 文件字节数。 */
  size: number;
}

/** 下载字节进度快照：downloaded 为当前文件已写入字节，total 为响应头声明的总字节（未知为 null）。 */
export interface DownloadProgress {
  downloaded: number;
  total: number | null;
}

/** 进度回调；每次调用应快速返回，回调异常由下载器吞掉，不影响下载与校验。 */
export type DownloadProgressListener = (progress: DownloadProgress) => void;

/** 注入的 fetch 形态初始化参数（与 fetch / undici.fetch 兼容的子集）。 */
export interface FetchLikeInit {
  method: string;
  headers: Record<string, string>;
  signal: AbortSignal;
  redirect: 'manual';
  dispatcher?: unknown;
}

/** fetch 返回值的最小结构（兼容原生 Response 与测试假响应）。 */
export interface FetchLikeResponse {
  status: number;
  /** 最终响应 URL（跟随重定向后）；mock 可提供该字段让版本探测从最终 URL 提取。 */
  url?: string;
  headers?: unknown;
  body?: unknown;
  text?(): Promise<string>;
}

export type FetchLike = (url: string, init: FetchLikeInit) => Promise<FetchLikeResponse>;

/** 单个 URL 的代理判定结果。 */
export interface ProxyDecision {
  /** 是否应当走代理（无有效代理或命中 NO_PROXY 时为 false）。 */
  readonly useProxy: boolean;
  readonly httpProxy?: string | undefined;
  readonly httpsProxy?: string | undefined;
  readonly noProxy: string;
}

/** createDownloader 的可注入依赖（单测隔离网络、环境变量与代理）。 */
export interface DownloadDeps {
  /** HTTP 客户端（默认使用 undici fetch + redirect: 'manual'）。 */
  readonly fetchLike?: FetchLike;
  /** 代理解析用的环境变量视图（默认 process.env；只读，绝不修改）。 */
  readonly env?: Record<string, string | undefined>;
  /** 额外请求头（跨源重定向时自动剥离敏感头）。 */
  readonly headers?: Record<string, string>;
  /** latest 单次源探测超时毫秒数，默认 8000。 */
  readonly timeoutMs?: number;
  /** 最大重定向跳数，默认 10。 */
  readonly maxRedirects?: number;
  /** 宿主/注入的代理 dispatcher；提供时优先于 EnvHttpProxyAgent。 */
  readonly dispatcher?: unknown;
  /** 自定义 dispatcher 工厂（测试或宿主需要定制代理客户端时使用）。 */
  readonly createDispatcher?: (decision: ProxyDecision, target: URL) => unknown;
}

export interface Downloader {
  latest(source: string): Promise<string>;
  download(
    source: string,
    version: string,
    asset: string,
    dir: string,
    signal: AbortSignal,
    pause?: PauseToken,
    onProgress?: DownloadProgressListener,
  ): Promise<Download>;
}

/**
 * 下载暂停令牌：由调用方（Runtime）持有并切换暂停状态；下载器用它中止在途请求、
 * 等待恢复并以 Range 断点续传。取消由 signal 表示，暂停与取消互不混淆。
 */
export interface PauseToken {
  /** 当前是否处于暂停状态（同步读取）。 */
  isPaused(): boolean;
  /** 订阅“进入暂停”事件（用于中止在途请求）；已暂停时立即回调。返回退订函数。 */
  onPause(listener: () => void): () => void;
  /** 等待解除暂停；signal 中止（取消安装）时以 aborted 错误拒绝。 */
  waitUntilResumed(signal: AbortSignal): Promise<void>;
}

/** 由调用方控制的暂停源：token 交给下载器，pause/resume 由 Runtime 调用。 */
export interface PauseSource {
  readonly token: PauseToken;
  isPaused(): boolean;
  /** 切换为暂停；状态实际改变返回 true。 */
  pause(): boolean;
  /** 解除暂停并唤醒等待者；状态实际改变返回 true。 */
  resume(): boolean;
}

/** 创建进程内暂停源（不触碰任何全局状态）。 */
export function createPauseSource(): PauseSource {
  let paused = false;
  const listeners = new Set<() => void>();
  const waiters = new Set<() => void>();
  const token: PauseToken = {
    isPaused: () => paused,
    onPause(listener) {
      if (paused) {
        try {
          listener();
        } catch {
          // 订阅方异常不得影响暂停状态切换
        }
        return () => {};
      }
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    waitUntilResumed(signal) {
      if (!paused) return Promise.resolve();
      if (signal.aborted) return Promise.reject(abortError());
      return new Promise<void>((resolve, reject) => {
        const cleanup = () => {
          waiters.delete(onResume);
          signal.removeEventListener('abort', onAbort);
        };
        const onResume = () => {
          cleanup();
          resolve();
        };
        const onAbort = () => {
          cleanup();
          reject(abortError());
        };
        waiters.add(onResume);
        signal.addEventListener('abort', onAbort, { once: true });
      });
    },
  };
  return {
    token,
    isPaused: () => paused,
    pause() {
      if (paused) return false;
      paused = true;
      for (const listener of listeners) {
        try {
          listener();
        } catch {
          // 单个订阅回调失败不影响暂停状态切换
        }
      }
      return true;
    },
    resume() {
      if (!paused) return false;
      paused = false;
      for (const waiter of waiters) waiter();
      return true;
    },
  };
}

type CodedError = Error & { code: string };

/** 生成带稳定 code 的中文错误。 */
function fail(code: string, message: string): CodedError {
  const err = new Error(message) as CodedError;
  err.code = code;
  return err;
}

/** 生成取消错误（同时满足 code === 'aborted' 与 name === 'AbortError'）。 */
function abortError(): CodedError {
  const err = fail('aborted', 'OfficeCLI 下载或版本探测已被调用方取消');
  err.name = 'AbortError';
  return err;
}

function httpStatusError(status: number, url: string): CodedError {
  const err = fail('http-error', `HTTP 请求失败（状态码 ${status}）：${url}`);
  (err as CodedError & { status: number }).status = status;
  return err;
}

function isAbortLike(err: unknown): boolean {
  if (!err || typeof err !== 'object') return false;
  const e = err as { name?: unknown; code?: unknown };
  return e.code === 'aborted' || e.code === 'UND_ERR_ABORTED' || e.name === 'AbortError';
}

/** 明确的 socket / 连接 / DNS / 网络超时错误码白名单（不含 UND_ERR_ABORTED 等取消码）。 */
const NETWORK_ERROR_CODES: ReadonlySet<string> = new Set([
  'ENOTFOUND',
  'ECONNREFUSED',
  'ECONNRESET',
  'ETIMEDOUT',
  'EAI_AGAIN',
  'ENETUNREACH',
  'EHOSTUNREACH',
  'EPIPE',
  'UND_ERR_CONNECT_TIMEOUT',
  'UND_ERR_SOCKET',
  'UND_ERR_HEADERS_TIMEOUT',
  'UND_ERR_BODY_TIMEOUT',
]);

/** 在 cause 链（如 undici `TypeError: fetch failed` → SocketError / errno）中查找明确网络码。 */
function hasNetworkErrorCode(err: unknown, seen = new Set<object>()): boolean {
  if (!err || typeof err !== 'object' || seen.has(err)) return false;
  seen.add(err);
  if (isAbortLike(err)) return false;
  const e = err as { code?: unknown; cause?: unknown };
  if (typeof e.code === 'string' && NETWORK_ERROR_CODES.has(e.code)) return true;
  if (e.cause !== undefined && e.cause !== null) return hasNetworkErrorCode(e.cause, seen);
  return false;
}

/**
 * 仅网络不可达、连接/DNS 失败、明确网络超时允许在默认源间重试。
 * 普通 TypeError（本地代码 bug、URL 解析、流处理异常）与任何取消一律返回 false。
 */
function isNetworkFailure(err: unknown): boolean {
  if (isAbortLike(err)) return false;
  return hasNetworkErrorCode(err);
}

/** 规范化单个下载源：必须是合法 http/https、无账号密码凭据、无 query/hash，去掉末尾 `/`。 */
export function normalizeSource(source: string): string {
  if (typeof source !== 'string' || source.trim() === '' || /\s/.test(source)) {
    throw fail('invalid-source', `无效的 OfficeCLI 下载源：${JSON.stringify(source)}`);
  }
  let u: URL;
  try {
    u = new URL(source);
  } catch {
    throw fail('invalid-source', `下载源不是合法的 URL：${JSON.stringify(source)}`);
  }
  if (u.protocol !== 'http:' && u.protocol !== 'https:') {
    throw fail('invalid-source', `下载源仅支持 http:/https: 协议，拒绝 ${u.protocol}：${source}`);
  }
  if (u.username !== '' || u.password !== '') {
    throw fail('invalid-source', `下载源 URL 不得包含用户名/密码凭据：${source}`);
  }
  if (u.search !== '' || u.hash !== '') {
    throw fail('invalid-source', `下载源 URL 不得包含查询串或锚点：${source}`);
  }
  return `${u.origin}${u.pathname.replace(/\/+$/, '')}`;
}

/** 根据空/非空 source 计算候选源顺序；非空指定源时只返回该源。 */
function candidateSources(source: string): string[] {
  if (typeof source !== 'string') {
    throw fail('invalid-source', '下载源必须是字符串（空串表示默认源顺序）');
  }
  if (source === '') return [...DEFAULT_SOURCES];
  return [normalizeSource(source)];
}

/** 校验资产文件名并返回解析出的 CPU 架构。 */
function parseAssetArch(asset: string): 'x64' | 'arm64' {
  if (typeof asset !== 'string' || !ASSET_RE.test(asset)) {
    throw fail('invalid-asset', `非法的 OfficeCLI 资产文件名：${JSON.stringify(asset)}`);
  }
  return asset.includes('-arm64') ? 'arm64' : 'x64';
}

function envValue(
  env: Record<string, string | undefined>,
  upper: string,
  lower: string,
): string | undefined {
  for (const key of [upper, lower]) {
    const v = env[key];
    if (typeof v === 'string' && v.trim() !== '') return v.trim();
  }
  return undefined;
}

/** NO_PROXY 匹配（支持 *、精确主机、.domain / *.domain 后缀、可选 :port）。 */
function matchesNoProxy(target: URL, noProxy: string): boolean {
  const rawHost = target.hostname.replace(/^\[|\]$/g, '').toLowerCase();
  const targetPort = target.port !== '' ? target.port : target.protocol === 'https:' ? '443' : '80';

  for (const token of noProxy.split(/[,\s]+/)) {
    if (!token) continue;
    if (token === '*') return true;
    const m = /^(.*?)(?::(\d+))?$/.exec(token);
    if (!m) continue;
    const entryRaw = m[1] ?? '';
    const entryPort = m[2];
    if (entryPort !== undefined && entryPort !== targetPort) continue;
    const entryHost = entryRaw
      .replace(/^\*\./, '')
      .replace(/^\./, '')
      .replace(/^\[|\]$/g, '')
      .toLowerCase();
    if (entryHost === '') continue;
    if (rawHost === entryHost || rawHost.endsWith(`.${entryHost}`)) return true;
  }
  return false;
}

/**
 * 解析某目标 URL 的代理决策：显式补 ALL_PROXY 回退，落实 HTTP_PROXY/HTTPS_PROXY/NO_PROXY。
 * 只读取传入 env（或当前 process.env），绝不写入环境变量。
 */
export function proxyForUrl(
  target: string | URL,
  env: Record<string, string | undefined> = process.env,
): ProxyDecision {
  const u = typeof target === 'string' ? new URL(target) : target;
  const allProxy = envValue(env, 'ALL_PROXY', 'all_proxy');
  const httpProxy = envValue(env, 'HTTP_PROXY', 'http_proxy') ?? allProxy;
  const httpsProxy = envValue(env, 'HTTPS_PROXY', 'https_proxy') ?? httpProxy;
  const noProxy = envValue(env, 'NO_PROXY', 'no_proxy') ?? '';
  const effective = u.protocol === 'https:' ? httpsProxy : httpProxy;
  const useProxy = effective !== undefined && !matchesNoProxy(u, noProxy);
  return { useProxy, httpProxy, httpsProxy, noProxy };
}

function getHeader(headers: unknown, name: string): string | undefined {
  if (!headers || typeof headers !== 'object') return undefined;
  const h = headers as { get?: (key: string) => string | null } & Record<string, unknown>;
  if (typeof h.get === 'function') {
    const v = h.get(name);
    return v === null || v === undefined ? undefined : String(v);
  }
  const lower = name.toLowerCase();
  for (const [k, v] of Object.entries(h)) {
    if (k.toLowerCase() === lower) {
      if (Array.isArray(v)) return v.join(', ');
      return v === undefined || v === null ? undefined : String(v);
    }
  }
  return undefined;
}

/** 尽力取消/销毁未消费响应体，释放底层连接资源。 */
async function discardBody(res: FetchLikeResponse): Promise<void> {
  try {
    const body = res.body as
      | { cancel?: () => Promise<unknown>; destroy?: () => void }
      | null
      | undefined;
    if (body && typeof body.cancel === 'function') {
      await body.cancel();
    } else if (body && typeof body.destroy === 'function') {
      body.destroy();
    }
  } catch {
    // 丢弃响应体失败不影响主流程错误抛出。
  }
}

/** 解析响应头里的十进制字节数；缺失或非法返回 null。 */
function parseByteCount(value: string | undefined): number | null {
  if (value === undefined) return null;
  const trimmed = value.trim();
  if (!/^\d+$/.test(trimmed)) return null;
  const parsed = Number(trimmed);
  return Number.isSafeInteger(parsed) && parsed >= 0 ? parsed : null;
}

/** 将不同形态的响应体统一为异步字节序列。 */
async function* iterateBody(body: unknown): AsyncGenerator<Buffer> {
  if (body === null || body === undefined) return;
  if (typeof body === 'string') {
    yield Buffer.from(body);
    return;
  }
  if (body instanceof ArrayBuffer) {
    yield Buffer.from(new Uint8Array(body));
    return;
  }
  if (body instanceof Uint8Array) {
    yield Buffer.from(body);
    return;
  }
  const asyncIterable = body as { [Symbol.asyncIterator]?: unknown };
  if (typeof asyncIterable[Symbol.asyncIterator] === 'function') {
    for await (const chunk of body as AsyncIterable<unknown>) {
      if (chunk !== undefined && chunk !== null) yield Buffer.from(chunk as Uint8Array);
    }
    return;
  }
  const streamLike = body as {
    getReader?: () => {
      read(): Promise<{ done: boolean; value?: unknown }>;
      releaseLock?: () => void;
    };
  };
  if (typeof streamLike.getReader === 'function') {
    const reader = streamLike.getReader();
    try {
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        if (value !== undefined && value !== null) yield Buffer.from(value as Uint8Array);
      }
    } finally {
      if (typeof reader.releaseLock === 'function') reader.releaseLock();
    }
    return;
  }
  throw fail('invalid-response-body', '响应体不是可读取的字节流');
}

const defaultFetchLike: FetchLike = async (url, init) => {
  const opts: Record<string, unknown> = {
    method: init.method,
    headers: init.headers,
    signal: init.signal,
    redirect: 'manual',
  };
  if (init.dispatcher !== undefined) opts['dispatcher'] = init.dispatcher;
  return (await undiciFetch(url, opts as never)) as unknown as FetchLikeResponse;
};

/** 解析并严格校验 SHA256SUMS：精确匹配唯一资产行，支持 `*文件名`，拒绝空/歧义/非 64 位 hex。 */
export function expectedSha256FromManifest(manifestText: string, asset: string): string {
  const matches: string[] = [];
  let nonEmptyLines = 0;
  for (const rawLine of manifestText.split(/\r?\n/)) {
    if (rawLine.trim() === '') continue;
    nonEmptyLines += 1;
    const m = /^([0-9a-fA-F]{64}) ([ *])(.+)$/.exec(rawLine);
    if (!m || !m[1] || !m[3]) {
      throw fail(
        'manifest-invalid',
        `SHA256SUMS 存在非法行（要求 <64位hex> 加两个空格或空格+*加文件名）：${JSON.stringify(rawLine.slice(0, 120))}`,
      );
    }
    const fileName = m[3];
    if (fileName === asset) matches.push(m[1].toLowerCase());
  }
  if (nonEmptyLines === 0) {
    throw fail('manifest-empty', 'SHA256SUMS 清单为空，拒绝跳过哈希校验');
  }
  if (matches.length === 0) {
    throw fail('manifest-missing', `SHA256SUMS 中没有匹配资产 ${asset} 的摘要行`);
  }
  if (matches.length > 1) {
    throw fail(
      'manifest-duplicate',
      `SHA256SUMS 中资产 ${asset} 出现 ${matches.length} 行，无法唯一确定摘要`,
    );
  }
  return matches[0] as string;
}

/** 原生可执行文件魔数、ELF/Mach-O/PE 头与目标架构硬校验。 */
export function verifyBinaryMagic(header: Buffer, asset: string): void {
  const arch = parseAssetArch(asset);
  const invalid = (reason: string): never => {
    throw fail('invalid-binary', `资产 ${asset} 的原生文件头或架构校验失败：${reason}`);
  };

  if (asset.endsWith('.exe')) {
    if (header.length < 0x40 || header[0] !== 0x4d || header[1] !== 0x5a) {
      return invalid('缺少 MZ 头');
    }
    const eLfanew = header.readUInt32LE(0x3c);
    if (eLfanew < 0x40 || eLfanew + 6 > header.length) {
      return invalid(`e_lfanew 偏移越界或不在已读取头范围内（${eLfanew}）`);
    }
    if (
      header[eLfanew] !== 0x50 ||
      header[eLfanew + 1] !== 0x45 ||
      header[eLfanew + 2] !== 0 ||
      header[eLfanew + 3] !== 0
    ) {
      return invalid('e_lfanew 处缺少 PE\\0\\0 签名');
    }
    const machine = header.readUInt16LE(eLfanew + 4);
    const expected = arch === 'arm64' ? 0xaa64 : 0x8664;
    if (machine !== expected) {
      return invalid(
        `PE machine 为 0x${machine.toString(16)}，目标架构要求 0x${expected.toString(16)}`,
      );
    }
    return;
  }

  if (asset.startsWith('officecli-mac-')) {
    if (header.length < 8) return invalid('Mach-O 头长度不足');
    let cpu: number;
    if (header[0] === 0xcf && header[1] === 0xfa && header[2] === 0xed && header[3] === 0xfe) {
      cpu = header.readUInt32LE(4);
    } else if (
      header[0] === 0xfe &&
      header[1] === 0xed &&
      header[2] === 0xfa &&
      header[3] === 0xcf
    ) {
      cpu = header.readUInt32BE(4);
    } else {
      return invalid('缺少 64 位 Mach-O magic');
    }
    const expectedCpu = arch === 'arm64' ? 0x0100000c : 0x01000007;
    if (cpu !== expectedCpu) {
      return invalid(
        `Mach-O cputype 为 0x${cpu.toString(16)}，目标架构要求 0x${expectedCpu.toString(16)}`,
      );
    }
    return;
  }

  // Linux ELF（含 alpine/musl 资产）
  if (
    header.length < 20 ||
    header[0] !== 0x7f ||
    header[1] !== 0x45 ||
    header[2] !== 0x4c ||
    header[3] !== 0x46
  ) {
    return invalid('缺少 0x7F ELF 魔数');
  }
  if (header[4] !== 2) return invalid(`EI_CLASS=${header[4] ?? 0}，要求 ELFCLASS64(2)`);
  if (header[5] !== 1) return invalid(`EI_DATA=${header[5] ?? 0}，要求小端 ELFDATA2LSB(1)`);
  const machine = header.readUInt16LE(18);
  const expectedMachine = arch === 'arm64' ? 183 : 62;
  if (machine !== expectedMachine) {
    return invalid(`ELF e_machine=${machine}，目标架构要求 ${expectedMachine}`);
  }
}

/** 创建带独立依赖注入的下载器实例；默认导出的 latest/download 共享默认实例。 */
export function createDownloader(deps: DownloadDeps = {}): Downloader {
  const fetchImpl: FetchLike = deps.fetchLike ?? defaultFetchLike;
  const env = deps.env ?? process.env;
  const timeoutMs = deps.timeoutMs ?? DEFAULT_PROBE_TIMEOUT_MS;
  const maxRedirects = deps.maxRedirects ?? MAX_REDIRECTS;
  const baseHeaders: Record<string, string> = {
    'user-agent': 'dsh-officecli/0.1',
    accept: '*/*',
  };
  if (deps.headers) {
    for (const [k, v] of Object.entries(deps.headers)) baseHeaders[k.toLowerCase()] = v;
  }

  const envAgents = new Map<string, EnvHttpProxyAgent>();
  const resolveDispatcher = (target: URL): unknown => {
    // 宿主/注入 dispatcher 优先（由宿主负责其代理策略）。
    if (deps.dispatcher !== undefined) return deps.dispatcher;
    const decision = proxyForUrl(target, env);
    if (!decision.useProxy) return undefined; // NO_PROXY 或无代理配置：直连，不走代理 dispatcher
    if (deps.createDispatcher) return deps.createDispatcher(decision, target);
    const key = `${decision.httpProxy ?? ''}|${decision.httpsProxy ?? ''}|${decision.noProxy}`;
    let agent = envAgents.get(key);
    if (!agent) {
      agent = new EnvHttpProxyAgent({
        httpProxy: decision.httpProxy,
        httpsProxy: decision.httpsProxy,
        noProxy: decision.noProxy,
      });
      envAgents.set(key, agent);
    }
    return agent;
  };

  /** 手动跟随重定向：最多 maxRedirects 跳、拒绝 HTTPS→HTTP 降级、跨源剥离凭据头。 */
  const requestFollowing = async (
    initialUrl: string,
    method: 'HEAD' | 'GET',
    signal: AbortSignal,
    extraHeaders?: Record<string, string>,
  ): Promise<{ res: FetchLikeResponse; finalUrl: string }> => {
    let currentUrl = initialUrl;
    let headers: Record<string, string> = { ...baseHeaders, ...extraHeaders };
    let redirects = 0;

    for (;;) {
      if (signal.aborted) throw abortError();
      const currentParsed = new URL(currentUrl);
      if (currentParsed.protocol !== 'http:' && currentParsed.protocol !== 'https:') {
        throw fail('invalid-redirect', `重定向目标协议非法：${currentUrl}`);
      }
      const init: FetchLikeInit = {
        method,
        headers: { ...headers },
        signal,
        redirect: 'manual',
      };
      const dispatcher = resolveDispatcher(currentParsed);
      if (dispatcher !== undefined) init.dispatcher = dispatcher;

      // fetch 拒绝时原样向上抛出（由上层按 signal.aborted / isAbortLike / 探测超时标志精确区分）
      const res: FetchLikeResponse = await fetchImpl(currentUrl, init);

      if (REDIRECT_STATUSES.has(res.status)) {
        await discardBody(res);
        if (redirects >= maxRedirects) {
          throw fail(
            'too-many-redirects',
            `HTTP 重定向超过最大跳数 ${maxRedirects}（疑似循环跳转）：${initialUrl}`,
          );
        }
        const location = getHeader(res.headers, 'location');
        if (!location) {
          throw fail(
            'invalid-redirect',
            `HTTP ${res.status} 重定向缺少 Location 头：${currentUrl}`,
          );
        }
        let nextUrl: URL;
        try {
          nextUrl = new URL(location, currentUrl);
        } catch {
          throw fail('invalid-redirect', `无效的 Location 重定向地址：${JSON.stringify(location)}`);
        }
        if (nextUrl.protocol !== 'http:' && nextUrl.protocol !== 'https:') {
          throw fail('invalid-redirect', `重定向目标协议不允许：${nextUrl.protocol}`);
        }
        if (currentParsed.protocol === 'https:' && nextUrl.protocol === 'http:') {
          throw fail(
            'redirect-downgrade',
            `拒绝 HTTPS 降级为 HTTP 的不安全重定向：${currentUrl} → ${nextUrl.href}`,
          );
        }
        if (currentParsed.origin !== nextUrl.origin) {
          headers = { ...headers };
          for (const sensitive of SENSITIVE_HEADERS) delete headers[sensitive];
        }
        currentUrl = nextUrl.href;
        redirects += 1;
        continue;
      }

      const finalUrl =
        typeof res.url === 'string' && res.url.trim() !== ''
          ? new URL(res.url, currentUrl).href
          : currentUrl;
      return { res, finalUrl };
    }
  };

  const latestFromBase = async (base: string, signal: AbortSignal): Promise<string> => {
    const latestUrl = `${base}/releases/latest`;
    let result = await requestFollowing(latestUrl, 'HEAD', signal);

    if (HEAD_FALLBACK_STATUSES.has(result.res.status)) {
      await discardBody(result.res);
      result = await requestFollowing(latestUrl, 'GET', signal);
    }

    if (result.res.status < 200 || result.res.status >= 300) {
      await discardBody(result.res);
      throw httpStatusError(result.res.status, latestUrl);
    }

    let version: string | undefined;
    try {
      const pathname = new URL(result.finalUrl).pathname;
      const m = /\/releases\/tag\/v(\d+\.\d+\.\d+)(?=$|\/)/.exec(pathname);
      if (m && m[1]) version = releaseTag(m[1]).slice(1);
    } finally {
      await discardBody(result.res);
    }

    if (!version) {
      throw fail(
        'latest-not-found',
        `无法从 ${latestUrl} 的最终响应 URL（${result.finalUrl}）解析 /releases/tag/vX.Y.Z 版本号`,
      );
    }
    return version;
  };

  const readManifestText = async (res: FetchLikeResponse): Promise<string> => {
    if (typeof res.text === 'function') {
      const text = await res.text();
      if (Buffer.byteLength(text, 'utf8') > MAX_MANIFEST_BYTES) {
        throw fail('manifest-invalid', 'SHA256SUMS 清单体积异常超限');
      }
      return text;
    }
    const chunks: Buffer[] = [];
    let total = 0;
    for await (const chunk of iterateBody(res.body)) {
      total += chunk.length;
      if (total > MAX_MANIFEST_BYTES) throw fail('manifest-invalid', 'SHA256SUMS 清单体积异常超限');
      chunks.push(chunk);
    }
    return Buffer.concat(chunks).toString('utf8');
  };

  const downloadOnce = async (
    base: string,
    tag: string,
    asset: string,
    dir: string,
    signal: AbortSignal,
    pause?: PauseToken,
    onProgress?: DownloadProgressListener,
  ): Promise<Download> => {
    if (signal.aborted) throw abortError();
    const immutableBase = `${base}/releases/download/${tag}`;
    const report = (downloaded: number, total: number | null): void => {
      if (!onProgress) return;
      try {
        onProgress({ downloaded, total });
      } catch {
        // 进度回调异常不得中断下载与校验
      }
    };

    /** 暂停后等待恢复；取消时抛出 aborted。 */
    const waitResume = async (): Promise<void> => {
      if (!pause) return;
      await pause.waitUntilResumed(signal);
      if (signal.aborted) throw abortError();
    };

    /** 无状态请求（清单/HEAD）：暂停时中止在途请求，恢复后重试同一请求。 */
    const requestPaused = async (
      url: string,
      method: 'HEAD' | 'GET',
    ): Promise<{ res: FetchLikeResponse; finalUrl: string }> => {
      for (;;) {
        if (signal.aborted) throw abortError();
        if (pause?.isPaused()) {
          await waitResume();
          continue;
        }
        const attempt = new AbortController();
        const unregister = pause ? pause.onPause(() => attempt.abort()) : () => undefined;
        try {
          const combined = pause ? AbortSignal.any([signal, attempt.signal]) : signal;
          return await requestFollowing(url, method, combined);
        } catch (err) {
          if (signal.aborted) throw abortError();
          if (pause?.isPaused() || attempt.signal.aborted) {
            await waitResume();
            continue;
          }
          throw err;
        } finally {
          unregister();
        }
      }
    };

    // 1) 先拉 SHA256SUMS 并解析唯一匹配摘要；拉不到或无匹配直接停止（HTTP 错误绝不换源）。
    const sumsResult = await requestPaused(`${immutableBase}/SHA256SUMS`, 'GET');
    if (sumsResult.res.status < 200 || sumsResult.res.status >= 300) {
      await discardBody(sumsResult.res);
      throw httpStatusError(sumsResult.res.status, `${immutableBase}/SHA256SUMS`);
    }
    let expectedSha: string;
    try {
      expectedSha = expectedSha256FromManifest(await readManifestText(sumsResult.res), asset);
    } finally {
      await discardBody(sumsResult.res);
    }
    if (signal.aborted) throw abortError();

    // 2) 下载固定版本资产并在 dir 下 wx 独占创建 .part；关闭后再对完整文件流式计算 SHA256。
    //    暂停：中止在途请求、保留 .part 与已写字节；恢复：带 Range: bytes=<offset>- 续传。
    await mkdir(dir, { recursive: true });
    const tempPath = path.join(dir, `.part.${process.pid}.${randomBytes(8).toString('hex')}`);
    let fh: FileHandle | undefined;
    let created = false;
    let succeeded = false;

    try {
      let offset = 0;
      let prefixChunks: Buffer[] = [];
      let prefixLen = 0;
      let restarts = 0;

      /** 丢弃已写入部分，下一次请求从头下载（非预取消，不计入失败）。 */
      const resetForRestart = async (): Promise<void> => {
        restarts += 1;
        if (restarts > MAX_RANGE_RESTARTS) {
          throw fail(
            'range-restart-limit',
            `资产 ${asset} 断点续传重启次数超过上限（${MAX_RANGE_RESTARTS}），已中止`,
          );
        }
        offset = 0;
        prefixChunks = [];
        prefixLen = 0;
        if (fh) await fh.truncate(0);
        report(0, null);
      };

      for (;;) {
        if (signal.aborted) throw abortError();
        if (pause?.isPaused()) {
          await waitResume();
          continue;
        }
        const attempt = new AbortController();
        const unregister = pause ? pause.onPause(() => attempt.abort()) : () => undefined;
        let pausedHere = false;
        try {
          const combined = pause ? AbortSignal.any([signal, attempt.signal]) : signal;
          const extra = offset > 0 ? { range: `bytes=${offset}-` } : undefined;
          const assetResult = await requestFollowing(
            `${immutableBase}/${asset}`,
            'GET',
            combined,
            extra,
          );
          const status = assetResult.res.status;
          let total: number | null = null;
          if (status === 416 && offset > 0) {
            await discardBody(assetResult.res);
            await resetForRestart();
            continue;
          }
          if (status === 200 && offset > 0) {
            // 服务端忽略 Range：丢弃已写部分，用本次完整响应从头写入
            await resetForRestart();
            total = parseByteCount(getHeader(assetResult.res.headers, 'content-length'));
          } else if (status === 206) {
            if (offset === 0) {
              await discardBody(assetResult.res);
              await resetForRestart();
              continue;
            }
            const rangeHeader = getHeader(assetResult.res.headers, 'content-range') ?? '';
            const match = /^bytes (\d+)-(\d+)\/(\d+|\*)$/i.exec(rangeHeader.trim());
            if (!match || Number(match[1]) !== offset) {
              await discardBody(assetResult.res);
              await resetForRestart();
              continue;
            }
            total = match[3] === '*' || match[3] === undefined ? null : parseByteCount(match[3]);
          } else if (status < 200 || status >= 300) {
            await discardBody(assetResult.res);
            throw httpStatusError(status, `${immutableBase}/${asset}`);
          } else {
            total = parseByteCount(getHeader(assetResult.res.headers, 'content-length'));
          }
          if (pause?.isPaused()) {
            await discardBody(assetResult.res);
            await waitResume();
            continue;
          }
          let handle = fh;
          if (!handle) {
            handle = await open(tempPath, 'wx');
            fh = handle;
            created = true;
          }
          report(offset, total);
          const iterator = iterateBody(assetResult.res.body)[Symbol.asyncIterator]();
          let streamEnded = false;
          for (;;) {
            if (signal.aborted) throw abortError();
            if (pause?.isPaused()) {
              pausedHere = true;
              attempt.abort();
              break;
            }
            const next = await iterator.next();
            if (next.done) {
              streamEnded = true;
              break;
            }
            const chunk = next.value;
            if (prefixLen < PREFIX_CAPTURE_BYTES) {
              const take = chunk.subarray(
                0,
                Math.min(chunk.length, PREFIX_CAPTURE_BYTES - prefixLen),
              );
              prefixChunks.push(take);
              prefixLen += take.length;
            }
            let written = 0;
            while (written < chunk.length) {
              const w = await handle.write(
                chunk,
                written,
                chunk.length - written,
                offset + written,
              );
              if (w.bytesWritten <= 0) {
                throw fail('write-failed', '写入临时文件时提前终止（bytesWritten=0）');
              }
              written += w.bytesWritten;
            }
            offset += chunk.length;
            report(offset, total);
          }
          if (pausedHere) {
            try {
              await iterator.return?.(undefined);
            } catch {
              // 已被暂停中止的流无需继续消费
            }
            await waitResume();
            continue;
          }
          if (streamEnded) break;
        } catch (err) {
          if (signal.aborted) throw abortError();
          if (pause?.isPaused() || attempt.signal.aborted) {
            // 暂停中止了在途请求：等恢复后按当前 offset 发 Range 续传
            await waitResume();
            continue;
          }
          throw err;
        } finally {
          unregister();
        }
      }

      if (signal.aborted) throw abortError();
      if (fh) {
        await fh.close();
        fh = undefined;
      }

      if (offset < MIN_BINARY_SIZE) {
        throw fail(
          'asset-too-small',
          `资产 ${asset} 体积仅 ${offset} 字节，小于最小 1 MiB 门禁，疑似截断或错误页`,
        );
      }
      // .part 已完整关闭：流式 SHA256 仅对完整文件计算；哈希异常不重试下载或换源。
      let actualSha: string;
      try {
        actualSha = await sha256File(tempPath, signal);
      } catch (err) {
        if (signal.aborted || isAbortLike(err)) throw abortError();
        throw fail(
          'hash-failed',
          `资产 ${asset} SHA256 计算失败：${err instanceof Error ? err.message : String(err)}`,
        );
      }
      if (signal.aborted) throw abortError();
      if (actualSha.toLowerCase() !== expectedSha.toLowerCase()) {
        throw fail(
          'checksum-mismatch',
          `资产 ${asset} SHA256 校验不符：期望 ${expectedSha.toLowerCase()}，实际 ${actualSha}`,
        );
      }

      const header = Buffer.concat(prefixChunks, prefixLen);
      verifyBinaryMagic(header, asset);

      succeeded = true;
      return { tempPath, source: base, asset, sha256: actualSha, size: offset };
    } finally {
      if (fh) {
        try {
          await fh.close();
        } catch {
          // 关闭失败继续执行清理。
        }
      }
      if (!succeeded && created) {
        try {
          await unlink(tempPath);
        } catch {
          // 仅删除本次创建的 .part 文件；清理失败不掩盖原始错误。
        }
      }
    }
  };

  return {
    async latest(source: string): Promise<string> {
      const bases = candidateSources(source);
      let lastErr: unknown;
      for (let i = 0; i < bases.length; i += 1) {
        // 每个默认源各自拥有完整 8 秒（或注入值）单次探测超时窗口；请求结束立即清理定时器
        const controller = new AbortController();
        let timedOut = false;
        const timeoutErr: Error & { code?: string } = new Error(
          `OfficeCLI 版本探测超时（${timeoutMs}ms）：${bases[i] as string}`,
        );
        timeoutErr.name = 'TimeoutError';
        timeoutErr.code = 'ETIMEDOUT';
        const timer = setTimeout(() => {
          timedOut = true;
          controller.abort(timeoutErr);
        }, timeoutMs);
        try {
          return await latestFromBase(bases[i] as string, controller.signal);
        } catch (err) {
          lastErr = err;
          if (timedOut && controller.signal.aborted) {
            // 仅本模块计时器触发的探测超时才算可换源超时；指定源/最后源抛 TimeoutError
            if (i < bases.length - 1) continue;
            throw timeoutErr;
          }
          if (isAbortLike(err) || i === bases.length - 1 || !isNetworkFailure(err)) throw err;
        } finally {
          clearTimeout(timer);
        }
      }
      throw lastErr;
    },

    async download(
      source: string,
      version: string,
      asset: string,
      dir: string,
      signal: AbortSignal,
      pause?: PauseToken,
      onProgress?: DownloadProgressListener,
    ): Promise<Download> {
      const bases = candidateSources(source);
      const tag = releaseTag(version); // 完整校验版本并剥离 -预发布/+构建 后缀为 vX.Y.Z
      parseAssetArch(asset);
      const absDir = path.resolve(dir); // 保证成功返回的 tempPath 始终为绝对路径
      const signalOrThrow = signal ?? new AbortController().signal;
      if (signalOrThrow.aborted) throw abortError();

      let lastErr: unknown;
      for (let i = 0; i < bases.length; i += 1) {
        try {
          return await downloadOnce(
            bases[i] as string,
            tag,
            asset,
            absDir,
            signalOrThrow,
            pause,
            onProgress,
          );
        } catch (err) {
          lastErr = err;
          // 调用方取消（signal.aborted 或 UND_ERR_ABORTED / AbortError）原样立即拒绝，绝不换源
          if (signalOrThrow.aborted || isAbortLike(err)) throw err;
          if (i === bases.length - 1 || !isNetworkFailure(err)) throw err;
        }
      }
      throw lastErr;
    },
  };
}

const defaultDownloader = createDownloader();

/** 查询最新版本：默认源 8 秒探测超时/网络不可达时回退下一源；指定源只用该源。返回纯净 `X.Y.Z`。 */
export function latest(source: string): Promise<string> {
  return defaultDownloader.latest(source);
}

/** 固定版本下载并硬校验 SHA256SUMS、≥1MiB 体积与原生魔数/架构；文件尚未执行，交由调用方安装。 */
export function download(
  source: string,
  version: string,
  asset: string,
  dir: string,
  signal: AbortSignal,
  pause?: PauseToken,
  onProgress?: DownloadProgressListener,
): Promise<Download> {
  return defaultDownloader.download(source, version, asset, dir, signal, pause, onProgress);
}
