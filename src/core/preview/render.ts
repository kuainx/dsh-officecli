/**
 * 预览调度器（设计稿 §7.1–§7.3 / T18）：
 * - 先 flush 并复制一致快照，再按文档哈希 + 后端版本构造二级缓存键（PDF 一级、PNG/grid/range 二级）。
 * - 仅原子发布校验通过的完整产物；读取缓存时核对存在性、元数据与文件内容身份。
 * - 自动模式按候选顺序降级并记录 degradedFrom/reason；显式后端失败不降级。
 * - Word COM 运行失败触发 10 分钟进程内熔断（600000ms 边界），probe(true) 可重置。
 */
import { spawn as nodeSpawn } from 'node:child_process';
import type { ChildProcess, SpawnOptions } from 'node:child_process';
import { copyFile, lstat, mkdir, mkdtemp, readFile, rm } from 'node:fs/promises';
import path from 'node:path';
import { abortError, fail, isAbortError } from '../errors.js';
import { sha256Bytes, sha256File } from '../hash.js';
import type { PreviewMode, Req } from '../requests.js';
import type { Task } from '../tasks.js';
import {
  assertPngFile,
  htmlShot,
  MAX_PNG_BYTES,
  parsePngHeader,
  publishFile,
  writeFileAtomic,
} from './html.js';
import {
  findPreviewTool,
  grid,
  librePdf,
  pageCount,
  raster,
  type PageImage,
  type PreviewToolPaths,
  type RenderDeps,
} from './pdf.js';
import {
  assertPagesWithin,
  candidates,
  normalizePreview,
  type Backend,
  type PreviewRequest,
  type Renderer,
} from './request.js';
import { hasWordCleanupRisk, WORD_CLEANUP_HINT, wordPdf } from './word.js';

export type Fidelity = 'native' | 'libreoffice' | 'approximate-html';
export type ProbeToolName = 'python' | 'soffice' | 'pdfinfo' | 'pdftoppm' | 'officecli';

export const WORD_COOLDOWN_MS = 600_000;
const HTML_TOTAL_PAGES_REASON = 'HTML 后端仅逐页截图，无法获知文档物理总页数（totalPages 为 null）';

const FIDELITY: Readonly<Record<Renderer, Fidelity>> = {
  'word-com': 'native',
  libreoffice: 'libreoffice',
  html: 'approximate-html',
};

export interface BackendStatus {
  backend: Renderer;
  available: boolean;
  fidelity: Fidelity;
  detail: string;
  reason?: string;
  cooldownRemainingMs?: number;
}

export interface PreviewImage {
  kind: 'page' | 'grid' | 'range';
  path: string;
  page?: number;
  pages?: number[];
  range?: string;
  width: number;
  height: number;
}

export interface PreviewResult {
  backend: Renderer;
  fidelity: Fidelity;
  totalPages: number | null;
  totalPagesReason?: string;
  renderedPages: number[];
  dpi: number | null;
  mode: PreviewMode;
  range?: string;
  images: PreviewImage[];
  degradedFrom?: Renderer;
  reason?: string;
}

export interface ProbeHtmlCheck {
  ok: boolean;
  version?: string;
  detail?: string;
  reason?: string;
}

export interface ProbeDeps {
  env?: NodeJS.ProcessEnv;
  spawn?: typeof nodeSpawn;
  now?: () => number;
  platform?: NodeJS.Platform;
  timeoutMs?: number;
  pythonPath?: string;
  toolPath?: PreviewToolPaths;
  officeCliPath?: string;
  locateOfficeCli?: () => string | null | Promise<string | null>;
  locateTool?: (name: ProbeToolName) => string | null | Promise<string | null>;
  probeHtml?: (binary: string | null) => ProbeHtmlCheck | Promise<ProbeHtmlCheck>;
}

export interface PreviewDeps {
  env?: NodeJS.ProcessEnv;
  spawn?: typeof nodeSpawn;
  now?: () => number;
  platform?: NodeJS.Platform;
  timeoutMs?: number;
  pythonPath?: string;
  scriptPath?: string;
  toolPath?: PreviewToolPaths;
  officeCliPath?: string;
  versions?: Partial<Record<Renderer, string>>;
  cacheDir?: string;
  wordTimeoutMs?: number;
  processTimeoutMs?: number;
  signal?: AbortSignal;
  locateTool?: ProbeDeps['locateTool'];
  probeHtml?: ProbeDeps['probeHtml'];
}

// ------------------------------ 熔断状态 ------------------------------

let wordCircuitUntilMs = 0;
const WORD_CIRCUIT_REASON = '最近一次 Word 预览运行失败，已进入冷却';

function wordCircuitRemaining(nowMs: number): number {
  if (wordCircuitUntilMs === 0) return 0;
  if (wordCircuitUntilMs > nowMs) return wordCircuitUntilMs - nowMs;
  wordCircuitUntilMs = 0;
  return 0;
}

function tripWordCircuit(nowMs: number): void {
  wordCircuitUntilMs = nowMs + WORD_COOLDOWN_MS;
}

// ------------------------------ 探测 ------------------------------

const PY_PROBE_SCRIPT = [
  'import importlib.util, json, sys',
  'mods = ("win32com.client", "pythoncom", "win32process", "win32gui", "win32api", "pywintypes")',
  'missing = []',
  'for m in mods:',
  '    try:',
  '        if importlib.util.find_spec(m) is None:',
  '            missing.append(m)',
  '    except Exception:',
  '        missing.append(m)',
  'word = False',
  'try:',
  '    import winreg',
  '    k = winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\\CLSID")',
  '    winreg.CloseKey(k)',
  '    word = True',
  'except Exception:',
  '    pass',
  'print(json.dumps({"ok": not missing and word, "missing": missing, "word": word, "version": ".".join(map(str, sys.version_info[:3]))}))',
].join('\n');

interface BaseStatus {
  available: boolean;
  detail: string;
  reason?: string;
}

interface RunResult {
  code: number | null;
  signal: NodeJS.Signals | null;
  stdout: string;
  stderr: string;
  error?: NodeJS.ErrnoException;
}

function errorMessage(err: unknown): string {
  if (err instanceof Error) return err.message;
  return String(err);
}

function errorCode(err: unknown): string | undefined {
  if (err && typeof err === 'object') {
    const code = (err as { code?: unknown }).code;
    if (typeof code === 'string' && code !== '') return code;
  }
  return undefined;
}

function errorHint(err: unknown): string | undefined {
  if (err && typeof err === 'object') {
    const hint = (err as { hint?: unknown }).hint;
    if (typeof hint === 'string' && hint !== '') return hint;
  }
  return undefined;
}

function throwIfAborted(signal?: AbortSignal): void {
  if (signal?.aborted) throw abortError('预览渲染已取消');
}

function cancellationError(err: unknown): Error {
  if (err instanceof Error && (isAbortError(err) || hasWordCleanupRisk(err))) return err;
  return abortError('预览渲染已取消');
}

function truncate(text: string, max: number): string {
  if (text.length <= max) return text;
  return `${text.slice(0, max)}…`;
}

function runTool(
  command: string,
  args: string[],
  deps: { spawn?: typeof nodeSpawn; env?: NodeJS.ProcessEnv; timeoutMs?: number },
): Promise<RunResult> {
  return new Promise((resolve) => {
    let settled = false;
    let child: ChildProcess | undefined;
    let stdout = '';
    let stderr = '';
    let timer: ReturnType<typeof setTimeout> | undefined;
    const finish = (res: RunResult) => {
      if (settled) return;
      settled = true;
      if (timer) clearTimeout(timer);
      resolve(res);
    };
    const timeoutMs = deps.timeoutMs ?? 8_000;
    timer = setTimeout(() => {
      try {
        child?.kill();
      } catch {
        // ignore
      }
      finish({
        code: null,
        signal: null,
        stdout,
        stderr,
        error: Object.assign(new Error(`命令超时（${timeoutMs}ms）`), { code: 'ETIMEDOUT' }),
      });
    }, timeoutMs);
    const options: SpawnOptions = {
      shell: false,
      windowsHide: true,
      stdio: ['ignore', 'pipe', 'pipe'],
      env: deps.env ?? process.env,
    };
    try {
      const spawnImpl = deps.spawn ?? nodeSpawn;
      child = spawnImpl(command, args, options);
    } catch (err) {
      finish({
        code: null,
        signal: null,
        stdout: '',
        stderr: '',
        error: err as NodeJS.ErrnoException,
      });
      return;
    }
    child.stdout?.on('data', (chunk: Buffer | string) => {
      stdout += Buffer.isBuffer(chunk) ? chunk.toString('utf8') : chunk;
      if (stdout.length > 256 * 1024) {
        try {
          child?.kill();
        } catch {
          // ignore
        }
      }
    });
    child.stderr?.on('data', (chunk: Buffer | string) => {
      stderr += Buffer.isBuffer(chunk) ? chunk.toString('utf8') : chunk;
      if (stderr.length > 256 * 1024) {
        try {
          child?.kill();
        } catch {
          // ignore
        }
      }
    });
    child.on('error', (err: NodeJS.ErrnoException) => {
      finish({ code: null, signal: null, stdout, stderr, error: err });
    });
    child.on('close', (code, signal) => {
      finish({ code, signal, stdout, stderr });
    });
  });
}

async function locateProbeTool(name: ProbeToolName, deps: ProbeDeps): Promise<string | null> {
  if (name === 'officecli' && deps.locateOfficeCli) {
    const located = await deps.locateOfficeCli();
    return typeof located === 'string' && located.trim() !== '' ? located : null;
  }
  if (deps.locateTool) {
    const located = await deps.locateTool(name);
    return typeof located === 'string' && located.trim() !== '' ? located : null;
  }
  const env = deps.env ?? process.env;
  if (name === 'python') {
    if (typeof deps.pythonPath === 'string' && deps.pythonPath.trim() !== '')
      return deps.pythonPath;
    return findPreviewTool('python', env);
  }
  if (name === 'officecli') {
    if (typeof deps.officeCliPath === 'string' && deps.officeCliPath.trim() !== '') {
      return deps.officeCliPath;
    }
    return findPreviewTool('officecli', env);
  }
  const explicit = deps.toolPath?.[name];
  if (typeof explicit === 'string' && explicit.trim() !== '') return explicit;
  return findPreviewTool(name, env);
}

async function probeWordBase(deps: ProbeDeps): Promise<BaseStatus> {
  const platform = deps.platform ?? process.platform;
  if (platform !== 'win32') {
    return {
      available: false,
      detail: '不可用（仅支持 Windows）',
      reason: 'Word COM 预览仅支持 Windows',
    };
  }
  let pythonPath: string | null;
  try {
    pythonPath = await locateProbeTool('python', deps);
  } catch (err) {
    const reason = `无法定位 python：${errorMessage(err)}`;
    return { available: false, detail: '不可用（无法定位 python）', reason };
  }
  if (!pythonPath) {
    return {
      available: false,
      detail: '不可用（缺少 python）',
      reason: '未找到 python 可执行文件（需要 Python 3 + pywin32）',
    };
  }
  const res = await runTool(pythonPath, ['-c', PY_PROBE_SCRIPT], {
    spawn: deps.spawn,
    env: deps.env,
    timeoutMs: deps.timeoutMs,
  });
  if (res.error) {
    return {
      available: false,
      detail: '不可用（python 无法运行）',
      reason: `Python 兼容性探测无法启动：${res.error.message}`,
    };
  }
  if (res.code !== 0) {
    const detail = truncate((res.stderr || res.stdout).trim(), 200);
    return {
      available: false,
      detail: '不可用（python 探测失败）',
      reason: `Python 兼容性探测失败（退出码 ${res.code ?? 'null'}）${detail ? `：${detail}` : ''}`,
    };
  }
  let parsed: Record<string, unknown> | null = null;
  try {
    const line = res.stdout
      .trim()
      .split(/\r?\n/)
      .filter((entry) => entry.trim() !== '')
      .pop();
    if (line) parsed = JSON.parse(line) as Record<string, unknown>;
  } catch {
    parsed = null;
  }
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    return {
      available: false,
      detail: '不可用（python 探测输出无效）',
      reason: 'Python 兼容性探测输出无法解析为 JSON',
    };
  }
  const version = typeof parsed.version === 'string' ? parsed.version : '';
  const missing = Array.isArray(parsed.missing)
    ? parsed.missing.filter((entry): entry is string => typeof entry === 'string')
    : [];
  if (missing.length > 0) {
    return {
      available: false,
      detail: `缺少 pywin32：${missing.join(', ')}`,
      reason: `缺少 pywin32 组件：${missing.join(', ')}`,
    };
  }
  if (parsed.word !== true) {
    return {
      available: false,
      detail: '未检测到 Word COM 注册',
      reason: '未检测到 Word COM 注册（Word.Application）',
    };
  }
  const missingTools: string[] = [];
  for (const tool of ['pdftoppm', 'pdfinfo'] as const) {
    let found: string | null = null;
    try {
      found = await locateProbeTool(tool, deps);
    } catch {
      found = null;
    }
    if (!found) missingTools.push(tool);
  }
  if (missingTools.length > 0) {
    return {
      available: false,
      detail: `缺少 Poppler：${missingTools.join(' / ')}`,
      reason: `缺少 Poppler 工具：${missingTools.join('、')}（Word 导出后需要 pdfinfo 与 pdftoppm）`,
    };
  }
  return {
    available: true,
    detail: `可用（Word + Python ${version || '3'} + pywin32 + pdftoppm）`,
  };
}

async function probeLibreBase(deps: ProbeDeps): Promise<BaseStatus> {
  const missing: string[] = [];
  for (const tool of ['soffice', 'pdftoppm', 'pdfinfo'] as const) {
    let found: string | null = null;
    try {
      found = await locateProbeTool(tool, deps);
    } catch {
      found = null;
    }
    if (!found) missing.push(tool);
  }
  if (missing.length > 0) {
    const detail =
      missing.length === 1 && missing[0] === 'soffice'
        ? '未检测到 soffice'
        : `缺少 ${missing.join(' / ')}`;
    return {
      available: false,
      detail,
      reason: `缺少 ${missing.join('、')}（LibreOffice 预览需要 soffice 与 Poppler）`,
    };
  }
  return { available: true, detail: '可用（soffice + pdftoppm）' };
}

async function probeHtmlBase(deps: ProbeDeps): Promise<BaseStatus> {
  let binary: string | null = null;
  try {
    binary = await locateProbeTool('officecli', deps);
  } catch {
    binary = null;
  }
  if (deps.probeHtml) {
    try {
      const check = await deps.probeHtml(binary);
      if (check && check.ok) {
        return {
          available: true,
          detail:
            check.detail ??
            `可用（${check.version ? `officecli ${check.version}` : 'officecli 截图'}，显式 --render html）`,
        };
      }
      const reason = check?.reason ?? 'HTML 截图自检失败';
      return { available: false, detail: `不可用（${reason}）`, reason };
    } catch (err) {
      const reason = `HTML 截图自检异常：${errorMessage(err)}`;
      return { available: false, detail: `不可用（${reason}）`, reason };
    }
  }
  if (!binary) {
    return {
      available: false,
      detail: '不可用（缺少 officecli）',
      reason: '未找到 officecli 可执行文件，无法执行 HTML 截图',
    };
  }
  const res = await runTool(binary, ['--version'], {
    spawn: deps.spawn,
    env: deps.env,
    timeoutMs: deps.timeoutMs,
  });
  if (res.error) {
    return {
      available: false,
      detail: '不可用（officecli 无法执行）',
      reason: `officecli 自检失败：${res.error.message}`,
    };
  }
  const text =
    (res.stdout || '')
      .trim()
      .split(/\r?\n/)
      .filter((entry) => entry.trim() !== '')[0] ?? '';
  if (res.code !== 0) {
    return {
      available: false,
      detail: '不可用（officecli 自检失败）',
      reason: `officecli 自检失败（退出码 ${res.code ?? 'null'}）：${truncate((res.stderr || text).trim(), 200)}`,
    };
  }
  return {
    available: true,
    detail: `可用（${text || 'officecli'}，显式 --render html）`,
  };
}

function baseToStatus(base: BaseStatus, backend: Renderer): BackendStatus {
  const status: BackendStatus = {
    backend,
    available: base.available,
    fidelity: FIDELITY[backend],
    detail: base.detail,
  };
  if (base.reason !== undefined) status.reason = base.reason;
  return status;
}

export async function probe(reset = false, deps: ProbeDeps = {}): Promise<BackendStatus[]> {
  const clock = deps.now ?? Date.now;
  if (reset === true) {
    wordCircuitUntilMs = 0;
  }
  const remaining = wordCircuitRemaining(clock());
  const safe = async (fn: () => Promise<BaseStatus>): Promise<BaseStatus> => {
    try {
      return await fn();
    } catch (err) {
      const reason = `探测异常：${errorMessage(err)}`;
      return { available: false, detail: `不可用（${reason}）`, reason };
    }
  };
  const [wordBase, libreBase, htmlBase] = await Promise.all([
    safe(() => probeWordBase(deps)),
    safe(() => probeLibreBase(deps)),
    safe(() => probeHtmlBase(deps)),
  ]);
  let word = baseToStatus(wordBase, 'word-com');
  if (remaining > 0) {
    word = {
      backend: 'word-com',
      available: false,
      fidelity: 'native',
      detail: wordBase.available ? `${wordBase.detail}；当前熔断冷却中` : wordBase.detail,
      reason: `word-com 熔断冷却中（剩余 ${remaining}ms）：${WORD_CIRCUIT_REASON}`,
      cooldownRemainingMs: remaining,
    };
  }
  return [word, baseToStatus(libreBase, 'libreoffice'), baseToStatus(htmlBase, 'html')];
}

function probeDepsFromPreview(t: Task, deps: PreviewDeps): ProbeDeps {
  return {
    env: deps.env,
    spawn: deps.spawn,
    now: deps.now,
    platform: deps.platform,
    timeoutMs: deps.timeoutMs,
    pythonPath: deps.pythonPath,
    toolPath: deps.toolPath,
    officeCliPath:
      deps.officeCliPath ??
      (typeof t.binary?.path === 'string' && t.binary.path.trim() !== ''
        ? t.binary.path
        : undefined),
    locateTool: deps.locateTool,
    probeHtml: deps.probeHtml,
  };
}

function availableBackends(statuses: BackendStatus[]): Renderer[] {
  return statuses.filter((item) => item.available).map((item) => item.backend);
}

// ------------------------------ 缓存 ------------------------------

interface CacheMeta {
  kind: 'pdf' | 'page' | 'grid' | 'range';
  material: string;
  draftHash: string;
  format: string;
  backend: Renderer;
  version: string;
  dpi: number | null;
  pages: number[];
  range: string | null;
  filename: string;
  bytes: number;
  sha256: string;
  totalPages: number | null;
  width: number | null;
  height: number | null;
}

type CacheExpectation = Pick<
  CacheMeta,
  'kind' | 'material' | 'draftHash' | 'format' | 'backend' | 'version' | 'dpi' | 'pages' | 'range'
>;

interface ArtifactPaths {
  finalPath: string;
  metaPath: string;
}

interface ArtifactSize {
  path: string;
  width: number;
  height: number;
}

interface StageExtra {
  totalPages: number | null;
  width: number | null;
  height: number | null;
}

const inflight = new Map<string, Promise<unknown>>();

function shared<T>(key: string, fn: () => Promise<T>): Promise<T> {
  const existing = inflight.get(key);
  if (existing) return existing as Promise<T>;
  const holder: { promise?: Promise<T> } = {};
  const promise = fn().finally(() => {
    if (inflight.get(key) === holder.promise) inflight.delete(key);
  });
  holder.promise = promise;
  inflight.set(key, promise);
  return promise;
}

function artifactPaths(
  cacheDir: string,
  kind: CacheMeta['kind'],
  material: string,
  ext: 'pdf' | 'png',
): ArtifactPaths {
  const key = sha256Bytes(material).slice(0, 32);
  const base = `${kind}-${key}`;
  return {
    finalPath: path.join(cacheDir, `${base}.${ext}`),
    metaPath: path.join(cacheDir, `${base}.json`),
  };
}

async function readCachedArtifact(
  paths: ArtifactPaths,
  expected: CacheExpectation,
  ext: 'pdf' | 'png',
): Promise<CacheMeta | null> {
  try {
    const metaInfo = await lstat(paths.metaPath);
    if (metaInfo.isSymbolicLink() || !metaInfo.isFile()) return null;
    if (metaInfo.size <= 0 || metaInfo.size > 1024 * 1024) return null;
    let parsed: unknown;
    try {
      parsed = JSON.parse(await readFile(paths.metaPath, 'utf8'));
    } catch {
      return null;
    }
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return null;
    const meta = parsed as Partial<CacheMeta>;
    if (
      meta.kind !== expected.kind ||
      meta.material !== expected.material ||
      meta.draftHash !== expected.draftHash ||
      meta.format !== expected.format ||
      meta.backend !== expected.backend ||
      meta.version !== expected.version ||
      meta.dpi !== expected.dpi ||
      meta.range !== expected.range
    ) {
      return null;
    }
    if (!Array.isArray(meta.pages) || meta.pages.length !== expected.pages.length) return null;
    for (let i = 0; i < expected.pages.length; i += 1) {
      if (meta.pages[i] !== expected.pages[i]) return null;
    }
    if (meta.filename !== path.basename(paths.finalPath)) return null;
    if (typeof meta.bytes !== 'number' || !Number.isSafeInteger(meta.bytes) || meta.bytes <= 0) {
      return null;
    }
    if (typeof meta.sha256 !== 'string' || !/^[0-9a-f]{64}$/.test(meta.sha256)) return null;
    const artifactInfo = await lstat(paths.finalPath);
    if (artifactInfo.isSymbolicLink() || !artifactInfo.isFile()) return null;
    if (artifactInfo.size !== meta.bytes) return null;
    if (ext === 'png' && artifactInfo.size > MAX_PNG_BYTES) return null;
    const buf = await readFile(paths.finalPath);
    if (buf.length !== meta.bytes) return null;
    if (sha256Bytes(buf) !== meta.sha256) return null;
    if (ext === 'png') {
      if (
        typeof meta.width !== 'number' ||
        typeof meta.height !== 'number' ||
        !Number.isSafeInteger(meta.width) ||
        !Number.isSafeInteger(meta.height)
      ) {
        return null;
      }
      const header = parsePngHeader(buf, '缓存 PNG');
      if (header.width !== meta.width || header.height !== meta.height) return null;
    } else {
      if (buf.toString('latin1', 0, 5) !== '%PDF-') return null;
      if (
        typeof meta.totalPages !== 'number' ||
        !Number.isSafeInteger(meta.totalPages) ||
        meta.totalPages < 1
      ) {
        return null;
      }
    }
    return meta as CacheMeta;
  } catch {
    return null;
  }
}

async function publishArtifact(
  stagedFile: string,
  paths: ArtifactPaths,
  expected: CacheExpectation,
  extra: StageExtra,
): Promise<CacheMeta> {
  const buf = await readFile(stagedFile);
  if (buf.length === 0) throw fail('preview-render-failed', '渲染产物为空，拒绝发布缓存');
  const sha256 = sha256Bytes(buf);
  const meta: CacheMeta = {
    ...expected,
    ...extra,
    filename: path.basename(paths.finalPath),
    bytes: buf.length,
    sha256,
  };
  await publishFile(stagedFile, paths.finalPath);
  await writeFileAtomic(paths.metaPath, JSON.stringify(meta));
  return meta;
}

async function withStageDir<T>(cacheDir: string, fn: (dir: string) => Promise<T>): Promise<T> {
  const dir = await mkdtemp(path.join(cacheDir, '.stage-'));
  try {
    return await fn(dir);
  } finally {
    await rm(dir, { recursive: true, force: true }).catch(() => undefined);
  }
}

function makeRenderDeps(deps: PreviewDeps): RenderDeps {
  return {
    spawn: deps.spawn,
    env: deps.env,
    toolPath: deps.toolPath,
    timeoutMs: deps.processTimeoutMs,
    signal: deps.signal,
  };
}

function rendererVersion(t: Task, backend: Renderer, deps: PreviewDeps): string {
  const custom = deps.versions?.[backend];
  if (typeof custom === 'string' && custom.trim() !== '') return custom.trim();
  if (backend === 'html') {
    const version =
      typeof t.binary?.version === 'string' && t.binary.version.trim() !== ''
        ? t.binary.version.trim()
        : 'unknown';
    return `officecli@${version}`;
  }
  if (backend === 'word-com') return 'script@1';
  return 'libreoffice@1';
}

// ------------------------------ 渲染执行 ------------------------------

interface Snapshot {
  task: Task;
  hash: string;
  dir: string;
}

function taskFormat(t: Task): string {
  const raw = typeof t.source?.format === 'string' ? t.source.format : '';
  return raw.trim().toLowerCase().replace(/^\./, '');
}

async function createSnapshot(t: Task, cacheDir: string, signal?: AbortSignal): Promise<Snapshot> {
  await mkdir(cacheDir, { recursive: true });
  const dir = await mkdtemp(path.join(cacheDir, '.snapshot-'));
  try {
    const base = path.basename(t.workFile);
    if (!base) throw new Error('工作副本缺少文件名');
    const file = path.join(dir, base);
    await copyFile(t.workFile, file);
    const hash = await sha256File(file, signal);
    return { task: { ...t, workFile: file }, hash, dir };
  } catch (err) {
    await rm(dir, { recursive: true, force: true }).catch(() => undefined);
    if (signal?.aborted || isAbortError(err)) throw cancellationError(err);
    throw fail('preview-render-failed', `无法创建一致预览快照：${errorMessage(err)}`);
  }
}

function pageRequest(norm: PreviewRequest, page: number): PreviewRequest {
  return {
    mode: 'pages',
    pages: [page],
    pageSpec: String(page),
    range: null,
    dpi: norm.dpi,
    backend: norm.backend,
  };
}

interface PdfPageBase {
  draftHash: string;
  format: string;
  backend: Renderer;
  version: string;
  pdfPath: string;
  dpi: number;
}

async function ensurePdf(
  snap: Snapshot,
  format: string,
  backend: Renderer,
  version: string,
  cacheDir: string,
  deps: PreviewDeps,
): Promise<{ path: string; totalPages: number }> {
  throwIfAborted(deps.signal);
  const material = [snap.hash, format, backend, version].join('|');
  const paths = artifactPaths(cacheDir, 'pdf', material, 'pdf');
  const expected: CacheExpectation = {
    kind: 'pdf',
    material,
    draftHash: snap.hash,
    format,
    backend,
    version,
    dpi: null,
    pages: [],
    range: null,
  };
  const hit = await readCachedArtifact(paths, expected, 'pdf');
  if (hit && typeof hit.totalPages === 'number') {
    return { path: paths.finalPath, totalPages: hit.totalPages };
  }
  return shared(`pdf:${paths.finalPath}`, async () => {
    const again = await readCachedArtifact(paths, expected, 'pdf');
    if (again && typeof again.totalPages === 'number') {
      return { path: paths.finalPath, totalPages: again.totalPages };
    }
    return withStageDir(cacheDir, async (stageDir) => {
      const staged = path.join(stageDir, 'export.pdf');
      const renderDeps = makeRenderDeps(deps);
      if (backend === 'word-com') {
        await wordPdf(snap.task, staged, deps.signal, {
          spawn: deps.spawn,
          pythonPath: deps.pythonPath,
          scriptPath: deps.scriptPath,
          env: deps.env,
          timeoutMs: deps.wordTimeoutMs,
        });
      } else if (backend === 'libreoffice') {
        await librePdf(snap.task, staged, renderDeps);
      } else {
        throw fail('invalid-argument', `不支持的 PDF 预览后端：${backend}`);
      }
      const totalPages = await pageCount(staged, renderDeps);
      throwIfAborted(deps.signal);
      await publishArtifact(staged, paths, expected, { totalPages, width: null, height: null });
      return { path: paths.finalPath, totalPages };
    });
  });
}

async function ensurePdfPage(
  base: PdfPageBase,
  page: number,
  cacheDir: string,
  deps: PreviewDeps,
): Promise<ArtifactSize> {
  throwIfAborted(deps.signal);
  const material = [
    base.draftHash,
    base.format,
    base.backend,
    base.version,
    `dpi:${base.dpi}`,
    `page:${page}`,
  ].join('|');
  const paths = artifactPaths(cacheDir, 'page', material, 'png');
  const expected: CacheExpectation = {
    kind: 'page',
    material,
    draftHash: base.draftHash,
    format: base.format,
    backend: base.backend,
    version: base.version,
    dpi: base.dpi,
    pages: [page],
    range: null,
  };
  const hit = await readCachedArtifact(paths, expected, 'png');
  if (hit && typeof hit.width === 'number' && typeof hit.height === 'number') {
    return { path: paths.finalPath, width: hit.width, height: hit.height };
  }
  return shared(`page:${paths.finalPath}`, async () => {
    const again = await readCachedArtifact(paths, expected, 'png');
    if (again && typeof again.width === 'number' && typeof again.height === 'number') {
      return { path: paths.finalPath, width: again.width, height: again.height };
    }
    return withStageDir(cacheDir, async (stageDir) => {
      const staged = path.join(stageDir, 'page.png');
      await raster(base.pdfPath, page, base.dpi, staged, makeRenderDeps(deps));
      throwIfAborted(deps.signal);
      const size = await assertPngFile(staged, '页面栅格输出');
      throwIfAborted(deps.signal);
      await publishArtifact(staged, paths, expected, {
        totalPages: null,
        width: size.width,
        height: size.height,
      });
      return { path: paths.finalPath, width: size.width, height: size.height };
    });
  });
}

async function ensurePdfGrid(
  base: Omit<PdfPageBase, 'pdfPath'>,
  pages: number[],
  pdfPath: string,
  cacheDir: string,
  deps: PreviewDeps,
): Promise<ArtifactSize> {
  throwIfAborted(deps.signal);
  const material = [
    base.draftHash,
    base.format,
    base.backend,
    base.version,
    `dpi:${base.dpi}`,
    `grid:${pages.join(',')}`,
  ].join('|');
  const paths = artifactPaths(cacheDir, 'grid', material, 'png');
  const expected: CacheExpectation = {
    kind: 'grid',
    material,
    draftHash: base.draftHash,
    format: base.format,
    backend: base.backend,
    version: base.version,
    dpi: base.dpi,
    pages: [...pages],
    range: null,
  };
  const hit = await readCachedArtifact(paths, expected, 'png');
  if (hit && typeof hit.width === 'number' && typeof hit.height === 'number') {
    return { path: paths.finalPath, width: hit.width, height: hit.height };
  }
  return shared(`grid:${paths.finalPath}`, async () => {
    const again = await readCachedArtifact(paths, expected, 'png');
    if (again && typeof again.width === 'number' && typeof again.height === 'number') {
      return { path: paths.finalPath, width: again.width, height: again.height };
    }
    const images: PageImage[] = [];
    for (const page of pages) {
      throwIfAborted(deps.signal);
      const art = await ensurePdfPage({ ...base, pdfPath }, page, cacheDir, deps);
      throwIfAborted(deps.signal);
      images.push({ page, path: art.path });
    }
    return withStageDir(cacheDir, async (stageDir) => {
      const staged = path.join(stageDir, 'grid.png');
      const size = await grid(images, staged);
      throwIfAborted(deps.signal);
      await publishArtifact(staged, paths, expected, {
        totalPages: null,
        width: size.width,
        height: size.height,
      });
      return { path: paths.finalPath, width: size.width, height: size.height };
    });
  });
}

async function ensureHtmlPage(
  snap: Snapshot,
  norm: PreviewRequest,
  page: number,
  format: string,
  version: string,
  cacheDir: string,
  signal?: AbortSignal,
): Promise<ArtifactSize> {
  throwIfAborted(signal);
  const material = [snap.hash, format, 'html', version, `page:${page}`].join('|');
  const paths = artifactPaths(cacheDir, 'page', material, 'png');
  const expected: CacheExpectation = {
    kind: 'page',
    material,
    draftHash: snap.hash,
    format,
    backend: 'html',
    version,
    dpi: null,
    pages: [page],
    range: null,
  };
  const hit = await readCachedArtifact(paths, expected, 'png');
  if (hit && typeof hit.width === 'number' && typeof hit.height === 'number') {
    return { path: paths.finalPath, width: hit.width, height: hit.height };
  }
  return shared(`page:${paths.finalPath}`, async () => {
    const again = await readCachedArtifact(paths, expected, 'png');
    if (again && typeof again.width === 'number' && typeof again.height === 'number') {
      return { path: paths.finalPath, width: again.width, height: again.height };
    }
    return withStageDir(cacheDir, async (stageDir) => {
      const staged = path.join(stageDir, 'page.png');
      await htmlShot(snap.task, pageRequest(norm, page), staged, signal);
      throwIfAborted(signal);
      const size = await assertPngFile(staged, 'HTML 截图输出');
      throwIfAborted(signal);
      await publishArtifact(staged, paths, expected, {
        totalPages: null,
        width: size.width,
        height: size.height,
      });
      return { path: paths.finalPath, width: size.width, height: size.height };
    });
  });
}

async function ensureHtmlGrid(
  snap: Snapshot,
  norm: PreviewRequest,
  pages: number[],
  format: string,
  version: string,
  cacheDir: string,
  signal?: AbortSignal,
): Promise<ArtifactSize> {
  throwIfAborted(signal);
  const material = [snap.hash, format, 'html', version, `grid:${pages.join(',')}`].join('|');
  const paths = artifactPaths(cacheDir, 'grid', material, 'png');
  const expected: CacheExpectation = {
    kind: 'grid',
    material,
    draftHash: snap.hash,
    format,
    backend: 'html',
    version,
    dpi: null,
    pages: [...pages],
    range: null,
  };
  const hit = await readCachedArtifact(paths, expected, 'png');
  if (hit && typeof hit.width === 'number' && typeof hit.height === 'number') {
    return { path: paths.finalPath, width: hit.width, height: hit.height };
  }
  return shared(`grid:${paths.finalPath}`, async () => {
    const again = await readCachedArtifact(paths, expected, 'png');
    if (again && typeof again.width === 'number' && typeof again.height === 'number') {
      return { path: paths.finalPath, width: again.width, height: again.height };
    }
    const images: PageImage[] = [];
    for (const page of pages) {
      throwIfAborted(signal);
      const art = await ensureHtmlPage(snap, norm, page, format, version, cacheDir, signal);
      throwIfAborted(signal);
      images.push({ page, path: art.path });
    }
    throwIfAborted(signal);
    return withStageDir(cacheDir, async (stageDir) => {
      const staged = path.join(stageDir, 'grid.png');
      const size = await grid(images, staged);
      throwIfAborted(signal);
      await publishArtifact(staged, paths, expected, {
        totalPages: null,
        width: size.width,
        height: size.height,
      });
      return { path: paths.finalPath, width: size.width, height: size.height };
    });
  });
}

async function ensureRangeHtml(
  snap: Snapshot,
  norm: PreviewRequest,
  range: string,
  format: string,
  version: string,
  cacheDir: string,
  signal?: AbortSignal,
): Promise<ArtifactSize> {
  throwIfAborted(signal);
  const material = [snap.hash, format, 'html', version, `range:${range}`].join('|');
  const paths = artifactPaths(cacheDir, 'range', material, 'png');
  const expected: CacheExpectation = {
    kind: 'range',
    material,
    draftHash: snap.hash,
    format,
    backend: 'html',
    version,
    dpi: null,
    pages: [],
    range,
  };
  const hit = await readCachedArtifact(paths, expected, 'png');
  if (hit && typeof hit.width === 'number' && typeof hit.height === 'number') {
    return { path: paths.finalPath, width: hit.width, height: hit.height };
  }
  return shared(`range:${paths.finalPath}`, async () => {
    const again = await readCachedArtifact(paths, expected, 'png');
    if (again && typeof again.width === 'number' && typeof again.height === 'number') {
      return { path: paths.finalPath, width: again.width, height: again.height };
    }
    return withStageDir(cacheDir, async (stageDir) => {
      const staged = path.join(stageDir, 'range.png');
      await htmlShot(snap.task, norm, staged, signal);
      throwIfAborted(signal);
      const size = await assertPngFile(staged, 'HTML 范围截图输出');
      throwIfAborted(signal);
      await publishArtifact(staged, paths, expected, {
        totalPages: null,
        width: size.width,
        height: size.height,
      });
      return { path: paths.finalPath, width: size.width, height: size.height };
    });
  });
}

async function renderWithBackend(
  snap: Snapshot,
  norm: PreviewRequest,
  format: string,
  backend: Renderer,
  cacheDir: string,
  deps: PreviewDeps,
): Promise<PreviewResult> {
  throwIfAborted(deps.signal);
  const version = rendererVersion(snap.task, backend, deps);
  if (backend === 'html') {
    if (norm.mode === 'range') {
      const range = typeof norm.range === 'string' ? norm.range.trim() : '';
      if (range === '') throw fail('invalid-argument', 'mode:"range" 需要非空 range 路径');
      const art = await ensureRangeHtml(snap, norm, range, format, version, cacheDir, deps.signal);
      throwIfAborted(deps.signal);
      return {
        backend: 'html',
        fidelity: 'approximate-html',
        totalPages: null,
        totalPagesReason: HTML_TOTAL_PAGES_REASON,
        renderedPages: [],
        dpi: null,
        mode: 'range',
        range,
        images: [{ kind: 'range', range, path: art.path, width: art.width, height: art.height }],
      };
    }
    if (norm.mode === 'grid') {
      const gridArt = await ensureHtmlGrid(
        snap,
        norm,
        norm.pages,
        format,
        version,
        cacheDir,
        deps.signal,
      );
      throwIfAborted(deps.signal);
      return {
        backend: 'html',
        fidelity: 'approximate-html',
        totalPages: null,
        totalPagesReason: HTML_TOTAL_PAGES_REASON,
        renderedPages: [...norm.pages],
        dpi: null,
        mode: 'grid',
        images: [
          {
            kind: 'grid',
            pages: [...norm.pages],
            path: gridArt.path,
            width: gridArt.width,
            height: gridArt.height,
          },
        ],
      };
    }
    const images: PreviewImage[] = [];
    for (const page of norm.pages) {
      throwIfAborted(deps.signal);
      const art = await ensureHtmlPage(snap, norm, page, format, version, cacheDir, deps.signal);
      throwIfAborted(deps.signal);
      images.push({ kind: 'page', page, path: art.path, width: art.width, height: art.height });
    }
    throwIfAborted(deps.signal);
    return {
      backend: 'html',
      fidelity: 'approximate-html',
      totalPages: null,
      totalPagesReason: HTML_TOTAL_PAGES_REASON,
      renderedPages: [...norm.pages],
      dpi: null,
      mode: 'pages',
      images,
    };
  }

  const pdf = await ensurePdf(snap, format, backend, version, cacheDir, deps);
  throwIfAborted(deps.signal);
  assertPagesWithin(norm.pages, pdf.totalPages);
  const base: Omit<PdfPageBase, 'pdfPath'> = {
    draftHash: snap.hash,
    format,
    backend,
    version,
    dpi: norm.dpi,
  };
  if (norm.mode === 'grid') {
    throwIfAborted(deps.signal);
    const gridArt = await ensurePdfGrid(base, norm.pages, pdf.path, cacheDir, deps);
    throwIfAborted(deps.signal);
    return {
      backend,
      fidelity: FIDELITY[backend],
      totalPages: pdf.totalPages,
      renderedPages: [...norm.pages],
      dpi: norm.dpi,
      mode: 'grid',
      images: [
        {
          kind: 'grid',
          pages: [...norm.pages],
          path: gridArt.path,
          width: gridArt.width,
          height: gridArt.height,
        },
      ],
    };
  }
  if (norm.mode === 'range') {
    throw fail('invalid-argument', `预览后端 ${backend} 不支持 range 模式`);
  }
  const images: PreviewImage[] = [];
  for (const page of norm.pages) {
    throwIfAborted(deps.signal);
    const art = await ensurePdfPage({ ...base, pdfPath: pdf.path }, page, cacheDir, deps);
    throwIfAborted(deps.signal);
    images.push({ kind: 'page', page, path: art.path, width: art.width, height: art.height });
  }
  throwIfAborted(deps.signal);
  return {
    backend,
    fidelity: FIDELITY[backend],
    totalPages: pdf.totalPages,
    renderedPages: [...norm.pages],
    dpi: norm.dpi,
    mode: 'pages',
    images,
  };
}

const NON_FALLBACK_CODES: ReadonlySet<string> = new Set([
  'invalid-argument',
  'preview-page-limit',
  'preview-page-out-of-range',
  'preview-too-large',
  'path-not-found',
  'unsupported-scope',
  'tool-denied',
  'invalid-mode',
  'task-not-found',
  'task-closed',
  'aborted',
]);

function isFallbackCandidateError(err: unknown): boolean {
  const code = errorCode(err);
  return code !== undefined && !NON_FALLBACK_CODES.has(code);
}

function handleBackendFailure(
  backend: Renderer,
  err: unknown,
  signal: AbortSignal | undefined,
  clock: () => number,
): string {
  const risk = backend === 'word-com' && hasWordCleanupRisk(err);
  if (risk) {
    tripWordCircuit(clock());
    // MCP 不发送已取消请求的响应，标准错误只记录通用告警，不泄露文档信息。
    try {
      console.warn(`[officecli] word-cleanup-risk：${WORD_CLEANUP_HINT}`);
    } catch {
      /* 不覆盖原错误 */
    }
  }
  if (signal?.aborted) throw cancellationError(err);
  if (!isFallbackCandidateError(err)) throw err;
  if (backend === 'word-com' && !risk) tripWordCircuit(clock());
  return risk ? `${errorMessage(err)}；${WORD_CLEANUP_HINT}` : errorMessage(err);
}

interface Failure {
  backend: Renderer;
  reason: string;
}

export async function preview(
  t: Task,
  req: Req<'preview'>,
  preference: Backend,
  deps: PreviewDeps = {},
): Promise<PreviewResult> {
  throwIfAborted(deps.signal);
  const norm = normalizePreview(req);
  const format = taskFormat(t);
  const order = candidates(format, norm, preference);
  const clock = deps.now ?? Date.now;
  const cacheDir = deps.cacheDir
    ? path.resolve(deps.cacheDir)
    : path.join(t.internal, 'preview-cache');

  await t.cli.flushBeforeExternalRead();
  throwIfAborted(deps.signal);
  const snap = await createSnapshot(t, cacheDir, deps.signal);
  try {
    throwIfAborted(deps.signal);
    if (norm.backend !== 'auto') {
      const result = await runExplicit(snap, norm, format, norm.backend, cacheDir, deps, clock);
      throwIfAborted(deps.signal);
      return result;
    }
    const prefNote: Failure | null =
      preference !== 'auto' && !order.includes(preference as Renderer)
        ? {
            backend: preference as Renderer,
            reason: `预览偏好 ${preference} 不适用于 ${format}${norm.mode === 'range' ? ' 的 range 模式' : ''}，已按可用优先级回退`,
          }
        : null;
    const failures: Failure[] = [];
    if (prefNote) failures.push(prefNote);
    for (const backend of order) {
      throwIfAborted(deps.signal);
      if (backend === 'word-com') {
        const remaining = wordCircuitRemaining(clock());
        if (remaining > 0) {
          failures.push({
            backend: 'word-com',
            reason: `熔断冷却中（剩余 ${remaining}ms）：${WORD_CIRCUIT_REASON}`,
          });
          continue;
        }
      }
      try {
        const result = await renderWithBackend(snap, norm, format, backend, cacheDir, deps);
        throwIfAborted(deps.signal);
        if (failures.length === 0) return result;
        const first = failures[0]!;
        return {
          ...result,
          degradedFrom: first.backend,
          reason: failures.map((item) => `${item.backend}: ${item.reason}`).join('；'),
        };
      } catch (err) {
        failures.push({ backend, reason: handleBackendFailure(backend, err, deps.signal, clock) });
      }
    }
    throw fail(
      'preview-backend-unavailable',
      `所有候选预览后端均失败：${failures.map((item) => `${item.backend}: ${item.reason}`).join('；')}`,
      '请检查本机预览依赖（Word COM 或 LibreOffice 与 Poppler），并运行预览检测后重试',
    );
  } finally {
    await rm(snap.dir, { recursive: true, force: true }).catch(() => undefined);
  }
}

async function runExplicit(
  snap: Snapshot,
  norm: PreviewRequest,
  format: string,
  backend: Renderer,
  cacheDir: string,
  deps: PreviewDeps,
  clock: () => number,
): Promise<PreviewResult> {
  throwIfAborted(deps.signal);
  const probeDeps = probeDepsFromPreview(snap.task, deps);
  if (backend === 'word-com') {
    const remaining = wordCircuitRemaining(clock());
    if (remaining > 0) {
      const statuses = await probe(false, probeDeps);
      const available = availableBackends(statuses);
      throw fail(
        'preview-backend-unavailable',
        `预览后端 word-com 正在熔断冷却（剩余 ${remaining}ms）：${WORD_CIRCUIT_REASON}；当前可用后端：${available.join(', ') || '无'}`,
        '请等待冷却结束、运行预览检测重置，或改用 backend:"auto" 自动降级',
      );
    }
  }
  if (backend === 'word-com' || backend === 'libreoffice') {
    const statuses = await probe(false, probeDeps);
    const status = statuses.find((item) => item.backend === backend);
    if (!status?.available) {
      const available = availableBackends(statuses);
      throw fail(
        'preview-backend-unavailable',
        `预览后端 ${backend} 当前不可用：${status?.reason ?? '未知原因'}；当前可用后端：${available.join(', ') || '无'}`,
        `可改用 backend:"auto" 自动降级，或显式选择可用后端：${available.join(', ') || '无'}`,
      );
    }
  }
  try {
    const result = await renderWithBackend(snap, norm, format, backend, cacheDir, deps);
    throwIfAborted(deps.signal);
    return result;
  } catch (err) {
    handleBackendFailure(backend, err, deps.signal, clock);
    const statuses = await probe(false, probeDeps);
    const available = availableBackends(statuses);
    const code = errorCode(err) ?? 'preview-render-failed';
    const hint =
      errorHint(err) ??
      `可改用 backend:"auto" 自动降级，或显式选择可用后端：${available.join(', ') || '无'}`;
    throw fail(
      code,
      `${errorMessage(err)}（显式指定预览后端 ${backend} 失败，不自动降级；当前可用后端：${available.join(', ') || '无'}）`,
      hint,
    );
  }
}
