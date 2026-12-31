/**
 * 预览后端探测与 Word 熔断（设计稿 §7.1–§7.3）：
 * - 只探测 Word COM / LibreOffice / HTML 的可用性与原因，不发起文档转换。
 * - Word 预览运行失败触发 10 分钟进程内熔断（600000ms 边界），probe(true) 可重置；
 *   熔断状态由本模块持有，渲染调度通过导出函数读取与触发。
 */
import { spawn as nodeSpawn } from 'node:child_process';
import type { ChildProcess, SpawnOptions } from 'node:child_process';
import { findPreviewTool, type PreviewToolPaths } from './pdf.js';
import type { Renderer } from './request.js';

export type Fidelity = 'native' | 'libreoffice' | 'approximate-html';
export type ProbeToolName = 'python' | 'soffice' | 'pdfinfo' | 'pdftoppm' | 'officecli';

export const WORD_COOLDOWN_MS = 600_000;

export const FIDELITY: Readonly<Record<Renderer, Fidelity>> = {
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

// ------------------------------ 熔断状态 ------------------------------

let wordCircuitUntilMs = 0;
export const WORD_CIRCUIT_REASON = '最近一次 Word 预览运行失败，已进入冷却';

export function wordCircuitRemaining(nowMs: number): number {
  if (wordCircuitUntilMs === 0) return 0;
  if (wordCircuitUntilMs > nowMs) return wordCircuitUntilMs - nowMs;
  wordCircuitUntilMs = 0;
  return 0;
}

export function tripWordCircuit(nowMs: number): void {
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
