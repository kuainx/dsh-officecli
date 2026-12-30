/**
 * OfficeCLI 无驻留执行器（设计稿 §4.2）。
 *
 * - 只接受 argv 数组，shell:false、windowsHide:true；固定关闭驻留/更新/自动安装。
 * - 退出码 0 成功，2 为“已落盘但带警告”，1/信号/超时/取消均为失败；不自动重试或重放。
 * - 批处理载荷写入私有 UTF-8 文件，长文本不进 argv，结束后（含失败/取消）清理。
 *
 * 未来驻留模式扩展点：StatelessCliExecutor 的 flushBeforeExternalRead/disposeTask 目前为空操作；
 * 若引入 ResidentCliExecutor，应在预览、检查点、交付、raw 读取前调用 save/close 放锁。
 */
import { spawn as nodeSpawn } from 'node:child_process';
import type { ChildProcess, SpawnOptions } from 'node:child_process';
import { randomBytes } from 'node:crypto';
import { mkdirSync } from 'node:fs';
import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises';
import path from 'node:path';
import {
  HTML_ISOLATION_FAILURE_CODE,
  HTML_ISOLATION_FAILURE_MARKER,
  isHtmlScreenshotCommand,
  prepareCommandSpawn,
  type PreparedSpawn,
} from './cli-isolation.js';
import { abortError, fail, isAbortError } from './errors.js';
import type { Binary } from './runtime.js';

export type Json = string | number | boolean | null | Json[] | { [key: string]: Json };

export interface BatchItem {
  command?: string;
  index?: number;
  warnings?: unknown;
  [key: string]: unknown;
}

export interface CliWarning {
  code: string;
  message: string;
  index?: number;
}

export interface CliResult {
  exitCode: number;
  data: Json | null;
  warnings: CliWarning[];
  items: BatchItem[];
}

export interface ExecutorDeps {
  spawn?: typeof nodeSpawn;
  timeoutMs?: number;
  maxOutputBytes?: number;
  killGraceMs?: number;
  platform?: NodeJS.Platform;
  /** 仅用于隔离进程组的模拟测试；生产默认直接向负 PID 发信号并探测组存在性。 */
  processGroup?: ProcessGroupOps;
}

export interface ProcessGroupOps {
  signal(pid: number, signal: NodeJS.Signals): void;
  exists(pid: number): boolean;
}

interface RawOutput {
  /** spawnCapture 只放行 0/2，其余退出码与信号均以错误返回。 */
  code: 0 | 2;
  stdout: string;
  stderr: string;
}

const DEFAULT_TIMEOUT_MS = 60_000;
const DEFAULT_MAX_OUTPUT = 8 * 1024 * 1024;
const DEFAULT_KILL_GRACE_MS = 1_000;
const STDERR_DIAGNOSTIC_LIMIT = 500;
const RESIDUAL_RISK_SUFFIX = '；未能确认子进程已退出，可能仍有残留进程';
const RESIDUAL_RISK_HINT = '未能确认进程树已退出，可能仍有残留进程；请检查并手动清理';

const realProcessGroup: ProcessGroupOps = {
  signal(pid, signal) {
    process.kill(-pid, signal);
  },
  exists(pid) {
    try {
      process.kill(-pid, 0);
      return true;
    } catch (err) {
      return (err as NodeJS.ErrnoException).code !== 'ESRCH';
    }
  },
};

function withResidualRisk(err: Error): Error {
  const candidate = err as Error & { code?: unknown; hint?: unknown };
  const code = typeof candidate.code === 'string' ? candidate.code : 'cli-exit';
  const hint = typeof candidate.hint === 'string' ? candidate.hint : undefined;
  const next = fail(
    code,
    `${err.message}${RESIDUAL_RISK_SUFFIX}`,
    hint ? `${hint}；${RESIDUAL_RISK_HINT}` : RESIDUAL_RISK_HINT,
  );
  if (err.name !== 'Error') next.name = err.name;
  return next;
}

/** 原生退出 2 但没有任何结构化警告时，保证调用方拿到一条有界、可读的诊断。 */
function nativeWarning(output: RawOutput): CliWarning {
  const detail = output.stderr.trim().slice(0, STDERR_DIAGNOSTIC_LIMIT);
  return {
    code: 'native-exit-2',
    message: detail || 'OfficeCLI 以退出码 2 结束（带警告），进程未提供诊断输出',
  };
}

function warningFrom(value: unknown, index?: number): CliWarning | null {
  if (typeof value === 'string') {
    const trimmed = value.trim();
    if (!trimmed) return null;
    const codeMatch =
      /^(UNSUPPORTED[^:]*|unrecognized_latex_command|[A-Za-z0-9_.-]+):?\s*(.*)$/.exec(trimmed);
    const w: CliWarning = {
      code: codeMatch?.[1] ?? 'warning',
      message: codeMatch?.[2]?.trim() || trimmed,
    };
    if (index !== undefined) w.index = index;
    return w;
  }
  if (value && typeof value === 'object') {
    const obj = value as Record<string, unknown>;
    const rawCode = obj.code ?? obj.type ?? obj.kind ?? 'warning';
    const rawMsg = obj.message ?? obj.msg ?? obj.error ?? obj.text ?? rawCode;
    const w: CliWarning = {
      code: typeof rawCode === 'string' ? rawCode : 'warning',
      message: typeof rawMsg === 'string' ? rawMsg : JSON.stringify(rawMsg),
    };
    if (typeof obj.index === 'number') w.index = obj.index;
    else if (index !== undefined) w.index = index;
    return w;
  }
  return null;
}

function extractWarnings(
  parsed: unknown,
  stdoutText: string,
): { data: Json | null; warnings: CliWarning[]; items: BatchItem[] } {
  const warnings: CliWarning[] = [];
  const seen = new Set<string>();
  const push = (w: CliWarning | null) => {
    if (!w) return;
    const key = `${w.code}\u0000${w.message}\u0000${w.index ?? ''}`;
    if (seen.has(key)) return;
    seen.add(key);
    warnings.push(w);
  };
  let data: Json | null = null;
  let items: BatchItem[] = [];
  if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
    const obj = parsed as Record<string, unknown>;
    data = ('data' in obj ? obj.data : obj) as Json;
    const topWarnings = Array.isArray(obj.warnings) ? obj.warnings : [];
    for (const w of topWarnings) push(warningFrom(w));
    if (obj.data && typeof obj.data === 'object' && !Array.isArray(obj.data)) {
      const nested = (obj.data as Record<string, unknown>).warnings;
      if (Array.isArray(nested)) for (const w of nested) push(warningFrom(w));
    }
    if (Array.isArray(obj.items)) {
      items = obj.items as BatchItem[];
      obj.items.forEach((rawItem, idx) => {
        if (!rawItem || typeof rawItem !== 'object') return;
        const item = rawItem as Record<string, unknown>;
        const itemIndex = typeof item.index === 'number' ? item.index : idx;
        if (Array.isArray(item.warnings))
          for (const w of item.warnings) push(warningFrom(w, itemIndex));
        if (item.warning !== undefined && item.warning !== null)
          push(warningFrom(item.warning, itemIndex));
      });
    }
  } else if (Array.isArray(parsed)) {
    data = parsed as Json;
  }
  if (warnings.length === 0 && /\bUNSUPPORTED\b/.test(stdoutText)) {
    const line = stdoutText.split(/\r?\n/).find((l) => /\bUNSUPPORTED\b/.test(l));
    push({ code: 'UNSUPPORTED', message: line?.trim() ?? 'UNSUPPORTED' });
  }
  return { data, warnings, items };
}

export class StatelessCliExecutor {
  readonly binary: Binary;
  readonly tempDir: string;
  private readonly spawnImpl: typeof nodeSpawn;
  private readonly timeoutMs: number;
  private readonly maxOutputBytes: number;
  private readonly killGraceMs: number;
  private readonly platform: NodeJS.Platform;
  private readonly processGroup: ProcessGroupOps;
  private readonly processGroupInjected: boolean;
  private seq = 0;

  constructor(binary: Binary, tempDir: string, deps: ExecutorDeps = {}) {
    this.binary = binary;
    this.tempDir = path.resolve(tempDir);
    this.spawnImpl = deps.spawn ?? nodeSpawn;
    this.timeoutMs = deps.timeoutMs ?? DEFAULT_TIMEOUT_MS;
    this.maxOutputBytes = deps.maxOutputBytes ?? DEFAULT_MAX_OUTPUT;
    this.killGraceMs = deps.killGraceMs ?? DEFAULT_KILL_GRACE_MS;
    this.platform = deps.platform ?? process.platform;
    this.processGroup = deps.processGroup ?? realProcessGroup;
    this.processGroupInjected = deps.processGroup !== undefined;
    mkdirSync(this.tempDir, { recursive: true });
  }

  private env(tempRoot = this.tempDir, includeTmpdir = false): NodeJS.ProcessEnv {
    const temp = process.platform === 'win32' ? path.win32.normalize(tempRoot) : tempRoot;
    return {
      ...process.env,
      OFFICECLI_NO_AUTO_RESIDENT: '1',
      OFFICECLI_SKIP_UPDATE: '1',
      OFFICECLI_NO_AUTO_INSTALL: '1',
      TEMP: temp,
      TMP: temp,
      ...(includeTmpdir ? { TMPDIR: temp } : {}),
    };
  }

  private async spawnCapture(
    argv: string[],
    signal: AbortSignal | undefined,
    isolate: boolean,
  ): Promise<RawOutput> {
    let shotTemp: string | undefined;
    if (isolate && !signal?.aborted) {
      try {
        shotTemp = await mkdtemp(path.join(this.tempDir, 'html-shot-'));
      } catch (err) {
        throw fail(
          'cli-isolation-failed',
          `无法创建 HTML 截图隔离临时目录：${err instanceof Error ? err.message : String(err)}`,
        );
      }
    }
    const run = new Promise<RawOutput>((resolve, reject) => {
      if (signal?.aborted) {
        reject(abortError('OfficeCLI 命令已取消'));
        return;
      }
      const options: SpawnOptions = {
        shell: false,
        windowsHide: true,
        env: this.env(shotTemp, shotTemp !== undefined),
        stdio: ['ignore', 'pipe', 'pipe'],
      };
      let settled = false;
      let outBytes = 0;
      const outChunks: Buffer[] = [];
      const errChunks: Buffer[] = [];
      let timer: ReturnType<typeof setTimeout> | undefined;
      let graceTimer: ReturnType<typeof setTimeout> | undefined;
      let cleanupTimer: ReturnType<typeof setTimeout> | undefined;
      let child: ChildProcess;
      let pendingError: Error | null = null;
      let terminating = false;
      let useGroupKill = false;
      let directClosed = false;
      let forceSent = false;

      const cleanup = () => {
        if (timer) clearTimeout(timer);
        if (graceTimer) clearTimeout(graceTimer);
        if (cleanupTimer) clearTimeout(cleanupTimer);
        signal?.removeEventListener('abort', onAbort);
      };
      const done = (err: Error | null, value?: RawOutput) => {
        if (settled) return;
        settled = true;
        cleanup();
        if (err) reject(err);
        else resolve(value as RawOutput);
      };
      const terminate = (sig: NodeJS.Signals) => {
        if (useGroupKill) {
          if (typeof child?.pid === 'number' && child.pid > 0) {
            try {
              this.processGroup.signal(child.pid, sig);
            } catch {
              // 组已消失或无权发送信号；由后续存在性探测与有界等待结算。
            }
          }
        } else {
          try {
            child?.kill(sig);
          } catch {
            // ignore
          }
        }
      };
      const groupAlive = (): boolean => {
        if (!useGroupKill) return false;
        if (typeof child?.pid !== 'number' || child.pid <= 0) return true;
        try {
          return this.processGroup.exists(child.pid);
        } catch {
          return true;
        }
      };
      const pollGroupCleanup = (deadline: number): void => {
        if (settled || pendingError === null) return;
        if (directClosed && !groupAlive()) {
          done(pendingError);
          return;
        }
        const remaining = deadline - Date.now();
        if (remaining <= 0) {
          done(withResidualRisk(pendingError));
          return;
        }
        cleanupTimer = setTimeout(
          () => {
            cleanupTimer = undefined;
            pollGroupCleanup(deadline);
          },
          Math.min(20, remaining),
        );
      };
      const forceGroupCleanup = (): void => {
        if (settled || pendingError === null) return;
        if (!forceSent) {
          forceSent = true;
          terminate('SIGKILL');
        }
        if (directClosed && !groupAlive()) {
          done(pendingError);
          return;
        }
        if (cleanupTimer !== undefined) return;
        pollGroupCleanup(Date.now() + this.killGraceMs);
      };
      const requestTerminate = (err: Error) => {
        if (settled) return;
        if (pendingError === null) pendingError = err;
        if (timer) {
          clearTimeout(timer);
          timer = undefined;
        }
        if (terminating) return;
        terminating = true;
        terminate('SIGTERM');
        if (settled) return;
        // 保留触发终止时的原错误，等待子进程真正退出（close）再结算；
        // 宽限期后升级强制终止；仍无法确认退出则有界结算并报告残留风险。
        graceTimer = setTimeout(() => {
          if (settled) return;
          if (useGroupKill) {
            forceGroupCleanup();
            return;
          }
          terminate('SIGKILL');
          if (settled) return;
          graceTimer = setTimeout(() => {
            if (pendingError !== null) done(withResidualRisk(pendingError));
          }, this.killGraceMs);
        }, this.killGraceMs);
      };
      const onAbort = () => {
        requestTerminate(abortError('OfficeCLI 命令已取消'));
      };
      let prepared: PreparedSpawn;
      try {
        prepared = prepareCommandSpawn(this.binary.path, argv, options, isolate, this.platform);
      } catch (err) {
        done(err instanceof Error ? err : fail('cli-isolation-failed', String(err)));
        return;
      }
      const isWindowsGuard = prepared.isolation === 'windows-job';
      useGroupKill =
        prepared.isolation === 'posix-group' &&
        (this.processGroupInjected || this.spawnImpl === nodeSpawn);
      try {
        child = this.spawnImpl(prepared.command, prepared.args, prepared.options);
      } catch (err) {
        done(
          fail(
            'cli-spawn',
            `无法启动 OfficeCLI：${err instanceof Error ? err.message : String(err)}`,
          ),
        );
        return;
      }

      child.stdout?.on('data', (chunk: Buffer | string) => {
        if (settled || pendingError !== null) return;
        const b = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
        outBytes += b.length;
        if (outBytes > this.maxOutputBytes) {
          requestTerminate(fail('cli-output-limit', 'OfficeCLI 输出超过安全上限'));
          return;
        }
        outChunks.push(b);
      });
      child.stderr?.on('data', (chunk: Buffer | string) => {
        if (settled || pendingError !== null) return;
        const b = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
        outBytes += b.length;
        if (outBytes > this.maxOutputBytes) {
          requestTerminate(fail('cli-output-limit', 'OfficeCLI 输出超过安全上限'));
          return;
        }
        errChunks.push(b);
      });
      child.on('error', (err) => {
        if (settled) return;
        if (pendingError !== null) return;
        done(fail('cli-spawn', `OfficeCLI 进程启动失败：${err.message}`));
      });
      child.on('close', (code, sig) => {
        if (settled) return;
        directClosed = true;
        if (pendingError !== null) {
          if (useGroupKill) {
            if (graceTimer) {
              clearTimeout(graceTimer);
              graceTimer = undefined;
            }
            // 直接子进程先退出时，同组后代可能仍存活；组清理不得因 close 被跳过。
            forceGroupCleanup();
            return;
          }
          done(pendingError);
          return;
        }
        const stdout = Buffer.concat(outChunks).toString('utf8');
        const stderr = Buffer.concat(errChunks).toString('utf8');
        if (
          isWindowsGuard &&
          code === HTML_ISOLATION_FAILURE_CODE &&
          stderr.includes(HTML_ISOLATION_FAILURE_MARKER)
        ) {
          done(
            fail(
              'cli-isolation-failed',
              `无法建立 HTML 截图进程树隔离：${stderr.trim().slice(0, 500)}`,
              '请确认系统 Windows PowerShell 与 Job Object 可用，或改用非 HTML 预览后端',
            ),
          );
          return;
        }
        // 0 成功；2 带警告（可能已落盘），由上层提取 warning 并决定是否回滚。
        if (code === 0 || code === 2) {
          done(null, { code, stdout, stderr });
          return;
        }
        if (code === null || sig) {
          done(
            fail(
              'cli-signal',
              `OfficeCLI 被信号终止（${sig ?? 'unknown'}）：${stderr.trim().slice(0, 300)}`,
            ),
          );
          return;
        }
        const detail = (stderr.trim() || stdout.trim()).slice(0, 500);
        done(fail('cli-exit', `OfficeCLI 执行失败（退出码 ${code}）：${detail}`));
      });
      signal?.addEventListener('abort', onAbort, { once: true });
      if (signal?.aborted) {
        onAbort();
      } else {
        timer = setTimeout(() => {
          requestTerminate(fail('cli-timeout', `OfficeCLI 命令执行超时（${this.timeoutMs}ms）`));
        }, this.timeoutMs);
      }
    });
    try {
      return await run;
    } finally {
      if (shotTemp) await rm(shotTemp, { recursive: true, force: true }).catch(() => undefined);
    }
  }

  private parseOutput(output: RawOutput, jsonExpected: boolean): CliResult {
    const text = output.stdout.trim();
    if (!jsonExpected) {
      // 纯文本命令仍保留原生 0/2；诊断只进 warnings，不混入 data。
      const warnings = output.code === 2 ? [nativeWarning(output)] : [];
      return { exitCode: output.code, data: text, warnings, items: [] };
    }
    let parsed: unknown;
    try {
      parsed = JSON.parse(text);
    } catch {
      throw fail('cli-json', `OfficeCLI 输出不是合法 JSON：${text.slice(0, 300)}`);
    }
    const { data, warnings, items } = extractWarnings(parsed, output.stdout);
    // 原生退出 2 是权威信号：JSON 没带 warnings 时补 stderr 诊断或通用警告，不丢 2。
    if (output.code === 2 && warnings.length === 0) warnings.push(nativeWarning(output));
    const exitCode =
      output.code === 2 ||
      warnings.length > 0 ||
      (parsed && typeof parsed === 'object' && (parsed as { success?: unknown }).success === false)
        ? 2
        : 0;
    return { exitCode, data, warnings, items };
  }

  async runCommand(
    file: string,
    verb: string,
    args: string[] = [],
    signal?: AbortSignal,
  ): Promise<CliResult> {
    if (typeof verb !== 'string' || !/^[a-z][a-z0-9-]*$/.test(verb)) {
      throw fail('invalid-verb', `非法 CLI 动词：${JSON.stringify(verb)}`);
    }
    // `help` 等纯文本命令不需要 --json；结构化命令统一追加 --json。
    const wantsJson = verb !== 'help';
    const argv = [verb, file, ...args];
    if (wantsJson && !argv.includes('--json')) argv.push('--json');
    const raw = await this.spawnCapture(argv, signal, isHtmlScreenshotCommand(verb, args));
    return this.parseOutput(raw, wantsJson);
  }

  async runBatch(file: string, items: BatchItem[], signal?: AbortSignal): Promise<CliResult> {
    if (!Array.isArray(items) || items.length === 0)
      throw fail('empty-batch', '批处理至少需要一项操作');
    await mkdir(this.tempDir, { recursive: true });
    const seq = this.seq++;
    const payloadPath = path.join(
      this.tempDir,
      `batch-${seq}-${process.pid}-${randomBytes(4).toString('hex')}.json`,
    );
    try {
      if (signal?.aborted) throw abortError('批处理已取消');
      const payload = JSON.stringify(items);
      await writeFile(payloadPath, payload, { encoding: 'utf8', flag: 'wx' });
      const raw = await this.spawnCapture(
        ['batch', file, '--input', payloadPath, '--stop-on-error', '--json'],
        signal,
        false,
      );
      return this.parseOutput(raw, true);
    } catch (err) {
      if (isAbortError(err)) throw err;
      throw err;
    } finally {
      await rm(payloadPath, { force: true }).catch(() => undefined);
    }
  }

  /** 预留：驻留模式下在外部读取前 flush/save/close 放锁；无驻留实现为空操作。 */
  async flushBeforeExternalRead(): Promise<void> {}

  /** 预留：任务结束时释放驻留进程；无驻留实现为空操作。 */
  async disposeTask(): Promise<void> {}
}
