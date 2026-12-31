/** 会话任务注册表、只读临时副本与编辑强制同级工作目录（设计稿 §5.1–5.2）。 */
import { copyFile, mkdir, rm } from 'node:fs/promises';
import { constants as fsConstants } from 'node:fs';
import { randomBytes } from 'node:crypto';
import os from 'node:os';
import path from 'node:path';
import { StatelessCliExecutor, type BatchItem, type CliResult } from './cli.js';
import { closeTask, dirIdentity, sameIdentity, type DirIdentity } from './cleanup.js';
import { fail, isAbortError, throwIfAborted } from './errors.js';
import { readTaskLedger, writeLedgerExclusive, type Ledger } from './ledger.js';
import {
  assertRealPath,
  assertTaskPaths,
  normalizeDocumentPath,
  resolveDocument,
  samePath,
  sha256File,
  type DocFormat,
  type Source,
} from './paths.js';
import type { Binary, Runtime } from './runtime.js';

export const WORKSPACE_PREFIX = 'dsh-';
export const MAX_WORKSPACE_NAME_BYTES = 200;

export interface TaskCli {
  runCommand(file: string, verb: string, args?: string[], signal?: AbortSignal): Promise<CliResult>;
  runBatch(file: string, items: BatchItem[], signal?: AbortSignal): Promise<CliResult>;
  flushBeforeExternalRead(): Promise<void>;
  disposeTask(): Promise<void>;
}

export interface Task {
  taskId: string;
  sessionId: string;
  mode: 'read' | 'edit';
  source: Source;
  binary: Binary;
  cli: TaskCli;
  workFile: string;
  workspaceDir: string | null;
  workspaceIdentity: DirIdentity | null;
  lastKnownLocation: string | null;
  internal: string;
  ledger: Ledger;
  draftHash: string;
  closed: boolean;
  closing: boolean;
}

export interface TaskView {
  taskId: string;
  sessionId: string;
  mode: 'read' | 'edit';
  sourcePath: string;
  fileName: string;
  format: DocFormat;
  workspaceDir: string | null;
  checkpointCount: number;
  deliveryCount: number;
  draftChanged: boolean;
  status: 'open' | 'closed';
}

export interface Context {
  sessionId: string;
  cwd: string;
  entry: 'dsh' | 'mcp';
  home: string;
  runtime: Runtime;
  signal?: AbortSignal;
  authorize(path: string, action: 'read' | 'write' | 'replace'): Promise<void>;
  approveReplace?: (task: Task, candidateHash: string) => Promise<boolean>;
  allowReplace?: boolean;
  makeExecutor?: (binary: Binary, tempDir: string) => TaskCli;
  now?: () => Date;
  platform?: NodeJS.Platform;
  recycle?: (path: string, options?: { expectedHash?: string }) => Promise<void>;
  onReplaceStage?: (
    stage: 'prepared' | 'recycled' | 'published',
    tx: unknown,
  ) => void | Promise<void>;
  lockActive?: (lockPath: string) => boolean;
}

export interface CloseResult {
  taskId: string;
  retained: boolean;
  reason: string;
  workspaceDir: string | null;
}

export interface CloseOptions {
  discard?: boolean;
  keepWorkspace?: boolean;
  /** 仅显式关闭请求可取消；会话收尾与打开失败的清理不沿用请求信号。 */
  signal?: AbortSignal;
}

export interface Tasks {
  open(
    ctx: Context,
    filePath: string,
    mode?: 'read' | 'edit',
    afterOpen?: (task: Task) => Promise<void>,
  ): Promise<Task>;
  list(sessionId: string): TaskView[];
  use<T>(
    ctx: Context,
    id: string,
    write: boolean | 'cache',
    fn: (task: Task) => Promise<T>,
  ): Promise<T>;
  getTask(sessionId: string, id: string): Task | undefined;
  close(ctx: Context, id: string, options?: CloseOptions): Promise<CloseResult>;
  closeSession(ctx: Context): Promise<CloseResult[]>;
  markDraft(task: Task, sha256: string): void;
}

function pad(n: number, w = 2): string {
  return String(n).padStart(w, '0');
}

export function formatStamp(at: Date): string {
  const date = `${pad(at.getFullYear() % 100)}${pad(at.getMonth() + 1)}${pad(at.getDate())}`;
  const time = `${pad(at.getHours())}${pad(at.getMinutes())}${pad(at.getSeconds())}`;
  return `${date}-${time}`;
}

/** 清理 Windows 非法字符与控制字符，且仅去掉尾部空格/点。 */
export function sanitizeName(name: string): string {
  // oxlint-disable-next-line no-control-regex -- 清洗 Windows 非法字符与控制字符，保留安全过滤
  return name.replace(/[<>:"/\\|?*\u0000-\u001f]+/g, '_').replace(/[ .]+$/g, '');
}

function splitExt(name: string): [string, string] {
  const at = name.lastIndexOf('.');
  if (at <= 0 || at === name.length - 1) return [name, ''];
  const ext = name.slice(at);
  if (ext.length > 16 || /[\\/]/u.test(ext)) return [name, ''];
  return [name.slice(0, at), ext];
}

/** 生成 `dsh-<含扩展原名>-<YYMMDD-HHmmss>-<8位ID>`；UTF-8 总字节 ≤200，仅截断主体保留扩展名。 */
export function workspaceDirName(sourceFileName: string, taskId: string, at: Date): string {
  const suffix = `-${formatStamp(at)}-${taskId}`;
  let name = sanitizeName(sourceFileName) || `document${path.extname(sourceFileName)}`;
  const budget =
    MAX_WORKSPACE_NAME_BYTES -
    Buffer.byteLength(WORKSPACE_PREFIX, 'utf8') -
    Buffer.byteLength(suffix, 'utf8');
  if (Buffer.byteLength(name, 'utf8') > budget) {
    const [stem, ext] = splitExt(name);
    const chars = [...stem];
    while (chars.length > 0 && Buffer.byteLength(chars.join('') + ext, 'utf8') > budget)
      chars.pop();
    name = sanitizeName(chars.join('')) + ext;
  }
  return `${WORKSPACE_PREFIX}${name}${suffix}`;
}

function sameHash(a: string, b: string): boolean {
  return a.toLowerCase() === b.toLowerCase();
}

function validateMode(mode: unknown): 'read' | 'edit' {
  if (mode === undefined) return 'read';
  if (mode !== 'read' && mode !== 'edit')
    throw fail('invalid-mode', `mode 只能是 "read" 或 "edit"：${JSON.stringify(mode)}`);
  return mode;
}

export function createTasks(): Tasks {
  const sessions = new Map<string, Map<string, Task>>();
  const queues = new WeakMap<Task, Promise<void>>();
  const closePromises = new WeakMap<Task, Promise<CloseResult>>();
  interface SessionGate {
    opens: Set<Promise<Task>>;
    closingAll: Promise<CloseResult[]> | null;
  }
  const gates = new Map<string, SessionGate>();

  const sessionGate = (sessionId: string): SessionGate => {
    let gate = gates.get(sessionId);
    if (!gate) {
      gate = { opens: new Set(), closingAll: null };
      gates.set(sessionId, gate);
    }
    return gate;
  };

  const sessionMap = (sessionId: string): Map<string, Task> => {
    let m = sessions.get(sessionId);
    if (!m) {
      m = new Map();
      sessions.set(sessionId, m);
    }
    return m;
  };

  const newId = (map?: Map<string, Task>): string => {
    for (let i = 0; i < 32; i += 1) {
      const id = randomBytes(4).toString('hex');
      if (!map?.has(id)) return id;
    }
    throw fail('task-id-exhausted', '无法生成唯一任务 ID');
  };

  const findTask = (ctx: Context, id: string): Task => {
    const task = sessions.get(ctx.sessionId)?.get(id);
    if (!task) throw fail('task-not-found', `当前会话不存在任务 ${id}（不会跨会话访问其他任务）`);
    return task;
  };

  async function verifyCopy(src: Source, dest: string): Promise<void> {
    const destHash = await sha256File(dest);
    if (!sameHash(destHash, src.sha256))
      throw fail('copy-corrupt', '工作副本哈希与源文件不一致，拒绝继续');
    const srcNow = await sha256File(src.path);
    if (!sameHash(srcNow, src.sha256))
      throw fail('source-changed', '复制期间源文件被外部修改，已中止并回收本次副本');
  }

  async function openTask(ctx: Context, filePath: string, mode: 'read' | 'edit'): Promise<Task> {
    throwIfAborted(ctx.signal, '打开任务已取消');
    const absPath = normalizeDocumentPath(filePath, ctx.cwd);
    await ctx.authorize(absPath, 'read');
    throwIfAborted(ctx.signal, '打开任务已取消');
    if (mode === 'edit') await ctx.authorize(absPath, 'write');
    throwIfAborted(ctx.signal, '打开任务已取消');
    const doc = await resolveDocument(absPath, ctx.cwd);
    const binary = await ctx.runtime.resolve(ctx.entry, undefined);
    throwIfAborted(ctx.signal, '打开任务已取消');
    const taskId = newId(sessions.get(ctx.sessionId));
    const at = ctx.now ? ctx.now() : new Date();

    if (mode === 'read') {
      let dir: string | undefined;
      try {
        for (let attempt = 0; attempt < 16; attempt += 1) {
          const candidate = path.join(
            os.tmpdir(),
            `dsh-officecli-read-${taskId}${attempt ? `-${attempt}` : ''}`,
          );
          try {
            await mkdir(candidate, { mode: 0o700 });
            dir = candidate;
            break;
          } catch (err) {
            if ((err as NodeJS.ErrnoException)?.code !== 'EEXIST') throw err;
          }
        }
        if (!dir) throw fail('temp-dir-failed', '无法创建只读临时目录');
        const workFile = path.join(dir, doc.name);
        await copyFile(doc.path, workFile, fsConstants.COPYFILE_EXCL);
        await verifyCopy(doc, workFile);
        throwIfAborted(ctx.signal, '打开任务已取消');
        const internal = path.join(dir, '.internal');
        await mkdir(internal, { recursive: true });
        const cli = ctx.makeExecutor
          ? ctx.makeExecutor(binary, internal)
          : new StatelessCliExecutor(binary, internal);
        const ledger: Ledger = {
          taskId,
          sessionId: ctx.sessionId,
          mode,
          sourcePath: doc.path,
          sourceName: doc.name,
          sourceHash: doc.sha256,
          workspaceDir: dir,
          workFile,
          createdAt: at.toISOString(),
          status: 'open',
          checkpoints: [],
          deliveries: [],
        };
        const task: Task = {
          taskId,
          sessionId: ctx.sessionId,
          mode,
          source: doc,
          binary,
          cli,
          workFile,
          workspaceDir: null,
          workspaceIdentity: null,
          lastKnownLocation: null,
          internal,
          ledger,
          draftHash: doc.sha256,
          closed: false,
          closing: false,
        };
        return task;
      } catch (err) {
        if (dir) await rm(dir, { recursive: true, force: true }).catch(() => undefined);
        throw err;
      }
    }

    // 编辑模式：必须在源文件同级独占创建工作目录，不降级到临时目录。
    let workspace: string | undefined;
    let workspaceIdentity: DirIdentity | null = null;
    try {
      let lastErr: unknown;
      for (let attempt = 0; attempt < 8; attempt += 1) {
        const name = workspaceDirName(doc.name, taskId, at);
        const candidate = path.join(doc.dir, name);
        await ctx.authorize(candidate, 'write');
        throwIfAborted(ctx.signal, '打开任务已取消');
        await assertRealPath(doc.dir, '源文件父目录');
        throwIfAborted(ctx.signal, '打开任务已取消');
        try {
          await mkdir(candidate);
          const identity = await dirIdentity(candidate);
          if (!identity)
            throw fail('workspace-identity-failed', `无法证明新建工作目录身份：${candidate}`);
          workspace = candidate;
          workspaceIdentity = identity;
          break;
        } catch (err) {
          const code = (err as NodeJS.ErrnoException)?.code;
          if (code === 'EEXIST') {
            lastErr = err;
            continue;
          }
          if (code === 'EACCES' || code === 'EPERM' || code === 'EROFS') {
            throw fail(
              'workspace-not-writable',
              `源文件所在目录不可写，无法创建安全工作目录，请申请写权限：${doc.dir}`,
            );
          }
          throw err;
        }
      }
      if (!workspace)
        throw fail('workspace-create-failed', `无法独占创建工作目录：${String(lastErr)}`);
      const draftDir = path.join(workspace, 'draft');
      const checkpointsDir = path.join(workspace, 'checkpoints');
      const internal = path.join(workspace, '.internal');
      await mkdir(draftDir);
      await mkdir(checkpointsDir);
      await mkdir(internal);
      const workFile = path.join(draftDir, doc.name);
      await copyFile(doc.path, workFile, fsConstants.COPYFILE_EXCL);
      await verifyCopy(doc, workFile);
      throwIfAborted(ctx.signal, '打开任务已取消');
      const cli = ctx.makeExecutor
        ? ctx.makeExecutor(binary, internal)
        : new StatelessCliExecutor(binary, internal);
      const ledger: Ledger = {
        taskId,
        sessionId: ctx.sessionId,
        mode,
        sourcePath: doc.path,
        sourceName: doc.name,
        sourceHash: doc.sha256,
        workspaceDir: workspace,
        workFile,
        createdAt: at.toISOString(),
        status: 'open',
        checkpoints: [],
        deliveries: [],
      };
      throwIfAborted(ctx.signal, '打开任务已取消');
      await writeLedgerExclusive(ledger);
      const task: Task = {
        taskId,
        sessionId: ctx.sessionId,
        mode,
        source: doc,
        binary,
        cli,
        workFile,
        workspaceDir: workspace,
        workspaceIdentity,
        lastKnownLocation: workspace,
        internal,
        ledger,
        draftHash: doc.sha256,
        closed: false,
        closing: false,
      };
      return task;
    } catch (err) {
      if (workspace && sameIdentity(await dirIdentity(workspace), workspaceIdentity)) {
        await rm(workspace, { recursive: true, force: true }).catch(() => undefined);
      }
      throw err;
    }
  }

  async function open(
    ctx: Context,
    filePath: string,
    modeInput?: 'read' | 'edit',
    afterOpen?: (task: Task) => Promise<void>,
  ): Promise<Task> {
    const mode = validateMode(modeInput);
    throwIfAborted(ctx.signal, '打开任务已取消');
    const gate = sessionGate(ctx.sessionId);
    if (gate.closingAll) throw fail('session-closing', '当前会话正在关闭，拒绝新打开任务');
    // 先登记再进入可重入的授权回调。
    const run = Promise.resolve().then(async () => {
      throwIfAborted(ctx.signal, '打开任务已取消');
      const task = await openTask(ctx, filePath, mode);
      try {
        // 概览等后续初始化仍计入 open gate，closeSession 必须等待它们结束。
        throwIfAborted(ctx.signal, '打开任务已取消');
        if (afterOpen) await afterOpen(task);
        throwIfAborted(ctx.signal, '打开任务已取消');
        // 初始化完成才对 list/use/close 可见；并发关闭最后一个任务可能已移除旧表。
        const map = sessionMap(ctx.sessionId);
        if (map.has(task.taskId)) throw fail('task-id-exhausted', '并发打开任务 ID 冲突');
        map.set(task.taskId, task);
        return task;
      } catch (err) {
        // 未发布任务无法通过 close 查找；仍走正常清理闸门，禁止丢弃发生变化的草稿。
        await closeTask(ctx, task, { failedOpen: true }).catch(() => undefined);
        throw err;
      }
    });
    gate.opens.add(run);
    try {
      return await run;
    } finally {
      gate.opens.delete(run);
      if (!gate.closingAll && !gate.opens.size) gates.delete(ctx.sessionId);
    }
  }

  function list(sessionId: string): TaskView[] {
    const map = sessions.get(sessionId);
    if (!map) return [];
    return [...map.values()].map((t) => ({
      taskId: t.taskId,
      sessionId: t.sessionId,
      mode: t.mode,
      sourcePath: t.source.path,
      fileName: t.source.name,
      format: t.source.format,
      workspaceDir: t.workspaceDir,
      checkpointCount: t.ledger.checkpoints.length,
      deliveryCount: t.ledger.deliveries.length,
      draftChanged: !sameHash(t.draftHash, t.source.sha256),
      status: t.closed ? 'closed' : 'open',
    }));
  }

  async function use<T>(
    ctx: Context,
    id: string,
    write: boolean | 'cache',
    fn: (task: Task) => Promise<T>,
  ): Promise<T> {
    throwIfAborted(ctx.signal, '操作已取消');
    const task = findTask(ctx, id);
    if (task.closed || task.closing) throw fail('task-closed', `任务 ${id} 正在关闭或已关闭`);
    if (write === true && task.mode !== 'edit') {
      throw fail('tool-denied', '只读任务不允许写操作；请以 edit 模式重新打开文档');
    }
    const prev = queues.get(task) ?? Promise.resolve();
    const run = prev.then(async () => {
      throwIfAborted(ctx.signal, '操作已取消');
      // 关闭前已入队的操作必须完成；关闭开始后的新请求已在入口拒绝。
      if (task.closed) throw fail('task-closed', `任务 ${id} 已关闭`);
      if (task.mode === 'edit' && task.workspaceDir) {
        await ctx.authorize(task.workspaceDir, write ? 'write' : 'read');
        await assertTaskPaths(task.workspaceDir, task.workFile);
      }
      throwIfAborted(ctx.signal, '操作已取消');
      return fn(task);
    });
    queues.set(
      task,
      run.then(
        () => undefined,
        () => undefined,
      ),
    );
    return run;
  }

  async function close(ctx: Context, id: string, options: CloseOptions = {}): Promise<CloseResult> {
    throwIfAborted(options.signal);
    const task = findTask(ctx, id);
    // 独立请求不能共用对方的取消信号、丢弃授权或保留选项。会话收尾单独等待在途关闭。
    if (closePromises.has(task))
      throw fail('task-closing', `任务 ${id} 正在关闭，请稍后核对任务列表`);
    task.closing = true;
    const run = (async (): Promise<CloseResult> => {
      try {
        // 等待已排队操作结束；之后不再接受新操作。
        await queues.get(task);
        throwIfAborted(options.signal);
        const result = await closeTask(ctx, task, options);
        task.closed = true;
        map_delete(ctx.sessionId, id);
        return result;
      } catch (err) {
        // 仅异常中断时解除 closing，让任务可重试；正常保留也是关闭成功。
        task.closing = false;
        closePromises.delete(task);
        throw err;
      }
    })();
    closePromises.set(task, run);
    return run;
  }

  function map_delete(sessionId: string, id: string): void {
    const map = sessions.get(sessionId);
    if (!map) return;
    map.delete(id);
    if (map.size === 0) sessions.delete(sessionId);
  }

  async function closeSession(ctx: Context): Promise<CloseResult[]> {
    const sessionId = ctx.sessionId;
    const gate = sessionGate(sessionId);
    if (gate.closingAll) return gate.closingAll;
    gate.closingAll = (async (): Promise<CloseResult[]> => {
      try {
        // 已开始的 open 允许完成并纳入本次关闭；关闭期间的新 open 在入口拒绝。
        await Promise.allSettled(gate.opens);
        const map = sessions.get(sessionId);
        const pending = map ? [...map.values()] : [];
        const results: CloseResult[] = [];
        for (const task of pending) {
          const id = task.taskId;
          let result: CloseResult;
          try {
            const pendingClose = closePromises.get(task);
            if (pendingClose) {
              result = await pendingClose.catch((err: unknown) => {
                // 显式关闭在排队或清理授权时被取消，会话仍须按默认策略收尾，不能继承 discard。
                if (isAbortError(err) && !task.closed) return close(ctx, id);
                throw err;
              });
            } else {
              result = await close(ctx, id);
            }
          } catch (err) {
            result = {
              taskId: id,
              retained: true,
              reason: `关闭失败：${err instanceof Error ? err.message : String(err)}`,
              workspaceDir: task.workspaceDir,
            };
          }
          results.push(result);
          if (
            task.mode === 'edit' &&
            result.retained &&
            (!result.workspaceDir ||
              !task.workspaceDir ||
              !samePath(result.workspaceDir, task.workspaceDir))
          ) {
            try {
              const lastKnown = result.workspaceDir ?? task.lastKnownLocation ?? task.workspaceDir;
              const location = result.workspaceDir
                ? `草稿目录已移位，实际位置：${result.workspaceDir}`
                : `草稿目录无法定位，请人工核查（最后已知位置：${lastKnown ?? '未知'}）`;
              console.warn(`[dsh-officecli] 任务 ${id} 关闭后保留草稿：${location}`);
            } catch {
              // 诊断日志失败不得影响关闭结果。
            }
          }
        }
        return results;
      } finally {
        gates.delete(sessionId);
      }
    })();
    return gate.closingAll;
  }

  return {
    open,
    list,
    use,
    close,
    closeSession,
    getTask(sessionId, id) {
      return sessions.get(sessionId)?.get(id);
    },
    markDraft(task, sha256) {
      task.draftHash = sha256;
    },
  };
}

/** 重新读取工作目录台账（供恢复/清理模块使用，避免依赖任务内存中的旧对象）。 */
export async function refreshLedger(task: Task): Promise<Ledger> {
  if (!task.workspaceDir) return task.ledger;
  const ledger = await readTaskLedger(task);
  task.ledger = ledger;
  return ledger;
}

export { samePath };
