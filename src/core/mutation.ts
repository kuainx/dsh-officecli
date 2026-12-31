/**
 * 草稿写事务（设计稿 §5.2）：写前校验 → last-good 原子快照 → 执行 → 写后校验；
 * 任一步失败恢复快照并核哈希；恢复失败写入 write-lock 标记锁住后续写并保留备份位置。
 */
import { copyFile, mkdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises';
import { constants as fsConstants } from 'node:fs';
import path from 'node:path';
import type { CliResult } from './cli.js';
import { fail, throwIfAborted } from './errors.js';
import { sha256File } from './hash.js';
import type { Task } from './tasks.js';

export const WRITE_LOCK_NAME = 'write-lock.json';

/** 进程内写锁定：回滚失败先锁任务，避免磁盘标记写入失败时后续写覆盖唯一 last-good。 */
const LOCKED_TASKS = new WeakSet<Task>();

function warningMessages(result: CliResult): string[] {
  const out: string[] = [];
  const data = result.data;
  if (data && typeof data === 'object' && !Array.isArray(data)) {
    const obj = data as Record<string, unknown>;
    if (Array.isArray(obj.warnings)) {
      for (const w of obj.warnings) out.push(typeof w === 'string' ? w : JSON.stringify(w));
    }
    if (Array.isArray(obj.errors)) {
      for (const e of obj.errors) out.push(typeof e === 'string' ? e : JSON.stringify(e));
    }
  }
  for (const w of result.warnings) out.push(`${w.code}: ${w.message}`);
  return out;
}

/** 校验当前草稿：结构错误抛出；返回可接受的既有警告文本列表。 */
export async function validateDraft(t: Task, signal?: AbortSignal): Promise<string[]> {
  throwIfAborted(signal);
  const res = await t.cli.runCommand(t.workFile, 'validate', [], signal);
  throwIfAborted(signal);
  if (res.exitCode !== 0) {
    throw fail('validation-failed', `OfficeCLI validate 失败（退出码 ${res.exitCode}）`);
  }
  const data = res.data;
  if (data && typeof data === 'object' && !Array.isArray(data)) {
    const obj = data as Record<string, unknown>;
    if (obj.valid === false || obj.success === false) {
      throw fail(
        'validation-failed',
        `草稿结构校验未通过：${warningMessages(res).join('; ') || 'valid=false'}`,
      );
    }
    if (Array.isArray(obj.errors) && obj.errors.length > 0) {
      throw fail('validation-failed', `草稿结构校验未通过：${warningMessages(res).join('; ')}`);
    }
  }
  const msgs = warningMessages(res);
  return [...new Set(msgs)];
}

export function lastGoodPath(t: Task): string {
  return path.join(t.internal, `last-good${path.extname(t.workFile)}`);
}

/** 进程内回滚失败写锁；在磁盘标记缺失（落盘失败）时依然有效，不访问文件系统。 */
export function hasInMemoryWriteLock(t: Task): boolean {
  return LOCKED_TASKS.has(t);
}

async function assertNotWriteLocked(t: Task): Promise<void> {
  const marker = path.join(t.internal, WRITE_LOCK_NAME);
  let locked = LOCKED_TASKS.has(t);
  if (!locked) {
    try {
      await stat(marker);
      locked = true;
    } catch (err) {
      // 仅 ENOENT 表示尚未锁定；其余错误无法确认未锁，拒绝写且不掩盖错误。
      if ((err as NodeJS.ErrnoException)?.code !== 'ENOENT') throw err;
    }
  }
  if (!locked) return;
  let backup = lastGoodPath(t);
  let detail = '';
  try {
    const info = JSON.parse(await readFile(marker, 'utf8')) as {
      backupPath?: string;
      reason?: string;
    };
    if (info.backupPath) backup = info.backupPath;
    detail = info.reason ? `：${info.reason}` : '';
  } catch {
    // 标记损坏或缺失仍视为锁定。
  }
  throw fail(
    'write-locked',
    `上次回滚失败，已锁定后续写以保护备份${detail}；请人工恢复：${backup}`,
  );
}

/** 复制到临时文件并核对期望哈希后原子改名；任何失败清理本次临时文件，不触碰目标既有内容。 */
async function copyAndVerify(
  srcFile: string,
  destFile: string,
  expectedSha: string,
  tmpTag: string,
  mismatch: () => Error,
  beforeRename?: () => Promise<void>,
  signal?: AbortSignal,
): Promise<string> {
  const tmp = `${destFile}.${tmpTag}.${process.pid}.${Math.random().toString(16).slice(2)}`;
  try {
    await copyFile(srcFile, tmp, fsConstants.COPYFILE_EXCL);
  } catch (err) {
    if ((err as NodeJS.ErrnoException)?.code !== 'EEXIST') {
      await rm(tmp, { force: true }).catch(() => undefined);
    }
    throw err;
  }
  try {
    const sha = await sha256File(tmp, signal);
    if (sha !== expectedSha) throw mismatch();
    await beforeRename?.();
    throwIfAborted(signal);
    await rename(tmp, destFile);
    return sha;
  } catch (err) {
    await rm(tmp, { force: true }).catch(() => undefined);
    throw err;
  }
}

/**
 * 以临时文件 + rename 原子恢复草稿内容；用于事务回滚与检查点恢复。
 * 先在临时文件上核对期望哈希，匹配后才 rename 覆盖草稿；传入 currentSha 时覆盖前再复核当前草稿未被外部修改。
 * 任何失败都清理本次临时文件并保留原草稿。
 */
export async function restoreFromFile(
  t: Task,
  srcFile: string,
  expectedSha: string,
  currentSha?: string,
  signal?: AbortSignal,
): Promise<string> {
  const sha = await copyAndVerify(
    srcFile,
    t.workFile,
    expectedSha,
    'restore',
    () => fail('restore-hash-mismatch', '待恢复文件哈希与预期不一致，已保留原草稿'),
    currentSha === undefined
      ? undefined
      : async () => {
          const current = await sha256File(t.workFile, signal);
          if (current !== currentSha) {
            throw fail(
              'restore-current-changed',
              '当前草稿在恢复期间已变化，已中止覆盖以防丢失外部修改',
            );
          }
        },
    signal,
  );
  t.draftHash = sha;
  return sha;
}

async function createLastGood(t: Task): Promise<{ path: string; sha256: string }> {
  await mkdir(t.internal, { recursive: true });
  const dest = lastGoodPath(t);
  const sha = await sha256File(t.workFile);
  await copyAndVerify(t.workFile, dest, sha, 'tmp', () =>
    fail('backup-failed', '写前快照哈希校验不一致，已中止写入'),
  );
  return { path: dest, sha256: sha };
}

async function rollbackOrLock(
  t: Task,
  backupPath: string,
  backupSha: string,
  cause: unknown,
): Promise<never> {
  try {
    await restoreFromFile(t, backupPath, backupSha);
  } catch (err) {
    // 先写入进程内锁定，再尽力落盘标记；标记写入失败也必须如实报告，不能误称已持久锁定。
    LOCKED_TASKS.add(t);
    const marker = path.join(t.internal, WRITE_LOCK_NAME);
    const reason = err instanceof Error ? err.message : String(err);
    let markerError: string | undefined;
    try {
      await mkdir(t.internal, { recursive: true });
      await writeFile(
        marker,
        `${JSON.stringify({ backupPath, reason, at: new Date().toISOString() }, null, 2)}\n`,
        'utf8',
      );
    } catch (writeErr) {
      markerError = writeErr instanceof Error ? writeErr.message : String(writeErr);
    }
    throw fail(
      'rollback-failed',
      markerError === undefined
        ? `回滚草稿失败，已锁定后续写并保留备份：${backupPath}（原因：${reason}）`
        : `回滚草稿失败，进程内已锁定后续写，但写锁标记写入失败（${markerError}）；请人工恢复并保留备份：${backupPath}（原因：${reason}）`,
      backupPath,
    );
  }
  throw cause;
}

function isCliResult(value: unknown): value is CliResult {
  return (
    Boolean(value) &&
    typeof value === 'object' &&
    typeof (value as { exitCode?: unknown }).exitCode === 'number'
  );
}

type WriteAction<T> = () => Promise<T>;

export async function mutate<T>(
  t: Task,
  action: WriteAction<T> | { prepare: () => Promise<WriteAction<T>> },
  signal?: AbortSignal,
): Promise<T> {
  if (t.mode !== 'edit') throw fail('tool-denied', '只读任务不允许写入');
  throwIfAborted(signal, '写操作已取消');
  await assertNotWriteLocked(t);
  throwIfAborted(signal, '写操作已取消');
  // 写前校验：草稿必须已是合法 OOXML；既有提示告警保留基线。
  const beforeWarnings = await validateDraft(t, signal);
  throwIfAborted(signal, '写操作已取消');
  const beforeSet = new Set(beforeWarnings);
  const backup = await createLastGood(t);
  throwIfAborted(signal, '写操作已取消');

  // 规划只能读取草稿。取消或规划失败时尚未写入，不得用旧快照覆盖外部保存。
  const fn = typeof action === 'function' ? action : await action.prepare();
  throwIfAborted(signal, '写操作已取消');
  if (typeof action !== 'function' && (await sha256File(t.workFile, signal)) !== backup.sha256) {
    throw fail('draft-changed', '写入规划期间草稿已变化，请重新读取后再编辑');
  }
  throwIfAborted(signal, '写操作已取消');
  try {
    const result = await fn();
    throwIfAborted(signal, '写操作已取消');
    // 结构化写入结果带 exitCode=2（警告落盘）一律回滚，避免半成品或静默有损。
    if (isCliResult(result)) {
      if (result.exitCode === 2) {
        const detail =
          result.warnings.map((w) => `${w.code}:${w.message}`).join('; ') || '退出码 2（警告）';
        throw fail('mutation-warning', `写入产生警告，已回滚草稿：${detail}`);
      }
      if (result.exitCode !== 0) {
        throw fail('mutation-failed', `写入失败（退出码 ${result.exitCode}），已回滚草稿`);
      }
    }
    // 写后校验：新增警告/结构错误一律回滚；既有告警不重复阻止。
    const afterWarnings = await validateDraft(t, signal);
    throwIfAborted(signal, '写操作已取消');
    const fresh = afterWarnings.filter((w) => !beforeSet.has(w));
    if (fresh.length > 0) {
      throw fail('mutation-warning', `写入后出现新的校验告警，已回滚草稿：${fresh.join('; ')}`);
    }
    const hash = await sha256File(t.workFile, signal);
    throwIfAborted(signal);
    t.draftHash = hash;
    return result;
  } catch (err) {
    // 业务执行或写后任一环节异常都统一回滚/失败锁定；业务 fn 不重放。
    return rollbackOrLock(t, backup.path, backup.sha256, err);
  }
}
