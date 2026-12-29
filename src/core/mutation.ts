/**
 * 草稿写事务（设计稿 §5.2）：写前校验 → last-good 原子快照 → 执行 → 写后校验；
 * 任一步失败恢复快照并核哈希；恢复失败写入 write-lock 标记锁住后续写并保留备份位置。
 */
import { copyFile, mkdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises';
import { constants as fsConstants } from 'node:fs';
import path from 'node:path';
import type { CliResult } from './cli.js';
import { fail } from './errors.js';
import { sha256File } from './paths.js';
import type { Task } from './tasks.js';

export const WRITE_LOCK_NAME = 'write-lock.json';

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
export async function validateDraft(t: Task): Promise<string[]> {
  const res = await t.cli.runCommand(t.workFile, 'validate', []);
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

async function fileExists(file: string): Promise<boolean> {
  try {
    await stat(file);
    return true;
  } catch {
    return false;
  }
}

async function assertNotWriteLocked(t: Task): Promise<void> {
  const marker = path.join(t.internal, WRITE_LOCK_NAME);
  if (await fileExists(marker)) {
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
      // 标记损坏仍视为锁定。
    }
    throw fail(
      'write-locked',
      `上次回滚失败，已锁定后续写以保护备份${detail}；请人工恢复：${backup}`,
    );
  }
}

/** 以临时文件 + rename 原子恢复草稿内容；用于事务回滚与检查点恢复。 */
export async function restoreFromFile(t: Task, srcFile: string): Promise<string> {
  const tmp = `${t.workFile}.restore.${process.pid}.${Math.random().toString(16).slice(2)}`;
  await copyFile(srcFile, tmp, fsConstants.COPYFILE_EXCL);
  try {
    await rename(tmp, t.workFile);
  } catch (err) {
    await rm(tmp, { force: true }).catch(() => undefined);
    throw err;
  }
  const sha = await sha256File(t.workFile);
  t.draftHash = sha;
  return sha;
}

async function createLastGood(t: Task): Promise<{ path: string; sha256: string }> {
  await mkdir(t.internal, { recursive: true });
  const dest = lastGoodPath(t);
  const tmp = `${dest}.tmp.${process.pid}.${Math.random().toString(16).slice(2)}`;
  const sha = await sha256File(t.workFile);
  await copyFile(t.workFile, tmp, fsConstants.COPYFILE_EXCL);
  await rename(tmp, dest);
  const check = await sha256File(dest);
  if (check !== sha) throw fail('backup-failed', '写前快照哈希校验不一致，已中止写入');
  return { path: dest, sha256: sha };
}

async function rollbackOrLock(
  t: Task,
  backupPath: string,
  backupSha: string,
  cause: unknown,
): Promise<never> {
  try {
    const restored = await restoreFromFile(t, backupPath);
    if (restored !== backupSha) throw new Error('恢复后哈希仍不匹配');
    throw cause;
  } catch (err) {
    if (err === cause) throw cause;
    const marker = path.join(t.internal, WRITE_LOCK_NAME);
    const reason = err instanceof Error ? err.message : String(err);
    await mkdir(t.internal, { recursive: true }).catch(() => undefined);
    await writeFile(
      marker,
      `${JSON.stringify({ backupPath, reason, at: new Date().toISOString() }, null, 2)}\n`,
      'utf8',
    ).catch(() => undefined);
    throw fail(
      'rollback-failed',
      `回滚草稿失败，已锁定后续写并保留备份：${backupPath}（原因：${reason}）`,
      backupPath,
    );
  }
}

function isCliResult(value: unknown): value is CliResult {
  return (
    Boolean(value) &&
    typeof value === 'object' &&
    typeof (value as { exitCode?: unknown }).exitCode === 'number'
  );
}

export async function mutate<T>(t: Task, fn: () => Promise<T>): Promise<T> {
  if (t.mode !== 'edit') throw fail('tool-denied', '只读任务不允许写入');
  await assertNotWriteLocked(t);
  // 写前校验：草稿必须已是合法 OOXML；既有提示告警保留基线。
  const beforeWarnings = await validateDraft(t);
  const beforeSet = new Set(beforeWarnings);
  const backup = await createLastGood(t);

  let result: T;
  try {
    result = await fn();
  } catch (err) {
    return rollbackOrLock(t, backup.path, backup.sha256, err);
  }

  // 结构化写入结果带 exitCode=2（警告落盘）一律回滚，避免半成品或静默有损。
  if (isCliResult(result)) {
    if (result.exitCode === 2) {
      const detail =
        result.warnings.map((w) => `${w.code}:${w.message}`).join('; ') || '退出码 2（警告）';
      return rollbackOrLock(
        t,
        backup.path,
        backup.sha256,
        fail('mutation-warning', `写入产生警告，已回滚草稿：${detail}`),
      );
    }
    if (result.exitCode !== 0) {
      return rollbackOrLock(
        t,
        backup.path,
        backup.sha256,
        fail('mutation-failed', `写入失败（退出码 ${result.exitCode}），已回滚草稿`),
      );
    }
  }

  // 写后校验：新增警告/结构错误一律回滚；既有告警不重复阻止。
  let afterWarnings: string[];
  try {
    afterWarnings = await validateDraft(t);
  } catch (err) {
    return rollbackOrLock(t, backup.path, backup.sha256, err);
  }
  const fresh = afterWarnings.filter((w) => !beforeSet.has(w));
  if (fresh.length > 0) {
    return rollbackOrLock(
      t,
      backup.path,
      backup.sha256,
      fail('mutation-warning', `写入后出现新的校验告警，已回滚草稿：${fresh.join('; ')}`),
    );
  }
  const sha = await sha256File(t.workFile);
  t.draftHash = sha;
  return result;
}
