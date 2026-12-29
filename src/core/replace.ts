/**
 * 就地替换原件的 Windows 回收站事务与崩溃恢复（设计稿 §5.3）。
 *
 * 事务日志阶段：prepared → recycled → published。日志原子持久化（写 .tmp + fsync + rename）。
 * 恢复只根据可信备份与候选的哈希、目标实际内容做确定性决策；未知占用/可疑日志/活跃锁
 * 一律保留证据并报告，绝不凭日志任意写路径，绝不覆盖后来出现的第三方文件。
 */
import { createHash, randomBytes } from 'node:crypto';
import { constants as fsConstants } from 'node:fs';
import {
  copyFile,
  lstat,
  mkdir,
  open,
  readFile,
  readdir,
  realpath,
  rename,
  rm,
  unlink,
  writeFile,
} from 'node:fs/promises';
import path from 'node:path';
import { fail } from './errors.js';
import { writeLedgerAtomic, type Delivery } from './ledger.js';
import { validateDraft } from './mutation.js';
import { resolveDocument, samePath, sha256File } from './paths.js';
import { recycle as systemRecycle } from './recycle.js';
import { refreshLedger, type Context, type Task } from './tasks.js';

export type CommitState = 'prepared' | 'recycled' | 'published';

export interface CommitJournal {
  txId: string;
  sourcePath: string;
  sourceHash: string;
  candidateHash: string;
  backupPath: string;
  candidatePath: string;
  state: CommitState;
  createdAt: string;
  updatedAt: string;
}

function commitsRoot(ctx: Context): string {
  return path.join(ctx.home, 'commits');
}

function lockKey(sourcePath: string): string {
  const norm =
    process.platform === 'win32'
      ? path.resolve(sourcePath).toLowerCase()
      : path.resolve(sourcePath);
  return createHash('sha256').update(norm).digest('hex');
}

export function commitLockPath(home: string, sourcePath: string): string {
  return path.join(home, 'commits', 'locks', `${lockKey(sourcePath)}.lock`);
}

function pidAlive(pid: number): boolean {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return (err as NodeJS.ErrnoException)?.code === 'EPERM';
  }
}

interface LockHandle {
  path: string;
  token: string;
}

async function acquireLock(ctx: Context, sourcePath: string): Promise<LockHandle> {
  const lockPath = commitLockPath(ctx.home, sourcePath);
  await mkdir(path.dirname(lockPath), { recursive: true });
  const token = randomBytes(8).toString('hex');
  const payload = JSON.stringify({ pid: process.pid, token, createdAt: new Date().toISOString() });
  for (let attempt = 0; attempt < 2; attempt += 1) {
    try {
      const fh = await open(lockPath, 'wx');
      try {
        await fh.writeFile(payload, 'utf8');
        await fh.sync();
      } finally {
        await fh.close();
      }
      return { path: lockPath, token };
    } catch (err) {
      if ((err as NodeJS.ErrnoException)?.code !== 'EEXIST') throw err;
      if (ctx.lockActive && ctx.lockActive(lockPath))
        throw fail('source-locked', `原件正在被另一替换事务处理：${sourcePath}`);
      let info: { pid?: number; token?: string } = {};
      try {
        info = JSON.parse(await readFile(lockPath, 'utf8')) as typeof info;
      } catch {
        // 损坏/半截锁文件：若不存在活跃进程则视为陈旧锁。
      }
      if (typeof info.pid === 'number' && pidAlive(info.pid)) {
        throw fail('source-locked', `原件正在被另一替换事务（PID ${info.pid}）处理：${sourcePath}`);
      }
      await unlink(lockPath).catch(() => undefined);
    }
  }
  throw fail('source-locked', `无法取得原件替换锁：${sourcePath}`);
}

async function releaseLock(lock: LockHandle): Promise<void> {
  try {
    const info = JSON.parse(await readFile(lock.path, 'utf8')) as { token?: string };
    if (info.token === lock.token) await unlink(lock.path).catch(() => undefined);
  } catch {
    // ignore
  }
}

async function writeJournal(txDir: string, journal: CommitJournal): Promise<void> {
  const file = path.join(txDir, 'journal.json');
  const tmp = `${file}.tmp.${process.pid}.${randomBytes(4).toString('hex')}`;
  const text = `${JSON.stringify(journal, null, 2)}\n`;
  const fh = await open(tmp, 'wx');
  try {
    await fh.writeFile(text, 'utf8');
    await fh.sync();
  } finally {
    await fh.close();
  }
  await rename(tmp, file);
  // 尽力 fsync 目录项（Windows 上可能不支持，忽略错误）。
  try {
    const dh = await open(txDir, 'r');
    try {
      await dh.sync();
    } finally {
      await dh.close();
    }
  } catch {
    // ignore
  }
}

async function statRegular(file: string): Promise<{ size: number } | null> {
  try {
    const info = await lstat(file);
    if (!info.isFile()) return null;
    return { size: info.size };
  } catch {
    return null;
  }
}

async function hashIfFile(file: string): Promise<string | null> {
  try {
    const info = await lstat(file);
    if (!info.isFile()) return null;
    return await sha256File(file);
  } catch {
    return null;
  }
}

function sha256Buffer(data: Buffer): string {
  return createHash('sha256').update(data).digest('hex');
}

function insideDir(child: string, parent: string): boolean {
  return path.dirname(path.resolve(child)) === path.resolve(parent);
}

/** 校验并读取事务日志；路径字段必须局限在事务目录内。 */
async function readJournal(
  txDir: string,
): Promise<{ journal: CommitJournal; valid: boolean; problem?: string }> {
  const file = path.join(txDir, 'journal.json');
  let parsed: Partial<CommitJournal>;
  try {
    parsed = JSON.parse(await readFile(file, 'utf8')) as Partial<CommitJournal>;
  } catch {
    return { journal: {} as CommitJournal, valid: false, problem: '日志无法解析' };
  }
  const states: CommitState[] = ['prepared', 'recycled', 'published'];
  const ok =
    parsed &&
    typeof parsed.txId === 'string' &&
    typeof parsed.sourcePath === 'string' &&
    path.isAbsolute(parsed.sourcePath) &&
    typeof parsed.sourceHash === 'string' &&
    /^[0-9a-f]{64}$/i.test(parsed.sourceHash) &&
    typeof parsed.candidateHash === 'string' &&
    /^[0-9a-f]{64}$/i.test(parsed.candidateHash) &&
    typeof parsed.backupPath === 'string' &&
    typeof parsed.candidatePath === 'string' &&
    insideDir(parsed.backupPath, txDir) &&
    insideDir(parsed.candidatePath, txDir) &&
    states.includes(parsed.state as CommitState);
  if (!ok) return { journal: parsed as CommitJournal, valid: false, problem: '日志字段或路径可疑' };
  return { journal: parsed as CommitJournal, valid: true };
}

async function cleanupTx(txDir: string): Promise<void> {
  await rm(txDir, { recursive: true, force: true }).catch(() => undefined);
}

export async function replace(ctx: Context, t: Task, confirm: boolean): Promise<Delivery> {
  if (t.mode !== 'edit' || !t.workspaceDir) throw fail('tool-denied', '只有编辑任务可以替换原件');
  if (confirm !== true)
    throw fail('confirm-required', '就地替换原件必须显式传入布尔 confirm: true');
  const platform = ctx.platform ?? process.platform;
  if (platform !== 'win32') {
    throw fail(
      'recycle-unavailable',
      '仅 Windows 支持回收站替换；当前平台请使用 officecli_deliver 另存',
    );
  }
  // 审批：不得以 confirm 本身冒充用户同意；必须由宿主/适配层提供可信审批。
  if (typeof ctx.approveReplace !== 'function') {
    throw fail(
      'approval-required',
      '缺少宿主替换审批通道；外部 MCP 默认禁用 replace，请改用 deliver',
    );
  }
  const sourcePath = t.source.path;
  // 替换路径授权先于审批哈希与宿主审批回调，避免未授权时读取文档或弹审批。
  await ctx.authorize(sourcePath, 'replace');
  // 审批前固定候选哈希：审批、校验、备份与发布必须针对同一份候选字节，
  // 不能在校验后重新选择候选（防止审批消费后换稿绕过审批）。
  const approvedCandidateHash = await sha256File(t.workFile);
  let approved = false;
  try {
    approved = (await ctx.approveReplace(t, approvedCandidateHash)) === true;
  } catch {
    approved = false;
  }
  if (!approved) throw fail('approval-denied', '用户未批准替换原件，操作已取消');

  const lock = await acquireLock(ctx, sourcePath);
  let txDir: string | undefined;
  let journalWritten = false;
  try {
    // 重新核验原件身份与基准哈希，防止外部修改被覆盖。
    const fresh = await resolveDocument(sourcePath, path.dirname(sourcePath));
    if (fresh.sha256 !== t.source.sha256) {
      throw fail('source-changed', '打开后源文件被外部修改，拒绝替换以避免覆盖他人改动');
    }
    const candidateHash = approvedCandidateHash;
    const originalHash = fresh.sha256;
    const txId = `${Date.now().toString(36)}-${randomBytes(4).toString('hex')}`;
    await mkdir(path.join(commitsRoot(ctx), 'locks'), { recursive: true });
    const createdTxDir = path.join(commitsRoot(ctx), `tx-${txId}`);
    await mkdir(createdTxDir);
    // 仅 mkdir 成功后登记清理归属，失败时不得清理他人同名目录。
    txDir = createdTxDir;
    const backupPath = path.join(txDir, `backup${path.extname(sourcePath)}`);
    const candidatePath = path.join(txDir, `candidate${path.extname(sourcePath)}`);
    await copyFile(sourcePath, backupPath, fsConstants.COPYFILE_EXCL);
    if ((await sha256File(backupPath)) !== originalHash) {
      throw fail('backup-failed', '原件恢复备份哈希校验失败，已中止替换');
    }
    await copyFile(t.workFile, candidatePath, fsConstants.COPYFILE_EXCL);
    if ((await sha256File(candidatePath)) !== candidateHash) {
      throw fail('candidate-changed', '候选草稿在审批后发生变化，已中止替换');
    }
    // 校验候选快照本身，避免校验工作稿却发布另一份字节。
    const validationWarnings = await validateDraft({ ...t, workFile: candidatePath });
    // 审批消费后校验期间工作稿若被改写，仍须在回收前拒绝。
    if ((await hashIfFile(t.workFile)) !== candidateHash) {
      throw fail('candidate-changed', '审批后候选草稿发生变化，原批准已失效，未执行替换');
    }
    const now = new Date().toISOString();
    const journal: CommitJournal = {
      txId,
      sourcePath,
      sourceHash: originalHash,
      candidateHash,
      backupPath,
      candidatePath,
      state: 'prepared',
      createdAt: now,
      updatedAt: now,
    };
    await writeJournal(txDir, journal);
    journalWritten = true;
    await ctx.onReplaceStage?.('prepared', journal);

    // 回收前最后复核：源、草稿和备份仍是审批时绑定的字节。
    if ((await hashIfFile(sourcePath)) !== originalHash) {
      throw fail('source-changed', '替换准备期间源文件发生变化，已中止');
    }
    if ((await hashIfFile(t.workFile)) !== candidateHash) {
      throw fail('candidate-changed', '替换准备期间草稿发生变化，已中止');
    }
    if ((await hashIfFile(backupPath)) !== originalHash) {
      throw fail('backup-failed', '替换准备期间恢复备份发生变化，已中止');
    }
    // 回收前把候选快照读入内存并核哈希；发布只写这份已验字节，避免按路径二次读取。
    let candidateBuffer: Buffer;
    try {
      candidateBuffer = await readFile(candidatePath);
    } catch {
      throw fail('candidate-changed', '替换准备期间候选快照无法读取，已中止');
    }
    if (sha256Buffer(candidateBuffer) !== candidateHash) {
      throw fail('candidate-changed', '替换准备期间候选快照发生变化，已中止');
    }
    const recycleFn = ctx.recycle ?? systemRecycle;
    try {
      await recycleFn(sourcePath, { expectedHash: originalHash });
    } catch (err) {
      // 结果不确定时保留事务证据待恢复，绝不继续发布。
      if ((await hashIfFile(sourcePath)) === originalHash) {
        await cleanupTx(txDir).catch(() => undefined);
        txDir = undefined;
      }
      throw err;
    }
    journal.state = 'recycled';
    journal.updatedAt = new Date().toISOString();
    await writeJournal(txDir, journal);
    await ctx.onReplaceStage?.('recycled', journal);

    // recycled 后仍复核候选快照未被改动；发布写入已验内存字节，不再按路径读取。
    if ((await hashIfFile(candidatePath)) !== candidateHash) {
      throw fail('candidate-changed', `回收后候选快照发生变化，拒绝发布；恢复备份：${backupPath}`);
    }
    // 若回收后原路径意外被他人重建，绝不覆盖。
    if (await statRegular(sourcePath)) {
      throw fail('publish-conflict', `回收后原路径已被其他文件占用，保留备份并中止：${backupPath}`);
    }
    try {
      await writeFile(sourcePath, candidateBuffer, { flag: 'wx' });
    } catch (err) {
      if ((err as NodeJS.ErrnoException)?.code === 'EEXIST') {
        throw fail('publish-conflict', `发布候选时目标路径已被占用，保留备份：${backupPath}`);
      }
      throw fail('publish-failed', `发布候选草稿失败，备份已保留：${backupPath}`);
    }
    if ((await sha256File(sourcePath)) !== candidateHash) {
      throw fail('publish-verify-failed', '发布后哈希校验失败，备份已保留待恢复');
    }
    journal.state = 'published';
    journal.updatedAt = new Date().toISOString();
    await writeJournal(txDir, journal);
    await ctx.onReplaceStage?.('published', journal);

    const delivery: Delivery = {
      path: sourcePath,
      size: candidateBuffer.length,
      sha256: candidateHash,
      validationWarnings: [...validationWarnings],
      createdAt: new Date().toISOString(),
    };
    const ledger = await refreshLedger(t);
    ledger.deliveries.push(delivery);
    ledger.sourceHash = candidateHash;
    await writeLedgerAtomic(ledger);
    t.ledger = ledger;
    t.source = { ...t.source, sha256: candidateHash, size: candidateBuffer.length };
    t.draftHash = candidateHash;
    await cleanupTx(txDir);
    txDir = undefined;
    return delivery;
  } finally {
    await releaseLock(lock);
    if (txDir && !journalWritten) {
      // 尚未写出事务日志（无恢复依据）的临时目录不保留。
      await cleanupTx(txDir).catch(() => undefined);
    }
  }
}

async function restoreBackupExclusive(
  backupPath: string,
  sourcePath: string,
  expectedHash: string,
): Promise<boolean> {
  try {
    await copyFile(backupPath, sourcePath, fsConstants.COPYFILE_EXCL);
  } catch {
    return false;
  }
  return (await hashIfFile(sourcePath)) === expectedHash;
}

export async function recoverCommits(ctx: Context): Promise<string[]> {
  const root = commitsRoot(ctx);
  let entries: string[] = [];
  try {
    entries = await readdir(root, { withFileTypes: true }).then((items) =>
      items.filter((d) => d.isDirectory() && d.name.startsWith('tx-')).map((d) => d.name),
    );
  } catch {
    return [];
  }
  const reports: string[] = [];
  for (const name of entries.sort()) {
    const txDir = path.join(root, name);
    const { journal, valid, problem } = await readJournal(txDir);
    if (!valid) {
      reports.push(`可疑事务日志已保留：${txDir}（${problem ?? '格式无效'}）`);
      continue;
    }
    // 授权先于取锁、内容读取与真实路径复核：授权回调内重定向父目录也会被随后的 realpath 拦住。
    // 源文件可能已被回收而缺失，改核其父目录真实路径以拒绝符号链接/目录联接重定向。
    const checkSource = async (
      deniedDetail: string,
    ): Promise<{ detail: string; isConflict: boolean } | null> => {
      try {
        await ctx.authorize(journal.sourcePath, 'replace');
      } catch {
        return { detail: deniedDetail, isConflict: false };
      }
      const sourceDir = path.dirname(journal.sourcePath);
      try {
        if (!samePath(await realpath(sourceDir), sourceDir))
          return { detail: '源父目录经链接重定向', isConflict: true };
      } catch {
        return { detail: '无法确认源父目录真实路径', isConflict: false };
      }
      return null;
    };
    const sourceProblem = await checkSource('替换授权被拒绝');
    if (sourceProblem) {
      reports.push(
        `事务 ${journal.txId} ${sourceProblem.isConflict ? '存在冲突已保留证据' : '未恢复'}（${sourceProblem.detail}）；备份：${journal.backupPath}`,
      );
      continue;
    }
    let lock: LockHandle;
    try {
      lock = await acquireLock(ctx, journal.sourcePath);
    } catch (err) {
      reports.push(
        `事务 ${journal.txId} 未恢复（锁占用）：${err instanceof Error ? err.message : String(err)}`,
      );
      continue;
    }
    try {
      const backupHash = await hashIfFile(journal.backupPath);
      const backupValid = backupHash === journal.sourceHash;
      const candidateHash = await hashIfFile(journal.candidatePath);
      const candidateValid = candidateHash === journal.candidateHash;
      const srcExists = Boolean(await statRegular(journal.sourcePath));
      const srcHash = srcExists ? await hashIfFile(journal.sourcePath) : null;
      const conflict = (detail: string): void => {
        reports.push(
          `事务 ${journal.txId} 存在冲突已保留证据（${detail}）；备份：${journal.backupPath}`,
        );
      };
      const finalize = async (msg: string): Promise<void> => {
        await cleanupTx(txDir);
        reports.push(msg);
      };
      const restore = async (): Promise<boolean> => {
        if (!backupValid) {
          conflict('备份缺失或被篡改，无法还原原件');
          return false;
        }
        // 写入前仍先授权再复核源父目录真实路径：授权回调内重定向会被 realpath 拦住。
        const restoreProblem = await checkSource('恢复授权被拒绝');
        if (restoreProblem) {
          conflict(restoreProblem.detail);
          return false;
        }
        const ok = await restoreBackupExclusive(
          journal.backupPath,
          journal.sourcePath,
          journal.sourceHash,
        );
        if (!ok) {
          conflict('独占还原原件失败（目标可能已被占用）');
          return false;
        }
        await finalize(`事务 ${journal.txId} 已从可信备份还原原件：${journal.sourcePath}`);
        return true;
      };

      if (journal.state === 'prepared') {
        if (srcExists) {
          if (srcHash === journal.sourceHash || srcHash === journal.candidateHash) {
            await finalize(`事务 ${journal.txId} 原件仍在，已取消未完成事务`);
          } else {
            conflict('prepared 阶段目标路径出现未知内容，不覆盖');
          }
        } else {
          await restore();
        }
      } else if (journal.state === 'recycled') {
        if (srcExists) {
          if (srcHash === journal.candidateHash) {
            await finalize(`事务 ${journal.txId} 候选已发布，已核验收尾`);
          } else if (srcHash === journal.sourceHash) {
            await finalize(`事务 ${journal.txId} 原件仍在，已取消事务`);
          } else {
            // 后来者占用：绝不覆盖，保留备份。
            conflict('目标路径已被后来者文件占用，未覆盖');
          }
        } else {
          await restore();
        }
      } else {
        // published
        if (srcExists && srcHash === journal.candidateHash) {
          await finalize(`事务 ${journal.txId} 发布已完成，已清理日志`);
        } else if (srcExists) {
          conflict('published 阶段目标内容既非候选也非原件哈希，不覆盖');
        } else {
          if (candidateValid) {
            // 发布后又被删除：优先安全还原原件备份。
          }
          await restore();
        }
      }
    } finally {
      await releaseLock(lock);
    }
  }
  return reports;
}
