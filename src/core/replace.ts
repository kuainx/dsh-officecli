/**
 * 就地替换原件的 Windows 回收站事务与崩溃恢复（设计稿 §5.3）。
 *
 * 事务日志阶段：prepared → recycled → published。日志原子持久化（写 .tmp + fsync + rename）。
 * 恢复只根据可信备份与候选的哈希、目标实际内容做确定性决策；未知占用/可疑日志/活跃锁
 * 一律保留证据并报告，绝不凭日志任意写路径，绝不覆盖后来出现的第三方文件。
 */
import { randomBytes } from 'node:crypto';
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
import { fail, isAbortError, throwIfAborted } from './errors.js';
import { sha256Bytes } from './hash.js';
import { readTaskLedger, type Delivery, type DeliveryRecovery } from './ledger.js';
import { recordDelivery, unrecorded, verifyPublication } from './publication.js';
import { validateDraft } from './mutation.js';
import { resolveDocument, samePath, sha256File } from './paths.js';
import { recycle as systemRecycle } from './recycle.js';
import type { Context, Task } from './tasks.js';

export type CommitState = 'prepared' | 'recycled' | 'published';

export interface CommitJournal {
  txId: string;
  sourcePath: string;
  sourceHash: string;
  candidateHash: string;
  backupPath: string;
  candidatePath: string;
  state: CommitState;
  /** 新事务在回收后、台账提交前保留原件备份。旧版日志没有该字段。 */
  recordingPending?: boolean;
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
  return sha256Bytes(norm);
}

export function commitLockPath(home: string, sourcePath: string): string {
  return path.join(home, 'commits', 'locks', `${lockKey(sourcePath)}.lock`);
}

function pidState(pid: number): 'alive' | 'dead' | 'unknown' {
  if (!Number.isSafeInteger(pid) || pid <= 0) return 'unknown';
  try {
    process.kill(pid, 0);
    return 'alive';
  } catch (err) {
    // 只有 ESRCH 能确认进程不存在；EPERM 等权限/平台错误无法确认。
    return (err as NodeJS.ErrnoException)?.code === 'ESRCH' ? 'dead' : 'unknown';
  }
}

interface LockHandle {
  path: string;
  token: string;
}

interface LockIdentity {
  pid: number;
  token: string;
  createdAt: string;
}

function guardPathFor(lockPath: string): string {
  return `${lockPath}.guard`;
}

function parseLockIdentity(text: string): LockIdentity | null {
  try {
    const info = JSON.parse(text) as Partial<LockIdentity>;
    if (
      !info ||
      typeof info !== 'object' ||
      !Number.isSafeInteger(info.pid) ||
      (info.pid as number) <= 0 ||
      typeof info.token !== 'string' ||
      info.token.length === 0 ||
      typeof info.createdAt !== 'string' ||
      info.createdAt.length === 0
    ) {
      return null;
    }
    return { pid: info.pid as number, token: info.token, createdAt: info.createdAt };
  } catch {
    return null;
  }
}

async function tryAcquireGuard(guardPath: string): Promise<boolean> {
  await mkdir(path.dirname(guardPath), { recursive: true });
  let created = false;
  try {
    const fh = await open(guardPath, 'wx');
    created = true;
    try {
      await fh.writeFile(
        JSON.stringify({ pid: process.pid, createdAt: new Date().toISOString() }),
        'utf8',
      );
    } finally {
      await fh.close();
    }
    return true;
  } catch (err) {
    if (created) await unlink(guardPath).catch(() => undefined);
    if ((err as NodeJS.ErrnoException)?.code === 'EEXIST') return false;
    throw err;
  }
}

async function createLockFile(lockPath: string, token: string): Promise<boolean> {
  const payload = JSON.stringify({ pid: process.pid, token, createdAt: new Date().toISOString() });
  let fh;
  try {
    fh = await open(lockPath, 'wx');
  } catch (err) {
    if ((err as NodeJS.ErrnoException)?.code === 'EEXIST') return false;
    throw fail(
      'source-locked',
      `无法创建原件替换锁，保留待人工核查：${lockPath}（${err instanceof Error ? err.message : String(err)}）`,
    );
  }
  try {
    await fh.writeFile(payload, 'utf8');
    await fh.sync();
  } catch (err) {
    await fh.close().catch(() => undefined);
    // 半截锁身份不完整，后续无法确认归属：保留待人工核查，绝不盲删。
    throw fail(
      'source-locked',
      `无法写入原件替换锁，锁文件可能不完整，保留待人工核查：${lockPath}（${err instanceof Error ? err.message : String(err)}）`,
    );
  }
  await fh.close().catch(() => undefined);
  return true;
}

async function acquireLock(ctx: Context, sourcePath: string): Promise<LockHandle> {
  const lockPath = commitLockPath(ctx.home, sourcePath);
  const guardPath = guardPathFor(lockPath);
  if (!(await tryAcquireGuard(guardPath))) {
    throw fail(
      'source-locked',
      `原件替换锁正被另一操作占用，无法确认归属，人工核查：${lockPath}、${guardPath}`,
    );
  }
  try {
    if (ctx.lockActive && ctx.lockActive(lockPath)) {
      throw fail('source-locked', `原件正在被另一替换事务处理：${sourcePath}；锁：${lockPath}`);
    }
    const token = randomBytes(8).toString('hex');
    if (await createLockFile(lockPath, token)) return { path: lockPath, token };
    let text: string;
    try {
      text = await readFile(lockPath, 'utf8');
    } catch {
      throw fail('source-locked', `无法读取原件替换锁，保留待人工核查：${lockPath}`);
    }
    const info = parseLockIdentity(text);
    if (!info) {
      throw fail('source-locked', `原件替换锁身份不完整或已损坏，保留待人工核查：${lockPath}`);
    }
    const state = pidState(info.pid);
    if (state === 'alive') {
      throw fail(
        'source-locked',
        `原件正在被另一替换事务（PID ${info.pid}）处理：${sourcePath}；锁：${lockPath}`,
      );
    }
    if (state === 'unknown') {
      throw fail(
        'source-locked',
        `无法确认原件替换锁持有进程（PID ${info.pid}）已退出，保留待人工核查：${lockPath}`,
      );
    }
    try {
      await unlink(lockPath);
    } catch (err) {
      if ((err as NodeJS.ErrnoException)?.code !== 'ENOENT') {
        throw fail('source-locked', `无法移除陈旧原件替换锁，保留待人工核查：${lockPath}`);
      }
    }
    if (!(await createLockFile(lockPath, token))) {
      throw fail('source-locked', `陈旧锁接管失败，保留待人工核查：${lockPath}`);
    }
    return { path: lockPath, token };
  } finally {
    await unlink(guardPath).catch(() => undefined);
  }
}

const RELEASE_GUARD_ATTEMPTS = 10;
const RELEASE_GUARD_DELAY_MS = 10;

async function releaseLock(lock: LockHandle): Promise<void> {
  const guardPath = guardPathFor(lock.path);
  const warn = (message: string): void => {
    console.warn(`[officecli] ${message}`);
  };
  try {
    let acquired = false;
    for (let attempt = 0; attempt < RELEASE_GUARD_ATTEMPTS; attempt += 1) {
      try {
        acquired = await tryAcquireGuard(guardPath);
      } catch (err) {
        warn(
          `释放原件替换锁时无法取得守卫（${err instanceof Error ? err.message : String(err)}），锁保留待人工核查：${lock.path}；守卫：${guardPath}`,
        );
        return;
      }
      if (acquired) break;
      if (attempt + 1 < RELEASE_GUARD_ATTEMPTS) {
        await new Promise((resolve) => setTimeout(resolve, RELEASE_GUARD_DELAY_MS));
      }
    }
    if (!acquired) {
      warn(`释放原件替换锁时守卫持续被占用，锁保留待人工核查：${lock.path}；守卫：${guardPath}`);
      return;
    }
    try {
      let text: string;
      try {
        text = await readFile(lock.path, 'utf8');
      } catch (err) {
        if ((err as NodeJS.ErrnoException)?.code === 'ENOENT') return;
        warn(`释放原件替换锁时无法读取锁文件，保留待人工核查：${lock.path}`);
        return;
      }
      const info = parseLockIdentity(text);
      if (!info) {
        warn(`释放原件替换锁时锁身份不完整或已损坏，保留待人工核查：${lock.path}`);
        return;
      }
      if (info.token !== lock.token) {
        warn(`释放原件替换锁时锁已被另一所有者改写，保留待人工核查：${lock.path}`);
        return;
      }
      try {
        await unlink(lock.path);
      } catch (err) {
        if ((err as NodeJS.ErrnoException)?.code !== 'ENOENT') {
          warn(`释放原件替换锁时无法删除锁文件，保留待人工核查：${lock.path}`);
        }
      }
    } finally {
      try {
        await unlink(guardPath);
      } catch (err) {
        if ((err as NodeJS.ErrnoException)?.code !== 'ENOENT') {
          warn(`无法删除原件替换锁守卫，保留待人工核查：${guardPath}`);
        }
      }
    }
  } catch (err) {
    warn(
      `释放原件替换锁时发生未预期错误（${err instanceof Error ? err.message : String(err)}），锁保留待人工核查：${lock.path}`,
    );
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
    (parsed.recordingPending === undefined || typeof parsed.recordingPending === 'boolean') &&
    states.includes(parsed.state as CommitState);
  if (!ok) return { journal: parsed as CommitJournal, valid: false, problem: '日志字段或路径可疑' };
  return { journal: parsed as CommitJournal, valid: true };
}

async function cleanupTx(txDir: string): Promise<boolean> {
  try {
    await rm(txDir, { recursive: true, force: true });
    return true;
  } catch {
    return false;
  }
}

export async function replace(ctx: Context, t: Task, confirm: boolean): Promise<Delivery> {
  const signal = ctx.signal;
  throwIfAborted(signal, '替换已取消');
  const workspaceDir = t.workspaceDir;
  if (t.mode !== 'edit' || !workspaceDir) throw fail('tool-denied', '只有编辑任务可以替换原件');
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
  throwIfAborted(signal, '替换已取消');
  // 发布前先读取并核验台账身份：台账缺失、损坏或身份不符时，在审批、回收与落盘前拒绝。
  await readTaskLedger(t);
  throwIfAborted(signal, '替换已取消');
  // 审批前固定候选哈希：审批、校验、备份与发布必须针对同一份候选字节，
  // 不能在校验后重新选择候选（防止审批消费后换稿绕过审批）。
  const approvedCandidateHash = await sha256File(t.workFile);
  throwIfAborted(signal, '替换已取消');
  let approved = false;
  try {
    approved = (await ctx.approveReplace(t, approvedCandidateHash)) === true;
  } catch {
    approved = false;
  }
  if (!approved) throw fail('approval-denied', '用户未批准替换原件，操作已取消');
  throwIfAborted(signal, '替换已取消');

  const lock = await acquireLock(ctx, sourcePath);
  let txDir: string | undefined;
  let journalWritten = false;
  let commitStarted = false;
  try {
    throwIfAborted(signal, '替换已取消');
    // 重新核验原件身份与基准哈希，防止外部修改被覆盖。
    const fresh = await resolveDocument(sourcePath, path.dirname(sourcePath));
    throwIfAborted(signal, '替换已取消');
    if (fresh.sha256 !== t.source.sha256) {
      throw fail('source-changed', '打开后源文件被外部修改，拒绝替换以避免覆盖他人改动');
    }
    const candidateHash = approvedCandidateHash;
    const originalHash = fresh.sha256;
    const txId = `${Date.now().toString(36)}-${randomBytes(4).toString('hex')}`;
    const createdTxDir = path.join(commitsRoot(ctx), `tx-${txId}`);
    await mkdir(createdTxDir);
    // 仅 mkdir 成功后登记清理归属，失败时不得清理他人同名目录。
    txDir = createdTxDir;
    throwIfAborted(signal, '替换已取消');
    const backupPath = path.join(txDir, `backup${path.extname(sourcePath)}`);
    const candidatePath = path.join(txDir, `candidate${path.extname(sourcePath)}`);
    await copyFile(sourcePath, backupPath, fsConstants.COPYFILE_EXCL);
    throwIfAborted(signal, '替换已取消');
    if ((await sha256File(backupPath)) !== originalHash) {
      throw fail('backup-failed', '原件恢复备份哈希校验失败，已中止替换');
    }
    throwIfAborted(signal, '替换已取消');
    await copyFile(t.workFile, candidatePath, fsConstants.COPYFILE_EXCL);
    throwIfAborted(signal, '替换已取消');
    if ((await sha256File(candidatePath)) !== candidateHash) {
      throw fail('candidate-changed', '候选草稿在审批后发生变化，已中止替换');
    }
    throwIfAborted(signal, '替换已取消');
    // 校验候选快照本身，避免校验工作稿却发布另一份字节。
    const validationWarnings = await validateDraft({ ...t, workFile: candidatePath }, signal);
    throwIfAborted(signal, '替换已取消');
    // 审批消费后校验期间工作稿若被改写，仍须在回收前拒绝。
    if ((await hashIfFile(t.workFile)) !== candidateHash) {
      throw fail('candidate-changed', '审批后候选草稿发生变化，原批准已失效，未执行替换');
    }
    throwIfAborted(signal, '替换已取消');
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
    throwIfAborted(signal, '替换已取消');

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
    throwIfAborted(signal, '替换已取消');
    // 回收前把候选快照读入内存并核哈希；发布只写这份已验字节，避免按路径二次读取。
    let candidateBuffer: Buffer;
    try {
      candidateBuffer = await readFile(candidatePath);
    } catch {
      throw fail('candidate-changed', '替换准备期间候选快照无法读取，已中止');
    }
    if (sha256Bytes(candidateBuffer) !== candidateHash) {
      throw fail('candidate-changed', '替换准备期间候选快照发生变化，已中止');
    }
    throwIfAborted(signal, '替换已取消');
    await readTaskLedger(t);
    throwIfAborted(signal, '替换已取消');
    const recycleFn = ctx.recycle ?? systemRecycle;
    // 即将回收原件：此后进入不可逆提交，必须完成发布、校验、记账与日志收尾，不再响应取消。
    commitStarted = true;
    try {
      await recycleFn(sourcePath, { expectedHash: originalHash });
    } catch (err) {
      // 结果不确定时保留事务证据待恢复，绝不继续发布。
      if ((await hashIfFile(sourcePath)) === originalHash) {
        await cleanupTx(txDir);
        txDir = undefined;
      }
      throw err;
    }
    journal.state = 'recycled';
    journal.recordingPending = true;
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
    const createdAt = new Date().toISOString();
    const base = {
      path: sourcePath,
      size: candidateBuffer.length,
      sha256: candidateHash,
      validationWarnings: [...validationWarnings],
      createdAt,
    };
    const recovery: DeliveryRecovery = {
      txId,
      backupPath,
      journalPath: path.join(createdTxDir, 'journal.json'),
      txDir: createdTxDir,
      candidatePath,
    };
    await verifyPublication(base, recovery);
    journal.state = 'published';
    journal.updatedAt = new Date().toISOString();
    try {
      await writeJournal(createdTxDir, journal);
    } catch (err) {
      return unrecorded(base, recovery, '发布事务日志写入', err);
    }
    // 崩溃注入：onReplaceStage('published') 抛出仍须向上传播并交由恢复流程处理。
    await ctx.onReplaceStage?.('published', journal);

    const delivery = await recordDelivery(t, base, recovery);
    if (delivery.status !== 'recorded') return delivery;
    t.source = { ...t.source, sha256: candidateHash, size: candidateBuffer.length };
    t.draftHash = candidateHash;
    journal.recordingPending = false;
    journal.updatedAt = new Date().toISOString();
    try {
      await writeJournal(createdTxDir, journal);
    } catch {
      return {
        ...delivery,
        cleanupPending: true,
        recovery,
        warnings: [`替换已记账，事务日志收尾失败，请人工核查：${createdTxDir}`],
      };
    }
    const cleaned = await cleanupTx(createdTxDir);
    if (!cleaned) {
      return {
        ...delivery,
        cleanupPending: true,
        recovery,
        warnings: [`原件已替换并记账，事务目录清理失败，请核查：${createdTxDir}`],
      };
    }
    txDir = undefined;
    return delivery;
  } catch (err) {
    if (isAbortError(err) && !commitStarted && txDir) {
      // 取消只清理尚未进入回收提交的事务；清理失败则保留现场供恢复流程识别。
      if (await cleanupTx(txDir)) txDir = undefined;
    }
    throw err;
  } finally {
    await releaseLock(lock);
    if (txDir && !journalWritten) {
      // 尚未写出事务日志（无恢复依据）的临时目录不保留。
      await cleanupTx(txDir);
    }
  }
}

async function sourceParentProblem(sourcePath: string): Promise<string | null> {
  const sourceDir = path.dirname(sourcePath);
  try {
    if (!samePath(await realpath(sourceDir), sourceDir)) return '源父目录经链接重定向';
  } catch {
    return '无法确认源父目录真实路径';
  }
  return null;
}

async function restoreBackupExclusive(
  backupPath: string,
  sourcePath: string,
  expectedHash: string,
): Promise<boolean> {
  // 恢复绑定已核验字节：先确认事务内备份是常规文件，再一次性读入并核哈希，
  // 只写这份缓冲区；校验后备份路径再被改写也不能改变写出的内容。
  // 大备份读取会拉长复核至写入的窗口，写出前再次核实源父目录真实路径（不多发授权）。
  try {
    if (!(await statRegular(backupPath))) return false;
    const backup = await readFile(backupPath);
    if (sha256Bytes(backup) !== expectedHash) return false;
    if (await sourceParentProblem(sourcePath)) return false;
    await writeFile(sourcePath, backup, { flag: 'wx' });
    return (await hashIfFile(sourcePath)) === expectedHash;
  } catch {
    return false;
  }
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
      const problem = await sourceParentProblem(journal.sourcePath);
      if (problem) return { detail: problem, isConflict: problem === '源父目录经链接重定向' };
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
      const srcExists = Boolean(await statRegular(journal.sourcePath));
      const srcHash = srcExists ? await hashIfFile(journal.sourcePath) : null;
      const conflict = (detail: string): void => {
        reports.push(
          `事务 ${journal.txId} 存在冲突已保留证据（${detail}）；备份：${journal.backupPath}`,
        );
      };
      const finalize = async (msg: string): Promise<void> => {
        if (await cleanupTx(txDir)) reports.push(msg);
        else reports.push(`事务 ${journal.txId} 文件已核验，事务目录清理失败：${txDir}`);
      };
      const restore = async (): Promise<boolean> => {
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
          conflict('独占还原原件失败（备份缺失/被篡改、源父目录重定向、目标被占用或写入失败）');
          return false;
        }
        await finalize(`事务 ${journal.txId} 已从可信备份还原原件：${journal.sourcePath}`);
        return true;
      };

      if (journal.recordingPending && srcHash === journal.candidateHash) {
        reports.push(
          `事务 ${journal.txId} 文件已发布，台账提交未确认，请人工核查；保留备份：${journal.backupPath}`,
        );
      } else if (journal.state === 'prepared') {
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
          await restore();
        }
      }
    } finally {
      await releaseLock(lock);
    }
  }
  return reports;
}
