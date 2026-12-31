/**
 * 任务关闭与安全清理（设计稿 §5.3）。
 * 三道闸门：① 台账证明目录由本插件创建；② 最新草稿已有工作目录外哈希一致的交付，或显式 discard；
 * ③ 目录内无未登记文件、无符号链接/目录联接。任一不满足即保留并给出原因。
 */
import { randomBytes } from 'node:crypto';
import {
  closeSync,
  fstatSync,
  lstatSync,
  openSync,
  readSync,
  readdirSync,
  realpathSync,
  type BigIntStats,
} from 'node:fs';
import { lstat, mkdir, readdir, realpath, rename, rm, rmdir } from 'node:fs/promises';
import path from 'node:path';
import { throwIfAborted } from './errors.js';
import { readLedgerSnapshot, LEDGER_NAME, type Ledger } from './ledger.js';
import { sha256Bytes, sha256File } from './hash.js';
import { hasInMemoryWriteLock } from './mutation.js';
import { assertRealPath, assertTaskPaths, isWithinRoot } from './paths.js';
import type { CloseOptions, CloseResult, Context, Task } from './tasks.js';

const READ_TEMP_RE = /^dsh-officecli-read-[0-9a-f]{8}(?:-\d+)?$/;

function samePath(a: string, b: string): boolean {
  const x = path.resolve(a);
  const y = path.resolve(b);
  return process.platform === 'win32' ? x.toLowerCase() === y.toLowerCase() : x === y;
}

async function lstatOrNull(p: string): Promise<BigIntStats | null> {
  try {
    return await lstat(p, { bigint: true });
  } catch {
    return null;
  }
}

type EntryKind = 'file' | 'directory' | 'symlink' | 'other';

interface EntrySnapshot {
  path: string;
  dev: bigint;
  ino: bigint;
  size: bigint;
  nlink: bigint;
  mtimeNs: bigint;
  ctimeNs: bigint;
  kind: EntryKind;
  entries?: string[];
  contentHash?: string;
}

type SnapshotMap = Map<string, EntrySnapshot>;

const MAX_VERIFY_BYTES = 16 * 1024 * 1024;

function overLimitReason(label: string, p: string): string {
  return `${label}超过 16 MiB 清理核验上限：${p}`;
}

function entryKind(info: BigIntStats): EntryKind {
  if (info.isFile()) return 'file';
  if (info.isDirectory()) return 'directory';
  if (info.isSymbolicLink()) return 'symlink';
  return 'other';
}

type FileHashResult = { ok: true; hash: string } | { ok: false; reason: string };

/**
 * 同步完整读取单个文件并核对真实路径、文件身份与大小上限。
 * 超过 16 MiB 时在读取前明确拒绝，避免清理收尾段把大文件整个读入内存。
 */
function hashFileSync(p: string, label: string): FileHashResult {
  let real: string;
  try {
    real = realpathSync.native(p);
  } catch {
    return { ok: false, reason: `${label}无法确认真实路径：${p}` };
  }
  if (!samePath(real, p)) return { ok: false, reason: `${label}真实路径已重定向：${p}` };
  let info: BigIntStats;
  try {
    info = lstatSync(p, { bigint: true });
  } catch {
    return { ok: false, reason: `${label}无法检查：${p}` };
  }
  if (info.isSymbolicLink() || !info.isFile()) {
    return { ok: false, reason: `${label}不是常规文件：${p}` };
  }
  if (info.size > BigInt(MAX_VERIFY_BYTES)) {
    return { ok: false, reason: overLimitReason(label, p) };
  }
  let fd: number;
  try {
    fd = openSync(p, 'r');
  } catch {
    return { ok: false, reason: `${label}无法完整读取：${p}` };
  }
  let result: FileHashResult;
  try {
    const opened = fstatSync(fd, { bigint: true });
    if (
      !opened.isFile() ||
      opened.dev !== info.dev ||
      opened.ino !== info.ino ||
      opened.size !== info.size
    ) {
      result = { ok: false, reason: `${label}读取前身份或大小已变化：${p}` };
    } else {
      const buffer = Buffer.allocUnsafe(Number(info.size));
      let offset = 0;
      let complete = true;
      while (offset < buffer.length) {
        const read = readSync(fd, buffer, offset, buffer.length - offset, offset);
        if (read <= 0) {
          complete = false;
          break;
        }
        offset += read;
      }
      if (!complete) {
        result = { ok: false, reason: `${label}无法完整读取：${p}` };
      } else {
        const after = fstatSync(fd, { bigint: true });
        if (
          !after.isFile() ||
          after.dev !== info.dev ||
          after.ino !== info.ino ||
          after.size !== info.size
        ) {
          result = { ok: false, reason: `${label}读取期间已变化：${p}` };
        } else {
          result = { ok: true, hash: sha256Bytes(buffer) };
        }
      }
    }
  } catch {
    result = { ok: false, reason: `${label}无法完整读取：${p}` };
  }
  try {
    closeSync(fd);
  } catch {
    // 真实 close 可能已消耗 fd，重试会误关被复用的句柄；只转为可上报的失败结果。
    return { ok: false, reason: `${label}关闭失败：${p}` };
  }
  return result;
}

function rememberSnapshot(map: SnapshotMap | undefined, p: string, info: BigIntStats): void {
  if (!map || map.has(p)) return;
  const kind = entryKind(info);
  map.set(p, {
    path: p,
    dev: info.dev,
    ino: info.ino,
    size: info.size,
    nlink: info.nlink,
    mtimeNs: info.mtimeNs,
    ctimeNs: info.ctimeNs,
    kind,
  });
}

function rememberEntries(
  map: SnapshotMap | undefined,
  p: string,
  entries: readonly string[],
): void {
  const snapshot = map?.get(p);
  if (snapshot) snapshot.entries = [...entries].sort();
}

function sameEntrySnapshot(snapshot: EntrySnapshot, info: BigIntStats): boolean {
  return (
    info.dev === snapshot.dev &&
    info.ino === snapshot.ino &&
    info.size === snapshot.size &&
    info.nlink === snapshot.nlink &&
    info.mtimeNs === snapshot.mtimeNs &&
    info.ctimeNs === snapshot.ctimeNs &&
    entryKind(info) === snapshot.kind
  );
}

function snapshotProblem(snapshots: SnapshotMap): string | null {
  try {
    for (const snapshot of snapshots.values()) {
      const current = lstatSync(snapshot.path, { bigint: true });
      if (!sameEntrySnapshot(snapshot, current)) {
        return `隔离后最终清单元数据已变化：${snapshot.path}`;
      }
      if (snapshot.contentHash !== undefined) {
        const currentContent = hashFileSync(snapshot.path, '隔离清单文件');
        if (!currentContent.ok) return currentContent.reason;
        if (currentContent.hash !== snapshot.contentHash) {
          return `隔离后最终清单内容已变化：${snapshot.path}`;
        }
      }
      if (snapshot.entries) {
        const currentEntries = readdirSync(snapshot.path).sort();
        if (
          currentEntries.length !== snapshot.entries.length ||
          currentEntries.some((name, index) => name !== snapshot.entries?.[index])
        ) {
          return `隔离后最终清单元数据已变化：${snapshot.path}`;
        }
      }
    }
  } catch {
    return '隔离后最终清单无法复查';
  }
  return null;
}

export interface DirIdentity {
  dev: string;
  ino: string;
}

function toDirIdentity(info: BigIntStats): DirIdentity | null {
  if (info.isSymbolicLink() || !info.isDirectory()) return null;
  if (info.dev === 0n || info.ino === 0n) return null;
  return { dev: info.dev.toString(), ino: info.ino.toString() };
}

/** 仅当路径未被重定向且是常规目录时返回身份；dev/ino 为零不作证明。 */
export async function dirIdentity(p: string): Promise<DirIdentity | null> {
  try {
    const real = await realpath(p);
    if (!samePath(real, p)) return null;
    const info = await lstat(p, { bigint: true });
    return toDirIdentity(info);
  } catch {
    return null;
  }
}

/** 同步版目录身份，用于最终哈希完成后的同步复核。 */
function syncDirIdentity(p: string): DirIdentity | null {
  try {
    if (!samePath(realpathSync.native(p), p)) return null;
    return toDirIdentity(lstatSync(p, { bigint: true }));
  } catch {
    return null;
  }
}

export function sameIdentity(a: DirIdentity | null, b: DirIdentity | null): boolean {
  return a !== null && b !== null && a.dev === b.dev && a.ino === b.ino;
}

interface GateResult {
  ok: boolean;
  reason: string;
}

interface Gate2Result extends GateResult {
  draftHash?: string;
  deliveryPath?: string;
  discarded?: boolean;
}

async function verifyGate3(
  rootDir: string,
  t: Task,
  ledger: Ledger,
  recordedWorkspace = rootDir,
  snapshots?: SnapshotMap,
): Promise<GateResult> {
  const registeredCheckpoints = new Set<string>();
  const checkpointsDir = path.join(recordedWorkspace, 'checkpoints');
  for (const cp of ledger.checkpoints) {
    if (path.dirname(path.resolve(cp.path)) !== path.resolve(checkpointsDir)) {
      return { ok: false, reason: `台账检查点路径越界：${cp.path}` };
    }
    registeredCheckpoints.add(path.basename(cp.path));
  }
  const sourceName = path.basename(t.source.name);
  const expectedDraft = path.resolve(rootDir, 'draft', sourceName);

  const safeDir = async (dir: string, label: string): Promise<GateResult | null> => {
    try {
      await assertRealPath(dir, label);
      return null;
    } catch (err) {
      return {
        ok: false,
        reason: err instanceof Error ? err.message : `${label} 真实路径复核失败`,
      };
    }
  };

  const walk = async (dir: string, relDir: string): Promise<GateResult> => {
    const unchecked = await safeDir(dir, relDir ? `工作目录/${relDir}` : '工作目录');
    if (unchecked) return unchecked;
    const dirInfo = await lstatOrNull(dir);
    if (!dirInfo || dirInfo.isSymbolicLink() || !dirInfo.isDirectory())
      return { ok: false, reason: `无法检查目录：${relDir || '工作目录'}` };
    rememberSnapshot(snapshots, dir, dirInfo);
    let names: string[];
    try {
      names = await readdir(dir);
    } catch (err) {
      return {
        ok: false,
        reason: `无法读取工作目录内容：${err instanceof Error ? err.message : String(err)}`,
      };
    }
    rememberEntries(snapshots, dir, names);
    for (const name of names.sort()) {
      const abs = path.join(dir, name);
      const rel = relDir ? `${relDir}/${name}` : name;
      const info = await lstatOrNull(abs);
      if (!info) return { ok: false, reason: `无法检查目录项：${rel}` };
      rememberSnapshot(snapshots, abs, info);
      if (info.isSymbolicLink())
        return { ok: false, reason: `工作目录含符号链接/目录联接，拒绝递归删除：${rel}` };
      if (relDir === '') {
        if (name === LEDGER_NAME) {
          if (!info.isFile()) return { ok: false, reason: '台账不是常规文件' };
          continue;
        }
        if (name === 'draft') {
          if (!info.isDirectory()) return { ok: false, reason: 'draft 不是目录' };
          const unsafe = await safeDir(abs, '工作目录/draft');
          if (unsafe) return unsafe;
          rememberSnapshot(snapshots, abs, info);
          // draft 仅允许唯一工作副本
          let draftNames: string[];
          try {
            draftNames = await readdir(abs);
          } catch {
            return { ok: false, reason: '无法读取 draft 目录' };
          }
          rememberEntries(snapshots, abs, draftNames);
          for (const dn of draftNames) {
            const dp = path.join(abs, dn);
            const di = await lstatOrNull(dp);
            if (!di || di.isSymbolicLink() || !di.isFile()) {
              return { ok: false, reason: `draft 中存在链接或非法项：${dn}` };
            }
            rememberSnapshot(snapshots, dp, di);
            if (path.resolve(dp) !== expectedDraft) {
              return { ok: false, reason: `draft 中存在未登记文件：${dn}` };
            }
          }
          if (draftNames.length !== 1)
            return { ok: false, reason: 'draft 中工作副本缺失或数量异常' };
          continue;
        }
        if (name === 'checkpoints') {
          if (!info.isDirectory()) return { ok: false, reason: 'checkpoints 不是目录' };
          const unsafe = await safeDir(abs, '工作目录/checkpoints');
          if (unsafe) return unsafe;
          rememberSnapshot(snapshots, abs, info);
          let cpNames: string[];
          try {
            cpNames = await readdir(abs);
          } catch {
            return { ok: false, reason: '无法读取 checkpoints 目录' };
          }
          rememberEntries(snapshots, abs, cpNames);
          for (const cn of cpNames) {
            const cpPath = path.join(abs, cn);
            const ci = await lstatOrNull(cpPath);
            if (!ci || ci.isSymbolicLink() || !ci.isFile())
              return { ok: false, reason: `检查点目录存在链接或非法项：${cn}` };
            rememberSnapshot(snapshots, cpPath, ci);
            if (!registeredCheckpoints.has(cn))
              return { ok: false, reason: `checkpoints 中存在未登记文件：${cn}` };
          }
          continue;
        }
        if (name === '.internal') {
          if (!info.isDirectory()) return { ok: false, reason: '.internal 不是目录' };
          const inner = await walkInternal(abs, '.internal');
          if (!inner.ok) return inner;
          continue;
        }
        return { ok: false, reason: `工作目录存在未登记文件：${rel}` };
      }
      return { ok: false, reason: `存在未登记路径：${rel}` };
    }
    return { ok: true, reason: '' };
  };

  const walkInternal = async (dir: string, relDir: string): Promise<GateResult> => {
    const unchecked = await safeDir(dir, relDir);
    if (unchecked) return unchecked;
    const dirInfo = await lstatOrNull(dir);
    if (!dirInfo || dirInfo.isSymbolicLink() || !dirInfo.isDirectory())
      return { ok: false, reason: `无法检查 ${relDir}` };
    rememberSnapshot(snapshots, dir, dirInfo);
    let names: string[];
    try {
      names = await readdir(dir);
    } catch {
      return { ok: false, reason: `无法读取 ${relDir}` };
    }
    rememberEntries(snapshots, dir, names);
    for (const name of names.sort()) {
      const abs = path.join(dir, name);
      const rel = `${relDir}/${name}`;
      const info = await lstatOrNull(abs);
      if (!info) return { ok: false, reason: `无法检查 ${rel}` };
      rememberSnapshot(snapshots, abs, info);
      if (info.isSymbolicLink()) return { ok: false, reason: `内部暂存区含链接：${rel}` };
      if (name === 'write-lock.json')
        return { ok: false, reason: '存在回滚失败写锁标记，保留工作目录待人工恢复' };
      if (name === 'preview-cache' || name === 'media') {
        if (!info.isDirectory()) return { ok: false, reason: `${name} 不是目录` };
        const sub = await walkManaged(abs, rel);
        if (!sub.ok) return sub;
        continue;
      }
      if (/^last-good\.[^.]+$/.test(name) && info.isFile()) continue;
      if (/^media-[0-9a-f]+.*$/.test(name) && info.isFile()) continue;
      return { ok: false, reason: `内部暂存区存在未登记文件：${rel}` };
    }
    return { ok: true, reason: '' };
  };

  const walkManaged = async (dir: string, relDir: string): Promise<GateResult> => {
    const unchecked = await safeDir(dir, relDir);
    if (unchecked) return unchecked;
    const dirInfo = await lstatOrNull(dir);
    if (!dirInfo || dirInfo.isSymbolicLink() || !dirInfo.isDirectory())
      return { ok: false, reason: `无法检查 ${relDir}` };
    rememberSnapshot(snapshots, dir, dirInfo);
    const names = await readdir(dir).catch(() => null);
    if (names === null) return { ok: false, reason: `无法读取 ${relDir}` };
    rememberEntries(snapshots, dir, names);
    for (const name of names) {
      const abs = path.join(dir, name);
      const info = await lstatOrNull(abs);
      if (!info || info.isSymbolicLink())
        return { ok: false, reason: `${relDir} 含链接或无法检查项：${name}` };
      rememberSnapshot(snapshots, abs, info);
      if (info.isDirectory()) {
        const sub = await walkManaged(abs, `${relDir}/${name}`);
        if (!sub.ok) return sub;
      } else if (!info.isFile()) {
        return { ok: false, reason: `${relDir}/${name} 不是常规文件` };
      }
    }
    return { ok: true, reason: '' };
  };

  return walk(rootDir, '');
}

async function gate1(
  workspace: string,
  t: Task,
  recordedWorkspace = workspace,
  snapshots?: SnapshotMap,
): Promise<{ ok: boolean; reason: string; ledger?: Ledger }> {
  const wsInfo = await lstatOrNull(workspace);
  if (!wsInfo) return { ok: false, reason: '工作目录已不存在' };
  if (wsInfo.isSymbolicLink() || !wsInfo.isDirectory())
    return { ok: false, reason: '工作目录被替换为链接或非常规目录' };
  if (!path.basename(workspace).startsWith('dsh-'))
    return { ok: false, reason: '目录名不符合本插件工作目录前缀' };
  const ledgerPath = path.join(workspace, LEDGER_NAME);
  const ledgerInfo = await lstatOrNull(ledgerPath);
  if (!ledgerInfo || ledgerInfo.isSymbolicLink() || !ledgerInfo.isFile())
    return { ok: false, reason: '缺少任务台账或其不是常规文件' };
  if (ledgerInfo.size > BigInt(MAX_VERIFY_BYTES)) {
    return { ok: false, reason: overLimitReason('任务台账', ledgerPath) };
  }
  rememberSnapshot(snapshots, ledgerPath, ledgerInfo);
  let ledger: Ledger;
  let ledgerHash: string;
  try {
    const read = await readLedgerSnapshot(workspace, MAX_VERIFY_BYTES);
    ledger = read.ledger;
    ledgerHash = read.sha256;
  } catch (err) {
    return { ok: false, reason: err instanceof Error ? err.message : '台账无效' };
  }
  if (!ledgerMatchesTask(ledger, t, recordedWorkspace)) {
    return { ok: false, reason: '台账身份与当前任务/目录不一致（可能被污染）' };
  }
  const snapshot = snapshots?.get(ledgerPath);
  if (snapshot) snapshot.contentHash = ledgerHash;
  return { ok: true, reason: '', ledger };
}

function ledgerMatchesTask(ledger: Ledger, t: Task, workspace: string): boolean {
  return (
    ledger.taskId === t.taskId &&
    ledger.sessionId === t.sessionId &&
    ledger.mode === 'edit' &&
    samePath(ledger.workspaceDir, workspace) &&
    samePath(ledger.workFile, t.workFile)
  );
}

function deliveryRegistered(ledger: Ledger, deliveryPath: string, draftHash: string): boolean {
  return ledger.deliveries.some(
    (delivery) =>
      samePath(delivery.path, deliveryPath) &&
      delivery.sha256.toLowerCase() === draftHash.toLowerCase(),
  );
}

async function findDeliveryEvidence(
  ctx: Context,
  workspace: string,
  draftHash: string,
  ledger: Ledger,
  expectedPath?: string,
  onSnapshot?: (p: string, info: BigIntStats) => void,
): Promise<{ path: string | null; reason?: string }> {
  const realWorkspace = await realpath(workspace).catch(() => path.resolve(workspace));
  let firstReason: string | undefined;
  for (const delivery of ledger.deliveries) {
    if (delivery.sha256.toLowerCase() !== draftHash.toLowerCase()) continue;
    const absDelivery = path.resolve(delivery.path);
    if (expectedPath && !samePath(absDelivery, expectedPath)) continue;
    if (isWithinRoot(absDelivery, workspace)) continue;
    try {
      await ctx.authorize(absDelivery, 'read');
    } catch {
      continue;
    }
    const info = await lstatOrNull(absDelivery);
    if (!info || info.isSymbolicLink() || !info.isFile()) continue;
    const realDelivery = await realpath(absDelivery).catch(() => null);
    if (!realDelivery || !samePath(realDelivery, absDelivery)) continue;
    if (isWithinRoot(realDelivery, workspace) || isWithinRoot(realDelivery, realWorkspace)) {
      continue;
    }
    if (info.size > BigInt(MAX_VERIFY_BYTES)) {
      firstReason ??= overLimitReason('交付文件', absDelivery);
      continue;
    }
    onSnapshot?.(absDelivery, info);
    const actual = await sha256File(absDelivery).catch(() => null);
    if (actual && actual.toLowerCase() === draftHash.toLowerCase()) return { path: absDelivery };
  }
  return { path: null, reason: firstReason };
}

async function gate2(
  ctx: Context,
  workspace: string,
  t: Task,
  ledger: Ledger,
  options: CloseOptions & { failedOpen?: boolean },
): Promise<Gate2Result> {
  const draftInfo = await lstatOrNull(t.workFile);
  if (!draftInfo || draftInfo.isSymbolicLink() || !draftInfo.isFile()) {
    return { ok: false, reason: `当前草稿不是常规文件：${t.workFile}` };
  }
  if (draftInfo.size > BigInt(MAX_VERIFY_BYTES)) {
    return { ok: false, reason: overLimitReason('当前草稿', t.workFile) };
  }
  let draftHash: string;
  try {
    draftHash = await sha256File(t.workFile);
  } catch {
    return { ok: false, reason: '无法读取当前草稿，无法证明可安全删除' };
  }
  if (options.failedOpen) {
    if (draftHash !== t.source.sha256 || ledger.checkpoints.length || ledger.deliveries.length) {
      return { ok: false, reason: '打开失败但工作副本或台账已变化，保留不清理' };
    }
    return { ok: true, reason: '打开失败且新副本未变化', draftHash, discarded: true };
  }
  if (options.discard === true) {
    return { ok: true, reason: '调用方显式 discard=true', draftHash, discarded: true };
  }
  const delivery = await findDeliveryEvidence(ctx, workspace, draftHash, ledger);
  if (!delivery.path) {
    return {
      ok: false,
      reason:
        delivery.reason ??
        '最新草稿没有工作目录外的有效交付，或交付文件已丢失/被改动；拒绝删除唯一新稿',
    };
  }
  return {
    ok: true,
    reason: '最新草稿已有落盘且哈希一致的交付',
    draftHash,
    deliveryPath: delivery.path,
  };
}

/** 仅当目标原路径不存在且平台保证目录改名不覆盖时，把隔离对象还原回原路径。 */
async function restoreIsolated(isolated: string, workspace: string): Promise<boolean> {
  if (process.platform !== 'win32') return false;
  if (await lstatOrNull(workspace)) return false;
  try {
    await rename(isolated, workspace);
    return true;
  } catch {
    return false;
  }
}

export async function closeTask(
  ctx: Context,
  t: Task,
  options: CloseOptions & { failedOpen?: boolean } = {},
): Promise<CloseResult> {
  let committed = false;
  const result = await cleanupTask(ctx, t, options, () => {
    throwIfAborted(options.signal);
    committed = true;
  });
  // 授权拒绝、检查失败、主动保留等提前返回也不能让已取消的请求注销任务。
  if (!committed) throwIfAborted(options.signal);
  return result;
}

async function cleanupTask(
  ctx: Context,
  t: Task,
  options: CloseOptions & { failedOpen?: boolean },
  beginCleanup: () => void,
): Promise<CloseResult> {
  try {
    await t.cli.disposeTask();
  } catch {
    // 释放失败不阻止关闭流程，但下面清理仍按安全闸门执行。
  }

  // 进程内回滚失败写锁优先于 discard/清理模式，保留工作区及 last-good 待人工恢复；磁盘标记在已授权的 gate3 中处理。
  if (t.mode === 'edit' && hasInMemoryWriteLock(t)) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: '存在进程内回滚失败写锁，保留工作区及 last-good 待人工恢复',
      workspaceDir: t.workspaceDir,
    };
  }

  if (t.mode === 'read') {
    const tempDir = path.dirname(t.workFile);
    if (!READ_TEMP_RE.test(path.basename(tempDir))) {
      return {
        taskId: t.taskId,
        retained: true,
        reason: `只读临时目录名不符合预期，拒绝清理：${tempDir}`,
        workspaceDir: null,
      };
    }
    beginCleanup();
    try {
      await rm(tempDir, { recursive: true, force: true });
      return {
        taskId: t.taskId,
        retained: false,
        reason: '只读临时副本已清理',
        workspaceDir: null,
      };
    } catch (err) {
      return {
        taskId: t.taskId,
        retained: true,
        reason: `只读临时副本清理失败：${err instanceof Error ? err.message : String(err)}`,
        workspaceDir: null,
      };
    }
  }

  const workspace = t.workspaceDir;
  if (!workspace)
    return { taskId: t.taskId, retained: true, reason: '编辑任务缺少工作目录', workspaceDir: null };

  const originalIdentity = t.workspaceIdentity;
  const unlocated = (detail: string, lastKnown: string): CloseResult => {
    t.lastKnownLocation = lastKnown;
    return {
      taskId: t.taskId,
      retained: true,
      reason: `${detail}；无法定位原件，请人工核查（最后已知路径：${lastKnown}）`,
      workspaceDir: null,
    };
  };

  try {
    await ctx.authorize(workspace, 'write');
  } catch (err) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: `工作目录写授权拒绝，保留不清理：${err instanceof Error ? err.message : String(err)}`,
      workspaceDir: workspace,
    };
  }
  if (!originalIdentity || !sameIdentity(await dirIdentity(workspace), originalIdentity)) {
    return unlocated(
      '清理前复核发现工作目录身份与创建时不一致（可能被移走、替换为同内容副本或经链接/目录联接重定向，真实路径无法确认），保留不清理',
      workspace,
    );
  }

  try {
    await assertTaskPaths(workspace, t.workFile);
  } catch (err) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: `工作目录真实路径或草稿复核失败，保留不清理：${err instanceof Error ? err.message : String(err)}`,
      workspaceDir: workspace,
    };
  }

  let settings = { cleanupMode: 'auto' as 'off' | 'auto' | 'on' };
  try {
    settings = (await ctx.runtime.status()).settings;
  } catch {
    // 运行时状态不可读时按最保守的 auto 处理（仍需所有闸门通过）。
  }
  const mode = settings.cleanupMode;

  const g1 = await gate1(workspace, t);
  if (!g1.ok || !g1.ledger)
    return { taskId: t.taskId, retained: true, reason: g1.reason, workspaceDir: workspace };
  const originalLedger = g1.ledger;

  if (mode === 'off')
    return {
      taskId: t.taskId,
      retained: true,
      reason: 'cleanupMode=off：始终保留工作目录',
      workspaceDir: workspace,
    };
  if (mode === 'auto' && options.keepWorkspace === true) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: '调用方请求 keepWorkspace（auto 模式）',
      workspaceDir: workspace,
    };
  }
  throwIfAborted(options.signal);
  const g2 = await gate2(ctx, workspace, t, originalLedger, options);
  if (!sameIdentity(await dirIdentity(workspace), originalIdentity)) {
    return unlocated('首次交付复核返回后发现工作目录已被移走或替换为同内容副本', workspace);
  }
  if (!g2.ok || !g2.draftHash)
    return { taskId: t.taskId, retained: true, reason: g2.reason, workspaceDir: workspace };
  const verifiedDraftHash = g2.draftHash;

  const g3 = await verifyGate3(workspace, t, originalLedger);
  if (!g3.ok)
    return { taskId: t.taskId, retained: true, reason: g3.reason, workspaceDir: workspace };

  // 第三道闸门后先比对草稿：已变则原地保留，不进入隔离。
  const draftAfterInfo = await lstatOrNull(t.workFile);
  if (!draftAfterInfo || draftAfterInfo.isSymbolicLink() || !draftAfterInfo.isFile()) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: `第三道闸门后草稿无法检查：${t.workFile}`,
      workspaceDir: workspace,
    };
  }
  if (draftAfterInfo.size > BigInt(MAX_VERIFY_BYTES)) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: overLimitReason('当前草稿', t.workFile),
      workspaceDir: workspace,
    };
  }
  const draftAfterGate3 = await sha256File(t.workFile).catch(() => null);
  if (!draftAfterGate3 || draftAfterGate3.toLowerCase() !== verifiedDraftHash.toLowerCase()) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: '第三道闸门后草稿已变化，原地保留不清理',
      workspaceDir: workspace,
    };
  }

  try {
    await assertTaskPaths(workspace, t.workFile);
  } catch (err) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: `清理前工作目录真实路径或草稿复核失败，保留不清理：${err instanceof Error ? err.message : String(err)}`,
      workspaceDir: workspace,
    };
  }

  // 同卷隔离：先独占创建并核对隔离容器身份，再把待删工作目录原子移入其中。
  const parentDir = path.dirname(workspace);
  const baseName = path.basename(workspace);
  const containerDir = path.join(
    parentDir,
    `${baseName}.cleanup-${randomBytes(4).toString('hex')}`,
  );
  let containerDenied = false;
  try {
    await ctx.authorize(containerDir, 'write');
  } catch {
    containerDenied = true;
  }
  // 对已经授权的原工作目录，无论容器授权通过还是拒绝，先核原件身份；
  // 拒权时不探查未获授权的候选容器路径。
  if (!sameIdentity(await dirIdentity(workspace), originalIdentity)) {
    return unlocated(
      containerDenied
        ? '隔离路径写授权拒绝且原工作目录已被移走或替换'
        : '隔离前复核发现工作目录已被移走或替换',
      workspace,
    );
  }
  if (containerDenied) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: '隔离路径写授权拒绝，保留不清理',
      workspaceDir: workspace,
    };
  }
  try {
    await assertRealPath(parentDir, '工作目录父目录');
  } catch (err) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: `工作目录父目录真实路径复核失败，保留不清理：${err instanceof Error ? err.message : String(err)}`,
      workspaceDir: workspace,
    };
  }
  // 开始隔离后必须完成清理或还原，不能因请求取消中断。
  beginCleanup();
  try {
    await mkdir(containerDir);
  } catch (err) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: `创建隔离目录失败，保留原目录不清理：${err instanceof Error ? err.message : String(err)}`,
      workspaceDir: workspace,
    };
  }
  const containerIdentity = await dirIdentity(containerDir);
  if (!containerIdentity) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: `无法证明隔离容器身份，保留原目录不清理（隔离容器：${containerDir}）`,
      workspaceDir: workspace,
    };
  }
  const isolatedWs = path.join(containerDir, baseName);
  try {
    await rename(workspace, isolatedWs);
  } catch (err) {
    if (sameIdentity(await dirIdentity(containerDir), containerIdentity)) {
      await rmdir(containerDir).catch(() => undefined);
    }
    if (!sameIdentity(await dirIdentity(workspace), originalIdentity)) {
      return unlocated(
        `隔离工作目录失败且原目录已被移走或替换：${err instanceof Error ? err.message : String(err)}`,
        workspace,
      );
    }
    return {
      taskId: t.taskId,
      retained: true,
      reason: `隔离工作目录失败，已保留原目录：${err instanceof Error ? err.message : String(err)}`,
      workspaceDir: workspace,
    };
  }

  const isolatedDraft = path.join(isolatedWs, 'draft', path.basename(t.source.name));
  const isolatedSnapshots: SnapshotMap = new Map();
  // 隔离后先复核交付凭据与容器/工作目录身份，再核对台账、最终清单与草稿。
  const verifyIsolated = async (): Promise<string | null> => {
    if (!g2.discarded) {
      // 重新授权回调可能产生副作用，必须先于读取隔离草稿/枚举容器执行。
      const evidence = await findDeliveryEvidence(
        ctx,
        isolatedWs,
        verifiedDraftHash,
        originalLedger,
        g2.deliveryPath,
        (p, info) => rememberSnapshot(isolatedSnapshots, p, info),
      );
      if (!evidence.path) {
        return evidence.reason ?? '隔离后重新授权交付证据失败，不能作为删除依据';
      }
    }
    if (!sameIdentity(await dirIdentity(containerDir), containerIdentity))
      return '隔离容器已被移走或替换';
    if (!sameIdentity(await dirIdentity(isolatedWs), originalIdentity))
      return '隔离工作目录已被移走或替换';
    const isolatedGate1 = await gate1(isolatedWs, t, workspace, isolatedSnapshots);
    if (!isolatedGate1.ok || !isolatedGate1.ledger) return isolatedGate1.reason;
    const isolatedLedger = isolatedGate1.ledger;
    if (
      !g2.discarded &&
      (!g2.deliveryPath || !deliveryRegistered(isolatedLedger, g2.deliveryPath, verifiedDraftHash))
    ) {
      return '隔离后台账不再登记已验证的交付凭据';
    }
    const containerInfo = await lstatOrNull(containerDir);
    if (!containerInfo || containerInfo.isSymbolicLink() || !containerInfo.isDirectory())
      return '隔离容器已无法检查';
    rememberSnapshot(isolatedSnapshots, containerDir, containerInfo);
    const containerNames = await readdir(containerDir).catch(() => null);
    if (!containerNames || containerNames.length !== 1 || containerNames[0] !== baseName)
      return '隔离容器内出现非本任务内容，拒绝递归清理';
    rememberEntries(isolatedSnapshots, containerDir, containerNames);
    const finalGate3 = await verifyGate3(
      isolatedWs,
      t,
      isolatedLedger,
      workspace,
      isolatedSnapshots,
    );
    if (!finalGate3.ok) return finalGate3.reason;
    try {
      await assertTaskPaths(isolatedWs, isolatedDraft);
    } catch (err) {
      return err instanceof Error ? err.message : '隔离后草稿路径复核失败';
    }
    if (
      !sameIdentity(await dirIdentity(containerDir), containerIdentity) ||
      !sameIdentity(await dirIdentity(isolatedWs), originalIdentity)
    ) {
      return '最终复核发现隔离容器或工作目录身份已变化';
    }
    return null;
  };

  // 复核失败只处理身份仍与原始目录一致的对象；否则只报告最后已知位置。
  const failIsolated = async (why: string): Promise<CloseResult> => {
    if (!sameIdentity(await dirIdentity(containerDir), containerIdentity)) {
      return unlocated(
        `隔离后复核失败（${why}），隔离容器已无法确认归属`,
        `${isolatedWs}（隔离容器：${containerDir}）`,
      );
    }
    if (!sameIdentity(await dirIdentity(isolatedWs), originalIdentity)) {
      return unlocated(`隔离后复核失败（${why}），隔离工作目录已无法确认归属`, isolatedWs);
    }
    if (await restoreIsolated(isolatedWs, workspace)) {
      if (!sameIdentity(await dirIdentity(workspace), originalIdentity)) {
        return unlocated(`隔离后复核失败（${why}），且还原后原路径目录身份不一致`, workspace);
      }
      if (sameIdentity(await dirIdentity(containerDir), containerIdentity)) {
        await rmdir(containerDir).catch(() => undefined);
      }
      return {
        taskId: t.taskId,
        retained: true,
        reason: `隔离后复核失败，已还原原目录：${why}`,
        workspaceDir: workspace,
      };
    }
    if (!sameIdentity(await dirIdentity(isolatedWs), originalIdentity)) {
      return unlocated(`隔离后复核失败（${why}），隔离工作目录已无法定位`, isolatedWs);
    }
    return {
      taskId: t.taskId,
      retained: true,
      reason: `隔离后复核失败，已保留在隔离路径：${why}`,
      workspaceDir: isolatedWs,
    };
  };

  const isolationFailure = await verifyIsolated();
  if (isolationFailure) {
    return failIsolated(isolationFailure);
  }

  const draftSnapshot = await lstat(isolatedDraft, { bigint: true }).catch(() => null);
  if (
    !draftSnapshot ||
    draftSnapshot.isSymbolicLink() ||
    !draftSnapshot.isFile() ||
    draftSnapshot.nlink !== 1n
  ) {
    return failIsolated('隔离后草稿不是唯一常规文件（存在硬链接别名或链接风险）');
  }
  if (draftSnapshot.size > BigInt(MAX_VERIFY_BYTES)) {
    return failIsolated(overLimitReason('隔离草稿', isolatedDraft));
  }
  const hashAfter = await sha256File(isolatedDraft).catch(() => null);
  // 最终异步哈希之后、直接发起 rm 之前，同一同步片段复核真实路径、清单、元数据
  // 与草稿/交付/台账完整内容，不再插入 await；超限文件在读取前明确保留。
  // 这不是平台原子操作，不对同权限外部进程在最后系统调用之间的写入作保证。
  const finalProblem = (() => {
    if (!hashAfter || hashAfter.toLowerCase() !== verifiedDraftHash.toLowerCase())
      return '隔离后最终草稿复验失败';
    if (
      !sameIdentity(syncDirIdentity(containerDir), containerIdentity) ||
      !sameIdentity(syncDirIdentity(isolatedWs), originalIdentity)
    ) {
      return '最终复核发现隔离容器或工作目录身份已变化';
    }
    let current: BigIntStats;
    try {
      current = lstatSync(isolatedDraft, { bigint: true });
    } catch {
      return '隔离后最终草稿已无法读取';
    }
    if (
      current.isSymbolicLink() ||
      !current.isFile() ||
      current.nlink !== 1n ||
      current.dev !== draftSnapshot.dev ||
      current.ino !== draftSnapshot.ino ||
      current.size !== draftSnapshot.size ||
      current.mtimeNs !== draftSnapshot.mtimeNs ||
      current.ctimeNs !== draftSnapshot.ctimeNs
    ) {
      return '隔离后最终草稿元数据已变化';
    }
    const snapshotFailure = snapshotProblem(isolatedSnapshots);
    if (snapshotFailure) return snapshotFailure;
    const draftContent = hashFileSync(isolatedDraft, '隔离草稿');
    if (!draftContent.ok) return draftContent.reason;
    if (draftContent.hash.toLowerCase() !== verifiedDraftHash.toLowerCase()) {
      return `隔离后草稿完整内容与已验草稿不一致：${isolatedDraft}`;
    }
    if (!g2.discarded) {
      if (!g2.deliveryPath) return '隔离后缺少已验证的交付路径';
      const deliveryContent = hashFileSync(g2.deliveryPath, '交付文件');
      if (!deliveryContent.ok) return deliveryContent.reason;
      if (deliveryContent.hash.toLowerCase() !== verifiedDraftHash.toLowerCase()) {
        return `交付文件完整内容与已验草稿不一致：${g2.deliveryPath}`;
      }
    }
    return null;
  })();
  if (finalProblem) {
    return failIsolated(finalProblem);
  }

  const removal = rm(isolatedWs, { recursive: true, force: false });
  try {
    await removal;
  } catch (err) {
    if (!sameIdentity(await dirIdentity(isolatedWs), originalIdentity)) {
      return unlocated(
        `清理隔离工作目录失败且隔离对象无法定位：${err instanceof Error ? err.message : String(err)}`,
        isolatedWs,
      );
    }
    return {
      taskId: t.taskId,
      retained: true,
      reason: `清理隔离工作目录失败，已保留：${err instanceof Error ? err.message : String(err)}`,
      workspaceDir: isolatedWs,
    };
  }
  if (!sameIdentity(await dirIdentity(containerDir), containerIdentity)) {
    return {
      taskId: t.taskId,
      retained: false,
      reason: `草稿工作目录已清理，但隔离容器身份不明或可能有残留，请人工核查：${containerDir}`,
      workspaceDir: null,
    };
  }
  try {
    // 仅删除已确认归属且为空的自建容器，绝不递归清容器。
    await rmdir(containerDir);
  } catch (err) {
    return {
      taskId: t.taskId,
      retained: false,
      reason: `草稿工作目录已清理，但隔离容器删除失败（残留），请人工核查：${containerDir}（${err instanceof Error ? err.message : String(err)}）`,
      workspaceDir: null,
    };
  }
  return {
    taskId: t.taskId,
    retained: false,
    reason: '已通过三道安全闸门并清理工作目录',
    workspaceDir: workspace,
  };
}
