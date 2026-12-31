/** 显式检查点：只增不改的版本化备份、列出与恢复前自动保护（设计稿 §5.2）。 */
import { copyFile, mkdir, rm, stat } from 'node:fs/promises';
import { constants as fsConstants } from 'node:fs';
import path from 'node:path';
import { fail, throwIfAborted } from './errors.js';
import { writeLedgerAtomic, type Checkpoint } from './ledger.js';
import { restoreFromFile, validateDraft } from './mutation.js';
import { sha256File } from './hash.js';
import { assertRealPath } from './paths.js';
import { refreshLedger, type Task } from './tasks.js';
import type { Req } from './requests.js';

function pad(n: number): string {
  return String(n).padStart(2, '0');
}

function stamp(at: Date): string {
  return `${pad(at.getFullYear() % 100)}${pad(at.getMonth() + 1)}${pad(at.getDate())}-${pad(at.getHours())}${pad(at.getMinutes())}${pad(at.getSeconds())}`;
}

function requireEdit(t: Task): void {
  if (t.mode !== 'edit' || !t.workspaceDir) throw fail('tool-denied', '检查点仅适用于编辑任务');
}

/** 只有恢复前保护副本才传 guardHash，直接校验复制出的字节，不要求当前稿结构完好。 */
async function createCheckpoint(
  t: Task,
  note?: string,
  guardHash?: string,
  signal?: AbortSignal,
): Promise<void> {
  throwIfAborted(signal, '检查点已取消');
  const ledger = await refreshLedger(t);
  throwIfAborted(signal, '检查点已取消');
  const dir = path.join(t.workspaceDir as string, 'checkpoints');
  await mkdir(dir, { recursive: true });
  throwIfAborted(signal, '检查点已取消');
  await assertRealPath(dir, '检查点目录');
  throwIfAborted(signal, '检查点已取消');
  const sha = guardHash ?? (await sha256File(t.workFile, signal));
  throwIfAborted(signal, '检查点已取消');
  const size = (await stat(t.workFile)).size;
  throwIfAborted(signal, '检查点已取消');
  const ext = path.extname(t.workFile);
  const stem = path.basename(t.workFile, ext);
  const maxVersion = ledger.checkpoints.reduce((m, c) => Math.max(m, c.version), 0);
  let version = maxVersion + 1;
  let dest = '';
  for (let attempts = 0; attempts < 1000; attempts += 1, version += 1) {
    throwIfAborted(signal);
    const candidate = path.join(dir, `${stem}-${stamp(new Date())}-v${version}${ext}`);
    try {
      await copyFile(t.workFile, candidate, fsConstants.COPYFILE_EXCL);
      dest = candidate;
      break;
    } catch (err) {
      if ((err as NodeJS.ErrnoException)?.code === 'EEXIST') continue;
      throw err;
    }
  }
  if (!dest) throw fail('checkpoint-create-failed', '无法分配未占用的检查点版本号');
  try {
    throwIfAborted(signal, '检查点已取消');
    if (guardHash === undefined) await validateDraft({ ...t, workFile: dest }, signal);
    throwIfAborted(signal, '检查点已取消');
    if ((await sha256File(dest, signal)) !== sha) {
      throw fail('checkpoint-create-failed', '检查点备份哈希校验失败');
    }
    throwIfAborted(signal, '检查点已取消');
  } catch (err) {
    await rm(dest, { force: true }).catch(() => undefined);
    throw err;
  }
  const cp: Checkpoint = {
    version,
    path: dest,
    sha256: sha,
    size,
    validated: guardHash === undefined,
    ...(note ? { note } : {}),
    createdAt: new Date().toISOString(),
  };
  const next = { ...ledger, checkpoints: [...ledger.checkpoints, cp] };
  // 台账写入即检查点提交点：之后不再响应取消，避免已记账副本被误报为未创建。
  await writeLedgerAtomic(next);
  t.ledger = next;
}

export async function checkpoint(
  t: Task,
  req: Req<'checkpoint'>,
  signal?: AbortSignal,
): Promise<Checkpoint[]> {
  throwIfAborted(signal, '检查点操作已取消');
  requireEdit(t);
  const action = req.action ?? 'create';
  if (action === 'list') {
    const ledger = await refreshLedger(t);
    return [...ledger.checkpoints].sort((a, b) => a.version - b.version);
  }
  if (action === 'create') {
    await createCheckpoint(t, req.note, undefined, signal);
    const ledger = await refreshLedger(t);
    return [...ledger.checkpoints].sort((a, b) => a.version - b.version);
  }
  if (action === 'restore') {
    const version = req.version;
    if (typeof version !== 'number' || !Number.isInteger(version) || version <= 0) {
      throw fail('invalid-version', 'restore 必须提供正整数 version');
    }
    const ledger = await refreshLedger(t);
    throwIfAborted(signal, '检查点操作已取消');
    const cp = ledger.checkpoints.find((c) => c.version === version);
    if (!cp) throw fail('checkpoint-not-found', `未找到检查点 v${version}`);
    const checkpointsDir = path.join(t.workspaceDir as string, 'checkpoints');
    if (path.dirname(cp.path) !== checkpointsDir) {
      throw fail('checkpoint-tampered', `检查点路径不在受管 checkpoints 目录内：${cp.path}`);
    }
    await assertIntegrity(cp);
    throwIfAborted(signal, '检查点操作已取消');
    if (cp.validated !== true) await validateDraft({ ...t, workFile: cp.path }, signal);
    throwIfAborted(signal, '检查点操作已取消');
    // 恢复前保护当前稿：只保存并核对原始字节，即使 CLI 对坏稿直接抛错也不影响恢复。
    const currentHash = await sha256File(t.workFile, signal);
    throwIfAborted(signal, '检查点操作已取消');
    if (currentHash !== cp.sha256) {
      await createCheckpoint(
        t,
        `恢复 v${version} 前自动备份（未校验原始草稿）`,
        currentHash,
        signal,
      );
      throwIfAborted(signal, '检查点操作已取消');
    }
    // 草稿覆盖即恢复提交点：开始后须完成恢复与台账刷新。
    await restoreFromFile(t, cp.path, cp.sha256, currentHash, signal);
    const latest = await refreshLedger(t);
    return [...latest.checkpoints].sort((a, b) => a.version - b.version);
  }
  throw fail('invalid-action', `未知检查点动作：${String(action)}`);
}

async function assertIntegrity(cp: Checkpoint): Promise<void> {
  let info: Awaited<ReturnType<typeof stat>>;
  try {
    info = await stat(cp.path);
  } catch {
    throw fail('checkpoint-missing', `检查点文件缺失：${cp.path}`);
  }
  if (!info.isFile() || info.size !== cp.size) {
    throw fail('checkpoint-tampered', `检查点文件体积不符，疑似被篡改：${cp.path}`);
  }
  await assertRealPath(cp.path, '检查点文件');
  const sha = await sha256File(cp.path);
  if (sha !== cp.sha256) {
    throw fail('checkpoint-tampered', `检查点哈希与台账不一致，拒绝恢复：${cp.path}`);
  }
}
