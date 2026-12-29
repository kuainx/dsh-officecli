/** 显式检查点：只增不改的版本化备份、列出与恢复前自动保护（设计稿 §5.2）。 */
import { copyFile, mkdir, stat } from 'node:fs/promises';
import { constants as fsConstants } from 'node:fs';
import path from 'node:path';
import { fail } from './errors.js';
import { writeLedgerAtomic, type Checkpoint } from './ledger.js';
import { restoreFromFile, validateDraft } from './mutation.js';
import { sha256File } from './paths.js';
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

async function createCheckpoint(t: Task, note?: string): Promise<Checkpoint> {
  requireEdit(t);
  await validateDraft(t);
  const ledger = await refreshLedger(t);
  const dir = path.join(t.workspaceDir as string, 'checkpoints');
  await mkdir(dir, { recursive: true });
  const sha = await sha256File(t.workFile);
  const size = (await stat(t.workFile)).size;
  const ext = path.extname(t.workFile);
  const stem = path.basename(t.workFile, ext);
  const maxVersion = ledger.checkpoints.reduce((m, c) => Math.max(m, c.version), 0);
  let version = maxVersion + 1;
  let dest = '';
  for (let attempts = 0; attempts < 1000; attempts += 1, version += 1) {
    const candidate = path.join(dir, `${stem}-${stamp(new Date())}-v${version}${ext}`);
    try {
      await stat(candidate);
      continue; // 已存在：递增，绝不覆盖
    } catch {
      // 未占用
    }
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
  const check = await sha256File(dest);
  if (check !== sha) {
    await import('node:fs/promises')
      .then((m) => m.rm(dest, { force: true }))
      .catch(() => undefined);
    throw fail('checkpoint-create-failed', '检查点备份哈希校验失败');
  }
  const cp: Checkpoint = {
    version,
    path: dest,
    sha256: sha,
    size,
    ...(note ? { note } : {}),
    createdAt: new Date().toISOString(),
  };
  ledger.checkpoints.push(cp);
  await writeLedgerAtomic(ledger);
  t.ledger = ledger;
  return cp;
}

export async function checkpoint(t: Task, req: Req<'checkpoint'>): Promise<Checkpoint[]> {
  requireEdit(t);
  const action = req.action ?? 'create';
  if (action === 'list') {
    const ledger = await refreshLedger(t);
    return [...ledger.checkpoints].sort((a, b) => a.version - b.version);
  }
  if (action === 'create') {
    await createCheckpoint(t, req.note);
    const ledger = await refreshLedger(t);
    return [...ledger.checkpoints].sort((a, b) => a.version - b.version);
  }
  if (action === 'restore') {
    const version = req.version;
    if (typeof version !== 'number' || !Number.isInteger(version) || version <= 0) {
      throw fail('invalid-version', 'restore 必须提供正整数 version');
    }
    const ledger = await refreshLedger(t);
    const cp = ledger.checkpoints.find((c) => c.version === version);
    if (!cp) throw fail('checkpoint-not-found', `未找到检查点 v${version}`);
    const checkpointsDir = path.join(t.workspaceDir as string, 'checkpoints');
    if (path.dirname(cp.path) !== checkpointsDir) {
      throw fail('checkpoint-tampered', `检查点路径不在受管 checkpoints 目录内：${cp.path}`);
    }
    await assertIntegrity(cp);
    // 恢复前保护当前稿：即使当前稿后来有非法改动也先尽力快照原始字节。
    const currentHash = await sha256File(t.workFile);
    if (currentHash !== cp.sha256) {
      const guard = await createCheckpoint(t, `恢复 v${version} 前自动备份`);
      if (guard.sha256 !== currentHash) throw fail('backup-failed', '恢复前自动备份哈希不一致');
    }
    const sha = await restoreFromFile(t, cp.path);
    if (sha !== cp.sha256) throw fail('checkpoint-restore-failed', '恢复后草稿哈希与检查点不一致');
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
  const sha = await sha256File(cp.path);
  if (sha !== cp.sha256) {
    throw fail('checkpoint-tampered', `检查点哈希与台账不一致，拒绝恢复：${cp.path}`);
  }
}
