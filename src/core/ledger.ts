/** 编辑任务台账与原子读写：`.officecli-task.json` 是清理/恢复的所有权凭据。 */
import { open, rename, rm, type FileHandle } from 'node:fs/promises';
import path from 'node:path';
import { fail } from './errors.js';
import { sha256Bytes } from './hash.js';
import { samePath } from './paths.js';
import type { Task } from './tasks.js';

export const LEDGER_NAME = '.officecli-task.json';

export interface Checkpoint {
  version: number;
  path: string;
  sha256: string;
  size: number;
  note?: string;
  /** 仅普通检查点记录为 true；原始保护副本与老版本记录不作为结构校验凭据。 */
  validated?: boolean;
  createdAt?: string;
}

export interface Delivery {
  path: string;
  size: number;
  sha256: string;
  validationWarnings?: string[];
  createdAt?: string;
  /** 发布结果状态；旧台账条目没有该字段，读取时按兼容的已记录交付处理。 */
  status?: 'recorded' | 'written-unrecorded';
  /** 发布后记录、日志或清理失败的告警；成功且无需提示时省略。 */
  warnings?: string[];
  /** 发布后失败时可用于核验或恢复的路径与摘要依据。 */
  recovery?: DeliveryRecovery;
  /** 文件已发布且已记账，但事务目录清理失败、仍保留恢复依据。 */
  cleanupPending?: boolean;
}

export interface DeliveryRecovery {
  txId?: string;
  backupPath?: string;
  journalPath?: string;
  txDir?: string;
  candidatePath?: string;
  ledgerPath?: string;
  deliveredPath?: string;
}

export interface Ledger {
  taskId: string;
  sessionId: string;
  mode: 'read' | 'edit';
  sourcePath: string;
  sourceName: string;
  sourceHash: string;
  workspaceDir: string;
  workFile: string;
  createdAt: string;
  status: 'open' | 'closed';
  checkpoints: Checkpoint[];
  deliveries: Delivery[];
}

export interface LedgerRead {
  ledger: Ledger;
  sha256: string;
}

export async function writeLedgerAtomic(ledger: Ledger): Promise<void> {
  const file = path.join(ledger.workspaceDir, LEDGER_NAME);
  const tmp = `${file}.tmp.${process.pid}.${Math.random().toString(16).slice(2)}`;
  const fh = await open(tmp, 'wx');
  try {
    await writeLedgerContents(fh, ledger);
    await rename(tmp, file);
  } catch (err) {
    await rm(tmp, { force: true }).catch(() => undefined);
    throw err;
  }
  // 文件已原子提交；部分平台（如 Windows）不支持目录句柄同步。
  const dir = await open(ledger.workspaceDir, 'r').catch(() => null);
  if (dir) {
    await dir.sync().catch(() => undefined);
    await dir.close().catch(() => undefined);
  }
}

export async function writeLedgerExclusive(ledger: Ledger): Promise<void> {
  const file = path.join(ledger.workspaceDir, LEDGER_NAME);
  await writeLedgerContents(await open(file, 'wx'), ledger);
}

async function writeLedgerContents(fh: FileHandle, ledger: Ledger): Promise<void> {
  try {
    await fh.writeFile(`${JSON.stringify(ledger, null, 2)}\n`, 'utf8');
    await fh.sync();
  } finally {
    await fh.close();
  }
}

function isValidFileEntry(value: unknown, checkpoint: boolean): boolean {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return false;
  const entry = value as Record<string, unknown>;
  if (!checkpoint && entry.status !== undefined && entry.status !== 'recorded') return false;
  if (checkpoint && entry.validated !== undefined && typeof entry.validated !== 'boolean')
    return false;
  if (
    checkpoint &&
    !(typeof entry.version === 'number' && Number.isInteger(entry.version) && entry.version > 0)
  ) {
    return false;
  }
  return (
    typeof entry.path === 'string' &&
    path.isAbsolute(entry.path) &&
    typeof entry.sha256 === 'string' &&
    /^[0-9a-fA-F]{64}$/.test(entry.sha256) &&
    typeof entry.size === 'number' &&
    Number.isSafeInteger(entry.size) &&
    entry.size >= 0
  );
}

export async function readLedgerSnapshot(
  workspaceDir: string,
  maxBytes?: number,
): Promise<LedgerRead> {
  const file = path.join(workspaceDir, LEDGER_NAME);
  let handle: FileHandle;
  try {
    handle = await open(file, 'r');
  } catch {
    throw fail('ledger-missing', `工作目录缺少任务台账：${file}`);
  }
  const tooLarge = (limit: number): Error =>
    fail('ledger-too-large', `任务台账超过 ${limit / (1024 * 1024)} MiB 清理核验上限：${file}`);
  let raw: Buffer;
  try {
    const info = await handle.stat({ bigint: true });
    if (maxBytes !== undefined && info.size > BigInt(maxBytes)) throw tooLarge(maxBytes);
    const chunks: Buffer[] = [];
    let total = 0;
    for (;;) {
      let want = 64 * 1024;
      if (maxBytes !== undefined) {
        const remaining = maxBytes + 1 - total;
        if (remaining <= 0) break;
        want = Math.min(want, remaining);
      }
      const chunk = Buffer.allocUnsafe(want);
      const { bytesRead } = await handle.read(chunk, 0, want, null);
      if (bytesRead === 0) break;
      total += bytesRead;
      if (maxBytes !== undefined && total > maxBytes) throw tooLarge(maxBytes);
      chunks.push(chunk.subarray(0, bytesRead));
    }
    raw = Buffer.concat(chunks);
  } catch (err) {
    if (err instanceof Error && (err as { code?: unknown }).code === 'ledger-too-large') throw err;
    throw fail('ledger-missing', `工作目录缺少任务台账：${file}`);
  } finally {
    await handle.close().catch(() => undefined);
  }
  const sha256 = sha256Bytes(raw);
  const text = raw.toString('utf8');
  let data: Ledger;
  try {
    data = JSON.parse(text) as Ledger;
  } catch {
    throw fail('ledger-invalid', `任务台账不是合法 JSON：${file}`);
  }
  if (
    !data ||
    typeof data !== 'object' ||
    typeof data.taskId !== 'string' ||
    typeof data.sessionId !== 'string' ||
    (data.mode !== 'read' && data.mode !== 'edit') ||
    typeof data.workspaceDir !== 'string' ||
    typeof data.workFile !== 'string' ||
    !Array.isArray(data.checkpoints) ||
    !Array.isArray(data.deliveries)
  ) {
    throw fail('ledger-invalid', `任务台账字段不完整：${file}`);
  }
  if (
    !data.checkpoints.every((c) => isValidFileEntry(c, true)) ||
    !data.deliveries.every((d) => isValidFileEntry(d, false))
  ) {
    throw fail('ledger-invalid', `任务台账数组元素非法：${file}`);
  }
  return { ledger: data, sha256 };
}

export async function readLedger(workspaceDir: string): Promise<Ledger> {
  return (await readLedgerSnapshot(workspaceDir)).ledger;
}

/** 纯函数核对台账是否确实属于当前编辑任务；返回具体不符项，null 表示一致。 */
export function taskLedgerProblem(ledger: Ledger, task: Task): string | null {
  if (ledger.taskId !== task.taskId) return '任务 ID 不一致';
  if (ledger.sessionId !== task.sessionId) return '会话 ID 不一致';
  if (ledger.mode !== 'edit' || task.mode !== 'edit') return '任务模式不是编辑';
  if (!task.workspaceDir || !samePath(ledger.workspaceDir, task.workspaceDir)) {
    return '工作目录不一致';
  }
  if (!samePath(ledger.workFile, task.workFile)) return '草稿路径不一致';
  if (typeof ledger.sourcePath !== 'string' || !samePath(ledger.sourcePath, task.source.path)) {
    return '源文件路径不一致';
  }
  return null;
}

/**
 * 读取并核对任务台账身份。发布前调用可避免旧台账缺失、损坏或身份不符时
 * 在文件已落盘后才失败；发布后仍应重新调用，防止操作期间台账被替换。
 */
export async function readTaskLedger(task: Task): Promise<Ledger> {
  if (!task.workspaceDir) {
    throw fail('ledger-missing', '编辑任务缺少工作目录，无法读取任务台账');
  }
  const ledger = await readLedger(task.workspaceDir);
  const problem = taskLedgerProblem(ledger, task);
  if (problem) {
    const file = path.join(task.workspaceDir, LEDGER_NAME);
    throw fail('ledger-invalid', `任务台账身份与当前任务不一致（${problem}），拒绝继续：${file}`);
  }
  return ledger;
}
