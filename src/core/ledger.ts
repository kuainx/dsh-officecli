/** 编辑任务台账与原子读写：`.officecli-task.json` 是清理/恢复的所有权凭据。 */
import { createHash } from 'node:crypto';
import { open, rename, rm, writeFile, type FileHandle } from 'node:fs/promises';
import path from 'node:path';
import { fail } from './errors.js';

export const LEDGER_NAME = '.officecli-task.json';

export interface Checkpoint {
  version: number;
  path: string;
  sha256: string;
  size: number;
  note?: string;
  createdAt?: string;
}

export interface Delivery {
  path: string;
  size: number;
  sha256: string;
  validationWarnings?: string[];
  createdAt?: string;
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
  await writeFile(tmp, `${JSON.stringify(ledger, null, 2)}\n`, 'utf8');
  try {
    await rename(tmp, file);
  } catch (err) {
    await rm(tmp, { force: true }).catch(() => undefined);
    throw err;
  }
}

export async function writeLedgerExclusive(ledger: Ledger): Promise<void> {
  const file = path.join(ledger.workspaceDir, LEDGER_NAME);
  const fh = await open(file, 'wx');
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
  const sha256 = createHash('sha256').update(raw).digest('hex');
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
