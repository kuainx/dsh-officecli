/** 编辑任务台账与原子读写：`.officecli-task.json` 是清理/恢复的所有权凭据。 */
import { mkdir, open, readFile, rename, rm, writeFile } from 'node:fs/promises';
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

export async function readLedger(workspaceDir: string): Promise<Ledger> {
  const file = path.join(workspaceDir, LEDGER_NAME);
  let raw: string;
  try {
    raw = await readFile(file, 'utf8');
  } catch {
    throw fail('ledger-missing', `工作目录缺少任务台账：${file}`);
  }
  let data: Ledger;
  try {
    data = JSON.parse(raw) as Ledger;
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
  return data;
}
