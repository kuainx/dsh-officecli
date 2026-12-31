/** 另存和替换共用发布后处理。只有已验证的文件才能作为交付结果或清理凭据。 */
import { stat } from 'node:fs/promises';
import { fail } from './errors.js';
import {
  readTaskLedger,
  writeLedgerAtomic,
  type Delivery,
  type DeliveryRecovery,
} from './ledger.js';
import { sha256File } from './hash.js';
import type { Task } from './tasks.js';

function detail(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

export async function verifyPublication(file: Delivery, recovery: DeliveryRecovery): Promise<void> {
  try {
    const actual = await sha256File(file.path);
    const size = (await stat(file.path)).size;
    if (actual !== file.sha256 || size !== file.size) {
      throw new Error(`期望 ${file.sha256}/${file.size} 字节，实际 ${actual}/${size} 字节`);
    }
  } catch (err) {
    const backup = recovery.backupPath
      ? `；恢复备份：${recovery.backupPath}；事务日志：${recovery.journalPath}`
      : '';
    throw fail(
      recovery.txId ? 'publish-verify-failed' : 'deliver-verify-failed',
      `文件已写入 ${file.path}，但发布后校验失败（${detail(err)}），未记入台账。请勿直接重试，请先核验文件${backup}`,
    );
  }
}

export function unrecorded(
  file: Delivery,
  recovery: DeliveryRecovery,
  stage: string,
  err: unknown,
): Delivery {
  return {
    ...file,
    status: 'written-unrecorded',
    warnings: [
      `文件已写入并通过校验：${file.path}，但${stage}失败（${detail(err)}），未记入台账。请勿直接重试。`,
    ],
    recovery,
  };
}

export async function recordDelivery(
  t: Task,
  file: Delivery,
  recovery: DeliveryRecovery,
): Promise<Delivery> {
  let stage = '发布后台账复核';
  try {
    const ledger = await readTaskLedger(t);
    const delivery: Delivery = { ...file, status: 'recorded' };
    ledger.deliveries.push(delivery);
    if (recovery.txId) ledger.sourceHash = file.sha256;
    stage = '台账写入';
    await writeLedgerAtomic(ledger);
    t.ledger = ledger;
    return delivery;
  } catch (err) {
    return unrecorded(file, recovery, stage, err);
  }
}
