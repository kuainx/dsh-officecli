/**
 * 统一 SHA-256 计算：仅对哈希计算本身的异常重试，最多 3 次（初次 + 2 次重试），
 * 成功即停；每次尝试使用独立的哈希实例/读取流，全部失败时抛出最后一次错误。
 * 明确取消（AbortSignal 或 AbortError）不重试；摘要比较与业务副作用不在此重试。
 */
import { createHash } from 'node:crypto';
import { createReadStream, type ReadStream } from 'node:fs';
import { abortError, isAbortError } from './errors.js';

const MAX_HASH_ATTEMPTS = 3;

function checkCancelled(signal?: AbortSignal): void {
  if (signal?.aborted) throw abortError('哈希计算已取消');
}

/** 等待流关闭（fd 已释放）后再返回，成功与失败路径都调用。 */
function closeStream(stream: ReadStream): Promise<void> {
  if (stream.closed) return Promise.resolve();
  return new Promise((resolve) => {
    stream.once('error', () => undefined);
    stream.once('close', () => resolve());
    stream.destroy();
  });
}

async function sha256FileOnce(file: string, signal?: AbortSignal): Promise<string> {
  const hash = createHash('sha256');
  const stream = createReadStream(file, signal === undefined ? undefined : { signal });
  try {
    for await (const chunk of stream) hash.update(chunk as Buffer);
    return hash.digest('hex');
  } finally {
    await closeStream(stream);
  }
}

/** 计算内存数据的 SHA-256 十六进制摘要；计算异常最多尝试 3 次。 */
export function sha256Bytes(data: string | Uint8Array): string {
  for (let attempt = 1; ; attempt++) {
    try {
      return createHash('sha256').update(data).digest('hex');
    } catch (err) {
      if (attempt >= MAX_HASH_ATTEMPTS || isAbortError(err)) throw err;
    }
  }
}

/**
 * 流式计算文件的 SHA-256 十六进制摘要。
 * signal 中止时立即以 AbortError（code=aborted）拒绝且不重试；读取流随尝试独立创建并在结束时关闭。
 */
export async function sha256File(file: string, signal?: AbortSignal): Promise<string> {
  checkCancelled(signal);
  for (let attempt = 1; ; attempt++) {
    let digest: string;
    try {
      digest = await sha256FileOnce(file, signal);
    } catch (err) {
      checkCancelled(signal);
      if (attempt >= MAX_HASH_ATTEMPTS || isAbortError(err)) throw err;
      continue;
    }
    checkCancelled(signal);
    return digest;
  }
}
