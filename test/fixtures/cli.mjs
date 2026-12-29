// 可注入的子进程假实现：按脚本输出任意分块的 stdout/stderr 与退出码/信号。
import { EventEmitter } from 'node:events';

export function createFakeSpawn(handler) {
  const calls = [];
  const spawn = (command, args, options) => {
    const call = { command, args: [...args], options };
    calls.push(call);
    const child = new EventEmitter();
    child.stdout = new EventEmitter();
    child.stderr = new EventEmitter();
    child.exitCode = null;
    child.killed = false;
    let finished = false;
    const finish = (code, signal) => {
      if (finished) return;
      finished = true;
      child.exitCode = code;
      child.emit('close', code, signal ?? null);
    };
    child.kill = () => {
      child.killed = true;
      queueMicrotask(() => finish(null, 'SIGTERM'));
    };
    queueMicrotask(async () => {
      try {
        const result = await handler(call, child);
        if (result?.delayMs) {
          await new Promise((resolve) => {
            const timer = setTimeout(resolve, result.delayMs);
            child.once('close', () => {
              clearTimeout(timer);
              resolve();
            });
          });
        }
        if (child.killed) return;
        for (const chunk of result?.stdout ?? []) {
          if (Buffer.isBuffer(chunk) || typeof chunk === 'string') {
            if (Buffer.isBuffer(chunk)) {
              // 将 Buffer 拆成多段字节，测试跨块 UTF-8。
              for (let i = 0; i < chunk.length; i += 2)
                child.stdout.emit('data', chunk.subarray(i, i + 2));
            } else {
              child.stdout.emit('data', Buffer.from(chunk, 'utf8'));
            }
          }
        }
        for (const chunk of result?.stderr ?? [])
          child.stderr.emit(
            'data',
            Buffer.isBuffer(chunk) ? chunk : Buffer.from(String(chunk), 'utf8'),
          );
        if (result?.error) child.emit('error', result.error);
        const resultCode = result && 'code' in result ? result.code : 0;
        child.exitCode = resultCode;
        finish(resultCode, result?.signal ?? null);
      } catch (error) {
        child.emit('error', error);
      }
    });
    return child;
  };
  return { spawn, calls };
}
