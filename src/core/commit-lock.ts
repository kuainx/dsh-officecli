/**
 * 原件替换提交锁（设计稿 §5.3）：同一原件路径跨进程互斥，锁带 PID + 随机令牌身份，
 * 守卫文件串行化获取/释放；陈旧锁只在确认持有进程已退出时接管，损坏或归属不明一律保留待人工核查。
 * 替换与恢复共用这一份实现，隔离在独立模块中，不改动事务阶段与日志顺序。
 */
import { randomBytes } from 'node:crypto';
import { mkdir, open, readFile, unlink } from 'node:fs/promises';
import path from 'node:path';
import { fail } from './errors.js';
import { sha256Bytes } from './hash.js';
import type { Context } from './tasks.js';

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

export interface LockHandle {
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

export async function acquireLock(ctx: Context, sourcePath: string): Promise<LockHandle> {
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

export async function releaseLock(lock: LockHandle): Promise<void> {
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
