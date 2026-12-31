// 统一哈希重试/取消与写事务写后异常保护测试。
import test, { mock } from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import { access, mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { syncBuiltinESMExports } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { Readable } from 'node:stream';
import { sha256Bytes, sha256File } from '../lib/src/core/hash.js';
import { sha256File as pathsSha256File } from '../lib/src/core/paths.js';
import { lastGoodPath, mutate, restoreFromFile } from '../lib/src/core/mutation.js';
import { createTasks } from '../lib/src/core/tasks.js';
import { createFakeCli, createFakeTaskContext, writeFakeDoc } from './fixtures/task.mjs';

const sha = (text) => crypto.createHash('sha256').update(text).digest('hex');

/** 读取时先吐出半截数据再报错，用于验证每次尝试使用独立流与哈希实例。 */
function brokenStream(error) {
  let pulled = false;
  return new Readable({
    read() {
      if (!pulled) {
        pulled = true;
        this.push('PARTIAL-');
      } else {
        this.destroy(error);
      }
    },
  });
}

/** 注入可控故障：替换内置模块导出并同步到 ESM 命名导入。 */
function patchBuiltin(target, name, impl) {
  const original = target[name];
  const spy = mock.method(target, name, function (...args) {
    return impl(original, ...args);
  });
  syncBuiltinESMExports();
  return () => {
    spy.mock.restore();
    syncBuiltinESMExports();
  };
}

async function setupMutation() {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-hash-mutation-'));
  const file = await writeFakeDoc(base, '稿.docx', 'v0-content');
  const cli = createFakeCli();
  const tasks = createTasks();
  const ctx = createFakeTaskContext({
    sessionId: 's',
    cwd: base,
    home: path.join(base, 'home'),
    cli,
  });
  const t = await tasks.open(ctx, file, 'edit');
  return { base, t, cli, ctx, tasks };
}

test('sha256Bytes/sha256File 摘要正确；异常最多 3 次、成功即停并重置流，摘要不匹配不重试', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-hash-test-'));
  const file = path.join(base, 'doc.bin');
  const content = 'hash-content';
  await writeFile(file, content);
  const expected = sha(content);
  try {
    assert.equal(sha256Bytes(content), expected);
    assert.equal(sha256Bytes(new TextEncoder().encode(content)), expected);
    assert.equal(await sha256File(file), expected);
    assert.equal(await pathsSha256File(file), expected);
    assert.deepEqual(
      await Promise.all([file].map(pathsSha256File)),
      [expected],
      'paths 旧单参数签名可作为回调',
    );

    // sha256Bytes：哈希实例前 2 次失败、第 3 次成功
    let hashCalls = 0;
    let restore = patchBuiltin(crypto, 'createHash', (original, algorithm) => {
      hashCalls += 1;
      if (hashCalls <= 2) throw new Error(`hash-fail-${hashCalls}`);
      return original(algorithm);
    });
    try {
      assert.equal(sha256Bytes(content), expected);
      assert.equal(hashCalls, 3);
    } finally {
      restore();
    }

    // sha256File：读取流前 2 次读到半截后失败、第 3 次成功且摘要不含半截污染
    let streamCalls = 0;
    let failuresLeft = 2;
    restore = patchBuiltin(fs, 'createReadStream', (original, target, options) => {
      if (target !== file) return original(target, options);
      streamCalls += 1;
      if (failuresLeft > 0) {
        failuresLeft -= 1;
        return brokenStream(new Error(`stream-fail-${streamCalls}`));
      }
      return original(target, options);
    });
    try {
      assert.equal(await sha256File(file), expected);
      assert.equal(streamCalls, 3);
      // 摘要由调用方比较，哈希函数不因不匹配重试
      assert.notEqual(await sha256File(file), '0'.repeat(64));
      assert.equal(streamCalls, 4, '一次不匹配只读取一次');
    } finally {
      restore();
    }
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('哈希持续异常恰好尝试 3 次并传播最后错误；明确取消不重试且关闭流', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-hash-test-'));
  const file = path.join(base, 'doc.bin');
  await writeFile(file, 'cancel-content');
  try {
    const errors = [new Error('boom-1'), new Error('boom-2'), new Error('boom-3')];
    let calls = 0;
    let restore = patchBuiltin(fs, 'createReadStream', (original, target, options) => {
      if (target !== file) return original(target, options);
      return brokenStream(errors[calls++] ?? new Error('unexpected-attempt'));
    });
    try {
      await assert.rejects(sha256File(file), (e) => e === errors[2]);
      assert.equal(calls, 3);
    } finally {
      restore();
    }

    // 预取消：不打开流、不重试
    calls = 0;
    restore = patchBuiltin(fs, 'createReadStream', (original, target, options) => {
      calls += 1;
      return original(target, options);
    });
    try {
      const controller = new AbortController();
      controller.abort();
      await assert.rejects(
        sha256File(file, controller.signal),
        (e) => e.name === 'AbortError' && e.code === 'aborted',
      );
      assert.equal(calls, 0);
    } finally {
      restore();
    }

    // 读取中取消：流被销毁并等待 close，不重试
    calls = 0;
    let closed = false;
    restore = patchBuiltin(fs, 'createReadStream', (original, target, options) => {
      if (target !== file) return original(target, options);
      calls += 1;
      let pushed = false;
      const stream = new Readable({
        read() {
          if (!pushed) {
            pushed = true;
            this.push('PARTIAL-');
          }
        },
      });
      stream.once('close', () => {
        closed = true;
      });
      options?.signal?.addEventListener(
        'abort',
        () =>
          stream.destroy(
            Object.assign(new Error('stream aborted'), { name: 'AbortError', code: 'ABORT_ERR' }),
          ),
        { once: true },
      );
      return stream;
    });
    try {
      const controller = new AbortController();
      const pending = sha256File(file, controller.signal);
      setImmediate(() => controller.abort());
      await assert.rejects(pending, (e) => e.name === 'AbortError' && e.code === 'aborted');
      assert.equal(calls, 1);
      assert.equal(closed, true, '取消后必须关闭读取流');
    } finally {
      restore();
    }

    // 流已读完但尚未交还摘要时仍可取消。
    const closing = new AbortController();
    calls = 0;
    restore = patchBuiltin(fs, 'createReadStream', (original, target, options) => {
      calls += 1;
      return original(target, options).once('close', () => closing.abort());
    });
    try {
      await assert.rejects(sha256File(file, closing.signal), { code: 'aborted' });
      assert.equal(calls, 1);
    } finally {
      restore();
    }

    // 流直接抛出明确取消错误：同样不重试
    calls = 0;
    restore = patchBuiltin(fs, 'createReadStream', (original, target, options) => {
      if (target !== file) return original(target, options);
      calls += 1;
      return brokenStream(Object.assign(new Error('cancelled'), { name: 'AbortError' }));
    });
    try {
      await assert.rejects(sha256File(file), (e) => e.name === 'AbortError');
      assert.equal(calls, 1);
    } finally {
      restore();
    }
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('写后最终哈希异常：重试可成功；持续失败回滚且不重放业务', async () => {
  const { base, t } = await setupMutation();
  try {
    let armed = false;
    let failuresLeft = 0;
    const injected = [];
    const restore = patchBuiltin(fs, 'createReadStream', (original, target, options) => {
      if (armed && failuresLeft > 0 && target === t.workFile) {
        failuresLeft -= 1;
        const err = new Error(`post-write-hash-${injected.length + 1}`);
        injected.push(err);
        return brokenStream(err);
      }
      return original(target, options);
    });
    try {
      let runs = 0;
      const result = await mutate(t, async () => {
        runs += 1;
        await writeFile(t.workFile, 'v1-content');
        armed = true;
        failuresLeft = 2;
        return { exitCode: 0, data: {}, warnings: [], items: [] };
      });
      assert.deepEqual(result, { exitCode: 0, data: {}, warnings: [], items: [] });
      assert.equal(runs, 1);
      assert.equal(injected.length, 2);
      assert.equal(await readFile(t.workFile, 'utf8'), 'v1-content');
      assert.equal(t.draftHash, sha('v1-content'), '写后哈希重试成功并更新 draftHash');

      // 写后哈希持续失败：3 次尝试后回滚到 last-good，不重放业务
      runs = 0;
      injected.length = 0;
      await assert.rejects(
        mutate(t, async () => {
          runs += 1;
          await writeFile(t.workFile, 'v2-corrupt');
          armed = true;
          failuresLeft = 3;
          return { exitCode: 0, data: {}, warnings: [], items: [] };
        }),
        (e) => e === injected[2],
        '传播最后一次哈希错误',
      );
      assert.equal(injected.length, 3);
      assert.equal(runs, 1, '业务不得重放');
      assert.equal(await readFile(t.workFile, 'utf8'), 'v1-content');
      assert.equal(t.draftHash, sha('v1-content'));
      assert.equal((await readdir(t.internal)).includes('write-lock.json'), false);

      // 写后结果解析异常同样回滚，不泄漏为裸异常
      runs = 0;
      armed = false;
      await assert.rejects(
        mutate(t, async () => {
          runs += 1;
          await writeFile(t.workFile, 'v3-bad-result');
          return { exitCode: 2 };
        }),
        (e) => e instanceof TypeError,
      );
      assert.equal(runs, 1);
      assert.equal(await readFile(t.workFile, 'utf8'), 'v1-content');
    } finally {
      restore();
    }
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('回滚异常统一锁定且不覆盖稿件：同一错误对象、摘要不匹配、临时文件哈希持续异常', async () => {
  // fn 抛出的 cause 与恢复校验抛出的错误是同一个对象，仍必须视为回滚失败并锁定
  const first = await setupMutation();
  try {
    const shared = new Error('same-object');
    let armed = false;
    let attempts = 0;
    const restore = patchBuiltin(fs, 'createReadStream', (originalStream, target, options) => {
      if (!armed || !target.startsWith(`${first.t.workFile}.restore.`)) {
        return originalStream(target, options);
      }
      attempts += 1;
      return brokenStream(shared);
    });
    try {
      await assert.rejects(
        mutate(first.t, async () => {
          await writeFile(first.t.workFile, 'v1-tampered');
          armed = true;
          throw shared;
        }),
        (e) => e.code === 'rollback-failed',
      );
      assert.equal(attempts, 3, '恢复校验的哈希异常仍按 3 次尝试');
      assert.equal(
        await readFile(first.t.workFile, 'utf8'),
        'v1-tampered',
        '恢复未验证前不得覆盖草稿',
      );
      assert.equal(
        (await readdir(path.dirname(first.t.workFile))).some((n) => n.includes('.restore.')),
        false,
        '失败后清理本次临时文件',
      );
      assert.equal((await readdir(first.t.internal)).includes('write-lock.json'), true);
      await assert.rejects(
        mutate(first.t, async () => 'x'),
        (e) => e.code === 'write-locked',
      );
    } finally {
      restore();
    }
  } finally {
    await rm(first.base, { recursive: true, force: true });
  }

  // 临时文件摘要与预期不匹配：拒绝覆盖草稿、直接锁定，不重试哈希
  const second = await setupMutation();
  try {
    let armed = false;
    let reads = 0;
    const restore = patchBuiltin(fs, 'createReadStream', (originalStream, target, options) => {
      if (armed && target.startsWith(`${second.t.workFile}.restore.`)) reads += 1;
      return originalStream(target, options);
    });
    try {
      await assert.rejects(
        mutate(second.t, async () => {
          await writeFile(second.t.workFile, 'v1-kept');
          await writeFile(lastGoodPath(second.t), 'tampered-backup');
          armed = true;
          throw new Error('business-failed');
        }),
        (e) => e.code === 'rollback-failed' && /哈希与预期不一致/.test(e.message),
      );
      assert.equal(reads, 1, '摘要不匹配不重试恢复');
      assert.equal(await readFile(second.t.workFile, 'utf8'), 'v1-kept', '不匹配时保留原草稿');
      assert.equal(
        (await readdir(path.dirname(second.t.workFile))).some((n) => n.includes('.restore.')),
        false,
        '失败后清理本次临时文件',
      );
      assert.equal((await readdir(second.t.internal)).includes('write-lock.json'), true);
    } finally {
      restore();
    }
  } finally {
    await rm(second.base, { recursive: true, force: true });
  }

  // 临时文件哈希持续异常：3 次尝试后锁定，原稿不被覆盖且临时文件被清理
  const third = await setupMutation();
  try {
    let armed = false;
    let attempts = 0;
    const restore = patchBuiltin(fs, 'createReadStream', (originalStream, target, options) => {
      if (!armed || !target.startsWith(`${third.t.workFile}.restore.`)) {
        return originalStream(target, options);
      }
      attempts += 1;
      return brokenStream(new Error(`restore-hash-fail-${attempts}`));
    });
    try {
      await assert.rejects(
        mutate(third.t, async () => {
          await writeFile(third.t.workFile, 'v1-kept');
          armed = true;
          throw new Error('business-failed');
        }),
        (e) => e.code === 'rollback-failed' && /restore-hash-fail-3/.test(e.message),
      );
      assert.equal(attempts, 3, '临时文件哈希异常仍按 3 次尝试');
      assert.equal(
        await readFile(third.t.workFile, 'utf8'),
        'v1-kept',
        '临时文件未验证前不覆盖稿件',
      );
      assert.equal(
        (await readdir(path.dirname(third.t.workFile))).some((n) => n.includes('.restore.')),
        false,
        '失败后清理本次临时文件',
      );
      assert.equal((await readdir(third.t.internal)).includes('write-lock.json'), true);
    } finally {
      restore();
    }
  } finally {
    await rm(third.base, { recursive: true, force: true });
  }
});

test('写锁标记失败如实报告且进程内仍锁定；stat 非 ENOENT 拒绝写且业务不执行', async () => {
  // 回滚失败且写锁标记落盘失败：错误不得误称已持久锁定，下次 mutate 仍被进程内保险拒绝
  const first = await setupMutation();
  try {
    let runs = 0;
    const restoreWrite = patchBuiltin(fs.promises, 'writeFile', (original, target, ...rest) => {
      if (String(target).endsWith('write-lock.json')) {
        return Promise.reject(Object.assign(new Error('marker write denied'), { code: 'EACCES' }));
      }
      return original(target, ...rest);
    });
    try {
      await assert.rejects(
        mutate(first.t, async () => {
          runs += 1;
          await rm(lastGoodPath(first.t), { force: true });
          throw new Error('disk failed');
        }),
        (e) =>
          e.code === 'rollback-failed' &&
          /写锁标记写入失败/.test(e.message) &&
          /marker write denied/.test(e.message) &&
          !/已锁定后续写并保留备份/.test(e.message),
      );
      assert.equal(runs, 1);
      assert.equal((await readdir(first.t.internal)).includes('write-lock.json'), false);
    } finally {
      restoreWrite();
    }
    runs = 0;
    await assert.rejects(
      mutate(first.t, async () => {
        runs += 1;
        return 'x';
      }),
      (e) => e.code === 'write-locked',
    );
    assert.equal(runs, 0, '写锁标记缺失仍由进程内锁定拒绝写，业务不执行');
    assert.equal(await readFile(first.t.workFile, 'utf8'), 'v0-content');
  } finally {
    await rm(first.base, { recursive: true, force: true });
  }

  // stat 非 ENOENT：无法确认未锁，必须原样拒绝写且不掩盖错误、不执行业务
  const second = await setupMutation();
  try {
    const denied = Object.assign(new Error('lock stat denied'), { code: 'EACCES' });
    const restoreStat = patchBuiltin(fs.promises, 'stat', (original, target, ...rest) => {
      if (String(target).endsWith('write-lock.json')) return Promise.reject(denied);
      return original(target, ...rest);
    });
    let runs = 0;
    try {
      await assert.rejects(
        mutate(second.t, async () => {
          runs += 1;
          return 'x';
        }),
        (e) => e === denied,
      );
      assert.equal(runs, 0, 'stat 非 ENOENT 必须拒绝写，不得当作未锁定');
      assert.equal(await readFile(second.t.workFile, 'utf8'), 'v0-content');
    } finally {
      restoreStat();
    }
  } finally {
    await rm(second.base, { recursive: true, force: true });
  }
});

test('写锁标记落盘失败时清理仍保留工作区与 last-good：CLI 清理后即使 discard 也拒绝', async () => {
  const { base, t, cli, ctx, tasks } = await setupMutation();
  try {
    const restoreWrite = patchBuiltin(fs.promises, 'writeFile', (original, target, ...rest) => {
      if (String(target).endsWith('write-lock.json')) {
        return Promise.reject(Object.assign(new Error('marker write denied'), { code: 'EACCES' }));
      }
      return original(target, ...rest);
    });
    try {
      await assert.rejects(
        mutate(t, async () => {
          await writeFile(lastGoodPath(t), 'tampered-backup');
          throw new Error('business-failed');
        }),
        (e) => e.code === 'rollback-failed' && /写锁标记写入失败/.test(e.message),
      );
    } finally {
      restoreWrite();
    }
    assert.equal((await readdir(t.internal)).includes('write-lock.json'), false, '标记未落盘');

    assert.equal(cli.disposed, 0);
    const closed = await tasks.close(ctx, t.taskId, { discard: true });
    assert.equal(cli.disposed, 1, '先完成 CLI 清理');
    assert.equal(closed.retained, true);
    assert.match(closed.reason, /写锁/);
    assert.equal(closed.workspaceDir, t.workspaceDir);
    await access(t.workspaceDir);
    await access(lastGoodPath(t));
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('写前 last-good 临时拷贝核验失败：保留既有可用备份、清理临时文件、不执行业务', async () => {
  const { base, t } = await setupMutation();
  try {
    const backup = lastGoodPath(t);
    await mutate(t, async () => {
      await writeFile(t.workFile, 'v1-content');
      return { exitCode: 0, data: {}, warnings: [], items: [] };
    });
    assert.equal(await readFile(backup, 'utf8'), 'v0-content');
    assert.equal(await readFile(t.workFile, 'utf8'), 'v1-content');

    let runs = 0;
    const restore = patchBuiltin(fs, 'createReadStream', (original, target, options) => {
      if (String(target).startsWith(`${backup}.tmp.`)) {
        return brokenStream(new Error('backup-hash-failed'));
      }
      return original(target, options);
    });
    try {
      await assert.rejects(
        mutate(t, async () => {
          runs += 1;
          return 'x';
        }),
        /backup-hash-failed/,
      );
      assert.equal(runs, 0, '写前快照失败不得执行业务');
      assert.equal(await readFile(backup, 'utf8'), 'v0-content', '既有可用备份不得被覆盖');
      assert.equal(
        (await readdir(t.internal)).some((n) => n.startsWith(`${path.basename(backup)}.tmp.`)),
        false,
        '失败后清理本次临时文件',
      );
      assert.equal(await readFile(t.workFile, 'utf8'), 'v1-content', '草稿不被写入或回滚');
    } finally {
      restore();
    }
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('restoreFromFile 可选 currentSha：覆盖前复核当前草稿，不一致中止且不重试', async () => {
  const { base, t } = await setupMutation();
  try {
    const src = path.join(base, 'restored.docx');
    await writeFile(src, 'restored-content');
    const restoredSha = sha('restored-content');
    const staleCurrent = sha('v0-content');
    await writeFile(t.workFile, 'external-edit');

    let reads = 0;
    const restoreRead = patchBuiltin(fs, 'createReadStream', (original, target, options) => {
      if (target === t.workFile || String(target).startsWith(`${t.workFile}.restore.`)) {
        reads += 1;
      }
      return original(target, options);
    });
    try {
      await assert.rejects(
        restoreFromFile(t, src, restoredSha, staleCurrent),
        (e) => e.code === 'restore-current-changed',
      );
      assert.equal(reads, 2, '临时文件与当前草稿各核对一次，不重试');
      assert.equal(await readFile(t.workFile, 'utf8'), 'external-edit', '外部修改后的草稿不被覆盖');
      assert.equal(t.draftHash, staleCurrent);
      assert.equal(
        (await readdir(path.dirname(t.workFile))).some((n) => n.includes('.restore.')),
        false,
        '中止后清理临时文件',
      );

      assert.equal(await restoreFromFile(t, src, restoredSha, sha('external-edit')), restoredSha);
      assert.equal(await readFile(t.workFile, 'utf8'), 'restored-content');
      assert.equal(t.draftHash, restoredSha);
    } finally {
      restoreRead();
    }
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});
