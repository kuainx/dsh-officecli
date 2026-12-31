// 下载哈希回归：.part 关闭后流式 SHA256；计算异常最多 3 次，哈希故障不换源，取消安全。
import test, { mock } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import fs from 'node:fs';
import { mkdtemp, readdir, rm } from 'node:fs/promises';
import { syncBuiltinESMExports } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { Readable } from 'node:stream';
import { createDownloader } from '../lib/src/core/download.js';

const MiB = 1024 * 1024;
const WIN_X64 = 'officecli-win-x64.exe';
const sha256 = (buf) => createHash('sha256').update(buf).digest('hex');

function makePe() {
  const buf = Buffer.alloc(MiB + 8192, 0x5a);
  buf.write('MZ', 0, 'latin1');
  buf.writeUInt32LE(0x80, 0x3c);
  buf.write('PE\0\0', 0x80, 'latin1');
  buf.writeUInt16LE(0x8664, 0x84);
  return buf;
}

const fakeRes = (body) => ({ status: 200, headers: {}, body, text: async () => String(body) });

function makeFetch(pe, requests, manifestHash = sha256(pe)) {
  return async (url) => {
    requests.push(String(url));
    return String(url).endsWith('/SHA256SUMS')
      ? fakeRes(`${manifestHash}  ${WIN_X64}\n`)
      : fakeRes(pe);
  };
}

function withDir(fn) {
  return mkdtemp(path.join(os.tmpdir(), 'dsh-hash-dl-')).then((dir) =>
    fn(dir).finally(() => rm(dir, { recursive: true, force: true })),
  );
}

function mockRead(handler) {
  const calls = [];
  const real = fs.createReadStream;
  const spy = mock.method(fs, 'createReadStream', (...args) => {
    calls.push(args);
    return handler(calls.length, real, args);
  });
  syncBuiltinESMExports();
  return { calls, restore: () => (spy.mock.restore(), syncBuiltinESMExports()) };
}

const downloadWith = (fetchLike, dir, signal = new AbortController().signal) =>
  createDownloader({ fetchLike, env: {} }).download('', '1.0.166', WIN_X64, dir, signal);

function assertFirstSourceOnly(requests) {
  assert.equal(requests.length, 2, '只允许首源清单与资产各一次请求');
  assert.ok(requests.every((url) => new URL(url).host === 'd.officecli.ai'));
}

function withDownload(handler, fn) {
  return withDir(async (dir) => {
    const pe = makePe();
    const requests = [];
    const m = mockRead(handler);
    try {
      return await fn({ dir, pe, requests, m });
    } finally {
      m.restore();
    }
  });
}

test('前两次 .part 流读取失败后第三次成功', async () => {
  await withDownload(
    (n, real, args) => {
      if (n <= 2) throw Object.assign(new Error('local hash fault'), { code: 'ECONNRESET' });
      return real.apply(fs, args);
    },
    async ({ dir, pe, requests, m }) => {
      const out = await downloadWith(makeFetch(pe, requests), dir);
      assert.equal(out.sha256, sha256(pe));
      assert.equal(m.calls.length, 3);
      assertFirstSourceOnly(requests);
      assert.deepEqual(await readdir(dir), [path.basename(out.tempPath)]);
    },
  );
});

test('哈希三次失败（网络型错误码）不换源、不嵌套重试、清理 .part', async () => {
  await withDownload(
    () => {
      throw Object.assign(new Error('local hash fault'), { code: 'ECONNRESET' });
    },
    async ({ dir, pe, requests, m }) => {
      await assert.rejects(
        downloadWith(makeFetch(pe, requests), dir),
        (err) => err.code === 'hash-failed' && /local hash fault/.test(err.message),
      );
      assert.equal(m.calls.length, 3, '本地哈希故障恰好尝试 3 次，不得换源后再次哈希');
      assertFirstSourceOnly(requests);
      assert.deepEqual(await readdir(dir), []);
    },
  );
});

test('摘要不符不重试：只读一次 .part、不换源、清理 .part', async () => {
  await withDownload(
    (_n, real, args) => real.apply(fs, args),
    async ({ dir, pe, requests, m }) => {
      await assert.rejects(
        downloadWith(makeFetch(pe, requests, sha256(Buffer.from('other-binary'))), dir),
        { code: 'checksum-mismatch' },
      );
      assert.equal(m.calls.length, 1);
      assertFirstSourceOnly(requests);
      assert.deepEqual(await readdir(dir), []);
    },
  );
});

test('哈希阶段取消：中断读取、不重试、不换源并清理 .part', async () => {
  let markStarted;
  const started = new Promise((resolve) => {
    markStarted = resolve;
  });
  await withDownload(
    (_n, _real, args) => {
      markStarted();
      let pushed = false;
      const stream = new Readable({
        read() {
          if (!pushed) {
            pushed = true;
            this.push('PARTIAL-');
          }
        },
      });
      args[1]?.signal?.addEventListener(
        'abort',
        () =>
          stream.destroy(
            Object.assign(new Error('stream aborted'), { name: 'AbortError', code: 'ABORT_ERR' }),
          ),
        { once: true },
      );
      return stream;
    },
    async ({ dir, pe, requests, m }) => {
      const controller = new AbortController();
      const pending = downloadWith(makeFetch(pe, requests), dir, controller.signal);
      await started;
      controller.abort();
      await assert.rejects(pending, (err) => err.code === 'aborted' || err.name === 'AbortError');
      assert.equal(m.calls.length, 1, '取消后不得重试哈希');
      assertFirstSourceOnly(requests);
      assert.deepEqual(await readdir(dir), []);
    },
  );
});
