// T03：受管 OfficeCLI 版本安装、激活、回退、状态查询的单元测试。
// 全部使用注入的假下载器/假进程，不访问公网、不真正执行外部二进制。
import test, { mock } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, rm, writeFile, chmod } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import fs from 'node:fs';
import { syncBuiltinESMExports } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { createHash } from 'node:crypto';
import { createRuntime, SMOKE_TIMEOUT_MS } from '../lib/src/core/runtime.js';

const PE_X64 = (() => {
  const b = Buffer.alloc(2048, 0x5a);
  b[0] = 0x4d;
  b[1] = 0x5a;
  b.writeUInt32LE(0x80, 0x3c);
  b[0x80] = 0x50;
  b[0x81] = 0x45;
  b.writeUInt16LE(0x8664, 0x84);
  return b;
})();

const sha = (b) => createHash('sha256').update(b).digest('hex');

async function tempHome() {
  return mkdtemp(path.join(os.tmpdir(), 'dsh-runtime-test-'));
}

async function observeRuntimeIO(fn, { denyListing = false } = {}) {
  const streams = mock.method(fs, 'createReadStream');
  const listing = mock.method(fs.promises, 'readdir');
  if (denyListing)
    listing.mock.mockImplementation(async () => {
      throw Object.assign(new Error('EACCES'), { code: 'EACCES' });
    });
  syncBuiltinESMExports();
  try {
    const result = await fn();
    const files = streams.mock.calls.map((call) => call.arguments[0]);
    return { result, files, listings: listing.mock.callCount() };
  } finally {
    listing.mock.restore();
    streams.mock.restore();
    syncBuiltinESMExports();
  }
}

function fakeDownloader({ version = '1.0.166', failSmoke = new Set(), pay = PE_X64, payFor } = {}) {
  const state = { latestCalls: 0, downloads: [], smokeCalls: 0 };
  const downloader = {
    async latest() {
      state.latestCalls += 1;
      return version;
    },
    async download(source, ver, asset, dir, signal) {
      state.downloads.push({ source, version: ver, asset, dir });
      if (signal?.aborted) throw Object.assign(new Error('aborted'), { name: 'AbortError' });
      await mkdir(dir, { recursive: true });
      const tempPath = path.join(dir, `.part.test.${state.downloads.length}`);
      const payload = payFor ? payFor(ver) : pay;
      await writeFile(tempPath, payload);
      if (!failSmoke.has(ver)) {
        // 正常版本由外层 smoke 校验
      }
      return {
        tempPath,
        source: source || 'https://d.officecli.ai',
        asset,
        sha256: sha(payload),
        size: payload.length,
      };
    },
  };
  return { downloader, state };
}

const baseDeps = (downloader, extra = {}) => ({
  downloader,
  platform: 'win32',
  arch: 'x64',
  env: {},
  now: () => new Date('2026-12-26T10:00:00Z'),
  runVersion: async (bin, ver) => ({ ok: true, output: `officecli ${ver}` }),
  ...extra,
});

test('配置未知字段在读取设置之前拒绝', async (t) => {
  const home = await tempHome();
  try {
    const rt = createRuntime(home, baseDeps(fakeDownloader().downloader));
    const reads = t.mock.method(fs.promises, 'readFile');
    syncBuiltinESMExports();
    try {
      await assert.rejects(rt.configure({ executable: 'x' }), { code: 'invalid-setting' });
      assert.equal(reads.mock.callCount(), 0);
    } finally {
      reads.mock.restore();
      syncBuiltinESMExports();
    }
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});

test('安装激活读取冒烟期间另一个实例已保存的偏好，回退也不丢失设置', async () => {
  const home = await tempHome();
  try {
    const { downloader } = fakeDownloader();
    const other = createRuntime(home, baseDeps(downloader));
    await other.install('1.0.166');
    const prefs = { previewBackend: 'html', cleanupMode: 'off' };
    const installer = createRuntime(
      home,
      baseDeps(downloader, {
        async runVersion(_bin, version) {
          await other.configure(prefs);
          return { ok: true, output: `officecli ${version}` };
        },
      }),
    );
    await installer.install('1.0.167');
    const saved = await other.readSettings();
    assert.equal(saved.runtimeVersion, '1.0.167');
    assert.equal(saved.cleanupMode, prefs.cleanupMode);
    assert.equal(saved.previewBackend, prefs.previewBackend);
    // 回退使用没有配置写入钩子的实例，避免测试替身自行补回丢失的偏好。
    await other.rollback('1.0.166');
    assert.deepEqual(await other.readSettings(), { ...saved, runtimeVersion: '1.0.166' });
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});

test('新版本冒烟失败，旧版本仍可执行；现有版本被改会被拒绝', async () => {
  const home = await tempHome();
  try {
    const { downloader, state } = fakeDownloader();
    const rt = createRuntime(home, baseDeps(downloader));
    const first = await rt.install('1.0.166');
    assert.equal(first.version, '1.0.166');
    assert.equal((await rt.status()).settings.runtimeVersion, '1.0.166');
    assert.equal(state.downloads.length, 1);
    assert.ok(first.path.endsWith('officecli.exe'));

    // 新版本冒烟失败：旧版本仍可执行并保持激活
    const bad = fakeDownloader({
      version: '1.0.167',
      failSmoke: new Set(['1.0.167']),
      payFor: (v) => (v === '1.0.167' ? PE_X64 : PE_X64),
    });
    const rt2 = createRuntime(
      home,
      baseDeps(bad.downloader, {
        runVersion: async (bin, ver) => ({ ok: ver !== '1.0.167', output: 'bad version' }),
      }),
    );
    await assert.rejects(rt2.install('1.0.167'), (e) => /冒烟|版本/.test(e.message));
    assert.equal((await rt2.status()).settings.runtimeVersion, '1.0.166');
    const old = await rt.resolve('dsh');
    assert.equal(old.version, '1.0.166');
    assert.ok(existsSync(old.path));

    // 篡改现有版本二进制后回退/解析必须拒绝
    await writeFile(first.path, Buffer.concat([PE_X64, Buffer.from('x')]));
    const damaged = await rt.status();
    assert.equal(damaged.effective, null);
    assert.match(damaged.guide, /配置版本 1\.0\.166 不可用/);
    await assert.rejects(rt.resolve('dsh'), (e) => /哈希|校验|篡改/.test(e.message));
    await assert.rejects(rt.rollback('1.0.166'));
    assert.equal(SMOKE_TIMEOUT_MS, 5000);
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});

test('受管安装与回退冒烟只接受精确版本输出', async () => {
  const home = await tempHome();
  try {
    const ambiguousProbes = [
      [true, '1.0.166-rc1'],
      [true, 'officecli 1.0.166-rc1'],
      [true, '诊断：期望 1.0.166，但进程启动失败'],
      [true, 'officecli v1.0.166\n警告：更新检查失败'],
      [false, '1.0.166'],
    ];
    for (const [ok, output] of ambiguousProbes) {
      const rt = createRuntime(
        home,
        baseDeps(fakeDownloader().downloader, {
          runVersion: async () => ({ ok, output }),
        }),
      );
      await assert.rejects(rt.install('1.0.166'), (e) => e.code === 'smoke-failed');
      assert.equal((await rt.readSettings()).runtimeVersion, '');
      assert.equal(existsSync(path.join(home, 'runtime', '1.0.166')), false);
    }

    const good = createRuntime(home, baseDeps(fakeDownloader().downloader));
    assert.equal((await good.install('1.0.166')).version, '1.0.166');
    assert.equal((await good.install('1.0.167')).version, '1.0.167');

    for (const [ok, output] of ambiguousProbes) {
      const bad = createRuntime(
        home,
        baseDeps(fakeDownloader().downloader, {
          runVersion: async () => ({ ok, output }),
        }),
      );
      await assert.rejects(bad.rollback('1.0.166'), (e) => e.code === 'smoke-failed');
      assert.equal((await bad.readSettings()).runtimeVersion, '1.0.167');
    }
    const back = await good.rollback('1.0.166');
    assert.equal(back.version, '1.0.166');
    assert.equal((await good.readSettings()).runtimeVersion, '1.0.166');
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});

async function installedPair(t) {
  const home = await tempHome();
  t.after(() => rm(home, { recursive: true, force: true }));
  const rt = createRuntime(home, baseDeps(fakeDownloader().downloader));
  const older = await rt.install('1.0.166');
  const current = await rt.install('1.0.167');
  return { rt, older, current };
}

test('readSettings 只读最新设置，不枚举目录或校验二进制', async (t) => {
  const { rt } = await installedPair(t);
  const settings = await rt.configure({ cleanupMode: 'on', previewBackend: 'html' });
  const { result, files, listings } = await observeRuntimeIO(() => rt.readSettings());
  assert.deepEqual(result, settings);
  assert.equal(listings, 0);
  assert.deepEqual(files, []);
});

test('status 同一请求每个版本只校验一次且不跨请求缓存', async (t) => {
  const { rt, older, current } = await installedPair(t);
  for (const selected of [current, older]) {
    if (selected === older) await rt.rollback(older.version);
    const { result, files } = await observeRuntimeIO(() => rt.status());
    assert.deepEqual(result.effective, selected);
    assert.deepEqual(
      result.installed.map((entry) => entry.version),
      [older.version, current.version],
    );
    assert.equal(files.at(-1), selected.path, '生效版本仍在最后校验');
    assert.deepEqual(files.sort(), [older.path, current.path]);
  }
});

test('status 损坏的配置版本只尝试一次并保留不可用诊断', async (t) => {
  const { rt, older, current } = await installedPair(t);
  const corrupt = await readFile(current.path);
  corrupt[corrupt.length - 1] ^= 0xff;
  await writeFile(current.path, corrupt);
  const { result, files } = await observeRuntimeIO(() => rt.status());
  assert.equal(result.effective, null);
  assert.match(result.guide, /配置版本 1\.0\.167 不可用/);
  assert.deepEqual(
    result.installed.map((entry) => entry.version),
    [older.version],
  );
  assert.deepEqual(files, [older.path, current.path]);
});

test('status 枚举运行时失败仍直接核实配置版本', async (t) => {
  const { rt, current } = await installedPair(t);
  const { result, files } = await observeRuntimeIO(() => rt.status(), { denyListing: true });
  assert.deepEqual(result.effective, current);
  assert.match(result.guide, /已就绪：OfficeCLI 1\.0\.167/);
  assert.deepEqual(result.installed, []);
  assert.deepEqual(files, [current.path]);
});

test('同根双实例：取消等待同版安装者不破坏下载中实例且保留目录内容', async () => {
  const home = await tempHome();
  try {
    const { downloader, state } = controlledDownloader();
    const versionDir = path.join(home, 'runtime', '1.0.167');
    await mkdir(versionDir, { recursive: true });
    const sentinel = path.join(versionDir, 'sentinel.txt');
    await writeFile(sentinel, 'keep');

    const rtA = createRuntime(home, baseDeps(downloader));
    const rtB = createRuntime(home, baseDeps(downloader));
    const aP = rtA.install('1.0.167');
    const entryA = await waitFor(() => state.pending[0], 'A 下载开始');

    const abortB = new AbortController();
    const bP = rtB.install('1.0.167', abortB.signal);
    await waitFor(() => state.pending.length > 1, 'B 是否进入下载', 300).catch(() => undefined);
    abortB.abort();

    await assert.rejects(bP, (e) => e.code === 'aborted');
    assert.equal(state.pending.length, 1, 'B 不得进入下载');

    await entryA.finish();
    const a = await aP;
    assert.equal(a.version, '1.0.167');
    assert.equal((await rtA.resolve('dsh')).version, '1.0.167');
    assert.equal(existsSync(sentinel), true, '取消的 B 不得清理 A 的目录内容');
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});

test('同根双实例：等待同版安装成功的等待者复用结果且只下载一次', async () => {
  const home = await tempHome();
  try {
    const { downloader, state } = controlledDownloader();
    const rtA = createRuntime(home, baseDeps(downloader));
    const rtB = createRuntime(home, baseDeps(downloader));
    const aP = rtA.install('1.0.167');
    const entryA = await waitFor(() => state.pending[0], 'A 下载开始');
    let bDone = false;
    const bP = rtB.install('1.0.167').then(
      (value) => {
        bDone = true;
        return value;
      },
      (err) => {
        bDone = true;
        throw err;
      },
    );
    await waitFor(() => state.pending.length > 1, 'B 是否进入下载', 300).catch(() => undefined);

    await entryA.finish();
    const a = await aP;
    assert.equal(a.version, '1.0.167');

    await waitFor(() => bDone || state.pending.length > 1, '等待 B 复用或误入下载', 1000);
    assert.equal(state.pending.length, 1, '等待者成功复用只下载一次');
    const b = await bP;
    assert.equal(b.version, '1.0.167');
    assert.equal((await rtB.resolve('dsh')).version, '1.0.167');
    assert.equal(state.pending.length, 1, '等待者不得再次下载');
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});

test('校验已装版本期间取消：不得写入激活设置', async () => {
  const home = await tempHome();
  const originalStream = fs.createReadStream;
  try {
    const fd = fakeDownloader();
    const rt = createRuntime(home, baseDeps(fd.downloader));
    await rt.install('1.0.167');
    await rt.install('1.0.166');
    assert.equal((await rt.status()).settings.runtimeVersion, '1.0.166');

    const bin167 = path.resolve(path.join(home, 'runtime', '1.0.167', 'officecli.exe'));
    const abortC = new AbortController();
    const streams = [];
    const readMock = mock.method(fs, 'createReadStream', (target, ...rest) => {
      const stream = originalStream(target, ...rest);
      if (path.resolve(String(target)) === bin167) {
        streams.push(stream);
        abortC.abort();
      }
      return stream;
    });
    syncBuiltinESMExports();
    try {
      await assert.rejects(rt.install('1.0.167', abortC.signal), (e) => e.code === 'aborted');
      assert.equal(streams.length, 1);
      assert.equal(streams[0].closed, true);
      assert.equal(streams[0].bytesRead, 0, '取消后不应继续读取已装二进制');
    } finally {
      readMock.mock.restore();
      syncBuiltinESMExports();
    }
    assert.equal((await rt.status()).settings.runtimeVersion, '1.0.166');
    assert.equal((await rt.resolve('dsh')).version, '1.0.166');
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});

test('同版本并发去重；已有安装幂等；无安装时零网络', async () => {
  const home = await tempHome();
  try {
    // 无安装状态查询不联网
    const idle = fakeDownloader();
    const rtIdle = createRuntime(home, baseDeps(idle.downloader));
    const st = await rtIdle.status();
    assert.equal(idle.state.latestCalls, 0);
    assert.equal(idle.state.downloads.length, 0);
    assert.equal(st.settings.runtimeVersion, '');
    assert.ok(st.guide && st.guide.includes('runtime install'));
    await assert.rejects(rtIdle.resolve('dsh'), (e) => e.code === 'runtime-missing');

    // 同版并发只下载一次
    const fd = fakeDownloader();
    const rt = createRuntime(home, baseDeps(fd.downloader));
    const [a, b] = await Promise.all([rt.install('1.0.166'), rt.install('1.0.166')]);
    assert.equal(a.path, b.path);
    assert.equal(fd.state.downloads.length, 1);

    // 已安装后再 install 不重复下载
    await rt.install('1.0.166');
    assert.equal(fd.state.downloads.length, 1);

    // 未指定版本走 latest，且仅主动调用 install() 时发生
    const fd2 = fakeDownloader({ version: '1.0.167' });
    const rt2 = createRuntime(home, baseDeps(fd2.downloader));
    const latest = await rt2.install();
    assert.equal(latest.version, '1.0.167');
    assert.equal(fd2.state.latestCalls, 1);
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});

test('check/rollback/configure 与 MCP 离线查找规则', async () => {
  const home = await tempHome();
  const binDir = await mkdtemp(path.join(os.tmpdir(), 'dsh-path-test-'));
  try {
    const fd = fakeDownloader();
    const rt = createRuntime(home, baseDeps(fd.downloader));
    await rt.install('1.0.166');
    const checked = await rt.check();
    assert.equal(checked, '1.0.166');
    assert.equal(fd.state.latestCalls, 1);

    // configure 校验设置键与取值，原子写入 settings.json
    const next = await rt.configure({
      cleanupMode: 'on',
      previewBackend: 'libreoffice',
      binarySource: '',
    });
    assert.equal(next.cleanupMode, 'on');
    const disk = JSON.parse(await readFile(path.join(home, 'settings.json'), 'utf8'));
    assert.equal(disk.previewBackend, 'libreoffice');
    await assert.rejects(rt.configure({ binarySource: 'ftp://bad' }));
    await assert.rejects(rt.configure({ cleanupMode: 'nope' }));
    await assert.rejects(rt.configure({ officecliPath: 'C:/x.exe' })); // 不允许写可执行路径

    // 安装新版本后回退
    const fd2 = fakeDownloader({ version: '1.0.177' });
    const rt2 = createRuntime(home, baseDeps(fd2.downloader));
    await rt2.install('1.0.177');
    assert.equal((await rt2.status()).settings.runtimeVersion, '1.0.177');
    const back = await rt2.rollback('1.0.166');
    assert.equal(back.version, '1.0.166');
    await assert.rejects(rt2.rollback('9.9.9'), (e) => e.code === 'not-installed');

    // DSH 模式不读 PATH；显式路径优先
    const sys = path.join(binDir, process.platform === 'win32' ? 'officecli.exe' : 'officecli');
    await writeFile(sys, PE_X64);
    await chmod(sys, 0o755);
    const env = { PATH: binDir, ...(process.platform === 'win32' ? { Path: binDir } : {}) };
    const rtPath = createRuntime(home, baseDeps(fd.downloader, { env }));
    const explicit = await rtPath.resolve('dsh', sys);
    assert.equal(explicit.path, sys);
    for (const [ok, output, expected] of [
      [true, 'OfficeCLI v1.0.166\r\n', '1.0.166'],
      [true, '1.0.166-rc1', 'unknown'],
      [false, '1.0.166', 'unknown'],
    ]) {
      const probe = createRuntime(
        home,
        baseDeps(fd.downloader, {
          env,
          runVersion: async () => ({ ok, output }),
        }),
      );
      assert.equal((await probe.resolve('dsh', sys)).version, expected);
    }

    // 显式路径无效必须报错，不回退
    await assert.rejects(rtPath.resolve('dsh', path.join(binDir, 'missing.exe')));

    // MCP 无已装版本时可用 PATH 中的原生二进制；DSH 不行
    const emptyHome = await tempHome();
    try {
      const rtMcp = createRuntime(emptyHome, baseDeps(fd.downloader, { env }));
      const found = await rtMcp.resolve('mcp');
      assert.equal(found.path, sys);
      const rtDsh = createRuntime(emptyHome, baseDeps(fd.downloader, { env }));
      await assert.rejects(rtDsh.resolve('dsh'), (e) => e.code === 'runtime-missing');
    } finally {
      await rm(emptyHome, { recursive: true, force: true });
    }

    // 低于基线 1.0.166 给出升级建议
    const lowFd = fakeDownloader({ version: '1.0.100' });
    const lowHome = await tempHome();
    try {
      const low = createRuntime(lowHome, baseDeps(lowFd.downloader));
      await low.install('1.0.100');
      const status = await low.status();
      assert.ok(status.guide.includes('升级'));
    } finally {
      await rm(lowHome, { recursive: true, force: true });
    }
  } finally {
    await rm(home, { recursive: true, force: true });
    await rm(binDir, { recursive: true, force: true });
  }
});

test('MCP 的 PATH 查找跳过探测失败候选并使用精确版本', async () => {
  const home = await tempHome();
  const badDir = await mkdtemp(path.join(os.tmpdir(), 'dsh-path-bad-'));
  const goodDir = await mkdtemp(path.join(os.tmpdir(), 'dsh-path-good-'));
  try {
    const exe = process.platform === 'win32' ? 'officecli.exe' : 'officecli';
    const bad = path.join(badDir, exe);
    const good = path.join(goodDir, exe);
    await writeFile(bad, PE_X64);
    await writeFile(good, PE_X64);
    await chmod(bad, 0o755);
    await chmod(good, 0o755);
    const env = { PATH: [badDir, goodDir].join(path.delimiter) };
    let probes = 0;
    const rt = createRuntime(
      home,
      baseDeps(fakeDownloader().downloader, {
        env,
        runVersion: async () => {
          probes += 1;
          if (probes === 1) return { ok: false, output: '诊断：期望 1.0.166，但进程退出失败' };
          return { ok: true, output: 'OfficeCLI v1.0.166\r\n' };
        },
      }),
    );
    const found = await rt.resolve('mcp');
    assert.equal(found.path, good);
    assert.equal(found.version, '1.0.166');
    assert.equal(probes, 2);
  } finally {
    await rm(home, { recursive: true, force: true });
    await rm(badDir, { recursive: true, force: true });
    await rm(goodDir, { recursive: true, force: true });
  }
});

/** 可暂停等待、由测试控制何时完成/中止的假下载器（透传 PauseToken 观察暂停状态）。 */
function controlledDownloader() {
  const state = { pending: [] };
  const downloader = {
    async latest() {
      return '1.0.167';
    },
    download(source, version, asset, dir, signal, pause, onProgress) {
      return new Promise((resolve, reject) => {
        const entry = {
          version,
          dir,
          pause,
          signal,
          settled: false,
          report: (downloaded, total) => onProgress?.({ downloaded, total }),
        };
        const abortErr = () =>
          Object.assign(new Error('OfficeCLI 下载已被取消'), {
            name: 'AbortError',
            code: 'aborted',
          });
        const onAbort = () => {
          if (entry.settled) return;
          entry.settled = true;
          reject(abortErr());
        };
        if (signal.aborted) {
          onAbort();
          return;
        }
        signal.addEventListener('abort', onAbort, { once: true });
        entry.finish = async () => {
          if (entry.settled) return;
          entry.settled = true;
          signal.removeEventListener('abort', onAbort);
          await mkdir(dir, { recursive: true });
          const tempPath = path.join(dir, '.part.controlled');
          await writeFile(tempPath, PE_X64);
          if (signal.aborted) {
            await rm(tempPath, { force: true });
            reject(abortErr());
            return;
          }
          resolve({
            tempPath,
            source: source || 'https://www.example.test',
            asset,
            sha256: sha(PE_X64),
            size: PE_X64.length,
          });
        };
        state.pending.push(entry);
      });
    },
  };
  return { downloader, state };
}

async function waitFor(predicate, label, timeoutMs = 2000) {
  const started = Date.now();
  for (;;) {
    const value = await predicate();
    if (value) return value;
    if (Date.now() - started > timeoutMs) throw new Error(`等待超时：${label}`);
    await new Promise((resolve) => setTimeout(resolve, 5));
  }
}

test('暂停/继续下载：状态反映暂停并保留任务，恢复后正常完成安装', async () => {
  const home = await tempHome();
  try {
    const { downloader, state } = controlledDownloader();
    const rt = createRuntime(home, baseDeps(downloader));
    const installP = rt.install('1.0.167');
    const entry = await waitFor(() => state.pending[0], '下载开始');
    assert.deepEqual((await rt.status()).progress, {
      version: '1.0.167',
      active: true,
      paused: false,
      pausable: true,
      downloaded: 0,
      total: null,
      bytesPerSecond: null,
    });
    assert.equal(entry.pause.isPaused(), false);

    assert.deepEqual(await rt.pauseInstall(), { version: '1.0.167', changed: true });
    assert.equal(entry.pause.isPaused(), true);
    const paused = await rt.status();
    assert.deepEqual(paused.progress, {
      version: '1.0.167',
      active: true,
      paused: true,
      pausable: true,
      downloaded: 0,
      total: null,
      bytesPerSecond: null,
    });
    // 重复暂停幂等
    assert.deepEqual(await rt.pauseInstall(), { version: '1.0.167', changed: false });

    // 暂停后可等待恢复，取消信号会拒绝等待
    const resumed = entry.pause.waitUntilResumed(new AbortController().signal);
    await rt.resumeInstall();
    await resumed;
    assert.equal(entry.pause.isPaused(), false);
    assert.equal((await rt.status()).progress.paused, false);
    await assert.rejects(rt.resumeInstall(), (e) => e.code === 'not-paused');

    await entry.finish();
    const binary = await installP;
    assert.equal(binary.version, '1.0.167');
    const done = await rt.status();
    assert.equal(done.progress, null);
    assert.equal(done.settings.runtimeVersion, '1.0.167');
    assert.ok(existsSync(binary.path));
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});

test('下载进度与速度：累计字节、暂停清零速度、恢复与进度回退按新样本计算', async () => {
  const home = await tempHome();
  try {
    let nowMs = 0;
    const { downloader, state } = controlledDownloader();
    const rt = createRuntime(home, baseDeps(downloader, { clock: () => nowMs }));
    const installP = rt.install('1.0.167');
    const entry = await waitFor(() => state.pending[0], '下载开始');

    nowMs = 1000;
    entry.report(512, PE_X64.length);
    let progress = (await rt.status()).progress;
    assert.equal(progress.downloaded, 512);
    assert.equal(progress.total, PE_X64.length);
    assert.equal(progress.bytesPerSecond, null, '单个采样点不出速度');

    nowMs = 2000;
    entry.report(1536, PE_X64.length);
    progress = (await rt.status()).progress;
    assert.equal(progress.downloaded, 1536);
    assert.equal(progress.bytesPerSecond, 1024, '1 秒写入 1024 字节即 1024 B/s');

    // 暂停：保留已下载字节与总大小，速度不再给出
    await rt.pauseInstall();
    progress = (await rt.status()).progress;
    assert.equal(progress.paused, true);
    assert.equal(progress.downloaded, 1536);
    assert.equal(progress.total, PE_X64.length);
    assert.equal(progress.bytesPerSecond, null);

    // 恢复：清空旧样本，首个采样点不直接给出速度
    nowMs = 2500;
    await rt.resumeInstall();
    entry.report(1536, PE_X64.length);
    progress = (await rt.status()).progress;
    assert.equal(progress.paused, false);
    assert.equal(progress.bytesPerSecond, null, '恢复后首个采样点不出速度');

    // 服务端忽略 Range 从头重下：进度回退时旧样本作废，不产生负速度
    nowMs = 3000;
    entry.report(256, PE_X64.length);
    progress = (await rt.status()).progress;
    assert.equal(progress.downloaded, 256);
    assert.equal(progress.bytesPerSecond, null, '进度回退后旧样本作废');

    nowMs = 3500;
    entry.report(768, PE_X64.length);
    progress = (await rt.status()).progress;
    assert.equal(progress.bytesPerSecond, 1024, '重下后按新样本计算速度');

    await entry.finish();
    const binary = await installP;
    assert.equal(binary.version, '1.0.167');
    assert.equal((await rt.status()).progress, null);
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});

test('启用阶段不可暂停；取消等待冒烟结束并回滚未启用版本', async () => {
  const home = await tempHome();
  try {
    // 先装好旧版本作为基线
    const baseline = fakeDownloader({ version: '1.0.166' });
    const rt0 = createRuntime(home, baseDeps(baseline.downloader));
    await rt0.install('1.0.166');

    const { downloader, state } = controlledDownloader();
    let releaseSmoke;
    const smokeGate = new Promise((resolve) => {
      releaseSmoke = resolve;
    });
    let smokeCalls = 0;
    const rt = createRuntime(
      home,
      baseDeps(downloader, {
        runVersion: async (bin, ver) => {
          smokeCalls += 1;
          await smokeGate;
          return { ok: true, output: `officecli ${ver}` };
        },
      }),
    );
    const installP = rt.install('1.0.167');
    const entry = await waitFor(() => state.pending[0], '下载开始');
    await entry.finish();
    await waitFor(() => smokeCalls === 1, '进入冒烟阶段');

    const activating = await rt.status();
    assert.deepEqual(activating.progress, {
      version: '1.0.167',
      active: true,
      paused: false,
      pausable: false,
      downloaded: PE_X64.length,
      total: PE_X64.length,
      bytesPerSecond: null,
    });
    await assert.rejects(rt.pauseInstall(), (e) => e.code === 'not-pausable');

    const cancelP = rt.cancelInstall();
    releaseSmoke();
    const cancelled = await cancelP;
    assert.deepEqual(cancelled, { version: '1.0.167', completed: false });
    await assert.rejects(installP, (e) => e.code === 'aborted');

    const after = await rt.status();
    assert.equal(after.progress, null);
    assert.equal(after.settings.runtimeVersion, '1.0.166');
    assert.equal(after.effective?.version, '1.0.166');
    assert.equal(existsSync(path.join(home, 'runtime', '1.0.167')), false, '取消后新目录必须清理');
    assert.equal(existsSync(path.join(home, 'runtime', '1.0.166', 'officecli.exe')), true);
    await assert.rejects(rt.pauseInstall(), (e) => e.code === 'no-active-install');
    await assert.rejects(rt.resumeInstall(), (e) => e.code === 'no-active-install');
    await assert.rejects(rt.cancelInstall(), (e) => e.code === 'no-active-install');
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});

test('下载中或暂停中取消：等待清理完成、拒绝 aborted、不留目录且可重复请求报错', async () => {
  for (const whilePaused of [false, true]) {
    const home = await tempHome();
    try {
      const { downloader, state } = controlledDownloader();
      const rt = createRuntime(home, baseDeps(downloader));
      const installP = rt.install('1.0.167');
      await waitFor(() => state.pending[0], '下载开始');
      if (whilePaused) {
        await rt.pauseInstall();
        assert.equal((await rt.status()).progress.paused, true);
      }
      const cancelled = await rt.cancelInstall();
      assert.deepEqual(cancelled, { version: '1.0.167', completed: false });
      await assert.rejects(installP, (e) => e.code === 'aborted');
      assert.equal((await rt.status()).progress, null);
      assert.equal((await rt.status()).settings.runtimeVersion, '');
      assert.equal(existsSync(path.join(home, 'runtime', '1.0.167')), false);
      if (whilePaused) {
        assert.equal(state.pending[0].pause.isPaused(), false, '取消必须解除暂停并唤醒等待者');
      }
      await assert.rejects(rt.cancelInstall(), (e) => e.code === 'no-active-install');
      await assert.rejects(rt.pauseInstall(), (e) => e.code === 'no-active-install');
      await assert.rejects(rt.resumeInstall(), (e) => e.code === 'no-active-install');
    } finally {
      await rm(home, { recursive: true, force: true });
    }
  }
});
