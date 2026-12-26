// T03：受管 OfficeCLI 版本安装、激活、回退、状态查询的单元测试。
// 全部使用注入的假下载器/假进程，不访问公网、不真正执行外部二进制。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, readdir, rm, writeFile, chmod } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createHash } from 'node:crypto';
import { createRuntime, SMOKE_TIMEOUT_MS } from '../lib/src/core/runtime.js';

const PE_X64 = (() => {
  const b = Buffer.alloc(2048, 0x5a);
  b[0] = 0x4d; b[1] = 0x5a;
  b.writeUInt32LE(0x80, 0x3c);
  b[0x80] = 0x50; b[0x81] = 0x45;
  b.writeUInt16LE(0x8664, 0x84);
  return b;
})();

const sha = (b) => createHash('sha256').update(b).digest('hex');

async function tempHome() {
  return mkdtemp(path.join(os.tmpdir(), 'dsh-runtime-test-'));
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
      return { tempPath, source: source || 'https://d.officecli.ai', asset, sha256: sha(payload), size: payload.length };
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
    const rt2 = createRuntime(home, baseDeps(bad.downloader, {
      runVersion: async (bin, ver) => ({ ok: ver !== '1.0.167', output: 'bad version' }),
    }));
    await assert.rejects(rt2.install('1.0.167'), (e) => /冒烟|版本/.test(e.message));
    assert.equal((await rt2.status()).settings.runtimeVersion, '1.0.166');
    const old = await rt.resolve('dsh');
    assert.equal(old.version, '1.0.166');
    assert.ok(existsSync(old.path));

    // 篡改现有版本二进制后回退/解析必须拒绝
    await writeFile(first.path, Buffer.concat([PE_X64, Buffer.from('x')]));
    await assert.rejects(rt.resolve('dsh'), (e) => /哈希|校验|篡改/.test(e.message));
    await assert.rejects(rt.rollback('1.0.166'));
    assert.equal(SMOKE_TIMEOUT_MS, 5000);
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
    const next = await rt.configure({ cleanupMode: 'on', previewBackend: 'libreoffice', binarySource: '' });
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
