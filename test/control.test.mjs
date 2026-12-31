// T19：用户运维控制面（状态/安装/检查/更新/回退/检测/设置）测试。
import test from 'node:test';
import assert from 'node:assert/strict';
import { control } from '../lib/src/core/control.js';
import { OfficeCliError } from '../lib/src/core/errors.js';
import { mkdtemp, mkdir, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { createHash } from 'node:crypto';
import { createRuntime } from '../lib/src/core/runtime.js';

const BINARY = Buffer.alloc(2048, 0x5a);
const sha = (b) => createHash('sha256').update(b).digest('hex');

function runtimeDownloader({ version = '1.0.167' } = {}) {
  const state = { downloads: [] };
  const downloader = {
    async latest() {
      return version;
    },
    async download(source, ver, asset, dir) {
      state.downloads.push({ version: ver, dir });
      await mkdir(dir, { recursive: true });
      const tempPath = path.join(dir, `.part.control-test.${state.downloads.length}`);
      await writeFile(tempPath, BINARY);
      return {
        tempPath,
        source: source || 'https://www.example.test',
        asset,
        sha256: sha(BINARY),
        size: BINARY.length,
      };
    },
  };
  return { downloader, state };
}

const BACKENDS = [
  {
    backend: 'word-com',
    available: true,
    fidelity: 'native',
    detail: 'Word + Python + pywin32 + pdftoppm',
  },
  {
    backend: 'libreoffice',
    available: false,
    fidelity: 'libreoffice',
    detail: '未检测到 soffice',
    reason: '缺少 soffice',
  },
  {
    backend: 'html',
    available: true,
    fidelity: 'approximate-html',
    detail: '可用（officecli 1.0.166）',
  },
];

function makeRuntime(initial = {}) {
  const state = {
    current: '1.0.166',
    latest: '1.0.167',
    installed: ['1.0.166'],
    settings: {
      runtimeVersion: '1.0.166',
      cleanupMode: 'auto',
      previewBackend: 'auto',
      binarySource: '',
      ...initial.settings,
    },
    calls: [],
    installError: null,
    rollbackError: null,
    ...initial,
  };
  const rt = {
    home: 'C:/fake-home/officecli',
    async status() {
      state.calls.push({ op: 'status' });
      return {
        settings: { ...state.settings },
        installed: state.installed.map((version) => ({
          version,
          asset: 'officecli-win-x64.exe',
          source: 'https://d.officecli.ai',
          sha256: 'a'.repeat(64),
          size: 2048,
          installedAt: '2026-12-26T00:00:00.000Z',
          path: `C:/fake/runtime/${version}/officecli.exe`,
        })),
        effective: state.current
          ? {
              path: 'C:/fake/runtime/officecli.exe',
              version: state.current,
              asset: 'officecli-win-x64.exe',
            }
          : null,
        source: state.settings.binarySource || '默认（官方镜像优先，GitHub 兜底）',
        progress: state.progress ?? null,
        lastCheck: null,
        guide: state.current
          ? `已就绪：OfficeCLI ${state.current}。`
          : '尚未安装受管 OfficeCLI 运行时。请执行 `dsh-officecli runtime install`',
      };
    },
    async install(version) {
      state.calls.push({ op: 'install', version });
      if (state.installError) throw state.installError;
      const target = version ?? state.latest;
      if (!state.installed.includes(target)) state.installed.push(target);
      state.current = target;
      state.settings.runtimeVersion = target;
      return {
        path: `C:/fake/runtime/${target}/officecli.exe`,
        version: target,
        asset: 'officecli-win-x64.exe',
      };
    },
    async check() {
      state.calls.push({ op: 'check' });
      return state.latest;
    },
    async rollback(version) {
      state.calls.push({ op: 'rollback', version });
      if (state.rollbackError) throw state.rollbackError;
      if (!state.installed.includes(version)) {
        throw new OfficeCliError('not-installed', `未安装 OfficeCLI 版本 ${version}`);
      }
      state.current = version;
      state.settings.runtimeVersion = version;
      return {
        path: `C:/fake/runtime/${version}/officecli.exe`,
        version,
        asset: 'officecli-win-x64.exe',
      };
    },
    async configure(patch) {
      state.calls.push({ op: 'configure', patch: { ...patch } });
      state.settings = { ...state.settings, ...patch };
      return { ...state.settings };
    },
    async resolve() {
      return {
        path: 'C:/fake/runtime/officecli.exe',
        version: state.current ?? '1.0.166',
        asset: 'officecli-win-x64.exe',
      };
    },
    bundleDir(version) {
      return `C:/fake/runtime/${version}`;
    },
  };
  return { rt, state };
}

function makeProbe() {
  const calls = [];
  const probe = async (reset = false) => {
    calls.push(reset);
    return BACKENDS;
  };
  return { probe, calls };
}

test('运维控制面不暴露为 Agent 工具且状态不触发下载', async () => {
  const { rt, state } = makeRuntime();
  const { probe, calls } = makeProbe();
  const res = await control(rt, { action: 'status' }, { probe });
  assert.equal(res.ok, true);
  assert.match(res.text, /1\.0\.166/);
  assert.match(res.text, /word-com/);
  assert.match(res.text, /libreoffice/);
  assert.match(res.text, /html/);
  assert.equal(res.data.status.effective.version, '1.0.166');
  assert.equal(res.data.backends.length, 3);
  assert.deepEqual(calls, [false], '状态查询只做非重置探测');
  assert.deepEqual(
    state.calls.map((c) => c.op),
    ['status'],
    '状态查询不得触发下载/检查更新',
  );
});

test('失效配置不算当前版本，不覆盖同版或降级，但允许升级和首次安装', async () => {
  for (const latest of ['1.0.166', '1.0.99']) {
    const { rt, state } = makeRuntime({ current: null, installed: [], latest });
    const check = await control(rt, { action: 'check' });
    assert.equal(check.data.current, null);
    assert.match(check.text, /配置版本 1\.0\.166 不可用/);
    assert.doesNotMatch(check.text, /已是最新/);
    const update = await control(rt, { action: 'update' });
    assert.equal(update.ok, false);
    assert.equal(update.data.code, 'runtime-unavailable');
    assert.equal(
      state.calls.some((c) => c.op === 'install'),
      false,
    );
  }
  for (const runtimeVersion of ['', '1.0.166']) {
    const { rt, state } = makeRuntime({ current: null, installed: [] });
    state.settings.runtimeVersion = runtimeVersion;
    const result = await control(rt, { action: 'update' });
    assert.equal(result.data.updated, true);
    assert.equal(state.current, '1.0.167');
  }
});

test('自动更新按数字段比较，忽略构建后缀，无法比较时不安装', async () => {
  for (const latest of ['1.0.166-test.1', '1.0.166+build.2', '1.0.166.0', '1..167']) {
    const { rt, state } = makeRuntime({ latest });
    const result = await control(rt, { action: 'update' });
    assert.equal(
      state.calls.some((c) => c.op === 'install'),
      false,
    );
    if (latest === '1..167') assert.equal(result.data.code, 'invalid-version');
    else assert.equal(result.data.updated, false);
  }
});

test('install/check/update/rollback 共用运行时且 update 不自动降级', async () => {
  {
    const { rt, state } = makeRuntime();
    const { probe } = makeProbe();
    const res = await control(rt, { action: 'install', version: '1.0.167' }, { probe });
    assert.equal(res.ok, true);
    assert.match(res.text, /1\.0\.167/);
    assert.deepEqual(
      state.calls.filter((c) => c.op === 'install'),
      [{ op: 'install', version: '1.0.167' }],
    );
    assert.equal(res.data.status.effective.version, '1.0.167');
  }
  {
    const { rt, state } = makeRuntime();
    const { probe } = makeProbe();
    const res = await control(rt, { action: 'install' }, { probe });
    assert.equal(res.ok, true);
    assert.deepEqual(
      state.calls.filter((c) => c.op === 'install'),
      [{ op: 'install', version: undefined }],
    );
    assert.equal(res.data.status.effective.version, '1.0.167');
  }
  {
    const { rt, state } = makeRuntime();
    const { probe } = makeProbe();
    const res = await control(rt, { action: 'check' }, { probe });
    assert.equal(res.ok, true);
    assert.match(res.text, /1\.0\.167/);
    assert.equal(
      state.calls.some((c) => c.op === 'install'),
      false,
      '检查更新不得安装',
    );
    assert.ok(state.calls.some((c) => c.op === 'check'));
  }
  {
    // 最新版本更高：执行更新。
    const { rt, state } = makeRuntime();
    const { probe } = makeProbe();
    const res = await control(rt, { action: 'update' }, { probe });
    assert.equal(res.ok, true);
    assert.ok(state.calls.some((c) => c.op === 'check'));
    assert.deepEqual(
      state.calls.filter((c) => c.op === 'install'),
      [{ op: 'install', version: '1.0.167' }],
    );
    assert.equal(res.data.status.effective.version, '1.0.167');
  }
  {
    // 数字段比较：1.0.99 小于 1.0.166，不得按字符串或自动降级。
    const { rt, state } = makeRuntime({ latest: '1.0.99' });
    const { probe } = makeProbe();
    const res = await control(rt, { action: 'update' }, { probe });
    assert.equal(res.ok, true);
    assert.equal(
      state.calls.some((c) => c.op === 'install'),
      false,
      '较旧的最新版不得触发安装',
    );
    assert.match(res.text, /1\.0\.99/);
    assert.equal(res.data.status.effective.version, '1.0.166');
  }
  {
    const { rt, state } = makeRuntime({ latest: '1.0.166' });
    const { probe } = makeProbe();
    const res = await control(rt, { action: 'update' }, { probe });
    assert.equal(res.ok, true);
    assert.equal(
      state.calls.some((c) => c.op === 'install'),
      false,
      '相同版本不重复安装',
    );
  }
  {
    // 显式指定版本的 update 按用户意图安装。
    const { rt, state } = makeRuntime();
    const { probe } = makeProbe();
    const res = await control(rt, { action: 'update', version: '1.0.165' }, { probe });
    assert.equal(res.ok, true);
    assert.equal(
      state.calls.some((c) => c.op === 'check'),
      false,
    );
    assert.deepEqual(
      state.calls.filter((c) => c.op === 'install'),
      [{ op: 'install', version: '1.0.165' }],
    );
  }
  {
    const { rt, state } = makeRuntime({ installed: ['1.0.150', '1.0.166'] });
    const { probe } = makeProbe();
    const res = await control(rt, { action: 'rollback', version: '1.0.150' }, { probe });
    assert.equal(res.ok, true);
    assert.match(res.text, /1\.0\.150/);
    assert.deepEqual(
      state.calls.filter((c) => c.op === 'rollback'),
      [{ op: 'rollback', version: '1.0.150' }],
    );
    assert.equal(res.data.status.effective.version, '1.0.150');
  }
  {
    const { rt, state } = makeRuntime();
    const { probe } = makeProbe();
    const missing = await control(rt, { action: 'rollback' }, { probe });
    assert.equal(missing.ok, false);
    const unknown = await control(rt, { action: 'rollback', version: '9.9.9' }, { probe });
    assert.equal(unknown.ok, false);
    assert.match(unknown.text, /未安装/);
    assert.equal(
      state.calls.some((c) => c.op === 'rollback' && c.version === '9.9.9'),
      true,
    );
  }
});

test('probe 重置熔断并返回三级后端中文诊断', async () => {
  const { rt, state } = makeRuntime();
  const { probe, calls } = makeProbe();
  const res = await control(rt, { action: 'probe' }, { probe });
  assert.equal(res.ok, true);
  assert.deepEqual(calls, [true], '检测预览必须重置熔断');
  assert.equal(res.data.backends.length, 3);
  assert.match(res.text, /Word \+ Python/);
  assert.match(res.text, /未检测到 soffice/);
  assert.match(res.text, /不可用/);
  assert.equal(
    state.calls.some((c) => c.op === 'install'),
    false,
  );
});

test('settings 只允许清理模式/预览偏好/下载源，拒绝注入可执行路径与运行时字段', async () => {
  {
    const { rt, state } = makeRuntime();
    const { probe } = makeProbe();
    const patch = {
      cleanupMode: 'off',
      previewBackend: 'html',
      binarySource: 'https://mirror.example.com/officecli',
    };
    const res = await control(rt, { action: 'settings', patch }, { probe });
    assert.equal(res.ok, true);
    assert.deepEqual(
      state.calls.filter((c) => c.op === 'configure'),
      [{ op: 'configure', patch }],
    );
    assert.equal(res.data.settings.cleanupMode, 'off');
    assert.equal(res.data.settings.previewBackend, 'html');
    assert.equal(res.data.settings.binarySource, 'https://mirror.example.com/officecli');
  }
  {
    const { rt, state } = makeRuntime();
    const { probe } = makeProbe();
    const reset = await control(rt, { action: 'settings', patch: { binarySource: '' } }, { probe });
    assert.equal(reset.ok, true);
    assert.equal(state.calls.filter((c) => c.op === 'configure').length, 1);
  }
  for (const patch of [
    { runtimeVersion: '9.9.9' },
    { officecliPath: 'C:/evil/officecli.exe' },
    { pythonPath: 'C:/evil/python.exe' },
    { pdftoppmPath: 'C:/evil/pdftoppm.exe' },
    { sofficePath: 'C:/evil/soffice.exe' },
    { cleanupMode: 'never' },
    { previewBackend: 'native' },
    { binarySource: 7 },
  ]) {
    const { rt, state } = makeRuntime();
    const { probe } = makeProbe();
    const res = await control(rt, { action: 'settings', patch }, { probe });
    assert.equal(res.ok, false, `应拒绝设置 ${JSON.stringify(patch)}`);
    assert.equal(
      state.calls.some((c) => c.op === 'configure'),
      false,
      `非法设置不得写入：${JSON.stringify(patch)}`,
    );
  }
});

test('状态文本按大小展示下载进度与速度、暂停与校验阶段', async () => {
  const { probe } = makeProbe();
  {
    const { rt } = makeRuntime({
      progress: {
        version: '1.0.167',
        active: true,
        paused: false,
        pausable: true,
        downloaded: 1572864,
        total: 4194304,
        bytesPerSecond: 524288,
      },
    });
    const res = await control(rt, { action: 'status' }, { probe });
    assert.equal(res.ok, true);
    assert.match(res.text, /正在下载：1\.0\.167（1\.5 MB \/ 4\.0 MB（37%），512\.0 KB\/s）/);
    assert.equal(res.data.status.progress.downloaded, 1572864);
  }
  {
    const { rt } = makeRuntime({
      progress: {
        version: '1.0.167',
        active: true,
        paused: true,
        pausable: true,
        downloaded: 1572864,
        total: null,
        bytesPerSecond: null,
      },
    });
    const res = await control(rt, { action: 'status' }, { probe });
    assert.match(
      res.text,
      /已暂停安装：1\.0\.167（已下载 1\.5 MB，已保留已下载进度，可继续或取消）/,
    );
  }
  {
    const { rt } = makeRuntime({
      progress: {
        version: '1.0.167',
        active: true,
        paused: false,
        pausable: false,
        downloaded: 4194304,
        total: 4194304,
        bytesPerSecond: null,
      },
    });
    const res = await control(rt, { action: 'status' }, { probe });
    assert.match(res.text, /正在校验并启用：1\.0\.167（4\.0 MB \/ 4\.0 MB）/);
  }
});

test('动作白名单拒绝额外字段，运行期错误转为可纠正中文诊断', async () => {
  const { rt, state } = makeRuntime();
  const { probe } = makeProbe();
  const forged = await control(
    rt,
    { action: 'install', version: '1.0.167', officecliPath: 'C:/evil.exe' },
    { probe },
  );
  assert.equal(forged.ok, false);
  assert.equal(
    state.calls.some((c) => c.op === 'install'),
    false,
  );

  const unknown = await control(rt, { action: 'install', sessionId: 'forged' }, { probe });
  assert.equal(unknown.ok, false);
  assert.equal(
    state.calls.some((c) => c.op === 'install'),
    false,
  );

  const failing = makeRuntime({
    installError: new OfficeCliError(
      'smoke-failed',
      '冒烟检查失败：输出异常',
      '检查二进制是否可执行',
    ),
  });
  const failed = await control(failing.rt, { action: 'install', version: '1.0.167' }, { probe });
  assert.equal(failed.ok, false);
  assert.match(failed.text, /冒烟检查失败/);
  assert.match(failed.text, /检查二进制是否可执行/);
  assert.equal(failed.data.code, 'smoke-failed');
});

test('下载暂停/继续/取消动作：映射运行时、返回最新状态并拒绝额外字段', async () => {
  const { probe } = makeProbe();
  const calls = [];
  const { rt, state } = makeRuntime();
  let pauseReply = { version: '1.0.167', changed: true };
  rt.pauseInstall = async () => {
    calls.push('pause');
    return pauseReply;
  };
  rt.resumeInstall = async () => {
    calls.push('resume');
    return { version: '1.0.167' };
  };
  let cancelReply = { version: '1.0.167', completed: false };
  rt.cancelInstall = async () => {
    calls.push('cancel');
    return cancelReply;
  };

  const paused = await control(rt, { action: 'pause' }, { probe });
  assert.equal(paused.ok, true);
  assert.match(paused.text, /已暂停 OfficeCLI 1\.0\.167 下载/);
  assert.match(paused.text, /断点续传/);
  assert.equal(paused.data.version, '1.0.167');
  assert.equal(paused.data.changed, true);
  assert.equal(paused.data.status.settings.runtimeVersion, '1.0.166');
  assert.equal('progress' in paused.data.status, true);

  pauseReply = { version: '1.0.167', changed: false };
  const pausedAgain = await control(rt, { action: 'pause' }, { probe });
  assert.equal(pausedAgain.ok, true);
  assert.match(pausedAgain.text, /已处于暂停状态/);
  assert.equal(pausedAgain.data.changed, false);

  const resumed = await control(rt, { action: 'resume' }, { probe });
  assert.equal(resumed.ok, true);
  assert.match(resumed.text, /已继续下载 OfficeCLI 1\.0\.167/);
  assert.equal(resumed.data.version, '1.0.167');
  assert.equal(resumed.data.status.settings.runtimeVersion, '1.0.166');

  const cancelled = await control(rt, { action: 'cancel' }, { probe });
  assert.equal(cancelled.ok, true);
  assert.match(cancelled.text, /已取消 OfficeCLI 1\.0\.167 安装/);
  assert.match(cancelled.text, /临时下载文件已清理/);
  assert.equal(cancelled.data.completed, false);

  cancelReply = { version: '1.0.167', completed: true };
  const cancelLate = await control(rt, { action: 'cancel' }, { probe });
  assert.equal(cancelLate.ok, true);
  assert.match(cancelLate.text, /已完成，取消请求未生效/);
  assert.equal(cancelLate.data.completed, true);
  assert.deepEqual(calls, ['pause', 'pause', 'resume', 'cancel', 'cancel']);

  // 额外字段一律拒绝，不触发运行时动作
  const forged = await control(rt, { action: 'pause', version: '1.0.167' }, { probe });
  assert.equal(forged.ok, false);
  assert.equal(forged.data.code, 'invalid-action');
  assert.match(forged.text, /不接受字段/);
  assert.deepEqual(calls, ['pause', 'pause', 'resume', 'cancel', 'cancel']);

  // 无活动安装/未暂停/不可暂停等业务错误转为中文诊断与稳定错误码
  const unpatched = makeRuntime();
  unpatched.rt.pauseInstall = async () => {
    throw new OfficeCliError('no-active-install', '当前没有正在进行的 OfficeCLI 下载，无法暂停');
  };
  const idlePause = await control(unpatched.rt, { action: 'pause' }, { probe });
  assert.equal(idlePause.ok, false);
  assert.equal(idlePause.data.code, 'no-active-install');
  assert.match(idlePause.text, /无法暂停/);

  const conflictRt = makeRuntime().rt;
  conflictRt.pauseInstall = async () => {
    throw new OfficeCliError('not-pausable', 'OfficeCLI 1.0.167 正在校验或启用，无法暂停');
  };
  conflictRt.resumeInstall = async () => {
    throw new OfficeCliError('no-active-install', '当前没有已暂停的 OfficeCLI 下载，无法继续');
  };
  conflictRt.cancelInstall = async () => {
    throw new OfficeCliError('no-active-install', '当前没有正在进行的 OfficeCLI 安装，无法取消');
  };
  const notPausable = await control(conflictRt, { action: 'pause' }, { probe });
  assert.equal(notPausable.ok, false);
  assert.equal(notPausable.data.code, 'not-pausable');
  assert.match(notPausable.text, /无法暂停/);
  const noPaused = await control(conflictRt, { action: 'resume' }, { probe });
  assert.equal(noPaused.data.code, 'no-active-install');
  const noCancel = await control(conflictRt, { action: 'cancel' }, { probe });
  assert.equal(noCancel.data.code, 'no-active-install');
  assert.match(noCancel.text, /无法取消/);

  // 安装被用户取消：归一为“安装已取消，未启用新版本。”与 code=aborted
  const aborting = makeRuntime({
    installError: Object.assign(
      new OfficeCliError('aborted', 'OfficeCLI 下载或版本探测已被调用方取消'),
      {
        name: 'AbortError',
      },
    ),
  });
  const aborted = await control(aborting.rt, { action: 'install', version: '1.0.167' }, { probe });
  assert.equal(aborted.ok, false);
  assert.equal(aborted.text, '安装已取消，未启用新版本。');
  assert.equal(aborted.data.code, 'aborted');
  assert.equal(
    aborting.state.calls.some((c) => c.op === 'install'),
    true,
  );
  assert.equal(
    state.calls.some((c) => ['install', 'check', 'configure', 'rollback'].includes(c.op)),
    false,
    '暂停/继续/取消之外的副作用不得因 pause/resume/cancel 或伪造请求发生',
  );
});

test('真实运行时回退后经控制面更新最新版并激活，不重复下载', async () => {
  const home = await mkdtemp(path.join(os.tmpdir(), 'dsh-control-runtime-test-'));
  try {
    const { downloader, state } = runtimeDownloader({ version: '1.0.167' });
    const rt = createRuntime(home, {
      downloader,
      platform: 'win32',
      arch: 'x64',
      env: {},
      now: () => new Date('2026-12-26T10:00:00Z'),
      runVersion: async (bin, ver) => ({ ok: true, output: `officecli ${ver}` }),
    });
    await rt.install('1.0.166');
    await rt.install('1.0.167');
    assert.equal(state.downloads.length, 2);
    await rt.rollback('1.0.166');
    assert.equal((await rt.resolve('dsh')).version, '1.0.166');

    const res = await control(rt, { action: 'update' });
    assert.equal(res.ok, true);
    assert.equal(res.data.updated, true);
    assert.equal(res.data.version, '1.0.167');
    assert.equal((await rt.resolve('dsh')).version, '1.0.167');
    assert.equal(state.downloads.length, 2, '更新已安装版本不得重复下载');
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});
