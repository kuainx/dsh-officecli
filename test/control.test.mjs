// T19：用户运维控制面（状态/安装/检查/更新/回退/检测/设置）测试。
import test from 'node:test';
import assert from 'node:assert/strict';
import { control } from '../lib/src/core/control.js';
import { OfficeCliError } from '../lib/src/core/errors.js';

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
        progress: null,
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
