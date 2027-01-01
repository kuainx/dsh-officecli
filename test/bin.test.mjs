// T20：独立 CLI 入口（runtime 运维命令与 mcp stdio）及路径参数覆盖测试。
import test from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { mkdtemp, rm } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { main } from '../lib/src/bin/officecli-plugin.js';
import { serve } from '../lib/src/mcp/server.js';
import { defaultDataHome } from '../lib/src/core/runtime.js';

const BIN = path.resolve('lib/src/bin/officecli-plugin.js');

async function tempHome() {
  return await mkdtemp(path.join(os.tmpdir(), 'dsh-bin-'));
}

// 只放行启动 Node 所需变量；父进程的 DSH_HOME、路径覆盖与替换开关一律不继承，
// 子进程只解析测试 home，extra 用于测试显式覆盖。
const BASE_ENV_KEYS = [
  'SYSTEMROOT',
  'windir',
  'ComSpec',
  'PATHEXT',
  'TEMP',
  'TMP',
  'LANG',
  'LC_ALL',
];

function minimalEnv(home, extra = {}) {
  const env = {
    HOME: home,
    USERPROFILE: home,
    PATH: '',
    Path: '',
    ProgramFiles: '',
    'ProgramFiles(x86)': '',
  };
  for (const key of BASE_ENV_KEYS) {
    if (process.env[key] !== undefined) env[key] = process.env[key];
  }
  return { ...env, ...extra };
}

function runCli(args, { env, input, timeoutMs = 20000 } = {}) {
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, [BIN, ...args], {
      env,
      cwd: process.cwd(),
      windowsHide: true,
      stdio: ['pipe', 'pipe', 'pipe'],
    });
    let stdout = '';
    let stderr = '';
    child.stdout.setEncoding('utf8');
    child.stderr.setEncoding('utf8');
    child.stdout.on('data', (chunk) => {
      stdout += chunk;
    });
    child.stderr.on('data', (chunk) => {
      stderr += chunk;
    });
    const timer = setTimeout(() => {
      child.kill();
      reject(new Error(`CLI 超时：${args.join(' ')}\nstdout=${stdout}\nstderr=${stderr}`));
    }, timeoutMs);
    child.on('error', (err) => {
      clearTimeout(timer);
      reject(err);
    });
    child.on('close', (code) => {
      clearTimeout(timer);
      resolve({ code, stdout, stderr });
    });
    if (input !== undefined) child.stdin.end(input);
    else child.stdin.end();
  });
}

function makeClient(input, output) {
  let buffer = '';
  const lines = [];
  const waiters = new Map();
  output.setEncoding('utf8');
  output.on('data', (chunk) => {
    buffer += chunk;
    while (true) {
      const idx = buffer.indexOf('\n');
      if (idx < 0) break;
      const line = buffer.slice(0, idx);
      buffer = buffer.slice(idx + 1);
      lines.push(line);
      let message;
      try {
        message = JSON.parse(line);
      } catch {
        message = { invalidLine: line };
      }
      if (message && message.id !== undefined && waiters.has(message.id)) {
        const resolve = waiters.get(message.id);
        waiters.delete(message.id);
        resolve(message);
      }
    }
  });
  let nextId = 1;
  return {
    lines,
    request(method, params) {
      const id = nextId;
      nextId += 1;
      const promise = new Promise((resolve) => waiters.set(id, resolve));
      input.write(
        `${JSON.stringify({ jsonrpc: '2.0', id, method, ...(params !== undefined ? { params } : {}) })}\n`,
      );
      return promise;
    },
    notify(method, params) {
      input.write(
        `${JSON.stringify({ jsonrpc: '2.0', method, ...(params !== undefined ? { params } : {}) })}\n`,
      );
    },
  };
}

function spawnMcp(args, env) {
  const child = spawn(process.execPath, [BIN, 'mcp', ...args], {
    env,
    cwd: process.cwd(),
    windowsHide: true,
    stdio: ['pipe', 'pipe', 'pipe'],
  });
  let stderr = '';
  let rawStdout = '';
  child.stderr.setEncoding('utf8');
  child.stderr.on('data', (chunk) => {
    stderr += chunk;
  });
  child.stdout.setEncoding('utf8');
  child.stdout.on('data', (chunk) => {
    rawStdout += chunk;
  });
  const client = makeClient(child.stdin, child.stdout);
  const closed = new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      child.kill();
      reject(new Error(`mcp 子进程超时；stderr=${stderr}`));
    }, 20000);
    child.on('error', (err) => {
      clearTimeout(timer);
      reject(err);
    });
    child.on('close', (code) => {
      clearTimeout(timer);
      resolve(code);
    });
  });
  return { child, client, closed, getStderr: () => stderr, getRawStdout: () => rawStdout };
}

test('bin 入口导出 main/serve 且保留 shebang', async () => {
  assert.equal(typeof main, 'function');
  assert.equal(typeof serve, 'function');
  const { readFile } = await import('node:fs/promises');
  const head = await readFile(BIN, 'utf8');
  assert.equal(head.startsWith('#!/usr/bin/env node'), true);
});

test('runtime 命令参数覆盖环境变量，并输出中文诊断', async () => {
  const home = await tempHome();
  try {
    const env = minimalEnv(home, {
      OFFICECLI_BIN: 'C:/env/officecli.exe',
      OFFICECLI_PYTHON: 'C:/env/python.exe',
      OFFICECLI_PDFTOPPM: 'C:/env/pdftoppm.exe',
      OFFICECLI_SOFFICE: 'C:/env/soffice.exe',
    });
    const flagged = await runCli(
      [
        'runtime',
        'status',
        '--officecli-bin',
        'C:/flag/officecli.exe',
        '--python-bin',
        'C:/flag/python.exe',
        '--pdftoppm-bin',
        'C:/flag/pdftoppm.exe',
        '--soffice-bin',
        'C:/flag/soffice.exe',
      ],
      { env },
    );
    assert.equal(flagged.code, 0, flagged.stderr);
    assert.match(flagged.stdout, /OfficeCLI 运行时/);
    assert.match(flagged.stdout, /C:\/flag\/officecli\.exe/);
    assert.match(flagged.stdout, /C:\/flag\/python\.exe/);
    assert.match(flagged.stdout, /C:\/flag\/pdftoppm\.exe/);
    assert.match(flagged.stdout, /C:\/flag\/soffice\.exe/);
    assert.equal(flagged.stdout.includes('C:/env/'), false, '命令行参数应覆盖环境变量');

    const fromEnv = await runCli(['runtime', 'status'], { env });
    assert.equal(fromEnv.code, 0, fromEnv.stderr);
    assert.match(fromEnv.stdout, /C:\/env\/officecli\.exe/);
    assert.match(fromEnv.stdout, /C:\/env\/python\.exe/);
    assert.equal(fromEnv.stdout.includes('C:/flag/'), false);

    const missingRuntime = await runCli(['runtime', 'status'], { env: minimalEnv(home) });
    assert.equal(missingRuntime.code, 0, missingRuntime.stderr);
    assert.match(missingRuntime.stdout, /尚未就绪|尚未安装/);

    const probed = await runCli(['runtime', 'probe', '--officecli-bin', 'C:/flag/officecli.exe'], {
      env: minimalEnv(home),
    });
    assert.equal(probed.code, 0, probed.stderr);
    assert.match(probed.stdout, /预览后端/);
    assert.match(probed.stdout, /word-com/);
    assert.match(probed.stdout, /C:\/flag\/officecli\.exe/);
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});

test('minimalEnv 子进程环境只解析测试 home：不继承外部 DSH_HOME、路径覆盖与替换开关', async () => {
  const home = await tempHome();
  const external = path.join(home, 'external-dsh-home');
  const parent = process.env;
  const snapshot = { ...parent };
  const leakKeys = [
    'DSH_HOME',
    'OFFICECLI_BIN',
    'OFFICECLI_PYTHON',
    'OFFICECLI_PDFTOPPM',
    'OFFICECLI_SOFFICE',
    'OFFICECLI_ALLOW_REPLACE',
  ];
  try {
    // 父环境放入外部数据根、路径覆盖与替换开关，子环境不得继承。
    parent.DSH_HOME = external;
    parent.OFFICECLI_BIN = 'C:/leak/officecli.exe';
    parent.OFFICECLI_PYTHON = 'C:/leak/python.exe';
    parent.OFFICECLI_PDFTOPPM = 'C:/leak/pdftoppm.exe';
    parent.OFFICECLI_SOFFICE = 'C:/leak/soffice.exe';
    parent.OFFICECLI_ALLOW_REPLACE = '1';

    const env = minimalEnv(home);
    assert.deepEqual(
      await defaultDataHome(env),
      path.join(home, '.dsh-officecli'),
      '只解析测试 home',
    );
    for (const key of leakKeys.filter((k) => k !== 'DSH_HOME')) {
      assert.equal(env[key], undefined, `不得继承父进程 ${key}`);
    }
    assert.notEqual(env.OFFICECLI_ALLOW_REPLACE, '1', '替换默认关闭');
    assert.equal(env.HOME, home);
    assert.equal(env.USERPROFILE, home);
    assert.equal(env.DSH_HOME, undefined);

    // 显式 extra 覆盖仍然生效，且只作用于测试 home。
    const overridden = minimalEnv(home, { OFFICECLI_BIN: 'C:/explicit/officecli.exe' });
    assert.equal(overridden.OFFICECLI_BIN, 'C:/explicit/officecli.exe');
    assert.equal(overridden.DSH_HOME, undefined);
    assert.deepEqual(await defaultDataHome(overridden), path.join(home, '.dsh-officecli'));
  } finally {
    for (const key of leakKeys) {
      const original = snapshot[key];
      if (original === undefined) delete parent[key];
      else parent[key] = original;
    }
    await rm(home, { recursive: true, force: true });
  }
});

test('runtime 参数校验：未知子命令/回退缺版本返回用法错误', async () => {
  const home = await tempHome();
  try {
    const env = minimalEnv(home);
    const noSub = await runCli(['runtime'], { env });
    assert.equal(noSub.code, 2);
    assert.equal(noSub.stdout, '');
    assert.ok(noSub.stderr.length > 0);

    const unknown = await runCli(['runtime', 'bogus'], { env });
    assert.equal(unknown.code, 2);
    assert.equal(unknown.stdout, '');
    assert.match(unknown.stderr, /bogus|未知/);

    const rollbackMissing = await runCli(['runtime', 'rollback'], { env });
    assert.equal(rollbackMissing.code, 2);
    assert.equal(rollbackMissing.stdout, '');
    assert.match(rollbackMissing.stderr, /version|版本/);

    const extra = await runCli(['runtime', 'status', 'extra'], { env });
    assert.equal(extra.code, 2);
    assert.equal(extra.stdout, '');

    const unknownFlag = await runCli(['runtime', 'status', '--nope', 'x'], { env });
    assert.equal(unknownFlag.code, 2);
    assert.equal(unknownFlag.stdout, '');
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});

test('独立 mcp 入口完成握手、stdout 仅协议且 EOF 后退出', async () => {
  const home = await tempHome();
  try {
    const proc = spawnMcp([], minimalEnv(home));
    const init = await proc.client.request('initialize', {
      protocolVersion: '2025-03-26',
      capabilities: {},
      clientInfo: { name: 'bin-test', version: '1.0.0' },
    });
    assert.equal(init.result.serverInfo.name, 'dsh-officecli');
    proc.client.notify('notifications/initialized');
    const listed = await proc.client.request('tools/list', {});
    assert.equal(listed.result.tools.length, 11);
    proc.child.stdin.end();
    const code = await proc.closed;
    assert.equal(code, 0, proc.getStderr());
    assert.equal(proc.client.lines.length > 0, true);
    for (const line of proc.client.lines) {
      const parsed = JSON.parse(line);
      assert.equal(parsed.jsonrpc, '2.0');
    }
    assert.equal(proc.getRawStdout().includes('用法'), false, 'stderr 诊断不得混入 stdout');
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});

test('mcp 默认禁用替换，--allow-replace 与环境变量可放行但仍经任务/审批检查', async () => {
  const home = await tempHome();
  try {
    const runReplaceProbe = async (args, extraEnv = {}) => {
      const proc = spawnMcp(args, minimalEnv(home, extraEnv));
      await proc.client.request('initialize', {
        protocolVersion: '2025-03-26',
        capabilities: {},
        clientInfo: { name: 'bin-test', version: '1.0.0' },
      });
      proc.client.notify('notifications/initialized');
      const res = await proc.client.request('tools/call', {
        name: 'officecli_replace',
        arguments: { task: 'missing-task', confirm: true },
      });
      proc.child.stdin.end();
      await proc.closed;
      return res;
    };

    const denied = await runReplaceProbe([], {});
    assert.equal(denied.result.isError, true);
    assert.match(denied.result.content[0].text, /未启用原件替换/);

    const flagAllowed = await runReplaceProbe(['--allow-replace'], {});
    assert.equal(flagAllowed.result.isError, true);
    assert.match(flagAllowed.result.content[0].text, /task-not-found/);
    assert.equal(/未启用原件替换/.test(flagAllowed.result.content[0].text), false);

    const envAllowed = await runReplaceProbe([], { OFFICECLI_ALLOW_REPLACE: '1' });
    assert.equal(envAllowed.result.isError, true);
    assert.match(envAllowed.result.content[0].text, /task-not-found/);
    assert.equal(/未启用原件替换/.test(envAllowed.result.content[0].text), false);
  } finally {
    await rm(home, { recursive: true, force: true });
  }
});
