// T04：无驻留 CLI 执行器与文档路径身份校验测试（不访问网络，不执行真实二进制）。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, readdir, rm, symlink, writeFile } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import { EventEmitter } from 'node:events';
import os from 'node:os';
import path from 'node:path';
import { createHash } from 'node:crypto';
import { createFakeSpawn } from './fixtures/cli.mjs';
import { StatelessCliExecutor } from '../lib/src/core/cli.js';
import { resolveDocument, sha256File } from '../lib/src/core/paths.js';
import { createTasks } from '../lib/src/core/tasks.js';
import { mutate } from '../lib/src/core/mutation.js';
import { createFakeTaskContext, writeFakeDoc } from './fixtures/task.mjs';

const binary = {
  path: 'C:/fake/officecli.exe',
  version: '1.0.166',
  asset: 'officecli-win-x64.exe',
};

async function tempDir(prefix = 'dsh-cli-test-') {
  return mkdtemp(path.join(os.tmpdir(), prefix));
}

const delay = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

async function waitFor(fn) {
  for (let i = 0; i < 200; i += 1) {
    if (fn()) return;
    await delay(2);
  }
  throw new Error('等待条件超时');
}

/** 专属假子进程：kill 只请求终止，close 可延迟/同步/不触发。 */
function createDeferredSpawn({
  closeDelayMs = 1000,
  killThrows = false,
  abortOnSpawn = null,
  neverClose = false,
} = {}) {
  const calls = [];
  const spawn = (command, args, options) => {
    const child = new EventEmitter();
    child.stdout = new EventEmitter();
    child.stderr = new EventEmitter();
    child.exitCode = null;
    child.killed = false;
    child.killSignals = [];
    let closed = false;
    let closeTimer;
    const emitClose = (code = null, signal = 'SIGTERM') => {
      if (closed) return;
      closed = true;
      child.exitCode = code;
      child.emit('close', code, signal);
    };
    child.closeNow = () => {
      if (closeTimer) {
        clearTimeout(closeTimer);
        closeTimer = undefined;
      }
      emitClose();
    };
    child.kill = (signal) => {
      child.killed = true;
      child.killSignals.push(signal);
      if (killThrows) throw new Error('kill failed');
      if (closeDelayMs === 0) {
        emitClose();
        return true;
      }
      if (!neverClose && closeDelayMs > 0 && closeTimer === undefined) {
        closeTimer = setTimeout(() => emitClose(), closeDelayMs);
      }
      return true;
    };
    calls.push({ command, args: [...args], options, child });
    if (abortOnSpawn) abortOnSpawn();
    return child;
  };
  return { spawn, calls };
}

test('取消、超时与输出超限均先请求终止并等待 close 后再以原错误结算', async () => {
  const dir = await tempDir();
  try {
    for (const scenario of ['cancel', 'timeout', 'overflow']) {
      const fake = createDeferredSpawn({ closeDelayMs: 1000 });
      const ctrl = new AbortController();
      const ex = new StatelessCliExecutor(binary, dir, {
        spawn: fake.spawn,
        timeoutMs: scenario === 'timeout' ? 30 : 5000,
        maxOutputBytes: scenario === 'overflow' ? 8 : 1024,
        killGraceMs: 500,
      });
      let settled = false;
      const outcome = ex.runCommand('a.docx', 'get', ['/body'], ctrl.signal).then(
        (value) => ({ value }),
        (error) => ({ error }),
      );
      outcome.then(() => {
        settled = true;
      });
      await waitFor(() => fake.calls.length === 1);
      if (scenario === 'cancel') ctrl.abort();
      if (scenario === 'overflow') fake.calls[0].child.stdout.emit('data', Buffer.alloc(64));
      if (scenario === 'timeout') {
        await delay(70);
      } else {
        await waitFor(() => fake.calls[0].child.killed === true);
      }
      assert.equal(fake.calls[0].child.killed, true, scenario);
      await delay(10);
      assert.equal(settled, false, `${scenario} 必须等待 close 再结算`);
      fake.calls[0].child.closeNow();
      const { error } = await outcome;
      const expected =
        scenario === 'cancel'
          ? 'aborted'
          : scenario === 'timeout'
            ? 'cli-timeout'
            : 'cli-output-limit';
      assert.equal(error.code, expected, scenario);
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('同步 close/同步 abort 与 kill 异常不掩盖原错误，不响应时仍有界结算', async () => {
  const dir = await tempDir();
  try {
    const syncCancel = createDeferredSpawn({ closeDelayMs: 0 });
    const cancelCtrl = new AbortController();
    const cancelEx = new StatelessCliExecutor(binary, dir, {
      spawn: syncCancel.spawn,
      timeoutMs: 5000,
    });
    const cancelPending = cancelEx.runCommand('a.docx', 'get', ['/body'], cancelCtrl.signal);
    await waitFor(() => syncCancel.calls.length === 1);
    cancelCtrl.abort();
    await assert.rejects(cancelPending, (e) => e.code === 'aborted');

    const syncTimeout = createDeferredSpawn({ closeDelayMs: 0 });
    const timeoutEx = new StatelessCliExecutor(binary, dir, {
      spawn: syncTimeout.spawn,
      timeoutMs: 20,
    });
    await assert.rejects(
      timeoutEx.runCommand('a.docx', 'get', ['/body']),
      (e) => e.code === 'cli-timeout',
    );

    const abortCtrl = new AbortController();
    const syncAbort = createDeferredSpawn({
      closeDelayMs: 20,
      abortOnSpawn: () => abortCtrl.abort(),
    });
    const abortEx = new StatelessCliExecutor(binary, dir, {
      spawn: syncAbort.spawn,
      timeoutMs: 80,
      killGraceMs: 200,
    });
    await assert.rejects(
      abortEx.runCommand('a.docx', 'get', ['/body'], abortCtrl.signal),
      (e) => e.code === 'aborted',
    );
    assert.equal(syncAbort.calls[0].child.killed, true);

    const unresponsive = createDeferredSpawn({ closeDelayMs: 1000, killThrows: true });
    const unresponsiveEx = new StatelessCliExecutor(binary, dir, {
      spawn: unresponsive.spawn,
      timeoutMs: 5000,
      killGraceMs: 25,
    });
    const unresponsiveCtrl = new AbortController();
    const started = Date.now();
    const pending = unresponsiveEx.runCommand('a.docx', 'get', ['/body'], unresponsiveCtrl.signal);
    await waitFor(() => unresponsive.calls.length === 1);
    unresponsiveCtrl.abort();
    await assert.rejects(pending, (e) => e.code === 'aborted');
    assert.ok(Date.now() - started < 500, '不响应进程必须有界结算');

    const brokenSpawn = new StatelessCliExecutor(binary, dir, {
      spawn: () => {
        throw new Error('spawn boom');
      },
    });
    await assert.rejects(
      brokenSpawn.runCommand('a.docx', 'get', ['/body']),
      (e) => e.code === 'cli-spawn',
    );
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('批量取消等待子进程退出后才清理载荷文件', async () => {
  const dir = await tempDir();
  try {
    const fake = createDeferredSpawn({ closeDelayMs: 1000 });
    const ctrl = new AbortController();
    const ex = new StatelessCliExecutor(binary, dir, {
      spawn: fake.spawn,
      killGraceMs: 500,
    });
    const outcome = ex.runBatch('a.docx', [{ command: 'set', path: '/body' }], ctrl.signal).then(
      (value) => ({ value }),
      (error) => ({ error }),
    );
    await waitFor(() => fake.calls.length === 1);
    const args = fake.calls[0].args;
    const payloadPath = args[args.indexOf('--input') + 1];
    assert.equal(existsSync(payloadPath), true);
    ctrl.abort();
    await waitFor(() => fake.calls[0].child.killed === true);
    await delay(10);
    assert.equal(existsSync(payloadPath), true, '子进程退出前不得先删载荷');
    fake.calls[0].child.closeNow();
    const { error } = await outcome;
    assert.equal(error.code, 'aborted');
    assert.equal(existsSync(payloadPath), false, '子进程退出后清理载荷');
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('同步 abort 且 kill 同步 close 时立即接收 close，不等待宽限期', async () => {
  const dir = await tempDir();
  try {
    const ctrl = new AbortController();
    const fake = createDeferredSpawn({
      closeDelayMs: 0,
      abortOnSpawn: () => ctrl.abort(),
    });
    const ex = new StatelessCliExecutor(binary, dir, {
      spawn: fake.spawn,
      timeoutMs: 5000,
      killGraceMs: 500,
    });
    const outcome = ex.runCommand('a.docx', 'get', ['/body'], ctrl.signal).then(
      (value) => ({ value }),
      (error) => ({ error }),
    );
    await waitFor(() => fake.calls.length === 1);
    const settledFast = await Promise.race([outcome.then(() => true), delay(40).then(() => false)]);
    assert.equal(settledFast, true, '同步 close 必须被接收，不能等宽限期');
    const { error } = await outcome;
    assert.equal(error.code, 'aborted');
    assert.deepEqual(fake.calls[0].child.killSignals, ['SIGTERM']);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('无响应时升级强制终止，仍无法确认退出则保留原错误码并报告残留风险', async () => {
  const dir = await tempDir();
  try {
    for (const scenario of ['cancel', 'timeout']) {
      const fake = createDeferredSpawn({ neverClose: true });
      const ctrl = new AbortController();
      const ex = new StatelessCliExecutor(binary, dir, {
        spawn: fake.spawn,
        timeoutMs: scenario === 'timeout' ? 25 : 5000,
        killGraceMs: 25,
      });
      const outcome = ex.runCommand('a.docx', 'get', ['/body'], ctrl.signal).then(
        (value) => ({ value }),
        (error) => ({ error }),
      );
      await waitFor(() => fake.calls.length === 1);
      if (scenario === 'cancel') ctrl.abort();
      const { error } = await outcome;
      assert.equal(error.code, scenario === 'cancel' ? 'aborted' : 'cli-timeout');
      assert.deepEqual(fake.calls[0].child.killSignals, ['SIGTERM', 'SIGKILL'], scenario);
      assert.match(error.message, /残留|无法确认.*退出/, scenario);
      assert.match(error.hint ?? '', /残留|无法确认.*退出/, scenario);
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('仅 view screenshot --render html 走专属进程树隔离并完整携带参数', async () => {
  const dir = await tempDir();
  try {
    const fake = createFakeSpawn(() => ({
      code: 0,
      stdout: ['{"success":true}'],
    }));
    const ex = new StatelessCliExecutor(binary, dir, { spawn: fake.spawn });
    const tricky = 'C:\\目录 带空格\\截图 "引号" & $变量 %PATH% ! | ` \' \\';
    const htmlArgs = ['screenshot', '--render', 'html', '--page', '1', '-o', tricky];
    await ex.runCommand('C:\\文档\\输入.docx', 'view', htmlArgs);
    const call = fake.calls[0];
    const expectedArgv = ['view', 'C:\\文档\\输入.docx', ...htmlArgs, '--json'];
    assert.equal(call.options.shell, false);
    assert.equal(call.options.windowsHide, true);
    if (process.platform === 'win32') {
      assert.match(call.command, /powershell(\.exe)?$/i);
      const fileFlag = call.args.indexOf('-File');
      assert.ok(fileFlag >= 0);
      assert.ok(call.args[fileFlag + 1].endsWith('html_screenshot_guard.ps1'));
      assert.ok(!call.args.some((arg) => arg.includes('文档') || arg.includes('引号')));
      const payload = call.options.env.OFFICECLI_HTML_GUARD_PAYLOAD;
      const decoded = JSON.parse(Buffer.from(payload, 'base64').toString('utf8'));
      assert.equal(decoded.exe, binary.path);
      assert.deepEqual(decoded.args, expectedArgv);
    } else {
      assert.equal(call.command, binary.path);
      assert.deepEqual(call.args, expectedArgv);
      assert.equal(call.options.detached, true);
    }

    const before = fake.calls.length;
    await ex.runCommand('a.docx', 'view', ['screenshot', '--render', 'auto', '--page', '1']);
    assert.equal(fake.calls[before].command, binary.path);
    assert.equal(fake.calls[before].options.detached, undefined);
    await ex.runCommand('a.docx', 'get', ['/body']);
    assert.equal(fake.calls[before + 1].command, binary.path);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('HTML 截图派生临时文件隔离到独占子目录，结束后清理且保留其他原有文件', async () => {
  const dir = await tempDir();
  const previousTmpdir = process.env.TMPDIR;
  const parentTmp = path.join(dir, 'parent-tmp');
  const parentMarker = path.join(parentTmp, 'keep-parent.txt');
  try {
    const keepPath = path.join(dir, 'keep.txt');
    await writeFile(keepPath, '原有文件保持', 'utf8');
    await mkdir(parentTmp);
    await writeFile(parentMarker, '父进程哨兵文件', 'utf8');
    process.env.TMPDIR = parentTmp;
    let shotTemp = '';
    let derivedPath = '';
    const fake = createFakeSpawn(async (call) => {
      shotTemp = call.options.env.TEMP;
      derivedPath = path.join(call.options.env.TMPDIR, '.internal', 'html-shot.tmp');
      await mkdir(path.dirname(derivedPath), { recursive: true });
      await writeFile(derivedPath, '截图派生文件', 'utf8');
      return { code: 0, stdout: ['{"success":true}'] };
    });
    const ex = new StatelessCliExecutor(binary, dir, { spawn: fake.spawn });
    const result = await ex.runCommand('a.docx', 'view', ['screenshot', '--render', 'html']);
    assert.equal(result.exitCode, 0);
    assert.equal(fake.calls[0].options.env.TMP, shotTemp, 'TEMP 与 TMP 必须指向同一隔离目录');
    assert.equal(
      fake.calls[0].options.env.TMPDIR,
      shotTemp,
      'TEMP、TMP 与 TMPDIR 必须指向同一隔离目录',
    );
    assert.equal(
      path.dirname(shotTemp),
      path.resolve(dir),
      'HTML 截图 TEMP 必须是 tempDir 下的独占子目录',
    );
    assert.equal(existsSync(derivedPath), false, '命令结束后必须清理截图派生临时文件');
    assert.equal(existsSync(shotTemp), false, '命令结束后必须清理隔离目录');
    assert.equal(await readFile(keepPath, 'utf8'), '原有文件保持');

    let failTemp = '';
    const failFake = createFakeSpawn(async (call) => {
      failTemp = call.options.env.TEMP;
      await writeFile(path.join(call.options.env.TMPDIR, 'derived.tmp'), 'x', 'utf8');
      return { code: 1, stderr: ['boom\n'] };
    });
    const exFail = new StatelessCliExecutor(binary, dir, { spawn: failFake.spawn });
    await assert.rejects(
      exFail.runCommand('a.docx', 'view', ['screenshot', '--render', 'html']),
      (err) => {
        assert.equal(err.code, 'cli-exit');
        return true;
      },
    );
    assert.equal(failFake.calls[0].options.env.TMPDIR, failTemp);
    assert.equal(existsSync(failTemp), false, '失败结束后也必须清理隔离目录');

    let cancelTemp = '';
    let cancelPath = '';
    const cancelCtrl = new AbortController();
    const cancelFake = createFakeSpawn(async (call) => {
      cancelTemp = call.options.env.TEMP;
      cancelPath = path.join(call.options.env.TMPDIR, 'derived.tmp');
      await writeFile(cancelPath, 'x', 'utf8');
      cancelCtrl.abort();
      return { code: 0, delayMs: 5000, stdout: ['{"success":true}'] };
    });
    const exCancel = new StatelessCliExecutor(binary, dir, { spawn: cancelFake.spawn });
    await assert.rejects(
      exCancel.runCommand('a.docx', 'view', ['screenshot', '--render', 'html'], cancelCtrl.signal),
      (err) => {
        assert.equal(err.code, 'aborted');
        return true;
      },
    );
    assert.equal(cancelFake.calls[0].options.env.TMPDIR, cancelTemp);
    assert.equal(existsSync(cancelTemp), false, '取消结束后也必须清理隔离目录');

    let normalEnv;
    const normalFake = createFakeSpawn((call) => {
      normalEnv = call.options.env;
      return { code: 0, stdout: ['[]'] };
    });
    const exNormal = new StatelessCliExecutor(binary, dir, { spawn: normalFake.spawn });
    await exNormal.runCommand('a.docx', 'get', ['/body']);
    assert.equal(normalEnv.TMPDIR, parentTmp, '普通命令不得改变父进程 TMPDIR');

    assert.equal(existsSync(keepPath), true, '其他原有文件必须保留');
    assert.equal(await readFile(keepPath, 'utf8'), '原有文件保持');
    assert.equal(await readFile(parentMarker, 'utf8'), '父进程哨兵文件');
    assert.deepEqual(
      await readdir(parentTmp),
      ['keep-parent.txt'],
      '父进程临时目录不得出现派生文件',
    );
  } finally {
    if (previousTmpdir === undefined) delete process.env.TMPDIR;
    else process.env.TMPDIR = previousTmpdir;
    await rm(dir, { recursive: true, force: true });
  }
});

test('Windows Job 边界建立失败时拒绝并解释', { skip: process.platform !== 'win32' }, async () => {
  const dir = await tempDir();
  try {
    const fake = createFakeSpawn(() => ({
      code: 125,
      stderr: ['OFFICECLI_HTML_ISOLATION_FAILED: AssignProcessToJobObject failed: 5\n'],
    }));
    const ex = new StatelessCliExecutor(binary, dir, { spawn: fake.spawn });
    await assert.rejects(
      ex.runCommand('a.docx', 'view', ['screenshot', '--render', 'html']),
      (err) => {
        assert.equal(err.code, 'cli-isolation-failed');
        assert.match(err.message, /隔离|Job/);
        assert.match(err.message, /AssignProcessToJobObject/);
        return true;
      },
    );
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('POSIX 隔离使用独立进程组，且不对注入的模拟 spawn 发组信号', async () => {
  const dir = await tempDir();
  try {
    const ctrl = new AbortController();
    const fake = createDeferredSpawn({ closeDelayMs: 10 });
    const ex = new StatelessCliExecutor(binary, dir, {
      platform: 'linux',
      spawn: fake.spawn,
      timeoutMs: 5000,
      killGraceMs: 100,
    });
    const outcome = ex
      .runCommand('a.docx', 'view', ['screenshot', '--render', 'html'], ctrl.signal)
      .then(
        (value) => ({ value }),
        (error) => ({ error }),
      );
    await waitFor(() => fake.calls.length === 1);
    assert.equal(fake.calls[0].command, binary.path);
    assert.equal(fake.calls[0].options.detached, true);
    fake.calls[0].child.pid = 999999;
    ctrl.abort();
    const { error } = await outcome;
    assert.equal(error.code, 'aborted');
    assert.equal(fake.calls[0].child.killed, true);
    assert.deepEqual(fake.calls[0].child.killSignals, ['SIGTERM']);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('POSIX 隔离组：直接子进程 close 后仍对存活组发 SIGKILL，组消失才普通结算', async () => {
  const dir = await tempDir();
  try {
    const ctrl = new AbortController();
    const fake = createDeferredSpawn({ neverClose: true });
    let groupAlive = true;
    let existsCalls = 0;
    const groupSignals = [];
    const groupPids = [];
    const ex = new StatelessCliExecutor(binary, dir, {
      platform: 'linux',
      spawn: fake.spawn,
      processGroup: {
        signal(pid, signal) {
          groupPids.push(pid);
          groupSignals.push(signal);
          if (signal === 'SIGKILL') groupAlive = false;
        },
        exists() {
          existsCalls += 1;
          return groupAlive;
        },
      },
      timeoutMs: 5000,
      killGraceMs: 100,
    });
    const outcome = ex
      .runCommand('a.docx', 'view', ['screenshot', '--render', 'html'], ctrl.signal)
      .then(
        (value) => ({ value }),
        (error) => ({ error }),
      );
    await waitFor(() => fake.calls.length === 1);
    fake.calls[0].child.pid = 888881;
    ctrl.abort();
    assert.deepEqual(groupSignals, ['SIGTERM']);
    // 直接子进程响应组 SIGTERM 并退出，但同组后代仍存活。
    fake.calls[0].child.closeNow();
    const { error } = await outcome;
    assert.equal(error.code, 'aborted');
    assert.equal(/残留/.test(error.message), false);
    assert.deepEqual(groupSignals, ['SIGTERM', 'SIGKILL']);
    assert.deepEqual(groupPids, [888881, 888881]);
    assert.ok(existsCalls >= 1, '必须确认进程组是否消失');
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('POSIX 隔离组：SIGKILL 后组仍存活则有界结算并报告残留风险', async () => {
  const dir = await tempDir();
  try {
    const ctrl = new AbortController();
    const fake = createDeferredSpawn({ neverClose: true });
    let existsCalls = 0;
    const groupSignals = [];
    const groupPids = [];
    const ex = new StatelessCliExecutor(binary, dir, {
      platform: 'linux',
      spawn: fake.spawn,
      processGroup: {
        signal(pid, signal) {
          groupPids.push(pid);
          groupSignals.push(signal);
        },
        exists() {
          existsCalls += 1;
          return true;
        },
      },
      timeoutMs: 5000,
      killGraceMs: 40,
    });
    const outcome = ex
      .runCommand('a.docx', 'view', ['screenshot', '--render', 'html'], ctrl.signal)
      .then(
        (value) => ({ value }),
        (error) => ({ error }),
      );
    await waitFor(() => fake.calls.length === 1);
    fake.calls[0].child.pid = 888882;
    ctrl.abort();
    fake.calls[0].child.closeNow();
    const { error } = await outcome;
    assert.equal(error.code, 'aborted');
    assert.match(error.message, /残留/);
    assert.match(error.hint ?? '', /残留|检查/);
    assert.deepEqual(groupSignals, ['SIGTERM', 'SIGKILL']);
    assert.deepEqual(groupPids, [888882, 888882]);
    assert.ok(existsCalls >= 1, '必须确认进程组是否消失');
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('警告不重放，失败只报一次：退出 0/1/2、分块 UTF-8、坏 JSON、信号退出', async () => {
  const dir = await tempDir();
  try {
    // 退出码 2：返回结构化 warnings（含 batch 子项 index）与环境隔离参数
    const okWarn = createFakeSpawn(() => ({
      code: 2,
      stdout: [
        Buffer.from(
          JSON.stringify({
            success: true,
            data: { changed: true },
            warnings: [{ code: 'UNSUPPORTED', message: '未知属性' }],
            items: [
              { index: 0, warnings: [{ code: 'latex-warning', message: '未识别 LaTeX' }] },
              {
                index: 1,
                warnings: [{ code: 'unrecognized_latex_command', message: '\\foo 未识别' }],
              },
            ],
          }),
          'utf8',
        ),
      ],
    }));
    const ex = new StatelessCliExecutor(binary, dir, { spawn: okWarn.spawn });
    const result = await ex.runCommand('C:/work/draft.docx', 'get', ['/body/p[1]']);
    assert.equal(result.exitCode, 2);
    assert.equal(okWarn.calls.length, 1, '不得重试或重放');
    assert.equal(result.warnings[0].code, 'UNSUPPORTED');
    const unrec = result.warnings.find((w) => w.code === 'unrecognized_latex_command');
    assert.equal(unrec.index, 1);
    assert.equal(
      result.warnings.some((w) => w.index === 1),
      true,
    );
    assert.deepEqual(result.data, { changed: true });
    const call = okWarn.calls[0];
    assert.equal(call.command, binary.path);
    assert.equal(call.options.shell, false);
    assert.equal(call.options.windowsHide, true);
    assert.ok(call.args.includes('--json'));
    assert.ok(call.args.includes('C:/work/draft.docx'));
    assert.ok(call.args.includes('/body/p[1]'));
    assert.equal(call.options.env.OFFICECLI_NO_AUTO_RESIDENT, '1');
    assert.equal(call.options.env.OFFICECLI_SKIP_UPDATE, '1');
    assert.equal(call.options.env.OFFICECLI_NO_AUTO_INSTALL, '1');
    assert.ok(path.isAbsolute(call.options.env.TEMP));
    assert.ok(path.isAbsolute(call.options.env.TMP));
    assert.ok(!call.options.env.TEMP.includes('/') || process.platform !== 'win32');

    // 退出 1：只执行一次并抛出带 code 的错误
    const fail1 = createFakeSpawn(() => ({ code: 1, stderr: ['失败原因'] }));
    const ex1 = new StatelessCliExecutor(binary, dir, { spawn: fail1.spawn });
    await assert.rejects(
      ex1.runCommand('a.docx', 'get', ['/body']),
      (e) => e.code === 'cli-exit' && /失败原因/.test(e.message),
    );
    assert.equal(fail1.calls.length, 1);

    // 退出 0 但损坏 JSON：报错一次，不重试
    const badJson = createFakeSpawn(() => ({ code: 0, stdout: ['{not json'] }));
    const exBad = new StatelessCliExecutor(binary, dir, { spawn: badJson.spawn });
    await assert.rejects(
      exBad.runCommand('a.docx', 'get', ['/body']),
      (e) => e.code === 'cli-json',
    );
    assert.equal(badJson.calls.length, 1);

    // 信号退出：报错一次
    const sig = createFakeSpawn(() => ({ code: null, signal: 'SIGTERM' }));
    const exSig = new StatelessCliExecutor(binary, dir, { spawn: sig.spawn });
    await assert.rejects(
      exSig.runCommand('a.docx', 'get', ['/body']),
      (e) => e.code === 'cli-signal',
    );
    assert.equal(sig.calls.length, 1);

    // 中文字符跨块输出仍正确解析（返回 JSON 文本）
    const split = createFakeSpawn(() => ({
      code: 0,
      stdout: [
        Buffer.from(JSON.stringify({ success: true, text: '中文内容：公式与底纹' }), 'utf8'),
      ],
    }));
    const exSplit = new StatelessCliExecutor(binary, dir, { spawn: split.spawn });
    const got = await exSplit.runCommand('a.docx', 'get', ['/body']);
    assert.equal(got.data.text, '中文内容：公式与底纹');

    assert.equal(typeof ex.flushBeforeExternalRead, 'function');
    assert.equal(typeof ex.disposeTask, 'function');
    await ex.flushBeforeExternalRead();
    await ex.disposeTask();
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('原生退出 2 在无结构化警告时仍保留 2，并附有界 stderr 诊断且不重放', async () => {
  const dir = await tempDir();
  try {
    const plain = JSON.stringify({ success: true, data: { changed: true } });
    const diag = `诊断第一行：属性未支持\n${'冗长诊断'.repeat(200)}`;
    const warn = createFakeSpawn(() => ({ code: 2, stdout: [plain], stderr: [diag] }));
    const ex = new StatelessCliExecutor(binary, dir, { spawn: warn.spawn });
    const res = await ex.runCommand('C:/work/draft.docx', 'set', ['/body/p[1]', '--noop']);
    assert.equal(res.exitCode, 2);
    assert.deepEqual(res.data, { changed: true });
    assert.ok(res.warnings.length > 0, '无结构化警告时必须补充诊断警告');
    const text = res.warnings.map((w) => `${w.code}:${w.message}`).join('\n');
    assert.match(text, /诊断第一行/);
    assert.ok(res.warnings[0].message.length <= 500, '补充诊断须有界');
    assert.equal(warn.calls.length, 1, '不得重试或重放');

    // 批量与纯文本命令同样保留 2；纯文本输出不得被诊断污染
    const batchWarn = createFakeSpawn(() => ({
      code: 2,
      stdout: ['{"success":true,"items":[{"index":0,"ok":true}]}'],
      stderr: ['批量诊断'],
    }));
    const exBatch = new StatelessCliExecutor(binary, dir, { spawn: batchWarn.spawn });
    const batchRes = await exBatch.runBatch('a.docx', [{ command: 'set', path: '/body' }]);
    assert.equal(batchRes.exitCode, 2);
    assert.equal(batchRes.items.length, 1);
    assert.match(batchRes.warnings.map((w) => w.message).join('\n'), /批量诊断/);
    assert.equal(batchWarn.calls.length, 1);

    const helpWarn = createFakeSpawn(() => ({
      code: 2,
      stdout: ['用法：officecli get <file>'],
      stderr: ['帮助期间诊断'],
    }));
    const exHelp = new StatelessCliExecutor(binary, dir, { spawn: helpWarn.spawn });
    const helpRes = await exHelp.runCommand('a.docx', 'help');
    assert.equal(helpRes.exitCode, 2);
    assert.equal(helpRes.data, '用法：officecli get <file>');
    assert.equal(helpRes.warnings[0].message, '帮助期间诊断');
    assert.equal(helpRes.warnings.length, 1);

    // 无 stderr 也不得降为 0
    const silent = createFakeSpawn(() => ({ code: 2, stdout: [plain] }));
    const exSilent = new StatelessCliExecutor(binary, dir, { spawn: silent.spawn });
    const silentRes = await exSilent.runCommand('a.docx', 'set', ['/body/p[1]']);
    assert.equal(silentRes.exitCode, 2);
    assert.ok(silentRes.warnings.length > 0, '无 stderr 时也需给出通用非空警告');

    // 已有结构化警告：不重复补，索引与告警保持不变
    const structured = createFakeSpawn(() => ({
      code: 2,
      stdout: [
        JSON.stringify({
          success: true,
          data: { changed: true },
          warnings: [{ code: 'UNSUPPORTED', message: '未知属性' }],
          items: [{ index: 1, warnings: [{ code: 'latex-warning', message: '未识别 LaTeX' }] }],
        }),
      ],
      stderr: ['诊断不应出现在告警里'],
    }));
    const exStructured = new StatelessCliExecutor(binary, dir, { spawn: structured.spawn });
    const structuredRes = await exStructured.runCommand('a.docx', 'set', ['/body/p[1]']);
    assert.equal(structuredRes.exitCode, 2);
    assert.deepEqual(
      structuredRes.warnings.map((w) => [w.code, w.message, w.index]),
      [
        ['UNSUPPORTED', '未知属性', undefined],
        ['latex-warning', '未识别 LaTeX', 1],
      ],
    );

    // 退出 0 但 stderr 有诊断：仍为 0，且不凭 stderr 造告警
    const noisyOk = createFakeSpawn(() => ({ code: 0, stdout: [plain], stderr: ['普通诊断'] }));
    const exNoisy = new StatelessCliExecutor(binary, dir, { spawn: noisyOk.spawn });
    assert.equal((await exNoisy.runCommand('a.docx', 'get', ['/body'])).exitCode, 0);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('原生退出 2 接入 mutate 后回滚草稿原字节', async () => {
  const base = await tempDir('dsh-cli-mutate-');
  try {
    const file = await writeFakeDoc(base, '稿.docx', 'v0-content');
    const fake = createFakeSpawn((call) => {
      if (call.args[0] === 'validate') {
        return { code: 0, stdout: [JSON.stringify({ success: true, data: { valid: true } })] };
      }
      // 写入：命令已落盘（由 fn 模拟），原生退出 2 但没有任何结构化警告。
      return { code: 2, stdout: [JSON.stringify({ success: true, data: { changed: true } })] };
    });
    const cli = new StatelessCliExecutor(binary, path.join(base, 'cli-tmp'), { spawn: fake.spawn });
    const tasks = createTasks();
    const ctx = createFakeTaskContext({
      sessionId: 's',
      cwd: base,
      home: path.join(base, 'home'),
      cli,
    });
    const t = await tasks.open(ctx, file, 'edit');
    const before = await sha256File(t.workFile);
    await assert.rejects(
      mutate(t, async () => {
        await writeFile(t.workFile, 'v1-written');
        return await cli.runCommand(t.workFile, 'set', ['/body/p[1]']);
      }),
      (e) => e.code === 'mutation-warning',
    );
    assert.equal(await sha256File(t.workFile), before);
    assert.equal(await readFile(t.workFile, 'utf8'), 'v0-content');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('批处理 40 KiB 中文不进 argv，私有载荷用后清理，取消不留批文件', async () => {
  const dir = await tempDir();
  try {
    const big = '公式内容'.repeat(4000); // > 40 KiB UTF-8
    let payloadText = '';
    let payloadPath = '';
    const fake = createFakeSpawn(async (call) => {
      const idx = call.args.indexOf('--input');
      payloadPath = call.args[idx + 1];
      payloadText = await readFile(payloadPath, 'utf8');
      assert.ok(call.args.includes('--stop-on-error'));
      assert.ok(!call.args.includes('--best-effort'));
      assert.ok(call.args.includes('--json'));
      assert.ok(call.args.includes('batch'));
      return {
        code: 0,
        stdout: [JSON.stringify({ success: true, items: [{ index: 0, ok: true }] })],
      };
    });
    const ex = new StatelessCliExecutor(binary, dir, { spawn: fake.spawn });
    const items = [{ command: 'set', path: '/body/p[1]', props: { text: big } }];
    const res = await ex.runBatch('C:/work/draft.docx', items);
    assert.equal(res.exitCode, 0);
    assert.equal(fake.calls.length, 1);
    assert.ok(payloadText.includes('公式内容'));
    assert.ok(!fake.calls[0].args.some((a) => a.includes(big)), '长内容不得进入命令行参数');
    assert.ok(!existsSync(payloadPath), '批处理载荷用后即删');
    assert.deepEqual(await readdir(dir).then((x) => x.filter((f) => f.startsWith('batch-'))), []);

    // 取消：返回取消错误且不残留批文件
    const ctrl = new AbortController();
    const hanging = createFakeSpawn(async () => {
      ctrl.abort();
      return { code: 0, delayMs: 1000, stdout: [JSON.stringify({ success: true })] };
    });
    const ex2 = new StatelessCliExecutor(binary, dir, { spawn: hanging.spawn });
    await assert.rejects(
      ex2.runBatch('a.docx', items, ctrl.signal),
      (e) => e.code === 'aborted' || e.name === 'AbortError',
    );
    assert.deepEqual(await readdir(dir).then((x) => x.filter((f) => f.startsWith('batch-'))), []);

    // 超时
    const slow = createFakeSpawn(() => ({ code: 0, delayMs: 1000 }));
    const ex3 = new StatelessCliExecutor(binary, dir, { spawn: slow.spawn, timeoutMs: 30 });
    await assert.rejects(
      ex3.runCommand('a.docx', 'get', ['/body']),
      (e) => e.code === 'cli-timeout',
    );
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('真实路径拒绝重定向：联接、目录、伪扩展、中文空格文件可识别', async () => {
  const base = await tempDir();
  const real = path.join(base, 'real');
  const outside = await tempDir();
  try {
    await mkdir(real);
    const good = path.join(real, '报告 初稿.DOCX');
    await writeFile(good, Buffer.from('PK fake docx bytes'));
    const src = await resolveDocument(good, base);
    assert.equal(src.name, '报告 初稿.DOCX');
    assert.equal(src.format, 'docx');
    assert.equal(src.dir, real);
    assert.equal(src.sha256, createHash('sha256').update('PK fake docx bytes').digest('hex'));
    assert.equal(await sha256File(good), src.sha256);

    // 中文空格相对路径
    const rel = await resolveDocument(path.join('real', '报告 初稿.DOCX'), base);
    assert.equal(rel.path, good);

    // 目录
    await assert.rejects(resolveDocument(real, base), (e) => e.code === 'not-a-file');
    // 伪扩展 / 不支持格式
    const txt = path.join(real, 'note.txt');
    await writeFile(txt, 'x');
    await assert.rejects(resolveDocument(txt, base), (e) => e.code === 'unsupported-format');
    // 不存在
    await assert.rejects(
      resolveDocument(path.join(real, 'none.docx'), base),
      (e) => e.code === 'not-found',
    );

    // 目录联接：经联接访问的文件 realpath 与规范路径不一致，必须拒绝
    const junction = path.join(base, 'link-dir');
    let linked = true;
    try {
      await symlink(real, junction, process.platform === 'win32' ? 'junction' : 'dir');
    } catch {
      linked = false;
    }
    if (linked) {
      await assert.rejects(
        resolveDocument(path.join(junction, '报告 初稿.DOCX'), base),
        (e) => e.code === 'path-redirected',
      );
    } else {
      // 没有创建链接权限时至少保证正常路径不误报
      assert.ok(src.path);
    }
  } finally {
    await rm(base, { recursive: true, force: true });
    await rm(outside, { recursive: true, force: true });
  }
});
