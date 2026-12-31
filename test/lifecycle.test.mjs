// 生命周期竞态与坏稿恢复回归：任务注册/关闭闸门、检查点保护副本与恢复目标重校验。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { createTasks } from '../lib/src/core/tasks.js';
import { checkpoint } from '../lib/src/core/checkpoint.js';
import { sha256File } from '../lib/src/core/paths.js';
import { createFakeTaskContext, createFakeCli, writeFakeDoc } from './fixtures/task.mjs';

async function tempDir(prefix = 'dsh-lifecycle-test-') {
  return mkdtemp(path.join(os.tmpdir(), prefix));
}

function deferred() {
  let resolve;
  let reject;
  const promise = new Promise((res, rej) => {
    resolve = res;
    reject = rej;
  });
  return { promise, resolve, reject };
}

function sameFsPath(a, b) {
  const x = path.resolve(a);
  const y = path.resolve(b);
  return process.platform === 'win32' ? x.toLowerCase() === y.toLowerCase() : x === y;
}

function createContentCli() {
  const cli = createFakeCli();
  let validate = async (file) => {
    const text = await readFile(file, 'utf8');
    return { exitCode: 0, data: { valid: text.startsWith('VALID') }, warnings: [], items: [] };
  };
  cli.handler = async ({ verb, file }) => {
    if (verb !== 'validate') return { exitCode: 0, data: {}, warnings: [], items: [] };
    return validate(file);
  };
  return {
    cli,
    setValidate(fn) {
      validate = fn;
    },
    validateCalls(file) {
      return cli.commands.filter(
        (command) =>
          command.verb === 'validate' && (file === undefined || sameFsPath(command.file, file)),
      );
    },
  };
}

test('并发关闭最后一个任务期间开始的 open 仍在当前会话可见且可用', async () => {
  const base = await tempDir();
  try {
    const f1 = await writeFakeDoc(base, '任务一.docx', 'one');
    const f2 = await writeFakeDoc(base, '任务二.docx', 'two');
    const tasks = createTasks();
    const sessionId = 'sess-life-open-visible';
    const home = path.join(base, 'home');
    const ctx = createFakeTaskContext({ sessionId, cwd: base, home });
    const t1 = await tasks.open(ctx, f1, 'edit');

    const entered = deferred();
    const release = deferred();
    const slowCtx = createFakeTaskContext({
      sessionId,
      cwd: base,
      home,
      authorize: async (p, action) => {
        // 旧实现会先捕获会话表再进入这里创建工作目录；停在此处才能复现“写入已移除旧表”。
        if (
          action === 'write' &&
          sameFsPath(path.dirname(p), base) &&
          path.basename(p).startsWith('dsh-任务二.docx-')
        ) {
          entered.resolve();
          await release.promise;
        }
      },
    });
    const pOpen = tasks.open(slowCtx, f2, 'edit');
    await entered.promise;

    // 关闭最后一个任务会把旧会话表从 sessions 删除；进行中的 open 不能写入已移除的旧表。
    const closed = await tasks.close(ctx, t1.taskId, { discard: true });
    assert.equal(closed.retained, false);
    assert.equal(tasks.list(sessionId).length, 0);

    release.resolve();
    const t2 = await pOpen;
    const views = tasks.list(sessionId);
    assert.equal(views.length, 1, '并发关闭后新打开的任务必须仍对当前会话可见');
    assert.equal(views[0].taskId, t2.taskId);
    assert.equal(tasks.getTask(sessionId, t2.taskId), t2);
    assert.equal(await readFile(t2.workFile, 'utf8'), 'two');

    const results = await tasks.closeSession(ctx);
    assert.deepEqual(
      results.map((r) => r.taskId),
      [t2.taskId],
    );
    assert.equal(tasks.list(sessionId).length, 0);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('closeSession 等待进行中的 open 并纳入关闭，关闭期间拒绝新 open 且完成后可复用会话', async () => {
  const base = await tempDir();
  try {
    const f1 = await writeFakeDoc(base, '关闭一.docx', 'one');
    const f2 = await writeFakeDoc(base, '关闭二.docx', 'two');
    const f3 = await writeFakeDoc(base, '关闭三.docx', 'three');
    const tasks = createTasks();
    const sessionId = 'sess-life-close-session';
    const home = path.join(base, 'home');
    const ctx = createFakeTaskContext({ sessionId, cwd: base, home });
    const t1 = await tasks.open(ctx, f1, 'edit');

    const entered = deferred();
    const release = deferred();
    const slowCtx = createFakeTaskContext({
      sessionId,
      cwd: base,
      home,
      authorize: async (p, action) => {
        if (action === 'read' && sameFsPath(p, f2)) {
          entered.resolve();
          await release.promise;
        }
      },
    });
    const pOpen = tasks.open(slowCtx, f2, 'edit');
    await entered.promise;

    const pClose = tasks.closeSession(ctx);
    // closeSession 已同步进入 closing 状态；此前已开始的 open 继续完成并纳入本次关闭。
    await assert.rejects(
      tasks.open(ctx, f3, 'read'),
      (e) => e.code === 'session-closing',
      '关闭期间新 open 必须被拒绝而不是泄漏到旧表',
    );
    assert.equal(tasks.list(sessionId).length, 1, '关闭期间不得注册新任务');
    assert.equal(
      (await readdir(base)).some((name) => name.startsWith('dsh-关闭三.docx-')),
      false,
      '被拒绝的 open 不得创建工作目录',
    );

    release.resolve();
    const [t2, results] = await Promise.all([pOpen, pClose]);
    assert.deepEqual(
      results.map((r) => r.taskId).sort(),
      [t1.taskId, t2.taskId].sort(),
      'closeSession 必须等进行中的 open 完成并将其任务一并关闭',
    );
    assert.equal(tasks.list(sessionId).length, 0);
    assert.equal(tasks.getTask(sessionId, t1.taskId), undefined);
    assert.equal(tasks.getTask(sessionId, t2.taskId), undefined);

    // 关闭结束后会话可重新 open；closing 状态不得永久保留。
    const after = await tasks.open(ctx, f1, 'read');
    assert.equal(tasks.list(sessionId).length, 1);
    await tasks.close(ctx, after.taskId, { discard: true });
    assert.equal(tasks.list(sessionId).length, 0);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('closeSession 等待失败的 open 清理完成后关闭其余任务，不泄漏也不挂起', async () => {
  const base = await tempDir();
  try {
    const f1 = await writeFakeDoc(base, '失败一.docx', 'one');
    const f2 = await writeFakeDoc(base, '失败二.docx', 'two');
    const tasks = createTasks();
    const sessionId = 'sess-life-close-failed-open';
    const home = path.join(base, 'home');
    const ctx = createFakeTaskContext({ sessionId, cwd: base, home });
    const t1 = await tasks.open(ctx, f1, 'edit');

    const entered = deferred();
    const release = deferred();
    const failingCtx = createFakeTaskContext({
      sessionId,
      cwd: base,
      home,
      authorize: async (p, action) => {
        if (action === 'read' && sameFsPath(p, f2)) {
          entered.resolve();
          await release.promise;
          throw Object.assign(new Error('拒绝读取'), { code: 'permission-denied' });
        }
      },
    });
    const pOpen = tasks.open(failingCtx, f2, 'edit');
    await entered.promise;

    const pClose = tasks.closeSession(ctx);
    release.resolve();
    const [openError, results] = await Promise.all([
      pOpen.then(
        () => null,
        (err) => err,
      ),
      pClose,
    ]);
    assert.equal(openError?.code, 'permission-denied');
    assert.deepEqual(
      results.map((r) => r.taskId),
      [t1.taskId],
    );
    assert.equal(tasks.list(sessionId).length, 0);
    assert.equal(
      (await readdir(base)).some((name) => name.startsWith('dsh-失败二.docx-')),
      false,
      '失败 open 不得残留工作目录',
    );
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('closeSession 等待已开始的 close(ctx,id) 真正完成，不提前返回正在关闭', async () => {
  const base = await tempDir();
  try {
    const f1 = await writeFakeDoc(base, '关闭中.docx', 'one');
    const cli = createFakeCli();
    const disposeEntered = deferred();
    const disposeRelease = deferred();
    cli.disposeTask = async () => {
      disposeEntered.resolve();
      await disposeRelease.promise;
    };
    const tasks = createTasks();
    const sessionId = 'sess-life-close-waits-inflight';
    const home = path.join(base, 'home');
    const ctx = createFakeTaskContext({ sessionId, cwd: base, home, cli });
    const t1 = await tasks.open(ctx, f1, 'edit');

    const pClose = tasks.close(ctx, t1.taskId, { discard: true });
    await disposeEntered.promise;
    assert.equal(t1.closing, true);

    const pSession = tasks.closeSession(ctx);
    let sessionSettled = false;
    pSession.then(
      () => {
        sessionSettled = true;
      },
      () => {
        sessionSettled = true;
      },
    );
    await new Promise((resolve) => setImmediate(resolve));
    assert.equal(sessionSettled, false, 'closeSession 必须等待进行中的 close(ctx,id) 完成');

    disposeRelease.resolve();
    const [closed, results] = await Promise.all([pClose, pSession]);
    assert.equal(closed.retained, false);
    assert.deepEqual(
      results.map((r) => r.taskId),
      [t1.taskId],
    );
    assert.equal(results[0].retained, false);
    assert.equal(
      results[0].reason,
      closed.reason,
      'closeSession 不得用“任务正在关闭”代替真实关闭结果',
    );
    assert.equal(results[0].workspaceDir, closed.workspaceDir);
    assert.equal(tasks.list(sessionId).length, 0);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('坏稿不能直接创建检查点，但恢复历史检查点成功；保护副本仅存原始字节并标记未校验', async () => {
  const base = await tempDir();
  try {
    const file = await writeFakeDoc(base, '稿.docx', 'VALID-v1');
    const cli = createContentCli();
    const tasks = createTasks();
    const ctx = createFakeTaskContext({
      sessionId: 'sess-life-checkpoint',
      cwd: base,
      home: path.join(base, 'home'),
      cli: cli.cli,
    });
    const t = await tasks.open(ctx, file, 'edit');

    const created = await checkpoint(t, { task: t.taskId, action: 'create', note: '初稿' });
    assert.equal(created.length, 1);
    assert.equal(created[0].validated, true, '普通 create 校验通过后写入 validated=true');

    await writeFile(t.workFile, 'BROKEN-v2');
    const brokenHash = await sha256File(t.workFile);
    await assert.rejects(
      checkpoint(t, { task: t.taskId, action: 'create', note: '坏稿' }),
      (e) => e.code === 'validation-failed',
      '普通 create 仍必须做结构校验',
    );
    assert.equal((await checkpoint(t, { task: t.taskId, action: 'list' })).length, 1);

    // 模拟真实损坏：CLI 对坏稿的 validate 直接抛错。恢复历史检查点不得依赖校验当前稿或保护副本。
    cli.setValidate(async (target) => {
      const text = await readFile(target, 'utf8');
      if (text.startsWith('VALID')) {
        return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
      }
      throw Object.assign(new Error('OfficeCLI 校验进程崩溃'), { code: 'cli-crash' });
    });
    const draftValidatesBefore = cli.validateCalls(t.workFile).length;
    const restored = await checkpoint(t, { task: t.taskId, action: 'restore', version: 1 });
    assert.equal(await readFile(t.workFile, 'utf8'), 'VALID-v1');
    assert.equal(
      cli.validateCalls(t.workFile).length,
      draftValidatesBefore,
      '恢复历史检查点不得校验坏稿阻塞恢复',
    );
    const guard = restored.find((c) => c.version === 2);
    assert.ok(guard, '恢复前必须保存保护副本');
    assert.equal(guard.validated, false, '保护副本只保存原始字节，必须明确标记未校验');
    assert.equal(guard.sha256, brokenHash);
    assert.equal(await readFile(guard.path, 'utf8'), 'BROKEN-v2');
    assert.match(guard.note ?? '', /恢复 v1 前自动备份/);

    const ledger = JSON.parse(
      await readFile(path.join(t.workspaceDir, '.officecli-task.json'), 'utf8'),
    );
    assert.equal(ledger.checkpoints.find((c) => c.version === 2).validated, false);

    // 未校验的保护副本作为恢复目标：先重新校验该副本，失败/取消/非预期异常都不得被吞掉或恢复草稿。
    const assertDraftUntouched = async () => {
      assert.equal(await readFile(t.workFile, 'utf8'), 'VALID-v1');
      assert.equal((await checkpoint(t, { task: t.taskId, action: 'list' })).length, 2);
    };

    cli.setValidate(async () => ({
      exitCode: 0,
      data: { valid: false, errors: ['XML 损坏'] },
      warnings: [],
      items: [],
    }));
    await assert.rejects(
      checkpoint(t, { task: t.taskId, action: 'restore', version: 2 }),
      (e) => e.code === 'validation-failed',
    );
    await assertDraftUntouched();

    cli.setValidate(async () => {
      throw Object.assign(new Error('已取消'), { name: 'AbortError', code: 'ABORT_ERR' });
    });
    await assert.rejects(
      checkpoint(t, { task: t.taskId, action: 'restore', version: 2 }),
      (e) => e.name === 'AbortError' || e.code === 'ABORT_ERR' || e.code === 'aborted',
      '取消不得被吞掉',
    );
    await assertDraftUntouched();

    cli.setValidate(async () => {
      throw Object.assign(new Error('CLI 非结构性故障'), { code: 'cli-crash' });
    });
    await assert.rejects(
      checkpoint(t, { task: t.taskId, action: 'restore', version: 2 }),
      (e) => e.code === 'cli-crash',
      '非结构性失败不得被吞掉',
    );
    await assertDraftUntouched();
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('有效保护副本重校验后可恢复，且状态判断不依赖用户可编辑 note', async () => {
  const base = await tempDir();
  try {
    const file = await writeFakeDoc(base, '有效稿.docx', 'VALID-A');
    const cli = createContentCli();
    const tasks = createTasks();
    const ctx = createFakeTaskContext({
      sessionId: 'sess-life-valid-guard',
      cwd: base,
      home: path.join(base, 'home'),
      cli: cli.cli,
    });
    const t = await tasks.open(ctx, file, 'edit');

    const created = await checkpoint(t, { task: t.taskId, action: 'create', note: 'A' });
    const v1 = created[0];
    assert.equal(v1.validated, true);

    await writeFile(t.workFile, 'VALID-B');
    const restored = await checkpoint(t, {
      task: t.taskId,
      action: 'restore',
      version: v1.version,
    });
    assert.equal(await readFile(t.workFile, 'utf8'), 'VALID-A');
    const guard = restored.find((c) => c.version === 2);
    assert.ok(guard);
    assert.equal(guard.validated, false, '保护副本即使来自有效草稿也只存字节且标记未校验');
    assert.equal(await readFile(guard.path, 'utf8'), 'VALID-B');

    // 保护副本作为恢复目标：重新校验通过后允许恢复为草稿。
    const callsBefore = cli.validateCalls().length;
    const afterGuard = await checkpoint(t, {
      task: t.taskId,
      action: 'restore',
      version: guard.version,
    });
    assert.equal(await readFile(t.workFile, 'utf8'), 'VALID-B');
    const guardValidates = cli.validateCalls().slice(callsBefore);
    assert.ok(
      guardValidates.some((command) => sameFsPath(command.file, guard.path)),
      '未校验的保护副本作为恢复目标前必须重新校验该副本',
    );
    const nextGuard = afterGuard.find((c) => c.version === 3);
    assert.ok(nextGuard);
    assert.equal(nextGuard.validated, false);
    assert.equal(await readFile(nextGuard.path, 'utf8'), 'VALID-A');

    // 用户可编辑的 note 即使伪装成保护副本说明，也不能让普通检查点变成未校验状态。
    const spoofNote = '恢复 v1 前自动备份（未校验原始草稿）';
    const spoofed = await checkpoint(t, { task: t.taskId, action: 'create', note: spoofNote });
    const spoof = spoofed.find((c) => c.version === 4);
    assert.ok(spoof);
    assert.equal(spoof.validated, true, '普通 create 通过校验后必须独立于 note 标记为已校验');

    await writeFile(t.workFile, 'BROKEN-NOTE');
    cli.setValidate(async (target) => {
      const text = await readFile(target, 'utf8');
      if (text.startsWith('VALID')) {
        return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
      }
      throw Object.assign(new Error('坏稿校验崩溃'), { code: 'cli-crash' });
    });
    const beforeSpoofRestore = cli.validateCalls(spoof.path).length;
    const spoofRestored = await checkpoint(t, {
      task: t.taskId,
      action: 'restore',
      version: spoof.version,
    });
    assert.equal(await readFile(t.workFile, 'utf8'), 'VALID-B');
    assert.equal(
      cli.validateCalls(spoof.path).slice(beforeSpoofRestore).length,
      0,
      '已校验的普通检查点恢复不应因 note 伪装而重新校验',
    );
    const brokenGuard = spoofRestored.find((c) => c.version === 5);
    assert.ok(brokenGuard);
    assert.equal(brokenGuard.validated, false);
    assert.equal(await readFile(brokenGuard.path, 'utf8'), 'BROKEN-NOTE');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('旧台账缺少 validated 字段不默认为有效：作为恢复目标前必须重新校验', async () => {
  const base = await tempDir();
  try {
    const file = await writeFakeDoc(base, '旧台账.docx', 'VALID-LEGACY');
    const cli = createContentCli();
    const tasks = createTasks();
    const ctx = createFakeTaskContext({
      sessionId: 'sess-life-legacy-ledger',
      cwd: base,
      home: path.join(base, 'home'),
      cli: cli.cli,
    });
    const t = await tasks.open(ctx, file, 'edit');
    const created = await checkpoint(t, { task: t.taskId, action: 'create', note: '旧版' });
    const v1 = created[0];

    const ledgerPath = path.join(t.workspaceDir, '.officecli-task.json');
    const ledger = JSON.parse(await readFile(ledgerPath, 'utf8'));
    delete ledger.checkpoints[0].validated;
    await writeFile(ledgerPath, JSON.stringify(ledger));

    cli.setValidate(async (target) => {
      if (sameFsPath(target, v1.path)) {
        return { exitCode: 0, data: { valid: false }, warnings: [], items: [] };
      }
      return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
    });
    const before = await readFile(t.workFile, 'utf8');
    await assert.rejects(
      checkpoint(t, { task: t.taskId, action: 'restore', version: v1.version }),
      (e) => e.code === 'validation-failed',
      '缺少 validated 标识的旧检查点不得默认为有效文档',
    );
    assert.equal(await readFile(t.workFile, 'utf8'), before);
    assert.equal((await checkpoint(t, { task: t.taskId, action: 'list' })).length, 1);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});
