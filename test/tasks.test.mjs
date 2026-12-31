// T05：会话任务隔离、只读临时副本、强制同级工作目录与串行访问测试。
import test, { mock } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import {
  access,
  mkdtemp,
  mkdir,
  readFile,
  readdir,
  rename,
  rm,
  rmdir,
  symlink,
  writeFile,
} from 'node:fs/promises';
import { syncBuiltinESMExports } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { createTasks, workspaceDirName } from '../lib/src/core/tasks.js';
import { resolveDocument } from '../lib/src/core/paths.js';
import { createFakeTaskContext, writeFakeDoc } from './fixtures/task.mjs';

async function tempDir(prefix = 'dsh-tasks-test-') {
  return mkdtemp(path.join(os.tmpdir(), prefix));
}

test('同文件两会话不串稿；只读副本不落源目录，读写拒绝', async () => {
  const base = await tempDir();
  try {
    const taskFile = await writeFakeDoc(base, '年度报告.docx', 'PK fake-docx-v1');
    const tasks = createTasks();
    const home = path.join(base, 'home');
    const ctxA = createFakeTaskContext({ sessionId: 'sess-a', cwd: base, home });
    const ctxB = createFakeTaskContext({ sessionId: 'sess-b', cwd: base, home });

    const ro = await tasks.open(ctxA, '年度报告.docx', 'read');
    assert.equal(ro.workspaceDir, null);
    assert.equal(ro.workspaceIdentity, null);
    assert.equal(ro.lastKnownLocation, null);
    assert.equal(ro.ledger.workspaceDir, path.dirname(ro.workFile));
    assert.equal(ro.internal, path.join(ro.ledger.workspaceDir, '.internal'));
    assert.equal(fs.existsSync(path.join(ro.ledger.workspaceDir, '.officecli-task.json')), false);
    assert.equal(ro.mode, 'read');
    assert.deepEqual(
      (await readdir(base)).sort(),
      ['年度报告.docx'],
      '只读打开不得在源目录创建任何目录',
    );
    assert.notEqual(ro.workFile, taskFile);
    assert.equal(await readFile(ro.workFile, 'utf8'), 'PK fake-docx-v1');

    const rw = await tasks.open(ctxB, taskFile, 'edit');
    assert.ok(rw.workspaceDir);
    assert.equal(path.dirname(rw.workspaceDir), base);
    assert.match(path.basename(rw.workspaceDir), /^dsh-年度报告\.docx-\d{6}-\d{6}-[0-9a-f]{8}$/);
    assert.equal(rw.workFile, path.join(rw.workspaceDir, 'draft', '年度报告.docx'));
    assert.notEqual(ro.workFile, rw.workFile);
    assert.equal(await readFile(taskFile, 'utf8'), 'PK fake-docx-v1', '源文件全程不变');
    assert.ok(rw.workspaceIdentity, '编辑任务必须绑定创建时目录身份');
    assert.equal(typeof rw.workspaceIdentity.dev, 'string');
    assert.equal(typeof rw.workspaceIdentity.ino, 'string');
    assert.doesNotThrow(() => JSON.stringify(rw.workspaceIdentity));
    const ledger = JSON.parse(
      await readFile(path.join(rw.workspaceDir, '.officecli-task.json'), 'utf8'),
    );
    assert.equal(rw.lastKnownLocation, rw.workspaceDir);
    assert.deepEqual(ledger, rw.ledger);
    assert.notEqual(ro.ledger.checkpoints, rw.ledger.checkpoints);
    assert.notEqual(ro.ledger.deliveries, rw.ledger.deliveries);
    assert.equal('workspaceIdentity' in ledger, false, '目录身份不得写入台账');

    // 跨会话访问被拒绝
    await assert.rejects(
      tasks.use(ctxA, rw.taskId, false, async (t) => readFile(t.workFile, 'utf8')),
      (e) => e.code === 'task-not-found',
    );
    // 只读任务写拒绝
    await assert.rejects(
      tasks.use(ctxA, ro.taskId, true, async () => 'never'),
      (e) => e.code === 'tool-denied',
    );
    // 任务视图不暴露 workFile/internal 路径
    const viewsA = tasks.list('sess-a');
    assert.equal(viewsA.length, 1);
    assert.equal(viewsA[0].taskId, ro.taskId);
    assert.equal(viewsA[0].workspaceDir, null);
    assert.equal('workFile' in viewsA[0], false);
    assert.equal(tasks.list('sess-b')[0].taskId, rw.taskId);
    assert.equal(tasks.list('sess-c').length, 0);
    await tasks.closeSession(ctxA);
    assert.equal(fs.existsSync(ro.ledger.workspaceDir), false);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('串行队列：同任务互斥、不同任务不阻塞；长中文与冲突命名', async () => {
  const base = await tempDir();
  try {
    const f1 = await writeFakeDoc(base, '一.docx', 'one');
    const longName = `${'超长中文名称'.repeat(11)}.docx`; // >200 UTF-8 字节
    const f2 = await writeFakeDoc(base, longName, 'two');
    const tasks = createTasks();
    const fixed = new Date('2026-12-26T10:20:30');
    const home = path.join(base, 'home');
    const ctx = createFakeTaskContext({ sessionId: 'sess-q', cwd: base, home, now: () => fixed });
    const ctx2 = createFakeTaskContext({ sessionId: 'sess-q2', cwd: base, home, now: () => fixed });

    const t1 = await tasks.open(ctx, f1, 'edit');
    const t2 = await tasks.open(ctx, f1, 'edit'); // 同秒同名不同 ID
    assert.equal(path.basename(t1.workspaceDir), `dsh-一.docx-261226-102030-${t1.taskId}`);
    assert.notEqual(t1.taskId, t2.taskId);
    assert.notEqual(t1.workspaceDir, t2.workspaceDir);

    const longTask = await tasks.open(ctx2, f2, 'edit');
    assert.ok(Buffer.byteLength(path.basename(longTask.workspaceDir), 'utf8') <= 200);
    assert.match(path.basename(longTask.workspaceDir), /-[0-9a-f]{8}$/);
    assert.ok(path.basename(longTask.workspaceDir).includes('.docx-'), '超长文件名保留扩展名');

    // 同任务串行：第二个不会在第一个释放前执行
    const order = [];
    const p1 = tasks.use(ctx, t1.taskId, false, async () => {
      order.push('a-start');
      await new Promise((r) => setTimeout(r, 60));
      order.push('a-end');
      return 1;
    });
    const p2 = tasks.use(ctx, t1.taskId, false, async () => {
      order.push('b-start');
      return 2;
    });
    const pOther = tasks.use(ctx2, longTask.taskId, false, async () => {
      order.push('other');
      return 3;
    });
    const [r1, r2, r3] = await Promise.all([p1, p2, pOther]);
    assert.deepEqual([r1, r2, r3], [1, 2, 3]);
    assert.ok(order.indexOf('a-end') < order.indexOf('b-start'), '同任务必须串行');
    assert.ok(order.indexOf('other') < order.indexOf('a-end'), '不同任务不得互相阻塞');

    // 授权拒绝：不创建工作目录
    const denied = createFakeTaskContext({
      sessionId: 'denied',
      cwd: base,
      home,
      authorize: async (_p, action) => {
        if (action === 'write')
          throw Object.assign(new Error('无写权限'), { code: 'permission-denied' });
      },
    });
    const before = await readdir(base);
    await assert.rejects(tasks.open(denied, f1, 'edit'), (e) => e.code === 'permission-denied');
    assert.deepEqual(await readdir(base), before, '授权失败不得留下工作目录');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('权限拒绝先于路径探查与源读取：不得读源内容，编辑拒绝不创建工作目录', async () => {
  const base = await tempDir();
  try {
    const file = await writeFakeDoc(base, '拒绝源.docx', 'secret-source');
    const home = path.join(base, 'home');
    const tasks = createTasks();
    const missing = path.join(base, '不存在.docx');
    const deny = (actions) =>
      createFakeTaskContext({
        sessionId: `denied-${actions.join('-')}`,
        cwd: base,
        home,
        authorize: async (_p, action) => {
          if (actions.includes(action))
            throw Object.assign(new Error(`无 ${action} 权限`), { code: 'permission-denied' });
        },
      });

    // 不存在路径也必须先拒绝权限，而不是先报 not-found
    const denyAll = deny(['read', 'write']);
    await assert.rejects(
      tasks.open(denyAll, missing, 'read'),
      (e) => e.code === 'permission-denied',
      '只读拒绝必须优先于路径探查',
    );
    await assert.rejects(
      tasks.open(denyAll, missing, 'edit'),
      (e) => e.code === 'permission-denied',
      '编辑写拒绝必须优先于路径探查',
    );
    assert.deepEqual(await readdir(base), ['拒绝源.docx'], '拒绝时不得留下工作目录');

    // 已存在源文件：读拒绝与编辑写拒绝都不得读取源内容
    const originalReadStream = fs.createReadStream;
    let sourceReads = 0;
    const readMock = mock.method(fs, 'createReadStream', (...args) => {
      sourceReads += 1;
      return originalReadStream(...args);
    });
    syncBuiltinESMExports();
    try {
      const denyRead = deny(['read']);
      await assert.rejects(
        tasks.open(denyRead, file, 'read'),
        (e) => e.code === 'permission-denied',
      );
      const denyWrite = deny(['write']);
      await assert.rejects(
        tasks.open(denyWrite, file, 'edit'),
        (e) => e.code === 'permission-denied',
      );
      assert.equal(sourceReads, 0, '拒绝时不得读取源文件内容');
      await resolveDocument(file, base);
      assert.ok(sourceReads > 0, 'createReadStream 监视必须能捕获源内容读取');
    } finally {
      readMock.mock.restore();
      syncBuiltinESMExports();
    }
    assert.deepEqual(await readdir(base), ['拒绝源.docx'], '编辑写拒绝不得创建工作目录');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('工作目录候选路径写授权拒绝：不得创建目录且保留权限错误', async () => {
  const base = await tempDir();
  try {
    const file = await writeFakeDoc(base, '候选授权.docx', 'candidate-auth');
    const tasks = createTasks();
    const home = path.join(base, 'home');
    const authorized = [];
    const ctx = createFakeTaskContext({
      sessionId: 'denied-workspace',
      cwd: base,
      home,
      now: () => new Date('2026-12-26T10:20:30'),
      authorize: async (p, action) => {
        authorized.push({ path: p, action });
        const isCandidate =
          path.dirname(p) === base && path.basename(p).startsWith('dsh-候选授权.docx-');
        if (action === 'write' && isCandidate)
          throw Object.assign(new Error('无工作目录写权限'), { code: 'permission-denied' });
      },
    });

    await assert.rejects(
      tasks.open(ctx, file, 'edit'),
      (e) => e.code === 'permission-denied' && /工作目录写权限/.test(e.message),
      '候选目录写拒绝必须原样抛出，不得转成通用错误',
    );
    assert.equal(tasks.list('denied-workspace').length, 0);
    assert.deepEqual(await readdir(base), ['候选授权.docx'], '拒绝后不得创建工作目录');
    assert.ok(
      authorized.some(
        (c) =>
          c.action === 'write' &&
          path.dirname(c.path) === base &&
          path.basename(c.path).startsWith('dsh-候选授权.docx-'),
      ),
      '应在创建前对实际工作目录候选路径请求写授权',
    );
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('关闭前排队项完成，开始关闭后新项拒绝且队尾后清理', async () => {
  const base = await tempDir();
  try {
    const file = await writeFakeDoc(base, '关闭队列.docx', 'close-queue');
    const tasks = createTasks();
    const ctx = createFakeTaskContext({ sessionId: 'sess-close-queue', cwd: base });
    const task = await tasks.open(ctx, file, 'edit');
    const order = [];
    let releaseFirst = () => {};
    let markStarted = () => {};
    const firstGate = new Promise((resolve) => {
      releaseFirst = resolve;
    });
    const firstStarted = new Promise((resolve) => {
      markStarted = resolve;
    });

    const p1 = tasks.use(ctx, task.taskId, false, async () => {
      order.push('q1-start');
      markStarted();
      await firstGate;
      const draft = await readFile(task.workFile, 'utf8');
      assert.equal(draft, 'close-queue', '排队任务执行时草稿仍应存在');
      order.push('q1-end');
      return 1;
    });
    await firstStarted;
    const p2 = tasks.use(ctx, task.taskId, false, async () => {
      order.push('q2-start');
      const draft = await readFile(task.workFile, 'utf8');
      assert.equal(draft, 'close-queue', '队尾任务清理前仍应可读草稿');
      order.push('q2-end');
      return 2;
    });

    const closePromise = tasks.close(ctx, task.taskId, { discard: true });
    await assert.rejects(
      tasks.use(ctx, task.taskId, false, async () => {
        order.push('late');
        return 3;
      }),
      (e) => e.code === 'task-closed',
      '开始关闭后新入队请求必须拒绝',
    );
    releaseFirst();

    const [r1, r2, closeResult] = await Promise.all([p1, p2, closePromise]);
    assert.deepEqual([r1, r2], [1, 2], '关闭前已接收的排队项都应完成');
    assert.deepEqual(order, ['q1-start', 'q1-end', 'q2-start', 'q2-end']);
    assert.equal(closeResult.retained, false, 'cleanupMode=auto 且 discard 时应清理工作目录');
    await assert.rejects(access(task.workspaceDir), '工作目录应在队尾任务结束后才被清理');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('workspaceDirName 清理非法字符并限制 200 字节', () => {
  const at = new Date('2026-12-26T10:20:30');
  const name = workspaceDirName('a<b>:c"d/e\\f|g?h* .docx', 'deadbeef', at);
  assert.ok(name.startsWith('dsh-'));
  assert.ok(!/[<>:"/\\|?*]/.test(name.slice(4, -25)));
  assert.ok(name.endsWith('-deadbeef'));
  const long = workspaceDirName(`${'报告'.repeat(100)}.docx`, '0123abcd', at);
  assert.ok(Buffer.byteLength(long, 'utf8') <= 200);
  assert.ok(long.endsWith('.docx-261226-102030-0123abcd'));
});

test('关闭清理前重新请求工作目录写授权：拒绝则保留工作目录但仍关闭任务', async () => {
  const base = await tempDir();
  try {
    const file = await writeFakeDoc(base, '关闭授权.docx', 'close-auth');
    const tasks = createTasks();
    const home = path.join(base, 'home');
    let allowWrite = true;
    const ctx = createFakeTaskContext({
      sessionId: 'sess-close-auth',
      cwd: base,
      home,
      authorize: async (_p, action) => {
        if (!allowWrite && action === 'write')
          throw Object.assign(new Error('关闭时无写权限'), { code: 'permission-denied' });
      },
    });

    const task = await tasks.open(ctx, file, 'edit');
    assert.ok(task.workspaceDir);
    allowWrite = false;

    const closeResult = await tasks.close(ctx, task.taskId, { discard: true });
    assert.equal(closeResult.retained, true, '工作目录写授权拒绝时必须保留不清理');
    assert.ok(
      typeof closeResult.reason === 'string' && /权限|授权/.test(closeResult.reason),
      '保留原因应说明写授权被拒绝',
    );
    assert.equal(tasks.list('sess-close-auth').length, 0, '任务本身仍应关闭移除');
    await access(task.workspaceDir);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('关闭发生未预期异常时解除 closing 并可重试；正常保留不复活已注销任务', async () => {
  const base = await tempDir();
  try {
    const file = await writeFakeDoc(base, '关闭异常.docx', 'close-error');
    const tasks = createTasks();
    const ctx = createFakeTaskContext({ sessionId: 'sess-close-error', cwd: base });
    const task = await tasks.open(ctx, file, 'edit');
    await writeFile(task.workFile, 'draft-v2');

    const explodingOptions = {
      get discard() {
        throw new Error('注入未预期的关闭异常');
      },
    };
    await assert.rejects(tasks.close(ctx, task.taskId, explodingOptions), /注入未预期的关闭异常/);
    assert.equal(task.closing, false, '关闭异常未完成时必须解除 closing');
    assert.equal(task.closed, false, '异常关闭不得标记为已关闭');
    assert.equal(tasks.list('sess-close-error').length, 1, '异常后任务仍应注册');

    const retry = await tasks.close(ctx, task.taskId);
    assert.equal(retry.retained, true, '消除故障后重试应正常走完关闭流程');
    assert.ok(await access(task.workspaceDir).then(() => true), '重试未交付仍应保留目录');
    assert.equal(await readFile(task.workFile, 'utf8'), 'draft-v2');
    assert.equal(task.closing, true, '正常保留也是关闭成功，不得解除 closing');
    assert.equal(task.closed, true);
    assert.equal(tasks.list('sess-close-error').length, 0);
    await assert.rejects(
      tasks.close(ctx, task.taskId),
      (e) => e.code === 'task-not-found',
      '已注销任务不得被复活',
    );
    assert.equal(tasks.getTask('sess-close-error', task.taskId), undefined);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('编辑任务 use 复核草稿与真实路径；祖先换目录联接时禁止操作且关闭保留不误删', async () => {
  const base = await tempDir();
  const outside = await mkdtemp(path.join(os.tmpdir(), 'dsh-tasks-outside-'));
  let junction;
  try {
    const src = path.join(base, 'src');
    await mkdir(src);
    const file = await writeFakeDoc(src, '联接稿.docx', 'link-source');
    const tasks = createTasks();
    const ctx = createFakeTaskContext({
      sessionId: 'sess-link',
      cwd: base,
      home: path.join(base, 'home'),
    });
    const task = await tasks.open(ctx, file, 'edit');
    assert.ok(task.workspaceDir);

    // 草稿被替换为目录：不是常规文件时必须拒绝且不执行回调。
    await rm(task.workFile, { force: true });
    await mkdir(task.workFile);
    let called = 0;
    await assert.rejects(
      tasks.use(ctx, task.taskId, false, async () => {
        called += 1;
        return 'x';
      }),
      (e) => e.code === 'path-redirected',
      '草稿不是常规文件时 use 必须拒绝',
    );
    await assert.rejects(
      tasks.use(ctx, task.taskId, true, async () => {
        called += 1;
        return 'y';
      }),
      (e) => e.code === 'path-redirected',
      '写操作同样不得绕过草稿复核',
    );
    assert.equal(called, 0, '复核失败不得执行回调');

    // 恢复草稿为常规文件，再模拟祖先目录被换为目录联接。
    await rm(task.workFile, { recursive: true, force: true });
    await writeFile(task.workFile, 'link-source');
    const wsName = path.basename(task.workspaceDir);
    const outsideWs = path.join(outside, wsName);
    await mkdir(path.join(outsideWs, 'draft'), { recursive: true });
    await mkdir(path.join(outsideWs, 'checkpoints'), { recursive: true });
    await mkdir(path.join(outsideWs, '.internal'), { recursive: true });
    await writeFile(path.join(outsideWs, 'draft', '联接稿.docx'), 'outside-draft');
    const ledgerText = await readFile(path.join(task.workspaceDir, '.officecli-task.json'), 'utf8');
    await writeFile(path.join(outsideWs, '.officecli-task.json'), ledgerText);

    let linked = true;
    try {
      await rename(src, path.join(base, 'src-moved'));
      await symlink(outside, src, process.platform === 'win32' ? 'junction' : 'dir');
      junction = src;
    } catch {
      linked = false;
    }
    if (!linked) return;

    await assert.rejects(
      tasks.use(ctx, task.taskId, false, async () => {
        called += 1;
        return 'read';
      }),
      (e) => e.code === 'path-redirected',
      '祖先换为目录联接后只读操作也必须禁止',
    );
    await assert.rejects(
      tasks.use(ctx, task.taskId, true, async () => {
        called += 1;
        return 'write';
      }),
      (e) => e.code === 'path-redirected',
      '祖先换为目录联接后写操作也必须禁止',
    );
    assert.equal(called, 0, '重定向后不得执行回调');

    const closed = await tasks.close(ctx, task.taskId, { discard: true });
    assert.equal(closed.retained, true, '真实路径复核失败时关闭必须保留');
    assert.match(closed.reason, /重定向|链接|联接|真实路径/);
    assert.ok(await access(outsideWs).then(() => true), '不得误删经联接指向的目标目录');
    assert.ok(
      await access(path.join(base, 'src-moved', wsName)).then(() => true),
      '原工作目录应保留',
    );
    assert.equal(tasks.list('sess-link').length, 0, '任务本身仍应关闭移除');
  } finally {
    if (junction) await rmdir(junction).catch(() => undefined);
    await rm(outside, { recursive: true, force: true });
    await rm(base, { recursive: true, force: true });
  }
});
