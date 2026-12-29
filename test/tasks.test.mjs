// T05：会话任务隔离、只读临时副本、强制同级工作目录与串行访问测试。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, readdir, rm } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { createTasks, workspaceDirName } from '../lib/src/core/tasks.js';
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
