// T09：关闭、保留与三道清理安全闸门测试。
import test from 'node:test';
import assert from 'node:assert/strict';
import { access, mkdtemp, readFile, rm, writeFile, mkdir, symlink } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { createTasks } from '../lib/src/core/tasks.js';
import { deliver } from '../lib/src/core/deliver.js';
import { checkpoint } from '../lib/src/core/checkpoint.js';
import { createFakeTaskContext, writeFakeDoc, createFakeRuntime } from './fixtures/task.mjs';

async function exists(p) {
  return access(p).then(
    () => true,
    () => false,
  );
}

async function setup(mode = 'auto', sessionId = 's') {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-cleanup-test-'));
  const file = await writeFakeDoc(base, '文档.docx', 'source-v1');
  const runtime = createFakeRuntime({ cleanupMode: mode });
  const tasks = createTasks();
  const ctx = createFakeTaskContext({
    sessionId,
    cwd: base,
    home: path.join(base, 'home'),
    runtime,
  });
  const t = await tasks.open(ctx, file, 'edit');
  await writeFile(t.workFile, 'draft-v2');
  return { base, file, tasks, ctx, t, runtime };
}

test('旧交付不能授权删除新稿；未交付/交付丢失一律保留', async () => {
  for (const mode of ['auto', 'on']) {
    const { base, tasks, ctx, t } = await setup(mode);
    try {
      // 1) 从未交付
      let res = await tasks.close(ctx, t.taskId);
      assert.equal(res.retained, true);
      assert.ok(await exists(t.workspaceDir));
      assert.equal(await readFile(t.workFile, 'utf8'), 'draft-v2');
    } finally {
      await rm(base, { recursive: true, force: true });
    }

    const s = await setup(mode);
    try {
      // 2) 交付 v1 后又改稿为 v2 → 旧交付不能授权删除新稿
      const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
      assert.ok(d.path);
      await writeFile(s.t.workFile, 'draft-v3-new');
      const res = await s.tasks.close(s.ctx, s.t.taskId);
      assert.equal(res.retained, true, `${mode}: 旧交付不得授权删除新稿`);
      assert.equal(await readFile(s.t.workFile, 'utf8'), 'draft-v3-new');
    } finally {
      await rm(s.base, { recursive: true, force: true });
    }

    const s2 = await setup(mode);
    try {
      // 3) 交付文件被外部删除 → 不能授权清理
      const d = await deliver(s2.ctx, s2.t, { task: s2.t.taskId });
      await rm(d.path);
      const res = await s2.tasks.close(s2.ctx, s2.t.taskId);
      assert.equal(res.retained, true, '交付丢失不得清理');
      assert.ok(await exists(s2.t.workspaceDir));
    } finally {
      await rm(s2.base, { recursive: true, force: true });
    }
  }
});

test('通过闸门后 auto/on 清理；keepWorkspace 仅 auto 尊重；off 总保留', async () => {
  for (const [mode, keep, expectedRetained] of [
    ['auto', false, false],
    ['auto', true, true],
    ['on', true, false],
    ['on', false, false],
    ['off', false, true],
  ]) {
    const { base, tasks, ctx, t } = await setup(mode);
    try {
      await deliver(ctx, t, { task: t.taskId });
      const res = await tasks.close(ctx, t.taskId, { keepWorkspace: keep });
      assert.equal(res.retained, expectedRetained, `${mode} keep=${keep} → ${res.reason}`);
      assert.equal(await exists(t.workspaceDir), expectedRetained);
      assert.equal(tasks.list('s').length, 0);
    } finally {
      await rm(base, { recursive: true, force: true });
    }
  }
});

test('未知文件、内部未登记文件、污染台账、目录联接均保留；已登记检查点可通过', async () => {
  // 未知文件在根目录
  let s = await setup('on');
  try {
    await deliver(s.ctx, s.t, { task: s.t.taskId });
    await writeFile(path.join(s.t.workspaceDir, '用户新增.txt'), 'keep');
    const res = await s.tasks.close(s.ctx, s.t.taskId);
    assert.equal(res.retained, true);
    assert.match(res.reason, /未登记/);
    assert.ok(await exists(path.join(s.t.workspaceDir, '用户新增.txt')));
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }

  // 内部暂存区未登记文件
  s = await setup('on');
  try {
    await deliver(s.ctx, s.t, { task: s.t.taskId });
    await writeFile(path.join(s.t.internal, 'batch-999.json'), '[]');
    const res = await s.tasks.close(s.ctx, s.t.taskId);
    assert.equal(res.retained, true);
    assert.match(res.reason, /未登记/);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }

  // 污损台账
  s = await setup('on');
  try {
    await deliver(s.ctx, s.t, { task: s.t.taskId });
    const ledgerPath = path.join(s.t.workspaceDir, '.officecli-task.json');
    const ledger = JSON.parse(await readFile(ledgerPath, 'utf8'));
    ledger.taskId = 'deadbeef';
    await writeFile(ledgerPath, JSON.stringify(ledger));
    const res = await s.tasks.close(s.ctx, s.t.taskId);
    assert.equal(res.retained, true);
    assert.match(res.reason, /台账/);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }

  // 目录联接（嵌套于 .internal 或根目录）
  s = await setup('on');
  try {
    await deliver(s.ctx, s.t, { task: s.t.taskId });
    const outside = path.join(s.base, 'outside-target');
    await mkdir(outside);
    let linked = true;
    try {
      await symlink(
        outside,
        path.join(s.t.workspaceDir, '.internal', 'preview-cache'),
        process.platform === 'win32' ? 'junction' : 'dir',
      );
    } catch {
      linked = false;
    }
    if (linked) {
      const res = await s.tasks.close(s.ctx, s.t.taskId);
      assert.equal(res.retained, true);
      assert.match(res.reason, /链接|联接/);
    }
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }

  // 已登记检查点 + preview-cache 内容 → 可通过并清理
  s = await setup('on');
  try {
    await checkpoint(s.t, { task: s.t.taskId, action: 'create' });
    await deliver(s.ctx, s.t, { task: s.t.taskId });
    await mkdir(path.join(s.t.internal, 'preview-cache'), { recursive: true });
    await writeFile(path.join(s.t.internal, 'preview-cache', 'page-1.png'), 'png');
    const res = await s.tasks.close(s.ctx, s.t.taskId);
    assert.equal(res.retained, false, res.reason);
    assert.equal(await exists(s.t.workspaceDir), false);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('断线关闭不合成 discard；只读临时目录清理；会话间互不影响', async () => {
  const s = await setup('on', 'sess-1');
  try {
    const tasks = s.tasks;
    const ctx2 = createFakeTaskContext({
      sessionId: 'sess-2',
      cwd: s.base,
      home: s.t.home,
      runtime: s.runtime,
    });
    const ro = await tasks.open(ctx2, s.file, 'read');
    const rw2 = await tasks.open(ctx2, s.file, 'edit');
    assert.ok(await exists(path.dirname(ro.workFile)));

    // sess-1 断线清理：未交付，on 档位也必须保留
    const res1 = await tasks.closeSession(s.ctx);
    assert.equal(res1.length, 1);
    assert.equal(res1[0].retained, true);
    assert.ok(await exists(s.t.workspaceDir));
    // sess-2 不受影响
    assert.equal(tasks.list('sess-2').length, 2);
    const res2 = await tasks.closeSession(ctx2);
    const roRes = res2.find((r) => r.taskId === ro.taskId);
    const rwRes = res2.find((r) => r.taskId === rw2.taskId);
    assert.equal(roRes.retained, false);
    assert.equal(await exists(path.dirname(ro.workFile)), false);
    assert.equal(rwRes.retained, true);
    assert.ok(await exists(rw2.workspaceDir));
    assert.equal(tasks.list('sess-2').length, 0);

    // 显式 discard 可放弃未交付草稿（on/auto 通过）
    const s2 = await setup('auto');
    try {
      const r = await s2.tasks.close(s2.ctx, s2.t.taskId, { discard: true });
      assert.equal(r.retained, false);
      assert.equal(await exists(s2.t.workspaceDir), false);
    } finally {
      await rm(s2.base, { recursive: true, force: true });
    }
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});
