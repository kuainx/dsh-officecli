// T08a：安全另存交付——不覆盖同名、目录边界、扩展名/设备名校验、99 上限与校验告警。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, symlink, writeFile, readdir } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { createTasks } from '../lib/src/core/tasks.js';
import { deliver } from '../lib/src/core/deliver.js';
import { refreshLedger } from '../lib/src/core/tasks.js';
import { sha256File } from '../lib/src/core/paths.js';
import { createFakeTaskContext, writeFakeDoc, createFakeCli } from './fixtures/task.mjs';

test('同名抢占不覆盖并依次编号；越界/非法文件名拒绝；99 个在庫报错', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-deliver-test-'));
  try {
    const file = await writeFakeDoc(base, '年度报告.docx', 'source-v1');
    const cli = createFakeCli();
    cli.handler = async ({ verb }) =>
      verb === 'validate'
        ? {
            exitCode: 0,
            data: { valid: true },
            warnings: [{ code: 'legacy', message: '历史提示' }],
            items: [],
          }
        : { exitCode: 0, data: {}, warnings: [], items: [] };
    const tasks = createTasks();
    const ctx = createFakeTaskContext({
      sessionId: 's',
      cwd: base,
      home: path.join(base, 'home'),
      cli,
    });
    const t = await tasks.open(ctx, file, 'edit');
    await writeFile(t.workFile, 'draft-v2');

    // 源目录报告.docx 已存在，(2) 也已存在 → 自动选 (3)
    await writeFile(path.join(base, '年度报告 (2).docx'), 'existing-2');
    const d1 = await deliver(ctx, t, { task: t.taskId });
    assert.equal(path.basename(d1.path), '年度报告 (3).docx');
    assert.equal(await readFile(d1.path, 'utf8'), 'draft-v2');
    assert.equal(await sha256File(d1.path), await sha256File(t.workFile));
    assert.deepEqual(d1.validationWarnings, ['legacy: 历史提示']);
    assert.equal(
      await readFile(path.join(base, '年度报告 (2).docx'), 'utf8'),
      'existing-2',
      '已有文件不得被覆盖',
    );
    assert.equal(await readFile(file, 'utf8'), 'source-v1', '源文件不得被改写');
    // 台账记录交付
    const ledger = await refreshLedger(t);
    assert.equal(ledger.deliveries.length, 1);
    assert.equal(ledger.deliveries[0].path, d1.path);

    // 子目录交付成功
    const sub = await deliver(ctx, t, { task: t.taskId, dir: '交付/终稿', fileName: '终稿.docx' });
    assert.equal(sub.path, path.join(base, '交付', '终稿', '终稿.docx'));
    assert.equal(await readFile(sub.path, 'utf8'), 'draft-v2');

    // 越界目录、工作目录、非法文件名/扩展名全部拒绝
    for (const req of [
      { dir: '../outside' },
      { dir: path.join(os.tmpdir(), 'abs-outside') },
      { dir: path.basename(t.workspaceDir) },
      { dir: path.join(base, path.basename(t.workspaceDir)) },
      { dir: 'DSH-other/nested' },
      { fileName: 'a/b.docx' },
      { fileName: 'a\\b.docx' },
      { fileName: 'CON.docx' },
      { fileName: 'x.docx.' },
      { fileName: 'x.pdf' },
      { fileName: 'x.xlsx' },
      { fileName: '.docx' },
      { fileName: 'bad.docx\u0000' },
    ]) {
      await assert.rejects(
        deliver(ctx, t, { task: t.taskId, ...req }),
        (e) =>
          [
            'deliver-outside',
            'deliver-into-workspace',
            'invalid-file-name',
            'invalid-deliver-dir',
          ].includes(e.code),
        `应拒绝 ${JSON.stringify(req)}`,
      );
    }

    // 校验失败不产生文件
    cli.handler = async () => ({
      exitCode: 0,
      data: { valid: false, errors: ['坏结构'] },
      warnings: [],
      items: [],
    });
    const beforeList = await readdir(base);
    await assert.rejects(
      deliver(ctx, t, { task: t.taskId, dir: '坏产物' }),
      (e) => e.code === 'validation-failed',
    );
    assert.deepEqual(await readdir(base), beforeList, '校验失败不创建输出目录/文件');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('99 个同名占满后报错；只读任务不可交付', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-deliver-test-'));
  try {
    const file = await writeFakeDoc(base, '满.docx', 'source');
    const tasks = createTasks();
    const ctx = createFakeTaskContext({ sessionId: 's', cwd: base, home: path.join(base, 'home') });
    const t = await tasks.open(ctx, file, 'edit');
    await writeFile(t.workFile, 'draft');
    for (let n = 1; n <= 99; n += 1) {
      await writeFile(path.join(base, n === 1 ? '满.docx' : `满 (${n}).docx`), 'taken');
    }
    await assert.rejects(deliver(ctx, t, { task: t.taskId }), (e) => e.code === 'name-exhausted');
    // 只读任务
    const ro = await tasks.open(ctx, file, 'read');
    await assert.rejects(deliver(ctx, ro, { task: ro.taskId }), (e) => e.code === 'tool-denied');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('授权拒绝仅拒最终候选时不创建目录', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-deliver-test-'));
  try {
    const file = await writeFakeDoc(base, '受限.docx', 'source');
    const tasks = createTasks();
    const ctx = createFakeTaskContext({
      sessionId: 's',
      cwd: base,
      home: path.join(base, 'home'),
      authorize: async (p, action) => {
        if (action === 'write' && path.basename(p) === '不出稿.docx') {
          throw Object.assign(new Error('无写权限'), { code: 'permission-denied' });
        }
      },
    });
    const t = await tasks.open(ctx, file, 'edit');
    await writeFile(t.workFile, 'draft');

    // 仅拒绝最终候选文件名，其余授权调用放行；拒绝后不得留下新建目录
    const beforeDenied = await readdir(base);
    await assert.rejects(
      deliver(ctx, t, { task: t.taskId, dir: '受限目录', fileName: '不出稿.docx' }),
      (e) => e.code === 'permission-denied',
      '应拒绝最终候选授权',
    );
    assert.deepEqual(await readdir(base), beforeDenied, '授权拒绝不得创建目标目录');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('非法文件名时不创建目标目录', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-deliver-test-'));
  try {
    const file = await writeFakeDoc(base, '非法名.docx', 'source');
    const tasks = createTasks();
    const ctx = createFakeTaskContext({
      sessionId: 's',
      cwd: base,
      home: path.join(base, 'home'),
    });
    const t = await tasks.open(ctx, file, 'edit');
    await writeFile(t.workFile, 'draft');
    const beforeInvalid = await readdir(base);
    await assert.rejects(
      deliver(ctx, t, { task: t.taskId, dir: '非法名目录', fileName: 'x.pdf' }),
      (e) => e.code === 'invalid-file-name',
      '应拒绝非法文件名',
    );
    assert.deepEqual(await readdir(base), beforeInvalid, '非法文件名不得创建目标目录');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('链接父目录指向源目录外且含不存在下级时不得在外创建目录', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-deliver-test-'));
  const outside = await mkdtemp(path.join(os.tmpdir(), 'dsh-deliver-outside-'));
  try {
    const file = await writeFakeDoc(base, '越界链接.docx', 'source');
    const tasks = createTasks();
    const ctx = createFakeTaskContext({
      sessionId: 's',
      cwd: base,
      home: path.join(base, 'home'),
    });
    const t = await tasks.open(ctx, file, 'edit');
    await writeFile(t.workFile, 'draft');

    const link = path.join(base, 'link-out');
    await symlink(outside, link, process.platform === 'win32' ? 'junction' : 'dir');

    const beforeOutside = await readdir(outside);
    await assert.rejects(
      deliver(ctx, t, { task: t.taskId, dir: 'link-out/不存在下级' }),
      (e) => e.code === 'deliver-outside',
      '经链接越界应拒绝',
    );
    assert.deepEqual(
      await readdir(outside),
      beforeOutside,
      '链接越界时不得在源目录外创建任何目录或文件',
    );
  } finally {
    await rm(base, { recursive: true, force: true });
    await rm(outside, { recursive: true, force: true });
  }
});
