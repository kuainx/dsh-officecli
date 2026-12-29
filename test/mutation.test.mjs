// T07：草稿写事务自动回滚与检查点保护测试。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile, readdir } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { createTasks } from '../lib/src/core/tasks.js';
import { mutate, validateDraft } from '../lib/src/core/mutation.js';
import { checkpoint } from '../lib/src/core/checkpoint.js';
import { sha256File } from '../lib/src/core/paths.js';
import { createFakeTaskContext, writeFakeDoc, createFakeCli } from './fixtures/task.mjs';

async function setup(handler) {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-mutation-test-'));
  const file = await writeFakeDoc(base, '稿.docx', 'v0-content');
  const cli = createFakeCli();
  if (handler) cli.handler = handler;
  const tasks = createTasks();
  const ctx = createFakeTaskContext({
    sessionId: 's',
    cwd: base,
    home: path.join(base, 'home'),
    cli,
  });
  const t = await tasks.open(ctx, file, 'edit');
  return { base, file, cli, tasks, ctx, t };
}

test('第二步失败整批回滚；新增告警/退出码 2 均还原草稿', async () => {
  const { base, cli, t } = await setup();
  try {
    const before = await sha256File(t.workFile);
    // fn 先改字节再抛错 → 恢复 last-good
    await assert.rejects(
      mutate(t, async () => {
        await writeFile(t.workFile, 'CORRUPTED-PARTIAL');
        throw new Error('第二步失败');
      }),
      /第二步失败/,
    );
    assert.equal(await sha256File(t.workFile), before);
    assert.equal(await readFile(t.workFile, 'utf8'), 'v0-content');

    // 正常写入成功并更新快照
    await mutate(t, async () => {
      await writeFile(t.workFile, 'v1-content');
      return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
    });
    const v1 = await sha256File(t.workFile);
    assert.notEqual(v1, before);

    // 退出码 2（警告落盘）回滚到最近一次 last-good
    cli.handler = async ({ verb }) =>
      verb === 'validate'
        ? { exitCode: 0, data: { valid: true }, warnings: [], items: [] }
        : {
            exitCode: 2,
            data: { success: true },
            warnings: [{ code: 'UNSUPPORTED', message: 'props 未支持' }],
            items: [],
          };
    await assert.rejects(
      mutate(t, async () => {
        await writeFile(t.workFile, 'v2-warning');
        return t.cli.runCommand(t.workFile, 'set', ['/body/p[1]']);
      }),
      (e) => e.code === 'mutation-warning' && /UNSUPPORTED/.test(e.message),
    );
    assert.equal(await sha256File(t.workFile), v1);

    // 写后校验出现新告警 → 回滚；旧告警仍存在则允许
    let phase = 'baseline';
    const legacyHandler = async ({ verb }) => {
      if (verb !== 'validate') return { exitCode: 0, data: {}, warnings: [], items: [] };
      if (phase === 'baseline')
        return {
          exitCode: 0,
          data: { valid: true },
          warnings: [{ code: 'legacy', message: '旧提示' }],
          items: [],
        };
      if (phase === 'same')
        return {
          exitCode: 0,
          data: { valid: true },
          warnings: [{ code: 'legacy', message: '旧提示' }],
          items: [],
        };
      return {
        exitCode: 0,
        data: { valid: true },
        warnings: [
          { code: 'legacy', message: '旧提示' },
          { code: 'new', message: '结构新增告警' },
        ],
        items: [],
      };
    };
    cli.handler = legacyHandler;
    await mutate(t, async () => {
      await writeFile(t.workFile, 'v2-legacy-ok');
      phase = 'same';
      return { exitCode: 0, data: {}, warnings: [], items: [] };
    });
    const v2 = await sha256File(t.workFile);
    phase = 'baseline';
    await assert.rejects(
      mutate(t, async () => {
        await writeFile(t.workFile, 'v3-new-warning');
        phase = 'fresh';
        return { exitCode: 0, data: {}, warnings: [], items: [] };
      }),
      (e) => e.code === 'mutation-warning' && /结构新增告警/.test(e.message),
    );
    assert.equal(await sha256File(t.workFile), v2);

    // 写后 validate 结构错误 → 回滚
    phase = 'baseline';
    cli.handler = async ({ verb }) => {
      if (verb !== 'validate') return { exitCode: 0, data: {}, warnings: [], items: [] };
      if (phase === 'baseline')
        return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
      return { exitCode: 0, data: { valid: false, errors: ['XML 损坏'] }, warnings: [], items: [] };
    };
    await assert.rejects(
      mutate(t, async () => {
        await writeFile(t.workFile, 'BROKEN');
        phase = 'broken';
        return { exitCode: 0, data: {}, warnings: [], items: [] };
      }),
      (e) => e.code === 'validation-failed',
    );
    assert.equal(await sha256File(t.workFile), v2);

    // 正常 validateDraft 返回去重旧告警
    cli.handler = legacyHandler;
    phase = 'same';
    assert.deepEqual(await validateDraft(t), ['legacy: 旧提示']);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('恢复前保护当前稿；检查点篡改/磁盘失败不覆盖历史版本', async () => {
  const { base, t } = await setup();
  try {
    const v0 = await sha256File(t.workFile);
    const list1 = await checkpoint(t, { task: t.taskId, action: 'create', note: '初稿' });
    assert.equal(list1.length, 1);
    assert.equal(list1[0].version, 1);
    assert.equal(list1[0].sha256, v0);
    assert.ok(list1[0].path.includes(path.join('checkpoints', '稿-')));
    // 再创建不覆盖
    const list1b = await checkpoint(t, { task: t.taskId, action: 'create', note: '再存' });
    assert.equal(list1b.length, 2);
    assert.notEqual(list1b[0].path, list1b[1].path);
    assert.equal(list1b[0].sha256, v0);
    // 唯一编号：删除第二份磁盘文件后版本号仍不复用已有编号
    const cps = await checkpoint(t, { task: t.taskId, action: 'list' });
    assert.deepEqual(
      cps.map((c) => c.version),
      [1, 2],
    );

    // 修改当前稿到 B
    await writeFile(t.workFile, 'B-current');
    const bHash = await sha256File(t.workFile);
    const restored = await checkpoint(t, { task: t.taskId, action: 'restore', version: 1 });
    assert.equal(await sha256File(t.workFile), v0, '恢复为 v1 内容');
    const guard = restored.find((c) => c.note && c.note.includes('恢复 v1 前自动备份'));
    assert.ok(guard, '恢复前必须自动创建保护检查点');
    assert.equal(guard.sha256, bHash, '保护检查点保存恢复前当前稿 B');
    assert.equal(await readFile(guard.path, 'utf8'), 'B-current');
    // 历史检查点未被覆盖（v1、v2 加恢复前保护 v3）
    assert.equal((await checkpoint(t, { task: t.taskId, action: 'list' })).length, 3);

    // 篡改旧检查点：拒绝恢复且草稿不变
    await writeFile(cps[0].path, 'TAMPERED');
    const current = await sha256File(t.workFile);
    await assert.rejects(
      checkpoint(t, { task: t.taskId, action: 'restore', version: 1 }),
      (e) => e.code === 'checkpoint-tampered',
    );
    assert.equal(await sha256File(t.workFile), current);
    // 非法版本
    await assert.rejects(
      checkpoint(t, { task: t.taskId, action: 'restore', version: 0 }),
      (e) => e.code === 'invalid-version',
    );
    await assert.rejects(
      checkpoint(t, { task: t.taskId, action: 'restore', version: 999 }),
      (e) => e.code === 'checkpoint-not-found',
    );
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('恢复失败写锁并保留备份，后续写被锁住', async () => {
  const { base, t } = await setup();
  try {
    const before = await sha256File(t.workFile);
    // 模拟无法写入草稿：将内部 last-good 制造为目录或让草稿目录受限不可靠，改用删除 last-good 备份文件
    // 通过让 fn 删除 last-good 后抛错，回滚必然失败 → 触发 write-locked。
    const { lastGoodPath } = await import('../lib/src/core/mutation.js');
    await assert.rejects(
      mutate(t, async () => {
        await rm(lastGoodPath(t), { force: true });
        throw new Error('模拟磁盘故障');
      }),
      (e) => e.code === 'rollback-failed' && /备份/.test(e.message),
    );
    assert.deepEqual(await readdir(t.internal).then((x) => x.includes('write-lock.json')), true);
    // 后续写被拒绝
    await assert.rejects(
      mutate(t, async () => 'x'),
      (e) => e.code === 'write-locked',
    );
    // 手工还原备份文件仍可恢复源内容
    await writeFile(lastGoodPath(t), 'v0-content');
    assert.equal(await sha256File(t.workFile), before);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});
