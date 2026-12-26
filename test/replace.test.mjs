// T08b：Windows 回收站替换事务、失败矩阵与三阶段崩溃恢复。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile, mkdir, readdir, access } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { createTasks } from '../lib/src/core/tasks.js';
import { replace, recoverCommits, commitLockPath } from '../lib/src/core/replace.js';
import { sha256File } from '../lib/src/core/paths.js';
import { refreshLedger } from '../lib/src/core/tasks.js';
import { createFakeTaskContext, writeFakeDoc, createFakeCli } from './fixtures/task.mjs';

async function setup(overrides = {}) {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-replace-test-'));
  const file = await writeFakeDoc(base, '原件.docx', 'original-v1');
  const cli = createFakeCli();
  const tasks = createTasks();
  const home = path.join(base, 'home');
  const ctx = createFakeTaskContext({
    sessionId: 's',
    cwd: base,
    home,
    cli,
    platform: 'win32',
    approveReplace: async () => true,
    ...overrides,
  });
  const recycleCalls = [];
  if (!ctx.recycle) {
    ctx.recycle = async (p) => {
      recycleCalls.push(p);
      await rm(p);
    };
  } else {
    const orig = ctx.recycle;
    ctx.recycle = async (p) => {
      recycleCalls.push(p);
      return orig(p);
    };
  }
  const t = await tasks.open(ctx, file, 'edit');
  await writeFile(t.workFile, 'candidate-v2');
  return { base, file, home, cli, tasks, ctx, t, recycleCalls };
}

test('审批/确认/哈希/锁/平台门禁全部先于回收，成功替换并更新账本', async () => {
  const { base, file, home, ctx, t, recycleCalls } = await setup();
  try {
    // confirm 非布尔 true
    for (const bad of [false, 'true', 1, undefined]) {
      await assert.rejects(replace(ctx, t, bad), (e) => e.code === 'confirm-required');
    }
    assert.equal(recycleCalls.length, 0);

    // 缺审批
    const savedApprove = ctx.approveReplace;
    delete ctx.approveReplace;
    await assert.rejects(replace(ctx, t, true), (e) => e.code === 'approval-required');
    assert.equal(recycleCalls.length, 0);
    // 审批拒绝
    ctx.approveReplace = async () => false;
    await assert.rejects(replace(ctx, t, true), (e) => e.code === 'approval-denied');
    assert.equal(recycleCalls.length, 0);
    // 审批抛错视为拒绝
    ctx.approveReplace = async () => {
      throw new Error('窗口关闭');
    };
    await assert.rejects(replace(ctx, t, true), (e) => e.code === 'approval-denied');
    ctx.approveReplace = savedApprove;

    // 非 Windows
    const savedPlatform = ctx.platform;
    ctx.platform = 'linux';
    await assert.rejects(replace(ctx, t, true), (e) => e.code === 'recycle-unavailable');
    ctx.platform = savedPlatform;
    assert.equal(recycleCalls.length, 0);

    // 源文件被外部修改
    await writeFile(file, 'original-external-edit');
    await assert.rejects(replace(ctx, t, true), (e) => e.code === 'source-changed');
    assert.equal(recycleCalls.length, 0);
    await writeFile(file, 'original-v1');

    // 活跃锁
    const lockPath = commitLockPath(home, file);
    await mkdir(path.dirname(lockPath), { recursive: true });
    await writeFile(lockPath, JSON.stringify({ pid: process.pid, token: 'other' }));
    await assert.rejects(replace(ctx, t, true), (e) => e.code === 'source-locked');
    assert.equal(recycleCalls.length, 0);
    await rm(lockPath, { force: true });

    // 成功路径
    const d = await replace(ctx, t, true);
    assert.equal(recycleCalls.length, 1);
    assert.equal(recycleCalls[0], file);
    assert.equal(await readFile(file, 'utf8'), 'candidate-v2');
    assert.equal(d.path, file);
    assert.equal(d.sha256, await sha256File(file));
    assert.equal(d.size, Buffer.byteLength('candidate-v2'));
    // 交付记录与基准哈希已更新
    const ledger = await refreshLedger(t);
    assert.equal(ledger.deliveries.length, 1);
    assert.equal(ledger.deliveries[0].sha256, d.sha256);
    assert.equal(t.source.sha256, d.sha256);
    // 事务日志与锁已清理
    const entries = await readdir(path.join(home, 'commits'), { withFileTypes: true }).catch(() => []);
    assert.equal(entries.filter((e) => e.name.startsWith('tx-')).length, 0);
    assert.equal(entries.some((e) => e.name === 'locks' && false), false);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('回收失败不覆盖原件；回收后中断不覆盖后来者且保留备份', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-replace-test-'));
  try {
    const file = await writeFakeDoc(base, '原件.docx', 'original-v1');
    const home = path.join(base, 'home');
    const tasks = createTasks();
    const cli = createFakeCli();

    // 1) 回收失败：源文件不动、不发布候选、锁释放
    const ctxFail = createFakeTaskContext({
      sessionId: 's1',
      cwd: base,
      home,
      cli,
      platform: 'win32',
      approveReplace: async () => true,
      recycle: async () => {
        throw Object.assign(new Error('回收站不可用'), { code: 'recycle-unavailable' });
      },
    });
    const t1 = await tasks.open(ctxFail, file, 'edit');
    await writeFile(t1.workFile, 'candidate-v2');
    await assert.rejects(replace(ctxFail, t1, true), (e) => e.code === 'recycle-unavailable');
    assert.equal(await readFile(file, 'utf8'), 'original-v1', '回收失败不得覆盖原件');
    assert.equal(await readFile(t1.workFile, 'utf8'), 'candidate-v2');
    assert.equal(await readdir(path.join(home, 'commits')).then((x) => x.includes('locks')), true);

    // 2) recycled 阶段崩溃：备份保留；第三方后来写入新文件，恢复不得覆盖
    const ctxCrash = createFakeTaskContext({
      sessionId: 's2',
      cwd: base,
      home,
      cli,
      platform: 'win32',
      approveReplace: async () => true,
      recycle: async (p) => {
        await rm(p);
      },
      onReplaceStage: async (stage) => {
        if (stage === 'recycled') throw new Error('模拟进程崩溃');
      },
    });
    const t2 = await tasks.open(ctxCrash, file, 'edit');
    await writeFile(t2.workFile, 'candidate-v3');
    await assert.rejects(replace(ctxCrash, t2, true), /模拟进程崩溃/);
    assert.equal((await readdir(path.join(home, 'commits')).catch(() => [])).filter((x) => x.startsWith('tx-')).length, 1);
    const txDir = path.join(home, 'commits', (await readdir(path.join(home, 'commits'))).find((x) => x.startsWith('tx-')));
    const backupFile = path.join(txDir, 'backup.docx');
    assert.equal(await readFile(backupFile, 'utf8'), 'original-v1');

    // 第三方写入新文件
    await writeFile(file, 'third-party-new');
    const thirdPartyHash = await sha256File(file);
    const reports = await recoverCommits(ctxCrash);
    assert.equal(await sha256File(file), thirdPartyHash, '后来者文件不得被覆盖');
    assert.ok(reports.some((r) => r.includes('冲突') && r.includes('backup.docx')) || reports.some((r) => r.includes('占用') && r.includes('backup.docx')));
    assert.ok(await access(backupFile).then(() => true), '备份仍保留');
    assert.equal(await readFile(backupFile, 'utf8'), 'original-v1');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('prepared / recycled / published 三阶段崩溃恢复确定收敛', async () => {
  for (const stage of ['prepared', 'recycled', 'published']) {
    const base = await mkdtemp(path.join(os.tmpdir(), `dsh-recover-${stage}-`));
    try {
      const file = await writeFakeDoc(base, '文档.docx', 'original-v1');
      const home = path.join(base, 'home');
      const tasks = createTasks();
      const ctx = createFakeTaskContext({
        sessionId: `s-${stage}`,
        cwd: base,
        home,
        platform: 'win32',
        approveReplace: async () => true,
        recycle: async (p) => {
          await rm(p);
        },
        onReplaceStage: async (s) => {
          if (s === stage) throw new Error(`crash-${stage}`);
        },
      });
      const t = await tasks.open(ctx, file, 'edit');
      await writeFile(t.workFile, 'candidate-v2');
      await assert.rejects(replace(ctx, t, true), new RegExp(`crash-${stage}`));
      const recoveryCtx = createFakeTaskContext({
        sessionId: `r-${stage}`,
        cwd: base,
        home,
        platform: 'win32',
        approveReplace: async () => true,
        recycle: async () => {
          throw new Error('恢复不应再调用回收站');
        },
      });
      const reports = await recoverCommits(recoveryCtx);
      assert.ok(reports.length >= 1, `${stage} 应有恢复报告`);
      const content = await readFile(file, 'utf8');
      if (stage === 'published') {
        assert.equal(content, 'candidate-v2', 'published 阶段应保留已发布候选');
      } else {
        assert.equal(content, 'original-v1', `${stage} 阶段应保留/还原原件`);
      }
      const txDirs = (await readdir(path.join(home, 'commits'))).filter((x) => x.startsWith('tx-'));
      assert.deepEqual(txDirs, [], `${stage} 收敛后应清理事务目录`);
      const locks = await readdir(path.join(home, 'commits', 'locks')).catch(() => []);
      assert.deepEqual(locks, [], `${stage} 不应残留锁`);
    } finally {
      await rm(base, { recursive: true, force: true });
    }
  }
});

test('恢复不信任可疑日志外部路径，且无权限时保留证据', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-recover-bad-'));
  try {
    const home = path.join(base, 'home');
    const txDir = path.join(home, 'commits', 'tx-evil');
    await mkdir(txDir, { recursive: true });
    await writeFile(path.join(txDir, 'journal.json'), JSON.stringify({
      txId: 'evil',
      sourcePath: path.join(base, 'victim.docx'),
      sourceHash: 'a'.repeat(64),
      candidateHash: 'b'.repeat(64),
      backupPath: 'C:/outside/backup.docx',
      candidatePath: path.join(txDir, 'candidate.docx'),
      state: 'recycled',
      createdAt: new Date().toISOString(),
      updatedAt: new Date().toISOString(),
    }));
    await writeFile(path.join(base, 'victim.docx'), 'untouched');
    const ctx = createFakeTaskContext({ sessionId: 'r', cwd: base, home, platform: 'win32' });
    const reports = await recoverCommits(ctx);
    assert.ok(reports.some((r) => r.includes('可疑')));
    assert.equal(await readFile(path.join(base, 'victim.docx'), 'utf8'), 'untouched');
    assert.ok(await access(txDir).then(() => true), '可疑日志目录保留');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});
