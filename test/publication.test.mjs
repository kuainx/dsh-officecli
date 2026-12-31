// 发布前台账身份核验与落盘后失败：真实路径、告警、恢复依据，且不诱导重试。
import test, { mock } from 'node:test';
import assert from 'node:assert/strict';
import { access, mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import fs from 'node:fs';
import { syncBuiltinESMExports } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { createTasks } from '../lib/src/core/tasks.js';
import { deliver } from '../lib/src/core/deliver.js';
import { replace, commitLockPath, recoverCommits } from '../lib/src/core/replace.js';
import { readLedger } from '../lib/src/core/ledger.js';
import { sha256File } from '../lib/src/core/paths.js';
import { createFakeTaskContext, writeFakeDoc, createFakeCli } from './fixtures/task.mjs';

const fsPromises = fs.promises;
const LEDGER = '.officecli-task.json';

async function setupDeliver() {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-publish-deliver-'));
  const file = await writeFakeDoc(base, '原件.docx', 'source-v1');
  const cli = createFakeCli();
  const tasks = createTasks();
  const ctx = createFakeTaskContext({
    sessionId: 's',
    cwd: base,
    home: path.join(base, 'home'),
    cli,
  });
  const t = await tasks.open(ctx, file, 'edit');
  await writeFile(t.workFile, 'draft-v2');
  return { base, file, cli, tasks, ctx, t };
}

async function setupReplace() {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-publish-replace-'));
  const file = await writeFakeDoc(base, '原件.docx', 'original-v1');
  const home = path.join(base, 'home');
  const cli = createFakeCli();
  const tasks = createTasks();
  const calls = { approved: 0, recycled: 0 };
  const ctx = createFakeTaskContext({
    sessionId: 's',
    cwd: base,
    home,
    cli,
    platform: 'win32',
    approveReplace: async () => {
      calls.approved += 1;
      return true;
    },
    recycle: async (p) => {
      calls.recycled += 1;
      await rm(p);
    },
  });
  const t = await tasks.open(ctx, file, 'edit');
  await writeFile(t.workFile, 'candidate-v2');
  return { base, file, home, cli, tasks, ctx, t, calls };
}

async function breakLedger(t, kind) {
  const ledgerPath = path.join(t.workspaceDir, LEDGER);
  if (kind === 'missing') {
    await rm(ledgerPath, { force: true });
    return;
  }
  if (kind === 'corrupt') {
    await writeFile(ledgerPath, '{broken-ledger');
    return;
  }
  const ledger = JSON.parse(await readFile(ledgerPath, 'utf8'));
  ledger.taskId = `${ledger.taskId}-other`;
  await writeFile(ledgerPath, `${JSON.stringify(ledger, null, 2)}\n`);
}

function assertNoRetryGuidance(warnings) {
  assert.ok(Array.isArray(warnings) && warnings.length > 0, '应返回告警');
  for (const warning of warnings) assert.match(warning, /请勿直接重试/);
}

async function txDirs(home) {
  return (await readdir(path.join(home, 'commits')).catch(() => [])).filter((x) =>
    x.startsWith('tx-'),
  );
}

test('deliver 发布前台账损坏/身份不符/缺失时拒绝且不创建目录或文件', async () => {
  for (const kind of ['corrupt', 'mismatch', 'missing']) {
    const s = await setupDeliver();
    try {
      await breakLedger(s.t, kind);
      const before = await readdir(s.base);
      const dir = `坏台账-${kind}`;
      await assert.rejects(
        deliver(s.ctx, s.t, { task: s.t.taskId, dir, fileName: '不应创建.docx' }),
        (e) => e.code === (kind === 'missing' ? 'ledger-missing' : 'ledger-invalid'),
        `${kind} 应在发布前拒绝`,
      );
      assert.deepEqual(await readdir(s.base), before, `${kind} 不得创建输出目录或文件`);
      await assert.rejects(access(path.join(s.base, dir)), `${kind} 不得留下目标目录`);
      assert.equal(await readFile(s.file, 'utf8'), 'source-v1');
      assert.deepEqual(s.t.ledger.deliveries, []);
    } finally {
      await rm(s.base, { recursive: true, force: true });
    }
  }
});

test('replace 发布前台账损坏/身份不符/缺失时拒绝且不审批、不回收、不落盘', async () => {
  for (const kind of ['corrupt', 'mismatch', 'missing']) {
    const s = await setupReplace();
    try {
      await breakLedger(s.t, kind);
      await assert.rejects(
        replace(s.ctx, s.t, true),
        (e) => e.code === (kind === 'missing' ? 'ledger-missing' : 'ledger-invalid'),
        `${kind} 应在发布前拒绝`,
      );
      assert.equal(s.calls.approved, 0, `${kind} 不得进入宿主审批`);
      assert.equal(s.calls.recycled, 0, `${kind} 不得回收原件`);
      assert.equal(await readFile(s.file, 'utf8'), 'original-v1');
      assert.deepEqual(await txDirs(s.home), [], `${kind} 不得创建事务目录`);
      assert.equal(fs.existsSync(commitLockPath(s.home, s.file)), false, `${kind} 不得留下锁`);
      assert.deepEqual(s.t.ledger.deliveries, []);
    } finally {
      await rm(s.base, { recursive: true, force: true });
    }
  }
});

test('授权或准备期间台账被换走，必须在复制或回收之前中止', async () => {
  const d = await setupDeliver();
  try {
    d.ctx.authorize = () => breakLedger(d.t, 'corrupt');
    await assert.rejects(
      deliver(d.ctx, d.t, { task: d.t.taskId, dir: '新目录', fileName: '另存.docx' }),
      { code: 'ledger-invalid' },
    );
    assert.equal(fs.existsSync(path.join(d.base, '新目录')), false);
  } finally {
    await rm(d.base, { recursive: true, force: true });
  }
  const s = await setupReplace();
  try {
    s.ctx.onReplaceStage = async (stage) => {
      if (stage === 'prepared') await breakLedger(s.t, 'mismatch');
    };
    await assert.rejects(replace(s.ctx, s.t, true), { code: 'ledger-invalid' });
    assert.equal(s.calls.recycled, 0);
    assert.equal(await readFile(s.file, 'utf8'), 'original-v1');
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('deliver 成功后标记已记录；台账写入失败返回已写入未记账及真实路径/恢复依据', async () => {
  {
    const s = await setupDeliver();
    try {
      const d = await deliver(s.ctx, s.t, { task: s.t.taskId, fileName: '成功.docx' });
      assert.equal(d.status, 'recorded');
      assert.equal(d.warnings, undefined);
      const ledger = await readLedger(s.t.workspaceDir);
      assert.equal(ledger.deliveries.length, 1);
      assert.equal(ledger.deliveries[0].status, 'recorded');
      assert.equal(ledger.deliveries[0].path, d.path);
    } finally {
      await rm(s.base, { recursive: true, force: true });
    }
  }

  const s = await setupDeliver();
  const originalRename = fsPromises.rename;
  let renameMock;
  try {
    const ledgerPath = path.resolve(s.t.workspaceDir, LEDGER);
    renameMock = mock.method(fsPromises, 'rename', async (src, dest) => {
      if (path.resolve(String(dest)) === ledgerPath) {
        throw Object.assign(new Error('模拟台账写入失败'), { code: 'EIO' });
      }
      return originalRename(src, dest);
    });
    syncBuiltinESMExports();
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId, fileName: '已写入未记账.docx' });
    assert.equal(d.status, 'written-unrecorded');
    assert.equal(await readFile(d.path, 'utf8'), 'draft-v2');
    assert.equal(d.path, path.join(s.base, '已写入未记账.docx'));
    assert.ok(d.warnings.some((w) => w.includes('台账写入失败')));
    assertNoRetryGuidance(d.warnings);
    assert.equal(d.recovery?.deliveredPath, d.path);
    assert.equal(d.recovery?.ledgerPath, path.join(s.t.workspaceDir, LEDGER));
    const ledger = await readLedger(s.t.workspaceDir);
    assert.equal(ledger.deliveries.length, 0, '未记账不得写入台账');
    assert.deepEqual(s.t.ledger.deliveries, [], '内存台账不得被未记账结果污染');
    const leftovers = (await readdir(s.t.workspaceDir)).filter((n) => n.includes(`${LEDGER}.tmp.`));
    assert.deepEqual(leftovers, [], '台账临时文件应清理');
  } finally {
    renameMock?.mock.restore();
    syncBuiltinESMExports();
    await rm(s.base, { recursive: true, force: true });
  }
});

test('deliver 落盘后台账复核失败与校验失败均不记账并返回状态和恢复依据', async () => {
  // 发布后复读发现台账被替换成损坏内容。
  {
    const s = await setupDeliver();
    const originalCopyFile = fsPromises.copyFile;
    let copyMock;
    try {
      const target = path.resolve(s.base, '发布后台账损坏.docx');
      const ledgerPath = path.join(s.t.workspaceDir, LEDGER);
      copyMock = mock.method(fsPromises, 'copyFile', async (src, dest, ...rest) => {
        const result = await originalCopyFile(src, dest, ...rest);
        if (path.resolve(String(dest)) === target)
          await writeFile(ledgerPath, '{broken-after-copy');
        return result;
      });
      syncBuiltinESMExports();
      const d = await deliver(s.ctx, s.t, {
        task: s.t.taskId,
        fileName: '发布后台账损坏.docx',
      });
      assert.equal(d.status, 'written-unrecorded');
      assert.equal(await readFile(d.path, 'utf8'), 'draft-v2', '真实文件保留在返回路径');
      assert.ok(d.warnings.some((w) => w.includes('发布后台账复核失败')));
      assertNoRetryGuidance(d.warnings);
      await assert.rejects(readLedger(s.t.workspaceDir), (e) => e.code === 'ledger-invalid');
      assert.deepEqual(s.t.ledger.deliveries, []);
    } finally {
      copyMock?.mock.restore();
      syncBuiltinESMExports();
      await rm(s.base, { recursive: true, force: true });
    }
  }

  // 落盘内容与草稿哈希不一致：保留真实路径，不删除、不记账，并明确未通过校验。
  {
    const s = await setupDeliver();
    const originalCopyFile = fsPromises.copyFile;
    let copyMock;
    try {
      const target = path.resolve(s.base, '未过校验.docx');
      copyMock = mock.method(fsPromises, 'copyFile', async (src, dest, ...rest) => {
        const result = await originalCopyFile(src, dest, ...rest);
        if (path.resolve(String(dest)) === target) await writeFile(dest, 'tampered-after-copy');
        return result;
      });
      syncBuiltinESMExports();
      await assert.rejects(
        deliver(s.ctx, s.t, { task: s.t.taskId, fileName: '未过校验.docx' }),
        (e) =>
          e.code === 'deliver-verify-failed' &&
          e.message.includes(target) &&
          e.message.includes('请勿直接重试'),
      );
      assert.equal(await readFile(target, 'utf8'), 'tampered-after-copy', '校验失败文件不得被删除');
      const ledger = await readLedger(s.t.workspaceDir);
      assert.equal(ledger.deliveries.length, 0, '未通过校验的交付不得记录');
      assert.deepEqual(s.t.ledger.deliveries, []);
    } finally {
      copyMock?.mock.restore();
      syncBuiltinESMExports();
      await rm(s.base, { recursive: true, force: true });
    }
  }
});

test('replace 成功后标记已记录；台账写入失败返回真实路径、告警和恢复依据', async () => {
  {
    const s = await setupReplace();
    try {
      const d = await replace(s.ctx, s.t, true);
      assert.equal(d.status, 'recorded');
      assert.equal(d.cleanupPending, undefined);
      assert.equal(await readFile(s.file, 'utf8'), 'candidate-v2');
      const ledger = await readLedger(s.t.workspaceDir);
      assert.equal(ledger.deliveries.length, 1);
      assert.equal(ledger.deliveries[0].status, 'recorded');
      assert.equal(ledger.sourceHash, d.sha256);
      assert.equal(s.t.source.sha256, d.sha256);
      assert.deepEqual(await txDirs(s.home), []);
      assert.equal(fs.existsSync(commitLockPath(s.home, s.file)), false);
    } finally {
      await rm(s.base, { recursive: true, force: true });
    }
  }

  const s = await setupReplace();
  const originalRename = fsPromises.rename;
  let renameMock;
  try {
    const ledgerPath = path.resolve(s.t.workspaceDir, LEDGER);
    renameMock = mock.method(fsPromises, 'rename', async (src, dest) => {
      if (path.resolve(String(dest)) === ledgerPath) {
        throw Object.assign(new Error('模拟台账写入失败'), { code: 'EIO' });
      }
      return originalRename(src, dest);
    });
    syncBuiltinESMExports();
    const d = await replace(s.ctx, s.t, true);
    assert.equal(d.status, 'written-unrecorded');
    assert.equal(d.path, s.file);
    assert.equal(await readFile(s.file, 'utf8'), 'candidate-v2');
    assert.ok(d.warnings.some((w) => w.includes('台账写入失败')));
    assertNoRetryGuidance(d.warnings);
    assert.ok(d.recovery?.backupPath);
    assert.ok(d.recovery?.journalPath);
    assert.ok(d.recovery?.txDir);
    assert.equal(await readFile(d.recovery.backupPath, 'utf8'), 'original-v1');
    assert.ok(fs.existsSync(d.recovery.txDir), '恢复事务目录与备份必须保留');
    const ledger = await readLedger(s.t.workspaceDir);
    assert.equal(ledger.deliveries.length, 0, '未记账不得写入台账');
    assert.equal(ledger.sourceHash, await sha256File(d.recovery.backupPath));
    assert.equal(s.t.source.sha256, await sha256File(d.recovery.backupPath));
    assert.deepEqual(s.t.ledger.deliveries, []);
    assert.equal(fs.existsSync(commitLockPath(s.home, s.file)), false, '失败返回后应释放锁');
    const journal = JSON.parse(await readFile(d.recovery.journalPath, 'utf8'));
    assert.equal(journal.state, 'published');
    assert.match((await recoverCommits(s.ctx)).join(' '), /台账提交未确认/);
    assert.equal(await readFile(d.recovery.backupPath, 'utf8'), 'original-v1');
  } finally {
    renameMock?.mock.restore();
    syncBuiltinESMExports();
    await rm(s.base, { recursive: true, force: true });
  }
});

test('replace 落盘后校验失败/日志失败不记账，保留恢复依据且不把故障当成功崩溃', async () => {
  // 发布写入成功但内容未通过哈希校验：保留真实路径与备份，不记账。
  {
    const s = await setupReplace();
    const originalWriteFile = fsPromises.writeFile;
    let writeMock;
    try {
      const sourceResolved = path.resolve(s.file);
      writeMock = mock.method(fsPromises, 'writeFile', async (target, data, options) => {
        if (path.resolve(String(target)) === sourceResolved && options?.flag === 'wx') {
          return originalWriteFile(target, 'tampered-after-write', options);
        }
        return originalWriteFile(target, data, options);
      });
      syncBuiltinESMExports();
      await assert.rejects(
        replace(s.ctx, s.t, true),
        (e) =>
          e.code === 'publish-verify-failed' &&
          e.message.includes(s.file) &&
          e.message.includes('恢复备份') &&
          e.message.includes('请勿直接重试'),
      );
      assert.equal(await readFile(s.file, 'utf8'), 'tampered-after-write');
      const [tx] = await txDirs(s.home);
      const journal = JSON.parse(
        await readFile(path.join(s.home, 'commits', tx, 'journal.json'), 'utf8'),
      );
      assert.equal(await readFile(journal.backupPath, 'utf8'), 'original-v1');
      assert.equal(journal.state, 'recycled', '未通过校验不得写成 published 日志');
      const ledger = await readLedger(s.t.workspaceDir);
      assert.equal(ledger.deliveries.length, 0);
      assert.equal(ledger.sourceHash, await sha256File(journal.backupPath));
      assert.equal(s.t.source.sha256, ledger.sourceHash);
      assert.equal(fs.existsSync(commitLockPath(s.home, s.file)), false);
    } finally {
      writeMock?.mock.restore();
      syncBuiltinESMExports();
      await rm(s.base, { recursive: true, force: true });
    }
  }

  // 文件已校验，但 published 日志写入失败：仍返回已写入未记账和恢复依据。
  {
    const s = await setupReplace();
    const originalRename = fsPromises.rename;
    let renameMock;
    let journalRenames = 0;
    try {
      renameMock = mock.method(fsPromises, 'rename', async (src, dest) => {
        if (path.resolve(String(dest)).endsWith(`${path.sep}journal.json`)) {
          journalRenames += 1;
          if (journalRenames === 3) {
            throw Object.assign(new Error('模拟 published 日志写入失败'), { code: 'EIO' });
          }
        }
        return originalRename(src, dest);
      });
      syncBuiltinESMExports();
      const d = await replace(s.ctx, s.t, true);
      assert.equal(d.status, 'written-unrecorded');
      assert.equal(await readFile(s.file, 'utf8'), 'candidate-v2');
      assert.ok(d.warnings.some((w) => w.includes('事务日志')));
      assertNoRetryGuidance(d.warnings);
      assert.ok(d.recovery?.journalPath);
      assert.ok(d.recovery?.backupPath);
      assert.equal(await readFile(d.recovery.backupPath, 'utf8'), 'original-v1');
      const journal = JSON.parse(await readFile(d.recovery.journalPath, 'utf8'));
      assert.equal(journal.state, 'recycled', '日志更新失败后仍保留旧日志供恢复');
      assert.match((await recoverCommits(s.ctx)).join(' '), /台账提交未确认/);
      assert.equal(await readFile(d.recovery.backupPath, 'utf8'), 'original-v1');
      const ledger = await readLedger(s.t.workspaceDir);
      assert.equal(ledger.deliveries.length, 0);
      assert.equal(s.t.source.sha256, await sha256File(d.recovery.backupPath));
      assert.equal(fs.existsSync(commitLockPath(s.home, s.file)), false);
    } finally {
      renameMock?.mock.restore();
      syncBuiltinESMExports();
      await rm(s.base, { recursive: true, force: true });
    }
  }
});

test('replace 已记账后事务目录清理失败：保留已记录状态、告警与恢复依据', async () => {
  const s = await setupReplace();
  const originalRm = fsPromises.rm;
  let rmMock;
  try {
    rmMock = mock.method(fsPromises, 'rm', async (target, ...rest) => {
      if (/[\\/]commits[\\/]tx-[^\\/]+$/.test(path.resolve(String(target)))) {
        throw Object.assign(new Error('模拟事务目录清理失败'), { code: 'EBUSY' });
      }
      return originalRm(target, ...rest);
    });
    syncBuiltinESMExports();
    const d = await replace(s.ctx, s.t, true);
    assert.equal(d.status, 'recorded');
    assert.equal(d.cleanupPending, true);
    assert.ok(d.warnings.some((w) => w.includes('清理失败') && w.includes(d.recovery.txDir)));
    assert.equal(await readFile(d.path, 'utf8'), 'candidate-v2');
    assert.ok(fs.existsSync(d.recovery.txDir), '清理失败应保留事务目录作为恢复依据');
    assert.equal(await readFile(d.recovery.backupPath, 'utf8'), 'original-v1');
    assert.match((await recoverCommits(s.ctx)).join(' '), /清理失败/);
    const ledger = await readLedger(s.t.workspaceDir);
    assert.equal(ledger.deliveries.length, 1);
    assert.equal(ledger.sourceHash, d.sha256);
    assert.equal(s.t.source.sha256, d.sha256);
    assert.equal(fs.existsSync(commitLockPath(s.home, s.file)), false);
  } finally {
    rmMock?.mock.restore();
    syncBuiltinESMExports();
    await rm(s.base, { recursive: true, force: true });
  }
});
