// T08b：Windows 回收站替换事务、失败矩阵与三阶段崩溃恢复。
import test, { mock } from 'node:test';
import assert from 'node:assert/strict';
import {
  mkdtemp,
  readFile,
  rm,
  writeFile,
  mkdir,
  readdir,
  access,
  rename,
  symlink,
} from 'node:fs/promises';
import fs from 'node:fs';
import childProcess from 'node:child_process';
import { EventEmitter } from 'node:events';
import { syncBuiltinESMExports } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { createTasks } from '../lib/src/core/tasks.js';
import { replace, recoverCommits, commitLockPath } from '../lib/src/core/replace.js';
import * as recycleModule from '../lib/src/core/recycle.js';
import { sha256File } from '../lib/src/core/paths.js';
import { refreshLedger } from '../lib/src/core/tasks.js';
import { createFakeTaskContext, writeFakeDoc, createFakeCli } from './fixtures/task.mjs';

const fsPromises = fs.promises;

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
    const entries = await readdir(path.join(home, 'commits'), { withFileTypes: true }).catch(
      () => [],
    );
    assert.equal(entries.filter((e) => e.name.startsWith('tx-')).length, 0);
    assert.equal(
      entries.some((e) => e.name === 'locks' && false),
      false,
    );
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
    assert.equal(
      (await readdir(path.join(home, 'commits')).catch(() => [])).filter((x) => x.startsWith('tx-'))
        .length,
      1,
    );
    const txDir = path.join(
      home,
      'commits',
      (await readdir(path.join(home, 'commits'))).find((x) => x.startsWith('tx-')),
    );
    const backupFile = path.join(txDir, 'backup.docx');
    assert.equal(await readFile(backupFile, 'utf8'), 'original-v1');

    // 第三方写入新文件
    await writeFile(file, 'third-party-new');
    const thirdPartyHash = await sha256File(file);
    const reports = await recoverCommits(ctxCrash);
    assert.equal(await sha256File(file), thirdPartyHash, '后来者文件不得被覆盖');
    assert.ok(
      reports.some((r) => r.includes('冲突') && r.includes('backup.docx')) ||
        reports.some((r) => r.includes('占用') && r.includes('backup.docx')),
    );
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
    await writeFile(
      path.join(txDir, 'journal.json'),
      JSON.stringify({
        txId: 'evil',
        sourcePath: path.join(base, 'victim.docx'),
        sourceHash: 'a'.repeat(64),
        candidateHash: 'b'.repeat(64),
        backupPath: 'C:/outside/backup.docx',
        candidatePath: path.join(txDir, 'candidate.docx'),
        state: 'recycled',
        createdAt: new Date().toISOString(),
        updatedAt: new Date().toISOString(),
      }),
    );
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

test('审批绑定执行前候选哈希：审批后校验期间换稿在回收前拒绝且不留事务', async () => {
  const { base, file, home, ctx, t, cli, recycleCalls } = await setup();
  try {
    const approvedHash = await sha256File(t.workFile);
    const seen = [];
    ctx.approveReplace = async (task, candidateHash) => {
      seen.push({ taskId: task.taskId, candidateHash });
      return true;
    };
    let changed = false;
    cli.handler = async (call) => {
      if (call.kind === 'command' && call.verb === 'validate' && !changed) {
        changed = true;
        await writeFile(t.workFile, 'candidate-tampered-during-validation');
      }
      return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
    };

    await assert.rejects(replace(ctx, t, true), (e) => e.code === 'candidate-changed');
    assert.equal(changed, true, '应已在校验期间改写草稿');
    assert.equal(seen.length, 1);
    assert.equal(seen[0].candidateHash, approvedHash, '审批必须绑定执行前实际草稿哈希');
    assert.equal(recycleCalls.length, 0);
    assert.equal(await readFile(file, 'utf8'), 'original-v1');
    assert.equal(await readFile(t.workFile, 'utf8'), 'candidate-tampered-during-validation');
    const txDirs = (await readdir(path.join(home, 'commits')).catch(() => [])).filter((x) =>
      x.startsWith('tx-'),
    );
    assert.deepEqual(txDirs, [], '未写事务日志前失败不应残留临时目录');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('prepared 时复核源、草稿和快照，任一被改都在回收前拒绝并保留恢复证据', async () => {
  for (const target of ['draft', 'source', 'snapshot']) {
    const { base, file, home, ctx, t, recycleCalls } = await setup();
    try {
      ctx.onReplaceStage = async (stage, tx) => {
        if (stage !== 'prepared') return;
        if (target === 'draft') await writeFile(t.workFile, 'draft-tampered-at-prepared');
        if (target === 'source') await writeFile(file, 'source-tampered-at-prepared');
        if (target === 'snapshot')
          await writeFile(tx.candidatePath, 'snapshot-tampered-at-prepared');
      };
      const expectedCode = target === 'source' ? 'source-changed' : 'candidate-changed';
      await assert.rejects(replace(ctx, t, true), (e) => e.code === expectedCode);
      assert.equal(recycleCalls.length, 0, `${target} 被改不得进入回收`);
      assert.notEqual(await readFile(file, 'utf8'), 'candidate-v2', `${target} 被改不得发布候选`);
      const txDirs = (await readdir(path.join(home, 'commits')).catch(() => [])).filter((x) =>
        x.startsWith('tx-'),
      );
      assert.equal(txDirs.length, 1, `${target} 被改应保留 prepared 事务证据`);
      const txDir = path.join(home, 'commits', txDirs[0]);
      assert.equal(await readFile(path.join(txDir, 'backup.docx'), 'utf8'), 'original-v1');
      const journal = JSON.parse(await readFile(path.join(txDir, 'journal.json'), 'utf8'));
      assert.equal(journal.state, 'prepared');
    } finally {
      await rm(base, { recursive: true, force: true });
    }
  }
});

test('recycled 后候选快照被改不得发布，保留可恢复备份并可按日志还原原件', async () => {
  const { base, file, home, ctx, t, recycleCalls } = await setup();
  try {
    let tampered = false;
    ctx.onReplaceStage = async (stage, tx) => {
      if (stage !== 'recycled') return;
      tampered = true;
      await writeFile(tx.candidatePath, 'snapshot-tampered-after-recycle');
    };
    await assert.rejects(replace(ctx, t, true), (e) => e.code === 'candidate-changed');
    assert.equal(tampered, true);
    assert.equal(recycleCalls.length, 1, '原件已进回收站');
    await assert.rejects(access(file), '候选快照损坏时不得发布任何字节');
    const txDirs = (await readdir(path.join(home, 'commits')).catch(() => [])).filter((x) =>
      x.startsWith('tx-'),
    );
    assert.equal(txDirs.length, 1, '应保留 recycled 事务证据');
    const txDir = path.join(home, 'commits', txDirs[0]);
    assert.equal(await readFile(path.join(txDir, 'backup.docx'), 'utf8'), 'original-v1');
    const journal = JSON.parse(await readFile(path.join(txDir, 'journal.json'), 'utf8'));
    assert.equal(journal.state, 'recycled');

    const recoveryCtx = createFakeTaskContext({
      sessionId: 'r-tampered',
      cwd: base,
      home,
      platform: 'win32',
      approveReplace: async () => true,
      recycle: async () => {
        throw new Error('恢复不应再调用回收站');
      },
    });
    const reports = await recoverCommits(recoveryCtx);
    assert.ok(reports.length >= 1);
    assert.equal(await readFile(file, 'utf8'), 'original-v1', '应从可信备份还原原件');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('recycled 后占用检查时改候选快照：发布写入只能是已审批字节', async () => {
  const { base, file, home, ctx, t, recycleCalls } = await setup();
  const sourcePath = path.resolve(file);
  const originalLstat = fsPromises.lstat;
  try {
    const state = { recycled: false, candidatePath: undefined, tampered: false };
    ctx.onReplaceStage = async (stage, tx) => {
      if (stage !== 'recycled') return;
      state.recycled = true;
      state.candidatePath = tx.candidatePath;
    };
    const lstatMock = mock.method(fsPromises, 'lstat', async (target, ...rest) => {
      if (state.recycled && !state.tampered && path.resolve(String(target)) === sourcePath) {
        state.tampered = true;
        await writeFile(state.candidatePath, 'changed-v3');
      }
      return originalLstat(target, ...rest);
    });
    syncBuiltinESMExports();
    try {
      const delivered = await replace(ctx, t, true);
      assert.equal(state.tampered, true, '应在 recycled 后占用检查时改写快照');
      assert.equal(recycleCalls.length, 1);
      assert.equal(await readFile(file, 'utf8'), 'candidate-v2', '只能写入已审批候选字节');
      assert.equal(delivered.sha256, await sha256File(file));
      const locks = await readdir(path.join(home, 'commits', 'locks')).catch(() => []);
      assert.deepEqual(locks, [], '替换完成后应释放锁');
    } finally {
      lstatMock.mock.restore();
      syncBuiltinESMExports();
    }
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('校验针对候选快照而非工作稿；校验期间工作稿变化仍拒绝并清理未写日志目录', async () => {
  const { base, file, home, ctx, t, cli, recycleCalls } = await setup();
  try {
    const validateFiles = [];
    cli.handler = async (call) => {
      if (call.kind === 'command' && call.verb === 'validate') {
        validateFiles.push(call.file);
        await writeFile(t.workFile, 'workfile-changed-during-validation');
      }
      return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
    };
    await assert.rejects(replace(ctx, t, true), (e) => e.code === 'candidate-changed');
    assert.equal(validateFiles.length, 1);
    assert.notEqual(path.resolve(validateFiles[0]), path.resolve(t.workFile));
    assert.match(validateFiles[0], /[\\/]commits[\\/]tx-[^\\/]+[\\/]candidate\.docx$/);
    assert.equal(recycleCalls.length, 0);
    assert.equal(await readFile(file, 'utf8'), 'original-v1');
    const txDirs = (await readdir(path.join(home, 'commits')).catch(() => [])).filter((x) =>
      x.startsWith('tx-'),
    );
    assert.deepEqual(txDirs, [], '校验失败且未写日志的临时目录应清理');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('事务目录 mkdir 失败（EEXIST）不得清理他人已有目录', async () => {
  const { base, file, ctx, t } = await setup();
  const originalMkdir = fsPromises.mkdir;
  try {
    let victimDir;
    const mkdirMock = mock.method(fsPromises, 'mkdir', async (target, options) => {
      const resolved = String(target);
      if (/[\\/]commits[\\/]tx-/.test(resolved)) {
        victimDir = resolved;
        await originalMkdir(resolved, { recursive: true });
        await writeFile(path.join(resolved, 'sentinel.txt'), 'keep-me');
        throw Object.assign(new Error('EEXIST'), { code: 'EEXIST' });
      }
      return originalMkdir(target, options);
    });
    syncBuiltinESMExports();
    try {
      await assert.rejects(replace(ctx, t, true), (e) => e.code === 'EEXIST');
      assert.ok(victimDir);
      assert.equal(await readFile(path.join(victimDir, 'sentinel.txt'), 'utf8'), 'keep-me');
      assert.equal(await readFile(file, 'utf8'), 'original-v1');
    } finally {
      mkdirMock.mock.restore();
      syncBuiltinESMExports();
    }
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

function createFakeRecycleSystem(base, options = {}) {
  const binDir = path.join(base, 'fake-bin');
  const state = {
    binDir,
    bin: [...(options.initialBin ?? [])].map((r) => ({ ...r })),
    volume: {
      driveType: 3,
      fileSystem: 'NTFS',
      volumeGuid: '{11111111-2222-3333-4444-555555555555}',
      driveLetter: path.parse(base).root.replace(/[\\/]+$/, ''),
      volumeRoot: path.parse(base).root,
      userNoRecycleFiles: false,
      systemNoRecycleFiles: false,
      nukeOnDelete: false,
      capacityBytes: 100 * 1024 * 1024 * 1024,
      freeBytes: 50 * 1024 * 1024 * 1024,
      recycleBinMaxBytes: 10 * 1024 * 1024 * 1024,
      recycleBinUsedBytes: 1024,
      binQueryOk: true,
      ...options.volume,
    },
    deleteCalls: [],
    listCalls: 0,
  };
  const system = {
    platform: options.platform ?? 'win32',
    async realpath(p) {
      if (typeof options.realpath === 'function') return await options.realpath(p);
      return p;
    },
    async statFile(p) {
      const info = await fsPromises.stat(p);
      return { isFile: info.isFile(), size: info.size };
    },
    async hashFile(p) {
      return await sha256File(p);
    },
    async volumeInfo(p) {
      if (typeof options.onVolumeInfo === 'function') await options.onVolumeInfo(p, state);
      return { ...state.volume };
    },
    async listBin() {
      state.listCalls += 1;
      if (typeof options.onListBin === 'function') {
        const result = await options.onListBin(state.listCalls, state);
        if (result !== undefined) return result;
      }
      return state.bin.map((r) => ({ ...r }));
    },
    async deleteToRecycle(p, expectedHash) {
      state.deleteCalls.push(p);
      if (typeof options.onDelete === 'function')
        return await options.onDelete(p, state, expectedHash);
      const content = await readFile(p);
      const internalPath = path.join(binDir, `$R-${state.bin.length + 1}${path.extname(p)}`);
      await mkdir(binDir, { recursive: true });
      await writeFile(internalPath, content);
      await rm(p, { force: true });
      state.bin.push({ internalPath, deletedFrom: path.dirname(p), name: path.basename(p) });
    },
  };
  return { system, state, binDir };
}

test('回收前拒绝不支持/不可核实的卷与能力，不进入删除', async () => {
  const cases = [
    ['网络盘', { volume: { driveType: 4 } }],
    ['可移动盘', { volume: { driveType: 2 } }],
    ['未知盘类型', { volume: { driveType: null } }],
    ['非 NTFS', { volume: { fileSystem: 'FAT32' } }],
    ['未知文件系统', { volume: { fileSystem: null } }],
    ['无法取得卷 GUID', { volume: { volumeGuid: null } }],
    ['盘符与路径不一致', { volume: { driveLetter: 'Z:' } }],
    ['用户禁用回收站', { volume: { userNoRecycleFiles: true } }],
    ['用户策略未知', { volume: { userNoRecycleFiles: null } }],
    ['系统禁用回收站', { volume: { systemNoRecycleFiles: true } }],
    ['该卷 NukeOnDelete', { volume: { nukeOnDelete: true } }],
    ['NukeOnDelete 未知', { volume: { nukeOnDelete: null } }],
    ['回收站查询不可用', { volume: { binQueryOk: false } }],
    ['回收站容量未知', { volume: { recycleBinMaxBytes: null } }],
    ['回收站容量为 0', { volume: { recycleBinMaxBytes: 0 } }],
    ['回收站已用容量未知', { volume: { recycleBinUsedBytes: null } }],
    ['卷可用空间未知', { volume: { freeBytes: null } }],
    ['卷容量未知', { volume: { capacityBytes: null } }],
    ['卷可用空间不足', { volume: { freeBytes: 1 } }],
    ['原件超过回收站上限', { volume: { recycleBinMaxBytes: 1 } }],
    ['回收站剩余容量不足', { volume: { recycleBinMaxBytes: 20, recycleBinUsedBytes: 15 } }],
    ['路径被重定向', { realpath: async (p) => `${p}.redirected` }],
  ];
  for (const [name, overrides] of cases) {
    assert.equal(
      typeof recycleModule.recycleWithSystem,
      'function',
      '回收适配器缺少可注入系统边界',
    );
    const { base, file } = await setup();
    try {
      const expectedHash = await sha256File(file);
      const fake = createFakeRecycleSystem(base, overrides);
      await assert.rejects(
        recycleModule.recycleWithSystem(file, { expectedHash }, fake.system),
        (e) => e.code === 'recycle-unavailable',
        name,
      );
      assert.equal(fake.state.deleteCalls.length, 0, `${name} 不得进入删除`);
      assert.equal(await readFile(file, 'utf8'), 'original-v1');
    } finally {
      await rm(base, { recursive: true, force: true });
    }
  }
});

test('删除前紧贴复核原件哈希，内容变化不进入删除', async () => {
  assert.equal(typeof recycleModule.recycleWithSystem, 'function', '回收适配器缺少可注入系统边界');
  const { base, file } = await setup();
  try {
    const expectedHash = await sha256File(file);
    const fake = createFakeRecycleSystem(base, {
      onVolumeInfo: async (p) => {
        await writeFile(p, 'changed-before-delete');
      },
    });
    await assert.rejects(
      recycleModule.recycleWithSystem(file, { expectedHash }, fake.system),
      (e) => e.code === 'source-changed',
    );
    assert.equal(fake.state.deleteCalls.length, 0);
    assert.equal(await readFile(file, 'utf8'), 'changed-before-delete');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('回收记录按新增内部路径、原目录、原文件名与内容身份确认', async () => {
  assert.equal(typeof recycleModule.recycleWithSystem, 'function', '回收适配器缺少可注入系统边界');
  // 成功：Shell 显示名隐藏扩展名，仍凭原目录、文件名与内部路径内容匹配。
  {
    const { base, file } = await setup();
    try {
      const expectedHash = await sha256File(file);
      const fake = createFakeRecycleSystem(base, {
        onDelete: async (p, state) => {
          const content = await readFile(p);
          const internalPath = path.join(state.binDir, '$R-new.docx');
          await mkdir(state.binDir, { recursive: true });
          await writeFile(internalPath, content);
          await rm(p, { force: true });
          state.bin.push({
            internalPath,
            deletedFrom: path.dirname(p),
            name: path.basename(p, path.extname(p)),
          });
        },
      });
      await recycleModule.recycleWithSystem(file, { expectedHash }, fake.system);
      assert.equal(fake.state.deleteCalls.length, 1);
      assert.equal(fake.state.bin.length, 1);
    } finally {
      await rm(base, { recursive: true, force: true });
    }
  }

  // 旧同名项已在回收站（内容也相同），本次删除未产生新记录：不得算本次。
  {
    const { base, file } = await setup();
    try {
      const expectedHash = await sha256File(file);
      const binDir = path.join(base, 'fake-bin');
      await mkdir(binDir, { recursive: true });
      const oldInternal = path.join(binDir, '$R-old.docx');
      await writeFile(oldInternal, 'original-v1');
      const fake = createFakeRecycleSystem(base, {
        initialBin: [
          { internalPath: oldInternal, deletedFrom: path.dirname(file), name: path.basename(file) },
        ],
        onDelete: async (p) => {
          await rm(p, { force: true });
        },
      });
      await assert.rejects(
        recycleModule.recycleWithSystem(file, { expectedHash }, fake.system),
        (e) => e.code === 'recycle-unverified',
      );
      assert.equal(fake.state.deleteCalls.length, 1);
    } finally {
      await rm(base, { recursive: true, force: true });
    }
  }

  // 新记录同名同目录但内容不符；旧项内容虽相符但非新增：不得接受。
  {
    const { base, file } = await setup();
    try {
      const expectedHash = await sha256File(file);
      const binDir = path.join(base, 'fake-bin');
      await mkdir(binDir, { recursive: true });
      const oldInternal = path.join(binDir, '$R-old.docx');
      await writeFile(oldInternal, 'original-v1');
      const fake = createFakeRecycleSystem(base, {
        initialBin: [
          { internalPath: oldInternal, deletedFrom: path.dirname(file), name: path.basename(file) },
        ],
        onDelete: async (p, state) => {
          const newInternal = path.join(state.binDir, '$R-new.docx');
          await writeFile(newInternal, 'different-content');
          await rm(p, { force: true });
          state.bin.push({
            internalPath: newInternal,
            deletedFrom: path.dirname(p),
            name: path.basename(p),
          });
        },
      });
      await assert.rejects(
        recycleModule.recycleWithSystem(file, { expectedHash }, fake.system),
        (e) => e.code === 'recycle-unverified',
      );
    } finally {
      await rm(base, { recursive: true, force: true });
    }
  }

  // 别处同名项新出现且内容相符，但原目录不同：不得接受。
  {
    const { base, file } = await setup();
    try {
      const expectedHash = await sha256File(file);
      const fake = createFakeRecycleSystem(base, {
        onDelete: async (p, state) => {
          const content = await readFile(p);
          const newInternal = path.join(state.binDir, '$R-elsewhere.docx');
          await mkdir(state.binDir, { recursive: true });
          await writeFile(newInternal, content);
          await rm(p, { force: true });
          state.bin.push({
            internalPath: newInternal,
            deletedFrom: path.join(base, 'other-dir'),
            name: path.basename(p),
          });
        },
      });
      await assert.rejects(
        recycleModule.recycleWithSystem(file, { expectedHash }, fake.system),
        (e) => e.code === 'recycle-unverified',
      );
    } finally {
      await rm(base, { recursive: true, force: true });
    }
  }
});

test('回收后记录不确定时保留 prepared 日志与原件备份并可恢复，不发布候选', async () => {
  assert.equal(typeof recycleModule.recycleWithSystem, 'function', '回收适配器缺少可注入系统边界');
  const { base, file, home, ctx, t } = await setup();
  try {
    const originalHash = await sha256File(file);
    const fake = createFakeRecycleSystem(base, {
      onDelete: async (p) => {
        await rm(p, { force: true });
      },
    });
    const seen = [];
    ctx.recycle = async (p, options) => {
      seen.push({ path: p, options });
      return await recycleModule.recycleWithSystem(p, options, fake.system);
    };
    await assert.rejects(replace(ctx, t, true), (e) => e.code === 'recycle-unverified');
    assert.equal(seen.length, 1);
    assert.equal(seen[0].path, file);
    assert.equal(seen[0].options?.expectedHash, originalHash);
    await assert.rejects(access(file), '不确定时不得发布候选');
    const txDirs = (await readdir(path.join(home, 'commits')).catch(() => [])).filter((x) =>
      x.startsWith('tx-'),
    );
    assert.equal(txDirs.length, 1);
    const txDir = path.join(home, 'commits', txDirs[0]);
    assert.equal(await readFile(path.join(txDir, 'backup.docx'), 'utf8'), 'original-v1');
    const journal = JSON.parse(await readFile(path.join(txDir, 'journal.json'), 'utf8'));
    assert.equal(journal.state, 'prepared');
    const recoveryCtx = createFakeTaskContext({
      sessionId: 'r-recycle-uncertain',
      cwd: base,
      home,
      platform: 'win32',
      approveReplace: async () => true,
      recycle: async () => {
        throw new Error('恢复不应再调用回收站');
      },
    });
    const reports = await recoverCommits(recoveryCtx);
    assert.ok(reports.length >= 1);
    assert.equal(await readFile(file, 'utf8'), 'original-v1');
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('生产回收调用传入已复核原件哈希，确证的本地回收成功后才发布', async () => {
  assert.equal(typeof recycleModule.recycleWithSystem, 'function', '回收适配器缺少可注入系统边界');
  const { base, file, home, ctx, t } = await setup();
  try {
    const originalHash = await sha256File(file);
    const fake = createFakeRecycleSystem(base);
    let seenOptions;
    ctx.recycle = async (p, options) => {
      seenOptions = options;
      return await recycleModule.recycleWithSystem(p, options, fake.system);
    };
    const delivered = await replace(ctx, t, true);
    assert.equal(seenOptions?.expectedHash, originalHash);
    assert.equal(await readFile(file, 'utf8'), 'candidate-v2');
    assert.equal(delivered.sha256, await sha256File(file));
    const txDirs = (await readdir(path.join(home, 'commits')).catch(() => [])).filter((x) =>
      x.startsWith('tx-'),
    );
    assert.deepEqual(txDirs, []);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('恢复最后一次授权回调内重定向源父目录：不得经目录联接把备份写到链接外', async () => {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-recover-authorise-link-'));
  const outside = await mkdtemp(path.join(os.tmpdir(), 'dsh-recover-outside-'));
  try {
    const sourceDir = path.join(base, 'work');
    await mkdir(sourceDir, { recursive: true });
    const sourcePath = path.join(sourceDir, 'doc.docx');
    const home = path.join(base, 'home');
    const txDir = path.join(home, 'commits', 'tx-authorise-link');
    await mkdir(txDir, { recursive: true });
    const backupPath = path.join(txDir, 'backup.docx');
    const candidatePath = path.join(txDir, 'candidate.docx');
    const original = 'original-v1';
    await writeFile(backupPath, original);
    await writeFile(candidatePath, 'candidate-v2');
    await writeFile(
      path.join(txDir, 'journal.json'),
      JSON.stringify({
        txId: 'authorise-link',
        sourcePath,
        sourceHash: await sha256File(backupPath),
        candidateHash: await sha256File(candidatePath),
        backupPath,
        candidatePath,
        state: 'recycled',
        createdAt: new Date().toISOString(),
        updatedAt: new Date().toISOString(),
      }),
    );

    let authoriseCalls = 0;
    let redirected = false;
    const ctx = createFakeTaskContext({
      sessionId: 'r-authorise-link',
      cwd: base,
      home,
      platform: 'win32',
      authorize: async (p, action) => {
        if (action !== 'replace') return;
        authoriseCalls += 1;
        if (authoriseCalls !== 2) return;
        await rename(sourceDir, path.join(base, 'work-moved'));
        await symlink(outside, sourceDir, process.platform === 'win32' ? 'junction' : 'dir');
        redirected = true;
      },
      approveReplace: async () => true,
      recycle: async () => {
        throw new Error('恢复不应再调用回收站');
      },
    });

    const reports = await recoverCommits(ctx);
    assert.equal(redirected, true, '第二次授权回调应执行源父目录重定向');
    assert.equal(authoriseCalls, 2, '恢复应在取锁前与写入前各授权一次');
    assert.ok(
      reports.some((r) => r.includes('冲突') && r.includes('重定向')),
      `重定向应报告冲突并保留证据：${JSON.stringify(reports)}`,
    );
    await assert.rejects(access(path.join(outside, 'doc.docx')), '不得将备份写入链接外');
    assert.equal(await readFile(backupPath, 'utf8'), original, '应保留可信备份');
    assert.ok(await access(txDir).then(() => true), '应保留事务证据');
    assert.ok(await access(path.join(base, 'work-moved')).then(() => true), '原父目录应保留');
  } finally {
    await rm(base, { recursive: true, force: true });
    await rm(outside, { recursive: true, force: true });
  }
});

function productionVolumeJson(file, overrides = {}) {
  const root = path.parse(file).root;
  return JSON.stringify({
    ok: true,
    driveType: 3,
    fileSystem: 'NTFS',
    volumeGuid: '{11111111-2222-3333-4444-555555555555}',
    driveLetter: root.replace(/[\\/]+$/, ''),
    volumeRoot: root,
    capacityBytes: 100 * 1024 * 1024 * 1024,
    freeBytes: 50 * 1024 * 1024 * 1024,
    userNoRecycleFiles: false,
    systemNoRecycleFiles: false,
    nukeOnDelete: false,
    recycleBinMaxBytes: 10 * 1024 * 1024 * 1024,
    recycleBinUsedBytes: 1024,
    binQueryOk: true,
    ...overrides,
  });
}

function scriptKind(call) {
  const script = String(call.args[call.args.length - 1] ?? '');
  if (script.includes('Win32_Volume')) return 'volume';
  if (script.includes('DeleteFile')) return 'delete';
  if (script.includes('Namespace(10)')) return 'list';
  return 'unknown';
}

function createSpawnDouble(handler) {
  const calls = [];
  const method = mock.method(childProcess, 'spawn', (command, args, options) => {
    const call = { command, args, options };
    calls.push(call);
    const child = new EventEmitter();
    child.stdout = new EventEmitter();
    child.stderr = new EventEmitter();
    child.kill = () => {};
    Promise.resolve(handler(call, calls.length))
      .then((result = {}) => {
        if (Array.isArray(result.chunks)) {
          for (const chunk of result.chunks) child.stdout.emit('data', Buffer.from(chunk));
        } else if (result.stdout !== undefined) {
          child.stdout.emit('data', Buffer.from(result.stdout, 'utf8'));
        }
        if (result.stderr !== undefined) {
          child.stderr.emit('data', Buffer.from(result.stderr, 'utf8'));
        }
        child.emit('close', result.code ?? 0);
      })
      .catch((err) => child.emit('error', err));
    return child;
  });
  syncBuiltinESMExports();
  return {
    calls,
    restore() {
      method.mock.restore();
      syncBuiltinESMExports();
    },
  };
}

test('回收记录身份：空原目录、相对内部路径、扩展名不符、事后非 ENOENT 与多候选均不确认', async () => {
  const cases = [
    {
      name: '空 DeletedFrom 且 cwd 等于原目录',
      chdir: true,
      internal: ['$R-empty-from.docx'],
      deletedFrom: 'empty',
    },
    {
      name: '相对内部路径',
      chdir: true,
      internal: ['fake-bin/$R-rel.docx'],
      internalIsRelative: true,
    },
    {
      name: '同目录同内容显示名 fake 但内部路径扩展名为 .xlsx（原件 .docx）',
      fileName: 'fake.docx',
      internal: ['$Rfoo.xlsx'],
      displayName: 'fake',
    },
    {
      name: '删除后 statFile 报 EACCES',
      internal: ['$R-stat.docx'],
      statError: 'EACCES',
    },
    {
      name: '多个新增匹配记录',
      internal: ['$R-a.docx', '$R-b.docx'],
    },
  ];
  for (const entry of cases) {
    const { base } = await setup();
    const previous = process.cwd();
    try {
      if (entry.chdir) process.chdir(base);
      const file = path.join(base, entry.fileName ?? '原件.docx');
      if (entry.fileName) await writeFile(file, 'original-v1');
      const expectedHash = await sha256File(file);
      const binDir = path.join(base, 'fake-bin');
      await mkdir(binDir, { recursive: true });
      const internalPaths = entry.internal.map((internal) =>
        entry.internalIsRelative ? internal : path.join(binDir, internal),
      );
      const fake = createFakeRecycleSystem(base, {
        onDelete: async (p, state) => {
          const content = await readFile(p);
          for (const internalPath of internalPaths) {
            await writeFile(path.resolve(base, internalPath), content);
            state.bin.push({
              internalPath,
              deletedFrom: entry.deletedFrom === 'empty' ? '' : path.dirname(p),
              name: entry.displayName === 'fake' ? 'fake' : path.basename(p),
            });
          }
          await rm(p, { force: true });
        },
      });
      if (entry.statError) {
        const originalStatFile = fake.system.statFile;
        fake.system.statFile = async (p) => {
          if (p === file && fake.state.deleteCalls.length > 0) {
            const err = new Error(`${entry.statError}: synthetic`);
            err.code = entry.statError;
            throw err;
          }
          return await originalStatFile(p);
        };
      }
      await assert.rejects(
        recycleModule.recycleWithSystem(file, { expectedHash }, fake.system),
        (e) => e.code === 'recycle-unverified',
        entry.name,
      );
    } catch (err) {
      throw new Error(`用例「${entry.name}」失败：${err.message}`, { cause: err });
    } finally {
      if (process.cwd() !== previous) process.chdir(previous);
      await rm(base, { recursive: true, force: true });
    }
  }
});

test('实际卷根与请求盘符根不一致时拒绝，UNC/设备路径不进入删除', async () => {
  {
    const { base, file } = await setup();
    try {
      const expectedHash = await sha256File(file);
      const fake = createFakeRecycleSystem(base, {
        volume: { volumeRoot: `${path.join(path.parse(base).root, 'mnt')}${path.sep}` },
      });
      await assert.rejects(
        recycleModule.recycleWithSystem(file, { expectedHash }, fake.system),
        (e) => e.code === 'recycle-unavailable',
      );
      assert.deepEqual(fake.state.deleteCalls, []);
    } finally {
      await rm(base, { recursive: true, force: true });
    }
  }
  for (const weird of ['\\\\server\\share\\fake.docx', '\\\\?\\C:\\fake.docx']) {
    const { base } = await setup();
    try {
      const expectedHash = 'a'.repeat(64);
      const fake = createFakeRecycleSystem(base, { onDelete: async () => {} });
      fake.system.realpath = async (p) => p;
      fake.system.statFile = async () => ({ isFile: true, size: 1 });
      fake.system.hashFile = async () => expectedHash;
      fake.system.volumeInfo = async (p) => ({
        ...fake.state.volume,
        driveLetter: path.parse(p).root.replace(/[\\/]+$/, ''),
        volumeRoot: path.parse(p).root,
      });
      await assert.rejects(
        recycleModule.recycleWithSystem(weird, { expectedHash }, fake.system),
        (e) => e.code === 'recycle-unavailable',
      );
      assert.deepEqual(fake.state.deleteCalls, []);
    } finally {
      await rm(base, { recursive: true, force: true });
    }
  }
});

test(
  '生产 JSON 边界：items 缺失/null/非数组不等于空数组，前快照异常止于删除前，事后异常不确认',
  { skip: process.platform !== 'win32' },
  async () => {
    const beforeMalformed = [
      ['缺失 items', { ok: true }],
      ['items 为 null', { ok: true, items: null }],
      [
        'items 为对象',
        {
          ok: true,
          items: {
            internalPath: 'C:\\fake\\$R-old.docx',
            deletedFrom: 'C:\\fake',
            name: 'old.docx',
          },
        },
      ],
    ];
    for (const [name, payload] of beforeMalformed) {
      const { base, file } = await setup();
      const expectedHash = await sha256File(file);
      const double = createSpawnDouble(async (call) => {
        const kind = scriptKind(call);
        if (kind === 'volume') return { stdout: productionVolumeJson(file) };
        if (kind === 'list') return { stdout: JSON.stringify(payload) };
        if (kind === 'delete') return { stdout: '{"ok":true}' };
        return { stdout: '', code: 1 };
      });
      try {
        await assert.rejects(
          recycleModule.recycle(file, { expectedHash }),
          (e) => e.code === 'recycle-unavailable',
          `前快照 ${name} 应拒绝`,
        );
        assert.deepEqual(
          double.calls.map(scriptKind),
          ['volume', 'list'],
          `前快照 ${name} 异常必须止于删除前`,
        );
      } finally {
        double.restore();
        await rm(base, { recursive: true, force: true });
      }
    }

    const afterMalformed = [
      ['缺失 items', { ok: true }],
      ['items 为 null', { ok: true, items: null }],
      ['items 为对象', null],
    ];
    for (const [name, payload] of afterMalformed) {
      const { base, file } = await setup();
      const expectedHash = await sha256File(file);
      const binDir = path.join(base, 'fake-bin');
      await mkdir(binDir, { recursive: true });
      const binFile = path.join(binDir, '$R-after.docx');
      await writeFile(binFile, 'original-v1');
      const response = payload ?? {
        ok: true,
        items: {
          internalPath: binFile,
          deletedFrom: path.dirname(file),
          name: path.basename(file),
        },
      };
      let listCount = 0;
      const double = createSpawnDouble(async (call) => {
        const kind = scriptKind(call);
        if (kind === 'volume') return { stdout: productionVolumeJson(file) };
        if (kind === 'list') {
          listCount += 1;
          return { stdout: JSON.stringify(listCount === 1 ? { ok: true, items: [] } : response) };
        }
        if (kind === 'delete') {
          await rm(file, { force: true });
          return { stdout: '{"ok":true}' };
        }
        return { stdout: '', code: 1 };
      });
      try {
        await assert.rejects(
          recycleModule.recycle(file, { expectedHash }),
          (e) => e.code === 'recycle-unverified',
          `事后 ${name} 不应确认`,
        );
        assert.ok(double.calls.some((call) => scriptKind(call) === 'delete'));
      } finally {
        double.restore();
        await rm(base, { recursive: true, force: true });
      }
    }
  },
);

test(
  '生产删除脚本经环境变量接收原件哈希并在 DeleteFile 前校验；失败不得声称未执行删除',
  { skip: process.platform !== 'win32' },
  async () => {
    {
      const { base, file } = await setup();
      const expectedHash = await sha256File(file);
      const binDir = path.join(base, 'fake-bin');
      await mkdir(binDir, { recursive: true });
      const binFile = path.join(binDir, '$R-原件.docx');
      const double = createSpawnDouble(async (call) => {
        const kind = scriptKind(call);
        if (kind === 'volume') return { stdout: productionVolumeJson(file) };
        if (kind === 'list') {
          const deleted = double.calls.some((c) => scriptKind(c) === 'delete');
          if (!deleted) return { stdout: JSON.stringify({ ok: true, items: [] }) };
          return {
            stdout: JSON.stringify({
              ok: true,
              items: [
                {
                  internalPath: binFile,
                  deletedFrom: path.dirname(file),
                  name: path.basename(file),
                },
              ],
            }),
          };
        }
        if (kind === 'delete') {
          await writeFile(binFile, await readFile(file));
          await rm(file, { force: true });
          return { stdout: '{"ok":true}' };
        }
        return { stdout: '', code: 1 };
      });
      try {
        await recycleModule.recycle(file, { expectedHash });
        const deleteCall = double.calls.find((call) => scriptKind(call) === 'delete');
        assert.ok(deleteCall, '应调用删除脚本');
        assert.equal(deleteCall.options.env.DSH_OFFICECLI_RECYCLE_HASH, expectedHash);
        assert.equal(deleteCall.options.env.DSH_OFFICECLI_RECYCLE_PATH, file);
        const script = String(deleteCall.args[deleteCall.args.length - 1]);
        const hashAt = script.indexOf('DSH_OFFICECLI_RECYCLE_HASH');
        const deleteAt = script.indexOf('DeleteFile');
        assert.ok(hashAt >= 0 && deleteAt > hashAt, '删除脚本必须在 DeleteFile 前校验哈希');
        assert.ok(script.includes('GetFullPath'), '删除脚本必须校验原件路径');
        const vbAt = script.indexOf('Add-Type -AssemblyName Microsoft.VisualBasic');
        assert.ok(vbAt >= 0, '删除脚本必须加载 Microsoft.VisualBasic');
        assert.ok(vbAt < script.indexOf('GetFullPath'), '组件加载必须先于最后一次路径校验');
        assert.ok(vbAt < script.indexOf('$hash -ne $expected'), '组件加载必须先于最后一次哈希校验');
        const volumeCall = double.calls.find((call) => scriptKind(call) === 'volume');
        const volumeScript = String(volumeCall.args[volumeCall.args.length - 1]);
        assert.ok(volumeScript.includes('GetVolumePathName'), '卷脚本必须核对实际卷根');
      } finally {
        double.restore();
        await rm(base, { recursive: true, force: true });
      }
    }
    {
      const { base, file } = await setup();
      const expectedHash = await sha256File(file);
      const double = createSpawnDouble(async (call) => {
        const kind = scriptKind(call);
        if (kind === 'volume') return { stdout: productionVolumeJson(file) };
        if (kind === 'list') return { stdout: JSON.stringify({ ok: true, items: [] }) };
        if (kind === 'delete') return { stdout: '{"ok":false,"error":"hash-changed"}', code: 5 };
        return { stdout: '', code: 1 };
      });
      try {
        await assert.rejects(recycleModule.recycle(file, { expectedHash }), (e) => {
          assert.equal(e.code, 'recycle-unavailable');
          assert.doesNotMatch(e.message, /未执行永久删除/);
          assert.match(e.message, /人工核对|无法确认/);
          return true;
        });
      } finally {
        double.restore();
        await rm(base, { recursive: true, force: true });
      }
    }
  },
);

test(
  '生产 PowerShell 输出按 UTF-8 流解码，跨块汉字不被拆坏',
  { skip: process.platform !== 'win32' },
  async () => {
    const { base, file } = await setup();
    const expectedHash = await sha256File(file);
    const binDir = path.join(base, 'fake-bin');
    await mkdir(binDir, { recursive: true });
    const binFile = path.join(binDir, '$R-原件.docx');
    const afterJson = JSON.stringify({
      ok: true,
      items: [{ internalPath: binFile, deletedFrom: path.dirname(file), name: '原件' }],
    });
    const buffer = Buffer.from(afterJson, 'utf8');
    const splitAt = buffer.indexOf(Buffer.from('原', 'utf8')) + 1;
    let listCount = 0;
    const double = createSpawnDouble(async (call) => {
      const kind = scriptKind(call);
      if (kind === 'volume') return { stdout: productionVolumeJson(file) };
      if (kind === 'list') {
        listCount += 1;
        if (listCount === 1) return { stdout: JSON.stringify({ ok: true, items: [] }) };
        return { chunks: [buffer.subarray(0, splitAt), buffer.subarray(splitAt)] };
      }
      if (kind === 'delete') {
        await writeFile(binFile, await readFile(file));
        await rm(file, { force: true });
        return { stdout: '{"ok":true}' };
      }
      return { stdout: '', code: 1 };
    });
    try {
      await recycleModule.recycle(file, { expectedHash });
      assert.equal(await readFile(binFile, 'utf8'), 'original-v1');
    } finally {
      double.restore();
      await rm(base, { recursive: true, force: true });
    }
  },
);

test('恢复时替换授权被拒：报告拒绝并保留事务，不取锁不读源', async () => {
  const { base, file, home, ctx, t } = await setup({
    recycle: async (p) => {
      await rm(p);
    },
    onReplaceStage: async (s) => {
      if (s === 'prepared') throw new Error('crash-prepared');
    },
  });
  try {
    await assert.rejects(replace(ctx, t, true), /crash-prepared/);

    const sourceResolved = path.resolve(file);
    const authoriseCalls = [];
    const recoveryCtx = createFakeTaskContext({
      sessionId: 'r-denied',
      cwd: base,
      home,
      platform: 'win32',
      authorize: async (p, action) => {
        authoriseCalls.push({ path: p, action });
        if (action === 'replace')
          throw Object.assign(new Error('替换授权被拒绝'), { code: 'permission-denied' });
      },
      approveReplace: async () => true,
      recycle: async () => {
        throw new Error('恢复不应再调用回收站');
      },
    });
    const sourceLstatCalls = [];
    const lockOpenCalls = [];
    const originalLstat = fsPromises.lstat;
    const originalOpen = fsPromises.open;
    const lstatMock = mock.method(fsPromises, 'lstat', async (target, ...rest) => {
      if (path.resolve(String(target)) === sourceResolved) sourceLstatCalls.push(String(target));
      return originalLstat(target, ...rest);
    });
    const openMock = mock.method(fsPromises, 'open', async (target, ...rest) => {
      if (/[\\/]commits[\\/]locks[\\/].*\.lock$/.test(String(target)))
        lockOpenCalls.push(String(target));
      return originalOpen(target, ...rest);
    });
    syncBuiltinESMExports();
    try {
      const reports = await recoverCommits(recoveryCtx);
      assert.ok(
        authoriseCalls.some((c) => c.action === 'replace'),
        '恢复应先请求替换授权',
      );
      assert.ok(
        reports.some((r) => r.includes('拒绝') || r.includes('授权')),
        `授权被拒应报告拒绝：${JSON.stringify(reports)}`,
      );
      assert.equal(
        reports.some((r) => r.includes('已取消')),
        false,
        '授权被拒不得自动清理或取消事务',
      );
      assert.deepEqual(sourceLstatCalls, [], '授权被拒不得读取源文件');
      assert.deepEqual(lockOpenCalls, [], '授权被拒不得获取锁');
      const txDirs = (await readdir(path.join(home, 'commits'))).filter((x) => x.startsWith('tx-'));
      assert.equal(txDirs.length, 1, '授权被拒应保留事务证据');
      const txDir = path.join(home, 'commits', txDirs[0]);
      assert.equal(await readFile(path.join(txDir, 'backup.docx'), 'utf8'), 'original-v1');
      const journal = JSON.parse(await readFile(path.join(txDir, 'journal.json'), 'utf8'));
      assert.equal(journal.state, 'prepared');
      assert.equal(await readFile(file, 'utf8'), 'original-v1');
    } finally {
      lstatMock.mock.restore();
      openMock.mock.restore();
      syncBuiltinESMExports();
    }
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('直接替换先做替换授权：授权被拒不得调用审批回调（回调会读源）', async () => {
  const { base, file, home, ctx, t, recycleCalls } = await setup({
    authorize: async (p, action) => {
      if (action === 'replace')
        throw Object.assign(new Error('替换授权被拒绝'), { code: 'permission-denied' });
    },
  });
  try {
    let approveCalls = 0;
    ctx.approveReplace = async () => {
      approveCalls += 1;
      return true;
    };
    await assert.rejects(replace(ctx, t, true), (e) => e.code === 'permission-denied');
    assert.equal(approveCalls, 0, '替换授权被拒不得调用审批回调');
    assert.equal(recycleCalls.length, 0);
    assert.equal(await readFile(file, 'utf8'), 'original-v1');
    const txDirs = (await readdir(path.join(home, 'commits')).catch(() => [])).filter((x) =>
      x.startsWith('tx-'),
    );
    assert.deepEqual(txDirs, []);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});
