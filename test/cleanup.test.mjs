// T09：关闭、保留与三道清理安全闸门测试。
import test, { mock } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import {
  access,
  cp,
  link,
  mkdtemp,
  open,
  readFile,
  readdir,
  realpath,
  rename,
  rm,
  rmdir,
  symlink,
  truncate,
  writeFile,
  mkdir,
} from 'node:fs/promises';
import { syncBuiltinESMExports } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { createTasks, refreshLedger } from '../lib/src/core/tasks.js';
import { deliver } from '../lib/src/core/deliver.js';
import { checkpoint } from '../lib/src/core/checkpoint.js';
import { readLedger } from '../lib/src/core/ledger.js';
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

function normalizePath(p) {
  return process.platform === 'win32' ? path.resolve(p).toLowerCase() : path.resolve(p);
}

function sameAbs(a, b) {
  return normalizePath(a) === normalizePath(b);
}

function mockFsAccess() {
  const entries = [
    ...['realpath', 'lstat', 'stat', 'open', 'readFile'].map((name) => ({
      name,
      spy: mock.method(fs.promises, name),
    })),
    { name: 'createReadStream', spy: mock.method(fs, 'createReadStream') },
  ];
  syncBuiltinESMExports();
  return {
    probes(targets, names) {
      const needles = new Set(targets.map(normalizePath));
      const hits = [];
      for (const e of entries) {
        if (names && !names.includes(e.name)) continue;
        for (const call of e.spy.mock.calls) {
          const p = call.arguments[0];
          if (typeof p === 'string' && needles.has(normalizePath(p))) hits.push(p);
        }
      }
      return hits;
    },
    restore() {
      for (const e of entries) e.spy.mock.restore();
      syncBuiltinESMExports();
    },
  };
}

function patchFs(method, impl) {
  const orig = fs.promises[method];
  const spy = mock.method(fs.promises, method, function (...args) {
    return impl(orig, ...args);
  });
  syncBuiltinESMExports();
  return () => {
    spy.mock.restore();
    syncBuiltinESMExports();
  };
}

function patchCreateReadStream(impl) {
  const orig = fs.createReadStream;
  const spy = mock.method(fs, 'createReadStream', function (...args) {
    return impl(orig, ...args);
  });
  syncBuiltinESMExports();
  return () => {
    spy.mock.restore();
    syncBuiltinESMExports();
  };
}

function patchLstatSync(impl) {
  const orig = fs.lstatSync;
  const spy = mock.method(fs, 'lstatSync', function (...args) {
    return impl(orig, ...args);
  });
  syncBuiltinESMExports();
  return () => {
    spy.mock.restore();
    syncBuiltinESMExports();
  };
}

async function cleanupContainers(base) {
  return (await readdir(base)).filter((name) => name.includes('.cleanup-'));
}

/**
 * 统一安装隔离改名跟踪与交付读授权回调，避免各用例重复包装。
 * onRename 返回 true 表示已自行处理；否则辅助器会执行原 rename 并记录隔离路径。
 */
function trackCleanup(
  s,
  { delivery, onWriteAuth, onReadAuth, onMoved, onSecondRead, onRename } = {},
) {
  let isolatedPath = null;
  let readAuthCount = 0;
  const restoreRename = patchFs('rename', async (orig, from, to) => {
    if (onRename) {
      const handled = await onRename(orig, from, to);
      if (handled === true) return;
    }
    await orig(from, to);
    if (sameAbs(from, s.t.workspaceDir)) {
      isolatedPath = to;
      if (onMoved) await onMoved(to, from);
    }
  });
  const originalAuthorize = s.ctx.authorize;
  s.ctx.authorize = async (p, action) => {
    if (onWriteAuth) await onWriteAuth(p, action);
    if (delivery && action === 'read' && sameAbs(p, delivery.path)) {
      readAuthCount += 1;
      if (onReadAuth) await onReadAuth(readAuthCount, p);
      if (readAuthCount === 2 && onSecondRead) await onSecondRead(isolatedPath);
      return;
    }
    return originalAuthorize(p, action);
  };
  return {
    get isolatedPath() {
      return isolatedPath;
    },
    get readAuthCount() {
      return readAuthCount;
    },
    restore() {
      restoreRename();
      s.ctx.authorize = originalAuthorize;
    },
  };
}

async function shiftedRetention() {
  const s = await setup('on');
  await writeFile(s.t.workFile, 'draft-1');
  const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
  const tr = trackCleanup(s, {
    delivery: d,
    onSecondRead: async (isolated) => {
      if (!isolated) return;
      await writeFile(path.join(isolated, '回调新增.txt'), 'keep');
      await mkdir(s.t.workspaceDir);
      await writeFile(path.join(s.t.workspaceDir, '后来者.txt'), 'keep');
    },
  });
  return { s, d, tr };
}

async function lostIsolation() {
  const s = await setup('on');
  await writeFile(s.t.workFile, 'draft-1');
  const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
  const first = path.join(s.base, 'first');
  const tr = trackCleanup(s, {
    delivery: d,
    onSecondRead: async (isolated) => {
      if (isolated) await rename(isolated, first);
    },
  });
  return { s, d, tr, first };
}

async function captureLogs(fn, { warnThrows = false } = {}) {
  const logs = [];
  const out = [];
  const originalWarn = console.warn;
  const originalWrite = process.stdout.write;
  console.warn = (...args) => {
    if (warnThrows) throw new Error('日志写入失败');
    logs.push(args.join(' '));
  };
  process.stdout.write = (chunk) => {
    out.push(String(chunk));
    return true;
  };
  try {
    return { result: await fn(), logs, out };
  } finally {
    console.warn = originalWarn;
    process.stdout.write = originalWrite;
  }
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
      if (!expectedRetained) {
        assert.equal(res.workspaceDir, t.workspaceDir);
        assert.deepEqual(await cleanupContainers(base), [], '正常清理后不得残留隔离容器');
      }
      assert.equal(tasks.list('s').length, 0);
    } finally {
      await rm(base, { recursive: true, force: true });
    }
  }
});

test('close 轻量读取设置不扫描运行时；仅有 status 的替身仍按 cleanupMode 处理', async () => {
  const s = await setup('on');
  try {
    const res = await s.tasks.close(s.ctx, s.t.taskId, { discard: true });
    assert.equal(res.retained, false, res.reason);
    assert.equal(s.runtime.state.settingsCalls, 1);
    assert.equal(s.runtime.state.statusCalls, 0, '不得为读取清理设置扫描运行时');
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }

  const fallback = await setup('off');
  try {
    delete fallback.runtime.readSettings;
    const res = await fallback.tasks.close(fallback.ctx, fallback.t.taskId, { discard: true });
    assert.equal(res.retained, true);
    assert.match(res.reason, /cleanupMode=off/);
    assert.equal(fallback.runtime.state.settingsCalls, 0);
    assert.equal(fallback.runtime.state.statusCalls, 1, '仅有 status 的替身必须回退读取设置');
  } finally {
    await rm(fallback.base, { recursive: true, force: true });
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
  let linked = true;
  try {
    await deliver(s.ctx, s.t, { task: s.t.taskId });
    const outside = path.join(s.base, 'outside-target');
    await mkdir(outside);
    const sentinel = path.join(outside, 'sentinel.txt');
    await writeFile(sentinel, 'keep');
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
      assert.equal(await readFile(sentinel, 'utf8'), 'keep', '目录联接外层哨兵不得被清理');
      assert.equal(await exists(sentinel), true);
    }
  } finally {
    if (linked) {
      await rmdir(path.join(s.t.workspaceDir, '.internal', 'preview-cache')).catch(() => undefined);
    }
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

test('台账数组含非法元素一律 ledger-invalid；关闭保留目录并注销任务', async () => {
  const cases = [
    ['deliveries 含 null', (l) => l.deliveries.push(null)],
    ['checkpoints 含 null', (l) => l.checkpoints.push(null)],
    ['交付路径不是字符串', (l) => (l.deliveries[0].path = 42)],
    ['交付路径不是绝对路径', (l) => (l.deliveries[0].path = 'relative.docx')],
    ['交付哈希非法', (l) => (l.deliveries[0].sha256 = 'abc')],
    ['交付哈希类型错误', (l) => (l.deliveries[0].sha256 = 123)],
    ['交付大小不是非负安全整数', (l) => (l.deliveries[0].size = -1)],
    ['检查点路径不是绝对路径', (l) => (l.checkpoints[0].path = 'checkpoints/cp.docx')],
    ['检查点版本不是正整数', (l) => (l.checkpoints[0].version = 0)],
    ['检查点版本类型错误', (l) => (l.checkpoints[0].version = '1')],
  ];
  for (const [name, mutate] of cases) {
    const s = await setup('on');
    try {
      await checkpoint(s.t, { task: s.t.taskId, action: 'create' });
      await deliver(s.ctx, s.t, { task: s.t.taskId });
      const ledgerPath = path.join(s.t.workspaceDir, '.officecli-task.json');
      const ledger = JSON.parse(await readFile(ledgerPath, 'utf8'));
      mutate(ledger);
      await writeFile(ledgerPath, JSON.stringify(ledger));
      await assert.rejects(
        readLedger(s.t.workspaceDir),
        (e) => e.code === 'ledger-invalid',
        `${name}: readLedger 必须报 ledger-invalid`,
      );
      const res = await s.tasks.close(s.ctx, s.t.taskId);
      assert.equal(res.retained, true, `${name}: ${res.reason}`);
      assert.ok(await exists(s.t.workspaceDir), `${name}: 工作目录必须保留`);
      assert.equal(s.tasks.list('s').length, 0, `${name}: 任务必须注销`);
    } finally {
      await rm(s.base, { recursive: true, force: true });
    }
  }
});

test('合法台账（含空数组）可读；脏台账不被 refreshLedger 接受', async () => {
  const s = await setup('auto');
  try {
    const ledgerPath = path.join(s.t.workspaceDir, '.officecli-task.json');
    const original = JSON.parse(await readFile(ledgerPath, 'utf8'));
    assert.deepEqual(original.checkpoints, []);
    assert.deepEqual(original.deliveries, []);
    const read = await readLedger(s.t.workspaceDir);
    assert.equal(read.taskId, s.t.taskId);
    assert.deepEqual(read.deliveries, []);

    // 合法旧台账字段：仅保留必需字段与空数组。
    const legacy = { ...original, checkpoints: [], deliveries: [] };
    await writeFile(ledgerPath, JSON.stringify(legacy));
    assert.equal((await readLedger(s.t.workspaceDir)).taskId, s.t.taskId);
    assert.equal((await refreshLedger(s.t)).taskId, s.t.taskId);

    const dirty = { ...legacy, deliveries: [null] };
    await writeFile(ledgerPath, JSON.stringify(dirty));
    await assert.rejects(refreshLedger(s.t), (e) => e.code === 'ledger-invalid');
    assert.deepEqual(s.t.ledger.deliveries, [], 'refreshLedger 失败不得覆盖内存台账');
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('交付件读取授权被拒：零探查、保留目录并注销任务（on）', async () => {
  const s = await setup('on');
  try {
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const denied = [];
    s.ctx.authorize = async (p, action) => {
      if (action === 'read' && sameAbs(p, d.path)) {
        denied.push(p);
        throw Object.assign(new Error('拒绝读取交付件'), { code: 'permission-denied' });
      }
    };
    const tracker = mockFsAccess();
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      tracker.restore();
    }
    assert.deepEqual(tracker.probes([d.path]), [], '拒读的候选交付件不得被任何文件系统调用探查');
    assert.equal(denied.length, 1, '必须先请求交付件读取授权');
    assert.equal(res.retained, true, res.reason);
    assert.ok(await exists(s.t.workspaceDir), '无有效证据时工作目录必须保留');
    assert.equal(await readFile(s.t.workFile, 'utf8'), 'draft-v2');
    assert.equal(s.tasks.list('s').length, 0, '任务必须注销');
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('首份交付件拒读后继续检查，合法第二份可独立作证', async () => {
  const s = await setup('on');
  try {
    const d1 = await deliver(s.ctx, s.t, { task: s.t.taskId, dir: 'out1' });
    const d2 = await deliver(s.ctx, s.t, { task: s.t.taskId });
    assert.notEqual(d1.path, d2.path);
    const denied = [];
    s.ctx.authorize = async (p, action) => {
      if (action === 'read' && sameAbs(p, d1.path)) {
        denied.push(p);
        throw Object.assign(new Error('拒绝第一份交付件'), { code: 'permission-denied' });
      }
    };
    const tracker = mockFsAccess();
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      tracker.restore();
    }
    assert.deepEqual(tracker.probes([d1.path]), [], '被拒的第一份候选零探查');
    assert.equal(denied.length, 1);
    assert.equal(res.retained, false, res.reason);
    assert.equal(await exists(s.t.workspaceDir), false);
    assert.ok(await exists(d2.path), '第二份合法交付保持不变');
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('授权回调内把候选父目录换成联接：不读取重定向目标，第二份合法交付通过', async () => {
  const s = await setup('on');
  const outDir = path.join(s.base, 'out1');
  let junction = null;
  try {
    const d1 = await deliver(s.ctx, s.t, { task: s.t.taskId, dir: 'out1' });
    const d2 = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const movedReal = path.join(s.base, 'out1-real');
    const redirectedTarget = path.join(movedReal, path.basename(d1.path));
    let swapped = false;
    s.ctx.authorize = async (p, action) => {
      if (action === 'read' && sameAbs(p, d1.path) && !swapped) {
        await rename(outDir, movedReal);
        junction = outDir;
        await symlink(movedReal, outDir, process.platform === 'win32' ? 'junction' : 'dir');
        const resolved = await realpath(d1.path);
        assert.ok(sameAbs(resolved, redirectedTarget), '父目录联接必须已生效');
        swapped = true;
      }
    };
    const tracker = mockFsAccess();
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      tracker.restore();
    }
    assert.equal(swapped, true, '授权回调必须被调用');
    assert.deepEqual(
      tracker.probes([redirectedTarget, d1.path], ['readFile', 'createReadStream']),
      [],
      '重定向目标不得发生内容读取',
    );
    assert.equal(res.retained, false, res.reason);
    assert.equal(await exists(s.t.workspaceDir), false);
    assert.ok(await exists(redirectedTarget), '重定向目标文件保持不变');
    assert.ok(await exists(d2.path));
  } finally {
    if (junction) await rmdir(junction).catch(() => undefined);
    await rm(s.base, { recursive: true, force: true });
  }
});

test('验交付后改稿：第三道闸门首次枚举时改稿则原地保留新稿', async () => {
  for (const mode of ['auto', 'on']) {
    const s = await setup(mode);
    try {
      await writeFile(s.t.workFile, 'draft-1');
      const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
      let flipped = false;
      const restoreReaddir = patchFs('readdir', async (orig, p, ...rest) => {
        if (!flipped && sameAbs(p, s.t.workspaceDir)) {
          flipped = true;
          await writeFile(s.t.workFile, 'draft-2');
        }
        return orig(p, ...rest);
      });
      let res;
      try {
        res = await s.tasks.close(s.ctx, s.t.taskId);
      } finally {
        restoreReaddir();
      }
      assert.equal(flipped, true, '第三道闸门必须枚举工作目录');
      assert.equal(res.retained, true, `${mode}: ${res.reason}`);
      assert.equal(res.workspaceDir, s.t.workspaceDir);
      assert.equal(await readFile(s.t.workFile, 'utf8'), 'draft-2');
      assert.equal(await readFile(d.path, 'utf8'), 'draft-1', '交付仍是旧稿');
      assert.ok(await exists(s.t.workspaceDir));
      assert.equal(s.tasks.list('s').length, 0);
    } finally {
      await rm(s.base, { recursive: true, force: true });
    }
  }
});

test('清理只删隔离对象：隔离后原路径重建的后来者保持不变', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    await deliver(s.ctx, s.t, { task: s.t.taskId });
    const tr = trackCleanup(s, {
      onMoved: async (_to, from) => {
        await mkdir(from);
        await writeFile(path.join(from, '后来者.txt'), 'later');
      },
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      tr.restore();
    }
    assert.ok(tr.isolatedPath, '必须先原子移入隔离目录，不能直接删除原路径');
    assert.equal(res.retained, false, res.reason);
    assert.equal(
      await readFile(path.join(s.t.workspaceDir, '后来者.txt'), 'utf8'),
      'later',
      '原路径后来者不得被删除',
    );
    assert.equal(await exists(tr.isolatedPath), false, '隔离对象应被清理');
    assert.deepEqual(await cleanupContainers(s.base), [], '清理后不得残留隔离容器');
    assert.equal(s.tasks.list('s').length, 0);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('隔离改名失败：原地保留草稿并回报原路径', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    await deliver(s.ctx, s.t, { task: s.t.taskId });
    let attempted = false;
    const tr = trackCleanup(s, {
      onRename: async (orig, from) => {
        if (sameAbs(from, s.t.workspaceDir)) {
          attempted = true;
          throw Object.assign(new Error('隔离改名失败'), { code: 'EPERM' });
        }
      },
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      tr.restore();
    }
    assert.equal(attempted, true, '必须尝试隔离改名');
    assert.equal(res.retained, true, res.reason);
    assert.equal(res.workspaceDir, s.t.workspaceDir);
    assert.equal(await readFile(s.t.workFile, 'utf8'), 'draft-1');
    assert.ok(await exists(s.t.workspaceDir));
    const leftovers = (await readdir(s.base)).filter(
      (n) => n.startsWith('dsh-') && n !== path.basename(s.t.workspaceDir),
    );
    assert.deepEqual(leftovers, [], '隔离失败不得留下隔离容器');
    assert.equal(s.tasks.list('s').length, 0);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('隔离后重新授权回调新增未知文件：不误删，可安全还原则还原原路径', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const tr = trackCleanup(s, {
      delivery: d,
      onSecondRead: async (isolated) => {
        if (isolated) await writeFile(path.join(isolated, '回调新增.txt'), 'unknown');
      },
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      tr.restore();
    }
    assert.ok(tr.isolatedPath, '必须先隔离待删目录');
    assert.equal(tr.readAuthCount, 2, '隔离后必须重新请求交付件读取授权');
    assert.equal(res.retained, true, res.reason);
    assert.ok(res.workspaceDir);
    assert.equal(await readFile(path.join(res.workspaceDir, '回调新增.txt'), 'utf8'), 'unknown');
    assert.equal(
      await readFile(path.join(res.workspaceDir, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-1',
    );
    if (process.platform === 'win32') {
      assert.equal(res.workspaceDir, s.t.workspaceDir, '可安全还原则还原原路径');
      assert.equal(await exists(tr.isolatedPath), false, '还原后隔离对象消失');
      assert.deepEqual(await cleanupContainers(s.base), [], '还原后不得留下隔离容器');
    } else {
      assert.equal(res.workspaceDir, tr.isolatedPath, '无法安全还原时报告隔离实际路径');
    }
    assert.equal(s.tasks.list('s').length, 0);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('隔离后原路径被占：不覆盖后来者，报告实际保留路径且可读出新稿', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const tr = trackCleanup(s, {
      delivery: d,
      onSecondRead: async (isolated) => {
        if (isolated) {
          await writeFile(path.join(isolated, 'draft', path.basename(s.t.workFile)), 'draft-2');
          await mkdir(s.t.workspaceDir);
          await writeFile(path.join(s.t.workspaceDir, '后来者.txt'), 'later');
        }
      },
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      tr.restore();
    }
    assert.ok(tr.isolatedPath, '必须先隔离待删目录');
    assert.equal(tr.readAuthCount, 2);
    assert.equal(res.retained, true, res.reason);
    assert.equal(res.workspaceDir, tr.isolatedPath, '无法无覆盖还原时报告实际保留路径');
    assert.equal(
      await readFile(path.join(res.workspaceDir, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-2',
      '报告位置必须可读出新稿',
    );
    assert.equal(
      await readFile(path.join(s.t.workspaceDir, '后来者.txt'), 'utf8'),
      'later',
      '原路径后来者保持不变',
    );
    assert.equal(s.tasks.list('s').length, 0);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test(
  '已打开写句柄的实测边界：Windows 改名 EPERM 时原地保留，改名不冻结内容',
  { skip: process.platform !== 'win32' },
  async () => {
    const s = await setup('on');
    const fh = await open(path.join(s.t.workspaceDir, 'draft', '文档.docx'), 'r+');
    try {
      await writeFile(s.t.workFile, 'draft-1');
      await deliver(s.ctx, s.t, { task: s.t.taskId });
      const res = await s.tasks.close(s.ctx, s.t.taskId);
      assert.equal(res.retained, true, res.reason);
      assert.equal(res.workspaceDir, s.t.workspaceDir);
      await fh.writeFile('draft-via-handle');
      assert.equal(await readFile(s.t.workFile, 'utf8'), 'draft-via-handle');
      const leftovers = (await readdir(s.base)).filter(
        (n) => n.startsWith('dsh-') && n !== path.basename(s.t.workspaceDir),
      );
      assert.deepEqual(leftovers, []);
    } finally {
      await fh.close().catch(() => undefined);
      await rm(s.base, { recursive: true, force: true });
    }
  },
);

test('隔离后交付复核期间对象被移走且未放回：报告无法定位原件，不按路径还原或声称位置', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const movedAway = path.join(s.base, 'moved-away');
    const tr = trackCleanup(s, {
      delivery: d,
      onSecondRead: async (isolated) => {
        if (isolated) await rename(isolated, movedAway);
      },
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      tr.restore();
    }
    assert.ok(tr.isolatedPath, '必须先隔离待删目录');
    assert.equal(tr.readAuthCount, 2);
    assert.equal(res.retained, true, res.reason);
    assert.equal(res.workspaceDir, null, '无法定位原件时不得报告路径');
    assert.match(res.reason, /人工/);
    assert.ok(res.reason.includes(tr.isolatedPath), 'reason 必须给出最后已知路径');
    assert.equal(
      await readFile(path.join(movedAway, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-1',
    );
    assert.equal(await exists(s.t.workspaceDir), false, '不得按原路径还原');
    assert.equal(await readFile(d.path, 'utf8'), 'draft-1');
    assert.equal(s.tasks.list('s').length, 0);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('隔离后交付复核期间同路径被替换为同内容副本：不删后来者，无法定位原件', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const movedAway = path.join(s.base, 'moved-away');
    const tr = trackCleanup(s, {
      delivery: d,
      onSecondRead: async (isolated) => {
        if (!isolated) return;
        await rename(isolated, movedAway);
        await cp(movedAway, isolated, { recursive: true });
      },
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      tr.restore();
    }
    assert.ok(tr.isolatedPath, '必须先隔离待删目录');
    assert.equal(tr.readAuthCount, 2);
    assert.equal(res.retained, true, res.reason);
    assert.equal(res.workspaceDir, null, '无法定位原件时不得报告路径');
    assert.match(res.reason, /人工/);
    assert.ok(res.reason.includes(tr.isolatedPath), 'reason 必须给出最后已知路径');
    assert.equal(
      await readFile(path.join(tr.isolatedPath, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-1',
      '后来者副本不得删除',
    );
    assert.equal(
      await readFile(path.join(movedAway, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-1',
      '被移走的原件不得删除',
    );
    assert.equal(await exists(s.t.workspaceDir), false, '不得按原路径还原');
    assert.equal(await readFile(d.path, 'utf8'), 'draft-1');
    assert.equal(s.tasks.list('s').length, 0);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('交付读/隔离容器写授权回调换目录后通过或拒绝：均先核原件，不误报副本', async () => {
  const stages = [
    { stage: '交付读', allow: true },
    { stage: '交付读', allow: false },
    { stage: '隔离容器写', allow: true },
    { stage: '隔离容器写', allow: false },
  ];
  for (const { stage, allow } of stages) {
    const s = await setup('on');
    try {
      await writeFile(s.t.workFile, 'draft-1');
      const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
      const first = path.join(s.base, 'first');
      let swapped = false;
      const swap = async () => {
        if (swapped) return;
        swapped = true;
        await rename(s.t.workspaceDir, first);
        await cp(first, s.t.workspaceDir, { recursive: true });
      };
      const tr = trackCleanup(s, {
        delivery: d,
        onReadAuth:
          stage === '交付读'
            ? async () => {
                await swap();
                if (!allow) throw new Error('denied');
              }
            : undefined,
        onWriteAuth:
          stage === '隔离容器写'
            ? async (p, action) => {
                if (action !== 'write' || sameAbs(p, s.t.workspaceDir)) return;
                await swap();
                if (!allow) throw new Error('denied');
              }
            : undefined,
      });
      let res;
      try {
        res = await s.tasks.close(s.ctx, s.t.taskId);
      } finally {
        tr.restore();
      }
      assert.equal(swapped, true, `${stage}/${allow}: 授权回调必须触发`);
      assert.equal(res.retained, true, res.reason);
      assert.equal(res.workspaceDir, null, '无法定位原件时不得报告路径');
      assert.match(res.reason, /人工/);
      assert.ok(res.reason.includes(s.t.workspaceDir), 'reason 必须给出最后已知路径');
      const draft = path.join('draft', path.basename(s.t.workFile));
      assert.equal(await readFile(path.join(s.t.workspaceDir, draft), 'utf8'), 'draft-1');
      assert.equal(await readFile(path.join(first, draft), 'utf8'), 'draft-1');
      assert.deepEqual(await cleanupContainers(s.base), [], '身份复核失败不得留下自建隔离容器');
      assert.equal(await readFile(d.path, 'utf8'), 'draft-1');
      assert.equal(s.tasks.list('s').length, 0);
    } finally {
      await rm(s.base, { recursive: true, force: true });
    }
  }
});

test('隔离容器写授权以无真值或不可转字符串值拒绝：均按拒绝保留且零探查', async () => {
  const cases = [
    ['undefined', undefined],
    ['null', null],
    ['false', false],
    ['0', 0],
    ['空字符串', ''],
    ['NaN', NaN],
    ['无原型对象', Object.create(null)],
    ['Error', new Error('denied')],
  ];
  for (const [label, deniedValue] of cases) {
    const s = await setup('on');
    try {
      await writeFile(s.t.workFile, 'draft-1');
      const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
      let candidate = null;
      let denied = false;
      const mockFs = mockFsAccess();
      const tr = trackCleanup(s, {
        delivery: d,
        onWriteAuth: async (p, action) => {
          if (action !== 'write' || sameAbs(p, s.t.workspaceDir)) return;
          candidate = p;
          denied = true;
          throw deniedValue;
        },
      });
      let res;
      try {
        res = await s.tasks.close(s.ctx, s.t.taskId);
      } finally {
        tr.restore();
        mockFs.restore();
      }
      assert.equal(denied, true, `${label}: 必须触发隔离容器写授权`);
      assert.ok(candidate, `${label}: 必须记录被拒候选路径`);
      assert.deepEqual(mockFs.probes([candidate]), [], `${label}: 被拒路径不得被探查`);
      assert.equal(await exists(candidate), false, `${label}: 不得创建隔离容器`);
      assert.equal(await exists(s.t.workspaceDir), true, `${label}: 不得移动原目录`);
      assert.equal(res.retained, true, `${label}: ${res.reason}`);
      assert.equal(res.workspaceDir, s.t.workspaceDir, label);
      assert.match(res.reason, /隔离路径写授权拒绝/);
      assert.equal(await readFile(s.t.workFile, 'utf8'), 'draft-1', `${label}: 草稿字节不变`);
      assert.deepEqual(await cleanupContainers(s.base), [], label);
      assert.equal(await readFile(d.path, 'utf8'), 'draft-1');
      assert.equal(s.tasks.list('s').length, 0, `${label}: 正常注销`);
    } finally {
      await rm(s.base, { recursive: true, force: true });
    }
  }
});

test('隔离后交付复核期间篡改台账：保留目录与草稿并报告实际位置', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const tr = trackCleanup(s, {
      delivery: d,
      onSecondRead: async (isolated) => {
        if (!isolated) return;
        await writeFile(path.join(isolated, '.officecli-task.json'), '{}');
      },
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      tr.restore();
    }
    assert.ok(tr.isolatedPath, '必须先隔离待删目录');
    assert.equal(tr.readAuthCount, 2);
    assert.equal(res.retained, true, res.reason);
    assert.ok(res.workspaceDir);
    assert.equal(await readFile(path.join(res.workspaceDir, '.officecli-task.json'), 'utf8'), '{}');
    assert.equal(
      await readFile(path.join(res.workspaceDir, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-1',
    );
    if (process.platform === 'win32') {
      assert.equal(res.workspaceDir, s.t.workspaceDir, '可安全还原则还原原路径');
      assert.deepEqual(await cleanupContainers(s.base), [], '还原后不得残留隔离容器');
    } else {
      assert.equal(res.workspaceDir, tr.isolatedPath, '无法安全还原时报告隔离实际路径');
    }
    assert.equal(await readFile(d.path, 'utf8'), 'draft-1');
    assert.equal(s.tasks.list('s').length, 0);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('隔离后交付复核期间台账仍合法但移除交付凭据：不得删除', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const tr = trackCleanup(s, {
      delivery: d,
      onSecondRead: async (isolated) => {
        if (!isolated) return;
        const ledgerPath = path.join(isolated, '.officecli-task.json');
        const ledger = JSON.parse(await readFile(ledgerPath, 'utf8'));
        ledger.deliveries = [];
        await writeFile(ledgerPath, JSON.stringify(ledger));
      },
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      tr.restore();
    }
    assert.ok(tr.isolatedPath, '必须先隔离待删目录');
    assert.equal(tr.readAuthCount, 2);
    assert.equal(res.retained, true, res.reason);
    assert.ok(res.workspaceDir);
    const retainedLedger = JSON.parse(
      await readFile(path.join(res.workspaceDir, '.officecli-task.json'), 'utf8'),
    );
    assert.deepEqual(retainedLedger.deliveries, []);
    assert.equal(
      await readFile(path.join(res.workspaceDir, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-1',
    );
    if (process.platform === 'win32') {
      assert.equal(res.workspaceDir, s.t.workspaceDir, '可安全还原则还原原路径');
      assert.deepEqual(await cleanupContainers(s.base), [], '还原后不得残留隔离容器');
    } else {
      assert.equal(res.workspaceDir, tr.isolatedPath, '无法安全还原时报告隔离实际路径');
    }
    assert.equal(await readFile(d.path, 'utf8'), 'draft-1');
    assert.equal(s.tasks.list('s').length, 0);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('隔离容器枚举期间改稿：最终草稿校验失败则保留新稿', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const tr = trackCleanup(s, { delivery: d });
    let changed = false;
    const restoreReaddir = patchFs('readdir', async (orig, p, ...rest) => {
      const isolated = tr.isolatedPath;
      if (isolated && !changed && sameAbs(p, path.dirname(isolated))) {
        changed = true;
        await writeFile(path.join(isolated, 'draft', path.basename(s.t.workFile)), 'draft-2');
      }
      return orig(p, ...rest);
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      restoreReaddir();
      tr.restore();
    }
    assert.equal(changed, true, '必须枚举隔离容器后再复核草稿');
    assert.equal(res.retained, true, res.reason);
    assert.ok(res.workspaceDir);
    assert.equal(
      await readFile(path.join(res.workspaceDir, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-2',
      '枚举期间写入的新稿不得删除',
    );
    if (process.platform === 'win32') {
      assert.equal(res.workspaceDir, s.t.workspaceDir, '可安全还原则还原原路径');
      assert.deepEqual(await cleanupContainers(s.base), [], '还原后不得残留隔离容器');
    } else {
      assert.equal(res.workspaceDir, tr.isolatedPath, '无法安全还原时报告隔离实际路径');
    }
    assert.equal(await readFile(d.path, 'utf8'), 'draft-1');
    assert.equal(s.tasks.list('s').length, 0);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('隔离容器出现非本任务内容：不递归删容器，保留任务目录', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const tr = trackCleanup(s, { delivery: d });
    let added = false;
    const restoreReaddir = patchFs('readdir', async (orig, p, ...rest) => {
      const isolated = tr.isolatedPath;
      if (isolated && !added && sameAbs(p, path.dirname(isolated))) {
        added = true;
        await writeFile(path.join(path.dirname(isolated), '外来.txt'), 'keep');
      }
      return orig(p, ...rest);
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      restoreReaddir();
      tr.restore();
    }
    assert.equal(added, true);
    assert.equal(res.retained, true, res.reason);
    assert.ok(res.workspaceDir);
    assert.equal(
      await readFile(path.join(res.workspaceDir, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-1',
    );
    if (process.platform === 'win32') {
      assert.equal(res.workspaceDir, s.t.workspaceDir);
      const containers = await cleanupContainers(s.base);
      assert.equal(containers.length, 1, '含外来内容的隔离容器不得被删除');
      assert.equal(await readFile(path.join(s.base, containers[0], '外来.txt'), 'utf8'), 'keep');
    } else {
      assert.equal(res.workspaceDir, tr.isolatedPath);
      assert.equal(
        await readFile(path.join(tr.isolatedPath, 'draft', path.basename(s.t.workFile)), 'utf8'),
        'draft-1',
      );
    }
    assert.equal(await readFile(d.path, 'utf8'), 'draft-1');
    assert.equal(s.tasks.list('s').length, 0);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('首次工作区写授权期间替换工作目录：不清理原件或同内容副本', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const first = path.join(s.base, 'first');
    let swapped = false;
    const tr = trackCleanup(s, {
      delivery: d,
      onWriteAuth: async (p, action) => {
        if (action !== 'write' || swapped || !sameAbs(p, s.t.workspaceDir)) return;
        swapped = true;
        await rename(s.t.workspaceDir, first);
        await cp(first, s.t.workspaceDir, { recursive: true });
      },
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      tr.restore();
    }
    assert.equal(swapped, true);
    assert.equal(res.retained, true, res.reason);
    assert.equal(res.workspaceDir, null, res.reason);
    assert.match(res.reason, /人工/);
    assert.ok(res.reason.includes(s.t.workspaceDir), res.reason);
    const draft = path.join('draft', path.basename(s.t.workFile));
    assert.equal(await readFile(path.join(first, draft), 'utf8'), 'draft-1');
    assert.equal(await readFile(path.join(s.t.workspaceDir, draft), 'utf8'), 'draft-1');
    assert.deepEqual(await cleanupContainers(s.base), []);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('隔离后最终一轮目录身份检查时改稿：最终哈希发现并保留新稿', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const tr = trackCleanup(s, { delivery: d });
    let identityChecks = 0;
    let changed = false;
    const restoreLstat = patchFs('lstat', async (orig, p, ...rest) => {
      if (tr.isolatedPath && sameAbs(p, tr.isolatedPath) && rest[0]?.bigint === true) {
        identityChecks += 1;
        if (identityChecks === 2 && !changed) {
          changed = true;
          await writeFile(
            path.join(tr.isolatedPath, 'draft', path.basename(s.t.workFile)),
            'draft-2',
          );
        }
      }
      return orig(p, ...rest);
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      restoreLstat();
      tr.restore();
    }
    assert.equal(changed, true, '最终一轮目录身份检查必须实际触发');
    assert.equal(res.retained, true, res.reason);
    assert.ok(res.workspaceDir);
    assert.equal(
      await readFile(path.join(res.workspaceDir, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-2',
    );
    if (process.platform === 'win32') {
      assert.equal(res.workspaceDir, s.t.workspaceDir);
      assert.deepEqual(await cleanupContainers(s.base), []);
    } else {
      assert.equal(res.workspaceDir, tr.isolatedPath);
    }
    assert.equal(await readFile(d.path, 'utf8'), 'draft-1');
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('最终哈希期间草稿被改写或隔离目录被同路径副本替换：同步元数据复核保留新稿', async () => {
  for (const kind of ['edit', 'clone']) {
    const s = await setup('on');
    try {
      await writeFile(s.t.workFile, 'draft-1');
      const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
      const originalId = (await fs.promises.lstat(s.t.workspaceDir, { bigint: true })).ino;
      const first = path.join(s.base, 'first');
      const tr = trackCleanup(s, { delivery: d });
      let changed = false;
      const restoreStream = patchCreateReadStream((orig, p, ...rest) => {
        const stream = orig(p, ...rest);
        const isolatedDraft =
          tr.isolatedPath && path.join(tr.isolatedPath, 'draft', path.basename(s.t.workFile));
        if (isolatedDraft && sameAbs(p, isolatedDraft)) {
          stream.prependOnceListener('close', () => {
            if (changed) return;
            changed = true;
            if (kind === 'edit') {
              fs.writeFileSync(p, 'draft-2');
            } else {
              fs.renameSync(tr.isolatedPath, first);
              fs.cpSync(first, tr.isolatedPath, { recursive: true });
            }
          });
        }
        return stream;
      });
      let res;
      try {
        res = await s.tasks.close(s.ctx, s.t.taskId);
      } finally {
        restoreStream();
        tr.restore();
      }
      const draftIn = (dir) => path.join(dir, 'draft', path.basename(s.t.workFile));
      assert.equal(changed, true, `${kind}: 最终哈希读取必须实际触发`);
      assert.equal(res.retained, true, res.reason);
      if (kind === 'edit') {
        assert.ok(res.workspaceDir, res.reason);
        assert.match(res.reason, /元数据/, res.reason);
        assert.equal(await readFile(draftIn(res.workspaceDir), 'utf8'), 'draft-2');
        if (process.platform === 'win32') {
          assert.equal(res.workspaceDir, s.t.workspaceDir);
          assert.deepEqual(await cleanupContainers(s.base), []);
        } else {
          assert.equal(res.workspaceDir, tr.isolatedPath);
        }
      } else {
        assert.equal(res.workspaceDir, null, res.reason);
        assert.match(res.reason, /人工/);
        assert.ok(res.reason.includes(tr.isolatedPath), res.reason);
        assert.equal(await readFile(draftIn(first), 'utf8'), 'draft-1');
        assert.equal(await readFile(draftIn(tr.isolatedPath), 'utf8'), 'draft-1');
        assert.equal((await fs.promises.lstat(first, { bigint: true })).ino, originalId);
        assert.notEqual(
          (await fs.promises.lstat(tr.isolatedPath, { bigint: true })).ino,
          originalId,
        );
      }
      assert.equal(await readFile(d.path, 'utf8'), 'draft-1');
      assert.equal(s.tasks.list('s').length, 0);
    } finally {
      await rm(s.base, { recursive: true, force: true });
    }
  }
});

test('隔离成功后授权回调持句柄写入新稿：异常报告路径可读新字节', async () => {
  const s = await setup('on');
  let fh;
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const tr = trackCleanup(s, {
      delivery: d,
      onSecondRead: async (isolated) => {
        if (!isolated) return;
        fh = await open(path.join(isolated, 'draft', path.basename(s.t.workFile)), 'r+');
        await fh.writeFile('draft-2');
        await fh.sync();
      },
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      tr.restore();
      if (fh) await fh.close().catch(() => undefined);
    }
    assert.equal(tr.readAuthCount, 2);
    assert.equal(res.retained, true, res.reason);
    assert.ok(res.workspaceDir);
    assert.equal(
      await readFile(path.join(res.workspaceDir, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-2',
    );
    assert.equal(await readFile(d.path, 'utf8'), 'draft-1');
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('草稿存在硬链接别名：拒绝清理并保留草稿与别名', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const alias = path.join(s.base, 'alias.docx');
    await link(s.t.workFile, alias);
    const tr = trackCleanup(s, { delivery: d });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      tr.restore();
    }
    assert.equal(res.retained, true, res.reason);
    assert.match(res.reason, /硬链接/);
    assert.ok(res.workspaceDir);
    assert.equal(
      await readFile(path.join(res.workspaceDir, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-1',
    );
    assert.equal(await readFile(alias, 'utf8'), 'draft-1');
    assert.equal(await readFile(d.path, 'utf8'), 'draft-1');
    if (process.platform === 'win32') {
      assert.equal(res.workspaceDir, s.t.workspaceDir);
      assert.deepEqual(await cleanupContainers(s.base), []);
    } else {
      assert.equal(res.workspaceDir, tr.isolatedPath);
      assert.equal((await cleanupContainers(s.base)).length, 1);
    }
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('隔离容器删除失败：不把容器误报为草稿目录', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const tr = trackCleanup(s, { delivery: d });
    let failed = false;
    const restoreRmdir = patchFs('rmdir', async (orig, p, ...rest) => {
      if (tr.isolatedPath && sameAbs(p, path.dirname(tr.isolatedPath))) {
        failed = true;
        throw new Error('注入 rmdir 失败');
      }
      return orig(p, ...rest);
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      restoreRmdir();
      tr.restore();
    }
    assert.equal(failed, true);
    assert.equal(res.retained, false, res.reason);
    assert.equal(res.workspaceDir, null, res.reason);
    assert.match(res.reason, /残留|未删除|人工/);
    assert.ok(res.reason.includes(path.dirname(tr.isolatedPath)), res.reason);
    assert.equal(await exists(tr.isolatedPath), false);
    assert.equal(await exists(path.dirname(tr.isolatedPath)), true);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('隔离容器清理后身份不明：不报告为已保留草稿目录', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const tr = trackCleanup(s, { delivery: d });
    const displaced = path.join(s.base, 'displaced-container');
    let tampered = false;
    const restoreRm = patchFs('rm', async (orig, p, ...rest) => {
      await orig(p, ...rest);
      if (tr.isolatedPath && sameAbs(p, tr.isolatedPath) && !tampered) {
        tampered = true;
        const container = path.dirname(tr.isolatedPath);
        await rename(container, displaced);
        await mkdir(container);
        await writeFile(path.join(container, '外来.txt'), 'keep');
      }
    });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      restoreRm();
      tr.restore();
    }
    assert.equal(tampered, true);
    assert.equal(res.retained, false, res.reason);
    assert.equal(res.workspaceDir, null, res.reason);
    assert.match(res.reason, /不明|残留|人工/);
    assert.ok(res.reason.includes(path.dirname(tr.isolatedPath)), res.reason);
    assert.equal(
      await readFile(path.join(path.dirname(tr.isolatedPath), '外来.txt'), 'utf8'),
      'keep',
    );
    assert.equal(await exists(displaced), true);
    assert.equal(await exists(tr.isolatedPath), false);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('断线关闭时草稿移位：单独告警实际位置且不污染 stdout', async () => {
  const { s, tr } = await shiftedRetention();
  try {
    const { result, logs, out } = await captureLogs(() => s.tasks.closeSession(s.ctx));
    assert.equal(result.length, 1);
    const res = result[0];
    assert.equal(res.retained, true, res.reason);
    assert.equal(res.workspaceDir, tr.isolatedPath);
    assert.equal(logs.length, 1, `logs=${JSON.stringify(logs)}`);
    assert.ok(logs[0].includes(res.workspaceDir), logs[0]);
    assert.deepEqual(out, []);
    assert.equal(
      await readFile(path.join(res.workspaceDir, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-1',
    );
    assert.equal(await readFile(path.join(s.t.workspaceDir, '后来者.txt'), 'utf8'), 'keep');
  } finally {
    tr.restore();
    await rm(s.base, { recursive: true, force: true });
  }
});

test('断线关闭时隔离目录被移走：告警最后已知隔离路径而非初始路径', async () => {
  const { s, d, tr, first } = await lostIsolation();
  try {
    const { result, logs, out } = await captureLogs(() => s.tasks.closeSession(s.ctx));
    const moved = tr.isolatedPath;
    assert.equal(result.length, 1);
    const res = result[0];
    assert.equal(res.retained, true, res.reason);
    assert.equal(res.workspaceDir, null, res.reason);
    assert.ok(moved);
    assert.equal(logs.length, 1, `logs=${JSON.stringify(logs)}`);
    assert.ok(logs[0].includes(moved), logs[0]);
    assert.deepEqual(out, []);
    assert.equal(
      await readFile(path.join(first, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-1',
    );
    assert.equal(await readFile(d.path, 'utf8'), 'draft-1');
    assert.equal(s.tasks.list('s').length, 0);
  } finally {
    tr.restore();
    await rm(s.base, { recursive: true, force: true });
  }
});

test('普通保留草稿原位：closeSession 不产生告警', async () => {
  const s = await setup('on');
  try {
    const { result, logs, out } = await captureLogs(() => s.tasks.closeSession(s.ctx));
    assert.equal(result.length, 1);
    assert.equal(result[0].retained, true, result[0].reason);
    assert.equal(result[0].workspaceDir, s.t.workspaceDir);
    assert.deepEqual(logs, []);
    assert.deepEqual(out, []);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('告警输出失败不改变 closeSession 的返回结果', async () => {
  const { s, tr } = await shiftedRetention();
  try {
    const { result, logs } = await captureLogs(() => s.tasks.closeSession(s.ctx), {
      warnThrows: true,
    });
    assert.equal(result.length, 1);
    assert.equal(result[0].retained, true, result[0].reason);
    assert.equal(result[0].workspaceDir, tr.isolatedPath);
    assert.deepEqual(logs, []);
  } finally {
    tr.restore();
    await rm(s.base, { recursive: true, force: true });
  }
});

test('隔离后交付、清单与台账的二次变更均在最终同步复核中保留', async (t) => {
  for (const mode of ['on', 'auto']) {
    for (const what of [
      'deliveryClose',
      'changed',
      'gone',
      'replaced',
      'newfile-root',
      'newfile-nested',
      'ledger',
      'ledger-same-size',
    ]) {
      await t.test(`${mode}/${what}`, async () => {
        const s = await setup(mode);
        try {
          await writeFile(s.t.workFile, 'draft-1');
          const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
          const tr = trackCleanup(s, { delivery: d });
          let restoreFrozen = () => {};
          let frozenLedger = null;
          let ledgerPath = '';
          let ledgerExpected = '{}';
          if (what === 'deliveryClose' || what === 'ledger-same-size') {
            const frozenDelivery =
              what === 'deliveryClose' ? fs.lstatSync(d.path, { bigint: true }) : null;
            restoreFrozen = patchLstatSync((orig, p, ...args) => {
              if (what === 'deliveryClose' && sameAbs(p, d.path)) return frozenDelivery;
              if (what === 'ledger-same-size' && frozenLedger && sameAbs(p, ledgerPath))
                return frozenLedger;
              return orig(p, ...args);
            });
          }
          let changed = false;
          let deliveryReads = 0;
          const mutate = (isolated) => {
            if (what === 'deliveryClose') {
              fs.writeFileSync(d.path, 'draft-2');
            } else if (what === 'changed') {
              fs.writeFileSync(d.path, 'delivery-2');
            } else if (what === 'gone') {
              fs.unlinkSync(d.path);
            } else if (what === 'replaced') {
              fs.renameSync(d.path, `${d.path}.moved`);
              fs.writeFileSync(d.path, 'delivery-2');
            } else if (what === 'newfile-root') {
              fs.writeFileSync(path.join(isolated, 'extra.txt'), 'important');
            } else if (what === 'newfile-nested') {
              fs.writeFileSync(path.join(isolated, 'draft', 'extra.txt'), 'important');
            } else if (what === 'ledger') {
              fs.writeFileSync(path.join(isolated, '.officecli-task.json'), '{}');
            } else {
              ledgerPath = path.join(isolated, '.officecli-task.json');
              const original = fs.readFileSync(ledgerPath, 'utf8');
              frozenLedger = fs.lstatSync(ledgerPath, { bigint: true });
              ledgerExpected = ' '.repeat(original.length);
              fs.writeFileSync(ledgerPath, ledgerExpected);
            }
            changed = true;
          };
          const restoreStream = patchCreateReadStream((orig, p, ...rest) => {
            const stream = orig(p, ...rest);
            if (what === 'deliveryClose') {
              if (sameAbs(p, d.path)) {
                deliveryReads += 1;
                if (deliveryReads === 2) {
                  stream.once('close', () => {
                    if (!changed) mutate(null);
                  });
                }
              }
            } else {
              const isolated = tr.isolatedPath;
              const draft = isolated && path.join(isolated, 'draft', path.basename(s.t.workFile));
              if (draft && sameAbs(p, draft)) {
                stream.once('readable', () => {
                  if (!changed) mutate(isolated);
                });
              }
            }
            return stream;
          });
          let res;
          try {
            res = await s.tasks.close(s.ctx, s.t.taskId);
          } finally {
            restoreStream();
            restoreFrozen();
            tr.restore();
          }
          assert.equal(changed, true, `${what}: 注入变更必须实际触发`);
          assert.equal(res.retained, true, `${what}: ${res.reason}`);
          assert.ok(res.workspaceDir, `${what}: 必须报告可找回位置`);
          const draftPath = path.join(res.workspaceDir, 'draft', path.basename(s.t.workFile));
          assert.equal(await readFile(draftPath, 'utf8'), 'draft-1');
          if (what === 'newfile-root') {
            assert.equal(
              await readFile(path.join(res.workspaceDir, 'extra.txt'), 'utf8'),
              'important',
            );
          }
          if (what === 'newfile-nested') {
            assert.equal(
              await readFile(path.join(res.workspaceDir, 'draft', 'extra.txt'), 'utf8'),
              'important',
            );
          }
          if (what === 'ledger' || what === 'ledger-same-size') {
            assert.equal(
              await readFile(path.join(res.workspaceDir, '.officecli-task.json'), 'utf8'),
              ledgerExpected,
            );
          }
          if (what === 'deliveryClose') {
            assert.equal(await readFile(d.path, 'utf8'), 'draft-2');
          }
          if (what === 'changed' || what === 'replaced') {
            assert.equal(await readFile(d.path, 'utf8'), 'delivery-2');
          }
          if (what === 'gone') assert.equal(await exists(d.path), false);
        } finally {
          await rm(s.base, { recursive: true, force: true });
        }
      });
    }
  }
});

test('discard 不读取或修改外部交付', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-1');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    const tr = trackCleanup(s, { delivery: d });
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId, { discard: true });
    } finally {
      tr.restore();
    }
    assert.equal(res.retained, false, res.reason);
    assert.equal(tr.readAuthCount, 0, 'discard 不得读取外部交付');
    assert.equal(await readFile(d.path, 'utf8'), 'draft-1');
    assert.equal(await exists(s.t.workspaceDir), false);
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});

test('最终同步按完整内容核验交付、隔离草稿与台账的中段等长改写', async (t) => {
  for (const mode of ['on', 'auto']) {
    for (const what of ['delivery', 'draft', 'ledger']) {
      await t.test(`${mode}/${what}`, async () => {
        const s = await setup(mode);
        try {
          const draft = Buffer.alloc(65536, 97);
          await writeFile(s.t.workFile, draft);
          const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
          const tr = trackCleanup(s, { delivery: d });
          if (what === 'ledger') {
            const ledgerPath = path.join(s.t.workspaceDir, '.officecli-task.json');
            const current = await readFile(ledgerPath);
            await writeFile(
              ledgerPath,
              Buffer.concat([current, Buffer.alloc(65536 - current.length, 32)]),
            );
          }
          let changed = false;
          let changedPath = null;
          let frozen = null;
          let deliveryReads = 0;
          const restoreFrozen = patchLstatSync((orig, p, ...args) => {
            if (changedPath && sameAbs(p, changedPath)) return frozen;
            return orig(p, ...args);
          });
          const restoreStream = patchCreateReadStream((orig, p, ...rest) => {
            const stream = orig(p, ...rest);
            const isolated = tr.isolatedPath;
            const isolatedDraft =
              isolated && path.join(isolated, 'draft', path.basename(s.t.workFile));
            const mutate = (target) => {
              if (changed) return;
              frozen = fs.lstatSync(target, { bigint: true });
              changed = true;
              changedPath = target;
              const fd = fs.openSync(target, 'r+');
              try {
                fs.writeSync(fd, Buffer.from('b'), 0, 1, 32768);
              } finally {
                fs.closeSync(fd);
              }
            };
            if (what === 'delivery' && sameAbs(p, d.path)) {
              deliveryReads += 1;
              if (deliveryReads === 2) stream.once('close', () => mutate(d.path));
            } else if (what !== 'delivery' && isolatedDraft && sameAbs(p, isolatedDraft)) {
              stream.once('close', () => {
                mutate(
                  what === 'draft' ? isolatedDraft : path.join(isolated, '.officecli-task.json'),
                );
              });
            }
            return stream;
          });
          let res;
          try {
            res = await s.tasks.close(s.ctx, s.t.taskId);
          } finally {
            restoreStream();
            restoreFrozen();
            tr.restore();
          }
          assert.equal(changed, true, `${what}: 注入变更必须实际触发`);
          assert.equal(res.retained, true, `${what}: ${res.reason}`);
          assert.ok(res.workspaceDir, `${what}: 必须报告可找回位置`);
          const retainedDraft = path.join(res.workspaceDir, 'draft', path.basename(s.t.workFile));
          if (what === 'draft') {
            const expected = Buffer.from(draft);
            expected[32768] = 98;
            assert.deepEqual(await readFile(retainedDraft), expected);
            assert.match(res.reason, /内容/, res.reason);
          } else {
            assert.deepEqual(await readFile(retainedDraft), draft);
          }
          if (what === 'delivery') {
            assert.equal((await readFile(d.path))[32768], 98);
            assert.match(res.reason, /内容/, res.reason);
          }
          if (what === 'ledger') {
            const retainedLedger = await readFile(
              path.join(res.workspaceDir, '.officecli-task.json'),
            );
            assert.equal(retainedLedger[32768], 98);
            assert.match(res.reason, /内容/, res.reason);
          }
        } finally {
          await rm(s.base, { recursive: true, force: true });
        }
      });
    }
  }
});

test('16 MiB 清理核验边界：超限保留并说明位置，恰好 16 MiB 可通过', async (t) => {
  const limit = 16 * 1024 * 1024;
  for (const mode of ['on', 'auto']) {
    await t.test(`${mode}/draft-over`, async () => {
      const s = await setup(mode);
      try {
        await writeFile(s.t.workFile, Buffer.alloc(limit + 1, 97));
        const res = await s.tasks.close(s.ctx, s.t.taskId, { discard: true });
        assert.equal(res.retained, true, res.reason);
        assert.match(res.reason, /16\s*MiB/);
        assert.ok(res.reason.includes(s.t.workFile), res.reason);
        assert.ok(res.workspaceDir);
      } finally {
        await rm(s.base, { recursive: true, force: true });
      }
    });

    await t.test(`${mode}/draft-exact`, async () => {
      const s = await setup(mode);
      try {
        await writeFile(s.t.workFile, Buffer.alloc(limit, 97));
        await deliver(s.ctx, s.t, { task: s.t.taskId });
        const res = await s.tasks.close(s.ctx, s.t.taskId);
        assert.equal(res.retained, false, res.reason);
      } finally {
        await rm(s.base, { recursive: true, force: true });
      }
    });

    await t.test(`${mode}/ledger-over`, async () => {
      const s = await setup(mode);
      try {
        await writeFile(s.t.workFile, Buffer.alloc(65536, 97));
        const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
        const tr = trackCleanup(s, { delivery: d });
        try {
          const ledgerPath = path.join(s.t.workspaceDir, '.officecli-task.json');
          const current = await readFile(ledgerPath);
          await writeFile(
            ledgerPath,
            Buffer.concat([current, Buffer.alloc(limit + 1 - current.length, 32)]),
          );
          const res = await s.tasks.close(s.ctx, s.t.taskId);
          assert.equal(res.retained, true, res.reason);
          assert.match(res.reason, /16\s*MiB/);
          assert.ok(res.reason.includes(ledgerPath), res.reason);
        } finally {
          tr.restore();
        }
      } finally {
        await rm(s.base, { recursive: true, force: true });
      }
    });

    await t.test(`${mode}/ledger-exact`, async () => {
      const s = await setup(mode);
      try {
        await writeFile(s.t.workFile, Buffer.alloc(65536, 97));
        await deliver(s.ctx, s.t, { task: s.t.taskId });
        const ledgerPath = path.join(s.t.workspaceDir, '.officecli-task.json');
        const current = await readFile(ledgerPath);
        await writeFile(
          ledgerPath,
          Buffer.concat([current, Buffer.alloc(limit - current.length, 32)]),
        );
        const res = await s.tasks.close(s.ctx, s.t.taskId);
        assert.equal(res.retained, false, res.reason);
      } finally {
        await rm(s.base, { recursive: true, force: true });
      }
    });
  }
});

test('两次 deliver 同一稿不同名：首件超限继续寻找有效交付，隔离后仍绑定已选路径', async (t) => {
  const limit = 16 * 1024 * 1024;
  for (const mode of ['on', 'auto']) {
    await t.test(`${mode}/首件超限`, async () => {
      const s = await setup(mode);
      try {
        await writeFile(s.t.workFile, Buffer.alloc(65536, 97));
        const first = await deliver(s.ctx, s.t, { task: s.t.taskId, fileName: 'first.docx' });
        const second = await deliver(s.ctx, s.t, { task: s.t.taskId, fileName: 'second.docx' });
        await truncate(first.path, limit + 1);
        const res = await s.tasks.close(s.ctx, s.t.taskId);
        assert.equal(res.retained, false, res.reason);
        assert.equal((await readFile(first.path)).length, limit + 1);
        assert.equal((await readFile(second.path)).length, 65536);
        assert.equal(await exists(s.t.workspaceDir), false);
      } finally {
        await rm(s.base, { recursive: true, force: true });
      }
    });
  }

  await t.test('on/隔离后不改选', async () => {
    const s = await setup('on');
    try {
      await writeFile(s.t.workFile, 'draft-two-delivery');
      const first = await deliver(s.ctx, s.t, { task: s.t.taskId, fileName: 'first.docx' });
      const second = await deliver(s.ctx, s.t, { task: s.t.taskId, fileName: 'second.docx' });
      const tr = trackCleanup(s, {
        delivery: first,
        onSecondRead: async () => {
          await truncate(first.path, limit + 1);
        },
      });
      let res;
      try {
        res = await s.tasks.close(s.ctx, s.t.taskId);
      } finally {
        tr.restore();
      }
      assert.equal(tr.readAuthCount, 2);
      assert.equal(res.retained, true, res.reason);
      assert.match(res.reason, /16\s*MiB/);
      assert.ok(res.reason.includes(first.path), res.reason);
      assert.equal(await readFile(second.path, 'utf8'), 'draft-two-delivery');
      assert.ok(await exists(res.workspaceDir));
    } finally {
      await rm(s.base, { recursive: true, force: true });
    }
  });
});

test('最终交付或草稿关闭失败时保留目录并报告实际位置，不重试关闭', async (t) => {
  for (const what of ['draft', 'delivery']) {
    await t.test(what, async () => {
      const s = await setup('on');
      try {
        await writeFile(s.t.workFile, 'draft-close-failure');
        const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
        let isolatedDraft = null;
        const tr = trackCleanup(s, {
          delivery: d,
          onMoved: (to) => {
            isolatedDraft = path.join(to, 'draft', path.basename(s.t.workFile));
          },
        });
        const fdPaths = new Map();
        const closeAttempts = new Map();
        let injectedFd;
        const origOpen = fs.openSync;
        const origClose = fs.closeSync;
        const openSpy = mock.method(fs, 'openSync', function (p, ...rest) {
          const fd = origOpen(p, ...rest);
          fdPaths.set(fd, String(p));
          return fd;
        });
        const closeSpy = mock.method(fs, 'closeSync', function (fd) {
          const p = fdPaths.get(fd);
          const target =
            what === 'draft'
              ? isolatedDraft && p && sameAbs(p, isolatedDraft)
              : p && sameAbs(p, d.path);
          if (target) {
            closeAttempts.set(fd, (closeAttempts.get(fd) ?? 0) + 1);
            origClose(fd);
            injectedFd = fd;
            throw new Error('注入 closeSync 失败');
          }
          return origClose(fd);
        });
        syncBuiltinESMExports();
        let res;
        try {
          res = await s.tasks.close(s.ctx, s.t.taskId);
        } finally {
          closeSpy.mock.restore();
          openSpy.mock.restore();
          syncBuiltinESMExports();
          tr.restore();
        }
        assert.notEqual(injectedFd, undefined, '必须触发最终关闭失败');
        assert.equal(closeAttempts.get(injectedFd), 1, '不得重试关闭');
        assert.equal(res.retained, true, res.reason);
        assert.ok(res.workspaceDir);
        assert.match(res.reason, what === 'draft' ? /隔离草稿关闭失败/ : /交付文件关闭失败/);
        assert.ok(res.reason.includes(what === 'draft' ? isolatedDraft : d.path), res.reason);
        assert.equal(
          await readFile(path.join(res.workspaceDir, 'draft', path.basename(s.t.workFile)), 'utf8'),
          'draft-close-failure',
        );
        assert.equal(await readFile(d.path, 'utf8'), 'draft-close-failure');
      } finally {
        await rm(s.base, { recursive: true, force: true });
      }
    });
  }
});

test('最终同步真实路径使用 native：普通 realpathSync 返回原地址、native 返回重定向时保留且不读取', async () => {
  const s = await setup('on');
  try {
    await writeFile(s.t.workFile, 'draft-native-path');
    const d = await deliver(s.ctx, s.t, { task: s.t.taskId });
    let isolatedDraft = null;
    const tr = trackCleanup(s, {
      delivery: d,
      onMoved: (to) => {
        isolatedDraft = path.join(to, 'draft', path.basename(s.t.workFile));
      },
    });
    let redirected = false;
    let deliveryOpens = 0;
    let nativeCalls = 0;
    const redirectedTarget = `${d.path}.redirected`;
    const origRealpath = fs.realpathSync;
    const origNative = origRealpath.native;
    const realpathMock = function (p, ...rest) {
      if (redirected && sameAbs(p, d.path)) return d.path;
      return origRealpath(p, ...rest);
    };
    realpathMock.native = function (p, ...rest) {
      if (redirected && sameAbs(p, d.path)) {
        nativeCalls += 1;
        return redirectedTarget;
      }
      return origNative.call(origRealpath, p, ...rest);
    };
    fs.realpathSync = realpathMock;
    const fdPaths = new Map();
    const origOpen = fs.openSync;
    const origClose = fs.closeSync;
    const openSpy = mock.method(fs, 'openSync', function (p, ...rest) {
      if (redirected && sameAbs(p, d.path)) deliveryOpens += 1;
      const fd = origOpen(p, ...rest);
      fdPaths.set(fd, String(p));
      return fd;
    });
    const closeSpy = mock.method(fs, 'closeSync', function (fd) {
      const p = fdPaths.get(fd);
      const wasDraft = isolatedDraft && p && sameAbs(p, isolatedDraft);
      origClose(fd);
      if (wasDraft) redirected = true;
    });
    syncBuiltinESMExports();
    let res;
    try {
      res = await s.tasks.close(s.ctx, s.t.taskId);
    } finally {
      closeSpy.mock.restore();
      openSpy.mock.restore();
      fs.realpathSync = origRealpath;
      syncBuiltinESMExports();
      tr.restore();
    }
    assert.equal(redirected, true, '必须在最终草稿关闭后模拟重定向');
    assert.equal(deliveryOpens, 0, 'native 发现重定向后不得打开或读取交付');
    assert.equal(res.retained, true, res.reason);
    assert.ok(nativeCalls >= 1, '最终同步必须调用 native realpath');
    assert.match(res.reason, /真实路径已重定向/);
    assert.ok(res.reason.includes(d.path), res.reason);
    assert.ok(await exists(res.workspaceDir));
    assert.equal(await readFile(d.path, 'utf8'), 'draft-native-path');
    assert.equal(
      await readFile(path.join(res.workspaceDir, 'draft', path.basename(s.t.workFile)), 'utf8'),
      'draft-native-path',
    );
  } finally {
    await rm(s.base, { recursive: true, force: true });
  }
});
