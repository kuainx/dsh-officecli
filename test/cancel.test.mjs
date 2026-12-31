// 阶段二：取消传播、写操作提交边界与 open/closeSession 协调的确定性回归。
import test, { mock } from 'node:test';
import assert from 'node:assert/strict';
import { access, mkdir, mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import fs from 'node:fs';
import { syncBuiltinESMExports } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { serve } from '../lib/src/mcp/server.js';
import { checkpoint } from '../lib/src/core/checkpoint.js';
import { deliver } from '../lib/src/core/deliver.js';
import { edit } from '../lib/src/core/edit.js';
import { hasInMemoryWriteLock } from '../lib/src/core/mutation.js';
import { read } from '../lib/src/core/read.js';
import { readLedger } from '../lib/src/core/ledger.js';
import { commitLockPath, replace } from '../lib/src/core/replace.js';
import { createTasks } from '../lib/src/core/tasks.js';
import {
  createFakeCli,
  createFakeRuntime,
  createFakeTaskContext,
  writeFakeDoc,
} from './fixtures/task.mjs';

const fsPromises = fs.promises;

function deferred() {
  let resolve;
  let reject;
  const promise = new Promise((res, rej) => {
    resolve = res;
    reject = rej;
  });
  return { promise, resolve, reject };
}

function abortError() {
  const err = new Error('aborted');
  err.name = 'AbortError';
  err.code = 'aborted';
  return err;
}

function isAbort(err) {
  return err?.name === 'AbortError' || err?.code === 'aborted' || err?.code === 'ABORT_ERR';
}

function waitAbortable(signal, release) {
  return new Promise((resolve, reject) => {
    if (signal?.aborted) {
      reject(abortError());
      return;
    }
    signal?.addEventListener('abort', () => reject(abortError()), { once: true });
    release?.promise.then(resolve, reject);
  });
}

async function waitFor(predicate, timeoutMs = 3000) {
  const deadline = Date.now() + timeoutMs;
  while (!(await predicate())) {
    if (Date.now() > deadline) throw new Error('等待条件超时');
    await new Promise((resolve) => setTimeout(resolve, 10));
  }
}

async function tempBase(prefix) {
  return await mkdtemp(path.join(os.tmpdir(), prefix));
}

async function setupMcp(cli, options = {}) {
  const root = await tempBase('dsh-cancel-mcp-');
  const cwd = path.join(root, 'work');
  await mkdir(cwd, { recursive: true });
  const sessionId = options.sessionId ?? 'cancel-mcp';
  const ctx = createFakeTaskContext({
    sessionId,
    cwd,
    home: path.join(root, 'home'),
    runtime: createFakeRuntime(),
    cli,
  });
  const baseTasks = createTasks();
  const tasks = options.track
    ? {
        ...baseTasks,
        use(taskCtx, id, write, fn) {
          const pending = baseTasks.use(taskCtx, id, write, fn);
          options.track(taskCtx, id, write);
          return pending;
        },
      }
    : baseTasks;
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  const serving = serve(ctx, tasks, { transport: serverTransport });
  const client = new Client({ name: 'cancel-test-client', version: '1.0.0' });
  await client.connect(clientTransport);
  return { root, cwd, sessionId, ctx, tasks, client, serving };
}

async function teardownMcp(h, release) {
  release?.resolve?.();
  try {
    await h.client.close();
  } catch {
    // ignore
  }
  await h.serving.catch(() => undefined);
  await rm(h.root, { recursive: true, force: true });
}

async function openViaMcp(client, args) {
  const result = await client.callTool({ name: 'officecli_open', arguments: args });
  assert.equal(result.isError, undefined, JSON.stringify(result));
  return JSON.parse(result.content[0].text);
}

test('MCP open 取消时 request signal 传入概览并回滚任务与工作目录', async () => {
  const outlineEntered = deferred();
  const release = deferred();
  let outlineSignal;
  let disposed = 0;
  const cli = {
    async runCommand(file, verb, args = [], signal) {
      if (verb === 'view' && args[0] === 'outline') {
        outlineSignal = signal;
        outlineEntered.resolve();
        await waitAbortable(signal, release);
        return { exitCode: 0, data: { totalSlides: 1 }, warnings: [], items: [] };
      }
      return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
    },
    async runBatch() {
      return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
    },
    async flushBeforeExternalRead() {},
    async disposeTask() {
      disposed += 1;
    },
  };
  const h = await setupMcp(cli);
  try {
    const file = await writeFakeDoc(h.cwd, 'slides.pptx', 'pptx-bytes');
    const controller = new AbortController();
    const pending = h.client.callTool(
      { name: 'officecli_open', arguments: { path: file, mode: 'edit' } },
      undefined,
      { signal: controller.signal },
    );
    await outlineEntered.promise;
    assert.ok(outlineSignal, 'open 概览必须收到请求 signal');
    assert.equal(outlineSignal.aborted, false);
    controller.abort();
    await assert.rejects(pending, (err) => isAbort(err) || /abort|cancel|取消/i.test(err?.message));
    await waitFor(
      async () =>
        outlineSignal.aborted === true &&
        h.tasks.list(h.sessionId).length === 0 &&
        (await readdir(h.cwd)).every((name) => !name.startsWith('dsh-')),
    );
    assert.ok(disposed >= 1, '取消后应释放任务执行器');
  } finally {
    release.resolve();
    await teardownMcp(h, release);
  }
});

test('MCP 交付校验中收到取消，即使校验随后成功也不创建文件', async () => {
  const cli = createFakeCli();
  const entered = deferred();
  const release = deferred();
  cli.handler = async ({ verb, signal }) => {
    if (verb === 'validate') {
      entered.resolve(signal);
      await release.promise;
    }
    return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
  };
  const h = await setupMcp(cli);
  try {
    const file = await writeFakeDoc(h.cwd, 'slides.pptx', 'original');
    const { taskId } = await openViaMcp(h.client, { path: file, mode: 'edit' });
    const controller = new AbortController();
    const pending = h.client.callTool(
      { name: 'officecli_deliver', arguments: { task: taskId, fileName: 'output.pptx' } },
      undefined,
      { signal: controller.signal },
    );
    const requestSignal = await entered.promise;
    assert.ok(requestSignal);
    controller.abort();
    await assert.rejects(pending, (err) => isAbort(err) || /AbortError/.test(err.message));
    await waitFor(() => requestSignal.aborted);
    release.resolve();
    await h.tasks.use(h.ctx, taskId, false, async (task) => {
      assert.equal((await readLedger(task.workspaceDir)).deliveries.length, 0);
      await assert.rejects(access(path.join(h.cwd, 'output.pptx')), { code: 'ENOENT' });
    });
  } finally {
    await teardownMcp(h, release);
  }
});

test('closeSession 等待进行中的 open 概览，期间不删除只读临时副本', async () => {
  const outlineEntered = deferred();
  const release = deferred();
  const cli = {
    async runCommand(file, verb, args = [], signal) {
      if (verb === 'view' && args[0] === 'outline') {
        outlineEntered.resolve(path.dirname(file));
        await waitAbortable(signal, release);
        return { exitCode: 0, data: { totalSlides: 1 }, warnings: [], items: [] };
      }
      return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
    },
    async runBatch() {
      return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
    },
    async flushBeforeExternalRead() {},
    async disposeTask() {},
  };
  const h = await setupMcp(cli);
  try {
    const file = await writeFakeDoc(h.cwd, 'slides.pptx', 'pptx-bytes');
    const pending = openViaMcp(h.client, { path: file, mode: 'read' });
    const tempDir = await outlineEntered.promise;
    assert.deepEqual(h.tasks.list(h.sessionId), [], '概览完成前不能暴露半初始化任务');
    await access(tempDir);

    let closed = false;
    const closePromise = h.tasks.closeSession(h.ctx);
    closePromise.then(
      () => {
        closed = true;
      },
      () => {
        closed = true;
      },
    );
    await new Promise((resolve) => setImmediate(resolve));
    assert.equal(closed, false, '概览未结束前 closeSession 不得返回');
    assert.deepEqual(h.tasks.list(h.sessionId), []);
    await access(tempDir);

    release.resolve();
    const opened = await pending;
    const results = await closePromise;
    assert.equal(results.length, 1);
    assert.equal(results[0].taskId, opened.taskId);
    assert.equal(results[0].retained, false);
    await assert.rejects(access(tempDir));
    assert.equal(h.tasks.list(h.sessionId).length, 0);
  } finally {
    release.resolve();
    await teardownMcp(h, release);
  }
});

test('MCP 排队中的 edit 被取消后不执行任何批次且草稿不变', async () => {
  const outlineEntered = deferred();
  const release = deferred();
  const queuedEntered = deferred();
  let outlineCalls = 0;
  const cli = {
    batches: [],
    async runCommand(file, verb, args = [], signal) {
      if (verb === 'view' && args[0] === 'outline') {
        outlineCalls += 1;
        if (outlineCalls === 2) {
          outlineEntered.resolve();
          await waitAbortable(signal, release);
        }
        return { exitCode: 0, data: { totalSlides: 1 }, warnings: [], items: [] };
      }
      return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
    },
    async runBatch(file, items, signal) {
      this.batches.push({ file, items, signal });
      return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
    },
    async flushBeforeExternalRead() {},
    async disposeTask() {},
  };
  const h = await setupMcp(cli, {
    track(taskCtx, id, write) {
      if (write === true) queuedEntered.resolve();
    },
  });
  try {
    const file = await writeFakeDoc(h.cwd, 'slides.pptx', 'pptx-bytes');
    const opened = await openViaMcp(h.client, { path: file, mode: 'edit' });
    const task = h.tasks.getTask(h.sessionId, opened.taskId);
    const draftBefore = await readFile(task.workFile, 'utf8');
    assert.equal(draftBefore, 'pptx-bytes');

    const firstRead = h.client.callTool({
      name: 'officecli_read',
      arguments: { task: opened.taskId, scope: 'outline' },
    });
    await outlineEntered.promise;
    const controller = new AbortController();
    const queuedEdit = h.client.callTool(
      {
        name: 'officecli_edit',
        arguments: {
          task: opened.taskId,
          operations: [{ op: 'set', path: '/slide[1]', props: { name: 'updated' } }],
        },
      },
      undefined,
      { signal: controller.signal },
    );
    await queuedEntered.promise;
    controller.abort();
    await assert.rejects(
      queuedEdit,
      (err) => isAbort(err) || /abort|cancel|取消/i.test(err?.message),
    );
    release.resolve();
    const readResult = await firstRead;
    assert.equal(readResult.isError, undefined, JSON.stringify(readResult));
    // 在已取消的写之后入队，避免测试在该写真正出队前就误判为通过。
    await h.tasks.use(h.ctx, task.taskId, false, async () => {});
    assert.equal(cli.batches.length, 0, '取消的排队 edit 不得进入 mutate/CLI 批次');
    assert.equal(await readFile(task.workFile, 'utf8'), draftBefore);
    assert.equal(await readFile(file, 'utf8'), 'pptx-bytes');
  } finally {
    release.resolve();
    await teardownMcp(h, release);
  }
});

async function setupEditTask() {
  const base = await tempBase('dsh-cancel-edit-');
  const file = await writeFakeDoc(base, 'slides.pptx', 'ORIGINAL');
  const cli = createFakeCli();
  const tasks = createTasks();
  const ctx = createFakeTaskContext({
    sessionId: 'cancel-edit',
    cwd: base,
    home: path.join(base, 'home'),
    runtime: createFakeRuntime(),
    cli,
  });
  const task = await tasks.open(ctx, file, 'edit');
  return { base, file, cli, tasks, ctx, task };
}

test('原生分页读取取消后不再请求下一页', async () => {
  const s = await setupEditTask();
  const controller = new AbortController();
  try {
    s.cli.handler = async ({ verb, signal }) => {
      assert.equal(signal, controller.signal);
      if (verb === 'get') controller.abort();
      return { exitCode: 0, data: { totalSlides: 3 }, warnings: [], items: [] };
    };
    await assert.rejects(read(s.task, { scope: 'content' }, controller.signal), isAbort);
    assert.deepEqual(
      s.cli.commands.map((call) => call.verb),
      ['view', 'get'],
    );
  } finally {
    await s.tasks.closeSession(s.ctx);
    await rm(s.base, { recursive: true, force: true });
  }
});

test('显式丢弃在清理授权时取消，工作目录不被隔离或删除', async () => {
  const s = await setupEditTask();
  const controller = new AbortController();
  try {
    const ctx = { ...s.ctx, authorize: async () => controller.abort() };
    await assert.rejects(
      s.tasks.close(ctx, s.task.taskId, { discard: true, signal: controller.signal }),
      isAbort,
    );
    assert.equal(s.tasks.getTask(s.ctx.sessionId, s.task.taskId), s.task);
    assert.equal(await readFile(s.task.workFile, 'utf8'), 'ORIGINAL');
  } finally {
    await s.tasks.closeSession(s.ctx);
    await rm(s.base, { recursive: true, force: true });
  }
});

test('关闭授权被拒且请求取消：保留草稿且任务仍可用', async () => {
  const s = await setupEditTask();
  const controller = new AbortController();
  try {
    const ctx = {
      ...s.ctx,
      authorize: async () => {
        controller.abort();
        throw new Error('deny');
      },
    };
    await assert.rejects(s.tasks.close(ctx, s.task.taskId, { signal: controller.signal }), isAbort);
    await s.tasks.use(s.ctx, s.task.taskId, false, async (t) => {
      assert.equal(await readFile(t.workFile, 'utf8'), 'ORIGINAL');
    });
  } finally {
    await s.tasks.closeSession(s.ctx);
    await rm(s.base, { recursive: true, force: true });
  }
});

test('两个 MCP 关闭请求不共用取消信号或丢弃选项', async () => {
  const h = await setupMcp(createFakeCli());
  const release = deferred();
  const entered = deferred();
  try {
    const file = await writeFakeDoc(h.cwd, 'slides.pptx', 'ORIGINAL');
    const { taskId } = await openViaMcp(h.client, { path: file, mode: 'edit' });
    const operation = h.tasks.use(h.ctx, taskId, false, async (task) => {
      entered.resolve(task);
      await release.promise;
    });
    const task = await entered.promise;
    const controller = new AbortController();
    const first = h.client.callTool(
      { name: 'officecli_close', arguments: { task: taskId, discard: true } },
      undefined,
      { signal: controller.signal },
    );
    await waitFor(() => task.closing);
    const second = await h.client.callTool({
      name: 'officecli_close',
      arguments: { task: taskId },
    });
    assert.equal(second.isError, true);
    assert.match(second.content[0].text, /task-closing|正在关闭/);
    controller.abort();
    await assert.rejects(first, (err) => isAbort(err) || /AbortError/.test(err.message));
    release.resolve();
    await operation;
    await waitFor(() => !task.closing);
    assert.equal(h.tasks.getTask(h.sessionId, taskId), task);
    assert.equal(await readFile(task.workFile, 'utf8'), 'ORIGINAL');
  } finally {
    await teardownMcp(h, release);
  }
});

test('会话关闭等待的显式丢弃被取消，仍注销任务且不继承 discard', async () => {
  const s = await setupEditTask();
  const controller = new AbortController();
  const release = deferred();
  const entered = deferred();
  try {
    const operation = s.tasks.use(s.ctx, s.task.taskId, false, async () => {
      entered.resolve();
      await release.promise;
    });
    await entered.promise;
    const closing = s.tasks.close(s.ctx, s.task.taskId, {
      discard: true,
      signal: controller.signal,
    });
    const session = s.tasks.closeSession(s.ctx);
    controller.abort();
    release.resolve();
    await assert.rejects(closing, isAbort);
    await operation;
    const results = await session;
    assert.equal(results[0].retained, true);
    assert.deepEqual(s.tasks.list(s.ctx.sessionId), []);
    assert.equal(await readFile(s.task.workFile, 'utf8'), 'ORIGINAL');
  } finally {
    release.resolve();
    await s.tasks.closeSession(s.ctx);
    await rm(s.base, { recursive: true, force: true });
  }
});

test('写操作开始前已取消：edit 不进入校验/批次', async () => {
  const s = await setupEditTask();
  try {
    const controller = new AbortController();
    controller.abort();
    const beforeValidate = s.cli.commands.length;
    await assert.rejects(
      edit({ ...s.ctx, signal: controller.signal }, s.task, [
        { op: 'set', path: '/slide[1]', props: { name: 'x' } },
      ]),
      isAbort,
    );
    assert.equal(s.cli.batches.length, 0);
    assert.equal(s.cli.commands.length, beforeValidate);
    assert.equal(await readFile(s.task.workFile, 'utf8'), 'ORIGINAL');
  } finally {
    await s.tasks.closeSession(s.ctx);
    await rm(s.base, { recursive: true, force: true });
  }
});

test('写操作中途取消：CLI 写入后中止会回滚草稿并释放快照', async () => {
  const s = await setupEditTask();
  const entered = deferred();
  const controller = new AbortController();
  s.cli.handler = async ({ kind, file, verb, signal }) => {
    if (kind === 'command' && verb === 'validate') {
      return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
    }
    if (kind === 'batch') {
      await writeFile(file, 'PARTIAL');
      entered.resolve();
      await new Promise((resolve, reject) => {
        if (signal?.aborted) {
          reject(abortError());
          return;
        }
        signal?.addEventListener('abort', () => reject(abortError()), { once: true });
      });
    }
    return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
  };
  try {
    const pending = edit({ ...s.ctx, signal: controller.signal }, s.task, [
      { op: 'set', path: '/slide[1]', props: { name: 'x' } },
    ]);
    await entered.promise;
    assert.equal(await readFile(s.task.workFile, 'utf8'), 'PARTIAL');
    controller.abort();
    await assert.rejects(pending, isAbort);
    assert.equal(await readFile(s.task.workFile, 'utf8'), 'ORIGINAL');
    assert.equal(s.task.draftHash, s.task.source.sha256);
    assert.equal(hasInMemoryWriteLock(s.task), false);
    assert.equal(s.cli.batches.length, 1);
  } finally {
    await s.tasks.closeSession(s.ctx);
    await rm(s.base, { recursive: true, force: true });
  }
});

test('写后最终哈希期间取消：回滚不沿用已取消信号', async () => {
  const s = await setupEditTask();
  const controller = new AbortController();
  const original = fs.createReadStream;
  let wrote = false;
  const hook = mock.method(fs, 'createReadStream', (file, options) => {
    const stream = original(file, options);
    if (wrote && file === s.task.workFile) stream.once('close', () => controller.abort());
    return stream;
  });
  syncBuiltinESMExports();
  try {
    s.cli.handler = async ({ kind, file }) => {
      if (kind === 'batch') {
        await writeFile(file, 'NEW');
        wrote = true;
      }
      return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
    };
    await assert.rejects(
      edit({ ...s.ctx, signal: controller.signal }, s.task, [
        { op: 'set', path: '/slide[1]', props: { name: 'x' } },
      ]),
      isAbort,
    );
    assert.equal(s.cli.batches.length, 1);
    assert.equal(await readFile(s.task.workFile, 'utf8'), 'ORIGINAL');
    assert.equal(s.task.draftHash, s.task.source.sha256);
    assert.equal(hasInMemoryWriteLock(s.task), false);
  } finally {
    hook.mock.restore();
    syncBuiltinESMExports();
    await s.tasks.closeSession(s.ctx);
    await rm(s.base, { recursive: true, force: true });
  }
});

async function setupDeliverTask() {
  const base = await tempBase('dsh-cancel-deliver-');
  const file = await writeFakeDoc(base, '原件.docx', 'source-v1');
  const cli = createFakeCli();
  const tasks = createTasks();
  const ctx = createFakeTaskContext({
    sessionId: 'cancel-deliver',
    cwd: base,
    home: path.join(base, 'home'),
    runtime: createFakeRuntime(),
    cli,
  });
  const task = await tasks.open(ctx, file, 'edit');
  await writeFile(task.workFile, 'draft-v2');
  return { base, file, cli, tasks, ctx, task };
}

test('deliver 授权等待中取消：不创建交付文件、不记账', async () => {
  const s = await setupDeliverTask();
  try {
    const target = path.join(s.base, '交付.docx');
    const entered = deferred();
    const release = deferred();
    const controller = new AbortController();
    const ctx = {
      ...s.ctx,
      signal: controller.signal,
      authorize: async (file, action) => {
        if (action === 'write' && path.resolve(file) === target) {
          entered.resolve();
          await release.promise;
        }
      },
    };
    const pending = deliver(ctx, s.task, { task: s.task.taskId, fileName: '交付.docx' });
    await entered.promise;
    controller.abort();
    release.resolve();
    await assert.rejects(pending, isAbort);
    await assert.rejects(access(target));
    const ledger = await readLedger(s.task.workspaceDir);
    assert.equal(ledger.deliveries.length, 0);
  } finally {
    await s.tasks.closeSession(s.ctx);
    await rm(s.base, { recursive: true, force: true });
  }
});

test('deliver 复制成功后取消仍完成校验与台账记账', async () => {
  const s = await setupDeliverTask();
  const target = path.join(s.base, '交付.docx');
  const controller = new AbortController();
  const originalCopyFile = fsPromises.copyFile;
  let copyMock;
  try {
    copyMock = mock.method(fsPromises, 'copyFile', async (src, dest, ...rest) => {
      const result = await originalCopyFile(src, dest, ...rest);
      if (path.resolve(String(dest)) === target) controller.abort();
      return result;
    });
    syncBuiltinESMExports();
    const delivery = await deliver({ ...s.ctx, signal: controller.signal }, s.task, {
      task: s.task.taskId,
      fileName: '交付.docx',
    });
    assert.equal(controller.signal.aborted, true);
    assert.equal(delivery.status, 'recorded');
    assert.equal(delivery.path, target);
    assert.equal(await readFile(target, 'utf8'), 'draft-v2');
    const ledger = await readLedger(s.task.workspaceDir);
    assert.equal(ledger.deliveries.length, 1);
    assert.equal(ledger.deliveries[0].path, target);
  } finally {
    copyMock?.mock.restore();
    syncBuiltinESMExports();
    await s.tasks.closeSession(s.ctx);
    await rm(s.base, { recursive: true, force: true });
  }
});

async function setupReplaceTask() {
  const base = await tempBase('dsh-cancel-replace-');
  const file = await writeFakeDoc(base, '原件.docx', 'original-v1');
  const cli = createFakeCli();
  const tasks = createTasks();
  const calls = { approved: 0, recycled: 0 };
  const ctx = createFakeTaskContext({
    sessionId: 'cancel-replace',
    cwd: base,
    home: path.join(base, 'home'),
    runtime: createFakeRuntime(),
    cli,
    platform: 'win32',
    allowReplace: true,
    approveReplace: async () => {
      calls.approved += 1;
      return true;
    },
    recycle: async (p) => {
      calls.recycled += 1;
      await rm(p);
    },
  });
  const task = await tasks.open(ctx, file, 'edit');
  await writeFile(task.workFile, 'candidate-v2');
  return { base, file, cli, tasks, ctx, task, calls };
}

test('replace 在回收前取消：不回收原件、不改草稿并清理事务与锁', async () => {
  const s = await setupReplaceTask();
  const controller = new AbortController();
  try {
    const ctx = {
      ...s.ctx,
      signal: controller.signal,
      onReplaceStage: async (stage) => {
        if (stage === 'prepared') controller.abort();
      },
    };
    await assert.rejects(replace(ctx, s.task, true), isAbort);
    assert.equal(s.calls.recycled, 0);
    assert.equal(await readFile(s.file, 'utf8'), 'original-v1');
    assert.equal(await readFile(s.task.workFile, 'utf8'), 'candidate-v2');
    const commits = await readdir(path.join(s.ctx.home, 'commits'));
    assert.deepEqual(
      commits.filter((name) => name.startsWith('tx-')),
      [],
    );
    await assert.rejects(access(commitLockPath(s.ctx.home, s.file)));
  } finally {
    await s.tasks.closeSession(s.ctx);
    await rm(s.base, { recursive: true, force: true });
  }
});

test('replace 开始回收后取消：仍完成发布、校验与台账记账', async () => {
  const s = await setupReplaceTask();
  const controller = new AbortController();
  try {
    const ctx = {
      ...s.ctx,
      signal: controller.signal,
      recycle: async (p) => {
        s.calls.recycled += 1;
        await rm(p);
        controller.abort();
      },
    };
    const delivery = await replace(ctx, s.task, true);
    assert.equal(controller.signal.aborted, true);
    assert.equal(delivery.status, 'recorded');
    assert.equal(s.calls.recycled, 1);
    assert.equal(await readFile(s.file, 'utf8'), 'candidate-v2');
    const ledger = await readLedger(s.task.workspaceDir);
    assert.equal(ledger.deliveries.length, 1);
    assert.equal(ledger.deliveries[0].path, s.file);
    assert.equal(s.task.source.sha256, ledger.deliveries[0].sha256);
    const commits = await readdir(path.join(s.ctx.home, 'commits'));
    assert.deepEqual(
      commits.filter((name) => name.startsWith('tx-')),
      [],
    );
    await assert.rejects(access(commitLockPath(s.ctx.home, s.file)));
  } finally {
    await s.tasks.closeSession(s.ctx);
    await rm(s.base, { recursive: true, force: true });
  }
});

test('checkpoint 开始前取消：不创建检查点也不改草稿', async () => {
  const s = await setupEditTask();
  try {
    const controller = new AbortController();
    controller.abort();
    await assert.rejects(
      checkpoint(s.task, { task: s.task.taskId, action: 'create' }, controller.signal),
      isAbort,
    );
    assert.equal(s.task.ledger.checkpoints.length, 0);
    const cpDir = path.join(s.task.workspaceDir, 'checkpoints');
    assert.deepEqual(await readdir(cpDir), []);
    assert.equal(await readFile(s.task.workFile, 'utf8'), 'ORIGINAL');
  } finally {
    await s.tasks.closeSession(s.ctx);
    await rm(s.base, { recursive: true, force: true });
  }
});
