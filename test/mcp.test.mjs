// T20：独立 MCP stdio 协议握手、工具列表/调用、图片 base64 与错误隔离测试。
import test from 'node:test';
import assert from 'node:assert/strict';
import { PassThrough } from 'node:stream';
import { mkdtemp, mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import os from 'node:os';
import path from 'node:path';
import { serve } from '../lib/src/mcp/server.js';
import { createTasks } from '../lib/src/core/tasks.js';
import { createFakeRuntime, createFakeTaskContext } from './fixtures/task.mjs';
import { makePngBuffer } from './fixtures/render.mjs';

function makeClient(input, output) {
  let buffer = '';
  const lines = [];
  const waiters = new Map();
  output.setEncoding('utf8');
  output.on('data', (chunk) => {
    buffer += chunk;
    while (true) {
      const idx = buffer.indexOf('\n');
      if (idx < 0) break;
      const line = buffer.slice(0, idx);
      buffer = buffer.slice(idx + 1);
      lines.push(line);
      let message;
      try {
        message = JSON.parse(line);
      } catch {
        message = { invalidLine: line };
      }
      if (message && message.id !== undefined && waiters.has(message.id)) {
        const resolve = waiters.get(message.id);
        waiters.delete(message.id);
        resolve(message);
      }
    }
  });
  let nextId = 1;
  return {
    lines,
    request(method, params) {
      const id = nextId;
      nextId += 1;
      const promise = new Promise((resolve) => waiters.set(id, resolve));
      input.write(
        `${JSON.stringify({ jsonrpc: '2.0', id, method, ...(params !== undefined ? { params } : {}) })}\n`,
      );
      return promise;
    },
    notify(method, params) {
      input.write(
        `${JSON.stringify({ jsonrpc: '2.0', method, ...(params !== undefined ? { params } : {}) })}\n`,
      );
    },
  };
}

function makeCli(shots) {
  return {
    async runCommand(file, verb, args = []) {
      if (verb === 'view' && args[0] === 'outline') {
        return { exitCode: 0, data: { totalSlides: 2 }, warnings: [], items: [] };
      }
      if (verb === 'view' && args[0] === 'screenshot') {
        const pageAt = args.indexOf('--page');
        const page = pageAt >= 0 ? Number(args[pageAt + 1]) : 1;
        const outAt = args.indexOf('-o');
        const out = outAt >= 0 ? args[outAt + 1] : undefined;
        const png = makePngBuffer(24 + page, 18, [page * 30, 20, 30]);
        shots.push({ page, png });
        if (out) await writeFile(out, png);
        return { exitCode: 0, data: null, warnings: [], items: [] };
      }
      return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
    },
    async runBatch() {
      return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
    },
    async flushBeforeExternalRead() {},
    async disposeTask() {},
  };
}

async function setup(overrides = {}) {
  const root = await mkdtemp(path.join(os.tmpdir(), 'dsh-mcp-'));
  const cwd = path.join(root, 'work');
  await mkdir(cwd, { recursive: true });
  const pptx = path.join(cwd, 'slides.pptx');
  await writeFile(pptx, 'pptx-bytes');
  const input = new PassThrough();
  const output = new PassThrough();
  const shots = [];
  const tasks = createTasks();
  const ctx = createFakeTaskContext({
    sessionId: overrides.sessionId ?? 'mcp-session-1',
    cwd,
    home: path.join(root, 'home'),
    runtime: createFakeRuntime(),
    cli: makeCli(shots),
    platform: 'win32',
    allowReplace: overrides.allowReplace,
  });
  if (overrides.beforeServe) {
    await overrides.beforeServe({ root, cwd, home: path.join(root, 'home'), tasks, ctx });
  }
  const serving = serve(ctx, tasks, {
    preview: {
      env: {},
      platform: 'win32',
      pythonPath: 'C:/definitely-missing/python.exe',
      toolPath: {
        soffice: 'C:/definitely-missing/soffice.exe',
        pdfinfo: 'C:/definitely-missing/pdfinfo.exe',
        pdftoppm: 'C:/definitely-missing/pdftoppm.exe',
      },
    },
    stdin: input,
    stdout: output,
  });
  const client = makeClient(input, output);
  return { root, cwd, pptx, input, output, shots, tasks, ctx, serving, client };
}

async function cleanup(h) {
  try {
    h.input.end();
  } catch {
    // ignore
  }
  await h.serving.catch(() => undefined);
  await rm(h.root, { recursive: true, force: true });
}

test('stdio 完成握手并返回两张 PNG', async () => {
  const h = await setup();
  try {
    const init = await h.client.request('initialize', {
      protocolVersion: '2025-03-26',
      capabilities: {},
      clientInfo: { name: 'test-client', version: '1.0.0' },
    });
    assert.equal(init.jsonrpc, '2.0');
    assert.ok(init.result);
    assert.equal(init.result.serverInfo.name, 'dsh-officecli');
    assert.ok(init.result.capabilities.tools);
    h.client.notify('notifications/initialized');

    const listed = await h.client.request('tools/list', {});
    const names = listed.result.tools.map((tool) => tool.name).sort();
    assert.deepEqual(names, [
      'officecli_checkpoint',
      'officecli_close',
      'officecli_deliver',
      'officecli_edit',
      'officecli_exec',
      'officecli_list',
      'officecli_open',
      'officecli_preview',
      'officecli_read',
      'officecli_replace',
      'officecli_styles',
    ]);
    for (const tool of listed.result.tools) {
      assert.equal(tool.inputSchema.type, 'object');
      assert.equal(tool.inputSchema.additionalProperties, false);
    }

    const opened = await h.client.request('tools/call', {
      name: 'officecli_open',
      arguments: { path: 'slides.pptx', mode: 'edit' },
    });
    assert.equal(opened.result.isError, undefined);
    const openedData = JSON.parse(opened.result.content[0].text);
    assert.equal(openedData.format, 'pptx');
    assert.equal(openedData.mode, 'edit');
    assert.equal(typeof openedData.taskId, 'string');

    const previewed = await h.client.request('tools/call', {
      name: 'officecli_preview',
      arguments: { task: openedData.taskId, pages: '1-2', backend: 'html' },
    });
    const content = previewed.result.content;
    assert.deepEqual(
      content.map((block) => block.type),
      ['text', 'image', 'image'],
    );
    const png1 = makePngBuffer(25, 18, [30, 20, 30]);
    const png2 = makePngBuffer(26, 18, [60, 20, 30]);
    assert.equal(content[1].mimeType, 'image/png');
    assert.equal(content[2].mimeType, 'image/png');
    assert.deepEqual(Buffer.from(content[1].data, 'base64'), png1);
    assert.deepEqual(Buffer.from(content[2].data, 'base64'), png2);
    const meta = JSON.parse(content[0].text);
    assert.equal(meta.backend, 'html');
    assert.equal(meta.fidelity, 'approximate-html');
    assert.equal(meta.images.length, 2);
    assert.deepEqual(
      meta.images.map((img) => img.page),
      [1, 2],
    );
    assert.equal(JSON.stringify(previewed).includes('preview-cache'), false);

    const replaceDenied = await h.client.request('tools/call', {
      name: 'officecli_replace',
      arguments: { task: openedData.taskId, confirm: true },
    });
    assert.equal(replaceDenied.result.isError, true);
    assert.match(replaceDenied.result.content[0].text, /未启用原件替换/);

    // 工具参数校验错误作为 isError 返回，不崩溃服务。
    const badArgs = await h.client.request('tools/call', {
      name: 'officecli_read',
      arguments: { task: openedData.taskId, scope: 'bogus' },
    });
    assert.equal(badArgs.result.isError, true);

    // 协议级错误后仍可继续服务。
    const badMethod = await h.client.request('unknown/method', {});
    assert.ok(badMethod.error);
    const afterError = await h.client.request('tools/list', {});
    assert.equal(afterError.result.tools.length, 11);

    // 每个输出行都必须是合法 JSON-RPC 协议帧。
    for (const line of h.client.lines) {
      const parsed = JSON.parse(line);
      assert.equal(parsed.jsonrpc, '2.0');
    }
  } finally {
    h.input.end();
    await h.serving;
    await cleanup(h);
  }
  assert.deepEqual(h.tasks.list(h.ctx.sessionId), []);
});

test('每连接独立会话，EOF 关闭时清理会话', async () => {
  const h = await setup({ sessionId: 'mcp-session-A' });
  try {
    await h.client.request('initialize', {
      protocolVersion: '2025-03-26',
      capabilities: {},
      clientInfo: { name: 'test-client', version: '1.0.0' },
    });
    h.client.notify('notifications/initialized');
    const opened = await h.client.request('tools/call', {
      name: 'officecli_open',
      arguments: { path: 'slides.pptx', mode: 'read' },
    });
    const taskId = JSON.parse(opened.result.content[0].text).taskId;

    // 另一个会话看不到该任务。
    const input2 = new PassThrough();
    const output2 = new PassThrough();
    const client2 = makeClient(input2, output2);
    const ctx2 = createFakeTaskContext({
      sessionId: 'mcp-session-B',
      cwd: h.cwd,
      home: h.ctx.home,
      runtime: createFakeRuntime(),
    });
    const serving2 = serve(ctx2, h.tasks, { stdin: input2, stdout: output2 });
    await client2.request('initialize', {
      protocolVersion: '2025-03-26',
      capabilities: {},
      clientInfo: { name: 'test-client', version: '1.0.0' },
    });
    client2.notify('notifications/initialized');
    const list2 = await client2.request('tools/call', { name: 'officecli_list', arguments: {} });
    assert.deepEqual(JSON.parse(list2.result.content[0].text).tasks, []);
    const readOther = await client2.request('tools/call', {
      name: 'officecli_read',
      arguments: { task: taskId },
    });
    assert.equal(readOther.result.isError, true);
    assert.match(readOther.result.content[0].text, /task-not-found/);
    input2.end();
    await serving2;
    assert.deepEqual(h.tasks.list('mcp-session-B'), []);
  } finally {
    await cleanup(h);
  }
});

test('启动恢复默认禁用，仅 allowReplace=true 且原件在工作根内才恢复', async () => {
  const checks = [];
  for (const [allowReplace, inside] of [
    [undefined, true],
    [true, false],
    [true, true],
  ]) {
    const h = await setup({
      allowReplace,
      beforeServe: async ({ cwd, home }) => {
        const sourcePath = path.join(inside ? cwd : home, 'doc.docx');
        const txDir = path.join(home, 'commits', 'tx-abc');
        await mkdir(txDir, { recursive: true });
        const backupPath = path.join(txDir, 'backup.docx');
        const candidatePath = path.join(txDir, 'candidate.docx');
        await writeFile(backupPath, 'old');
        await writeFile(candidatePath, 'new');
        const hash = (value) => createHash('sha256').update(value).digest('hex');
        await writeFile(
          path.join(txDir, 'journal.json'),
          JSON.stringify({
            txId: 'abc',
            sourcePath,
            backupPath,
            candidatePath,
            sourceHash: hash('old'),
            candidateHash: hash('new'),
            state: 'recycled',
          }),
        );
      },
    });
    try {
      await h.client.request('initialize', {
        protocolVersion: '2025-03-26',
        capabilities: {},
        clientInfo: { name: 'test-client', version: '1.0.0' },
      });
      h.client.notify('notifications/initialized');
      const sourcePath = path.join(inside ? h.cwd : h.ctx.home, 'doc.docx');
      const backupPath = path.join(h.ctx.home, 'commits', 'tx-abc', 'backup.docx');
      const saved = await readFile(sourcePath, 'utf8').catch((err) => err.code);
      const backup = await readFile(backupPath, 'utf8').catch((err) => err.code);
      checks.push([saved, backup]);
    } finally {
      await cleanup(h);
    }
  }
  assert.deepEqual(checks, [
    ['ENOENT', 'old'],
    ['ENOENT', 'old'],
    ['old', 'ENOENT'],
  ]);
});

test('协议 open 拒绝工作根外的现存合成文档', async () => {
  const h = await setup();
  try {
    const outside = path.join(h.root, 'outside.pptx');
    await writeFile(outside, 'outside-bytes');
    await h.client.request('initialize', {
      protocolVersion: '2025-03-26',
      capabilities: {},
      clientInfo: { name: 'test-client', version: '1.0.0' },
    });
    h.client.notify('notifications/initialized');
    const opened = await h.client.request('tools/call', {
      name: 'officecli_open',
      arguments: { path: outside, mode: 'read' },
    });
    assert.equal(opened.result.isError, true);
    assert.match(opened.result.content[0].text, /permission-denied/);
  } finally {
    await cleanup(h);
  }
});
