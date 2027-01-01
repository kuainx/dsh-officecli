// T19：十一个共享工具的入参校验与会话分发（DSH / MCP 两端共用）。
import test from 'node:test';
import assert from 'node:assert/strict';
import { access, mkdtemp, mkdir, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { createTasks } from '../lib/src/core/tasks.js';
import { createTools, MAX_TOOL_IMAGE_BYTES } from '../lib/src/core/tools.js';
import { createFakeRuntime, createFakeTaskContext } from './fixtures/task.mjs';
import { sha256File } from '../lib/src/core/paths.js';
import { buildDocx } from './fixtures/docx.mjs';
import { makePngBuffer } from './fixtures/render.mjs';

const EXPECTED_NAMES = [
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
];

async function exists(p) {
  return access(p).then(
    () => true,
    () => false,
  );
}

function makeCli(state) {
  return {
    async runCommand(file, verb, args = []) {
      state.commands.push({ file, verb, args: [...args] });
      if (verb === 'validate')
        return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
      if (verb === 'view' && args[0] !== 'screenshot')
        return { exitCode: 0, data: { totalSlides: 2 }, warnings: [], items: [] };
      if (verb === 'get')
        return { exitCode: 0, data: { path: args[0] ?? null }, warnings: [], items: [] };
      if (verb === 'query')
        return { exitCode: 0, data: { matches: 0, results: [] }, warnings: [], items: [] };
      if (verb === 'view' && args[0] === 'screenshot') {
        const at = args.indexOf('-o');
        const out = at >= 0 ? args[at + 1] : undefined;
        if (!out) return { exitCode: 1, data: null, warnings: [], items: [] };
        const png = makePngBuffer(40, 30, [10, 20, 30]);
        await writeFile(
          out,
          state.bigShot ? Buffer.concat([png, Buffer.alloc(state.bigShot)]) : png,
        );
        return { exitCode: 0, data: null, warnings: [], items: [] };
      }
      return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
    },
    async runBatch(file, items) {
      state.batches.push({ file, items });
      // 模拟写命令落盘：改变草稿内容以便观察 draftChanged。
      await writeFile(file, `changed-${state.batches.length}`);
      return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
    },
    async flushBeforeExternalRead() {
      state.flushes += 1;
    },
    async disposeTask() {
      state.disposed += 1;
    },
  };
}

function previewDeps() {
  return {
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
  };
}

async function setup(overrides = {}) {
  const root = await mkdtemp(path.join(os.tmpdir(), 'dsh-tools-'));
  const cwd = path.join(root, 'work');
  await mkdir(cwd, { recursive: true });
  const docx = path.join(cwd, 'doc.docx');
  const docxBytes = await buildDocx({ body: '<w:p><w:r><w:t>你好</w:t></w:r></w:p>' });
  await writeFile(docx, docxBytes);
  const pptx = path.join(cwd, 'slides.pptx');
  await writeFile(pptx, 'pptx-source-bytes');
  const broken = path.join(cwd, 'broken.docx');
  await writeFile(broken, 'this is not a zip package');

  const state = {
    commands: [],
    batches: [],
    flushes: 0,
    disposed: 0,
    bigShot: 0,
  };
  const cli = makeCli(state);
  const runtime = createFakeRuntime({ previewBackend: 'auto' });
  const tasks = createTasks();
  const allowReplace = overrides.allowReplace;
  const approveReplace = overrides.approveReplace;
  const recycleCalls = [];
  const ctx = createFakeTaskContext({
    sessionId: overrides.sessionId ?? 's1',
    cwd,
    home: path.join(root, 'home'),
    runtime,
    cli,
    platform: 'win32',
    allowReplace,
    approveReplace,
    recycle: async (p) => {
      recycleCalls.push(p);
      await rm(p, { force: true });
    },
  });
  const tools = createTools(tasks, previewDeps());
  const byName = Object.fromEntries(tools.map((tool) => [tool.name, tool]));
  return {
    root,
    cwd,
    docx,
    docxBytes,
    pptx,
    broken,
    state,
    cli,
    runtime,
    tasks,
    ctx,
    tools,
    byName,
    recycleCalls,
  };
}

async function cleanup(h) {
  await rm(h.root, { recursive: true, force: true });
}

test('两个入口只见这十一个名字', async () => {
  const h = await setup();
  try {
    const names = h.tools.map((tool) => tool.name);
    assert.deepEqual([...names].sort(), EXPECTED_NAMES);
    assert.equal(new Set(names).size, 11);
    for (const tool of h.tools) {
      assert.equal(typeof tool.description, 'string');
      assert.ok(tool.description.length > 0);
      assert.equal(tool.inputSchema.type, 'object');
      assert.equal(tool.inputSchema.additionalProperties, false);
      assert.equal(typeof tool.execute, 'function');
    }
  } finally {
    await cleanup(h);
  }
});

test('运维不是 Agent 工具', () => {
  const names = createTools(createTasks()).map((tool) => tool.name);
  for (const hidden of [
    'officecli_install',
    'officecli_update',
    'officecli_rollback',
    'officecli_settings',
    'officecli_probe',
  ]) {
    assert.equal(names.includes(hidden), false, `不应暴露运维工具 ${hidden}`);
  }
});

test('入参严格拒绝非法类型、额外字段与互斥冲突且不触发 CLI', async () => {
  const h = await setup({ allowReplace: true, approveReplace: async () => true });
  try {
    const { byName, ctx, docx } = h;
    const edit = await byName.officecli_open.execute(ctx, { path: docx, mode: 'edit' });
    const editTask = edit.data.taskId;
    const read = await byName.officecli_open.execute(ctx, { path: docx, mode: 'read' });
    const readTask = read.data.taskId;
    const beforeCommands = h.state.commands.length;
    const beforeBatches = h.state.batches.length;

    const invalid = [
      ['officecli_open', {}],
      ['officecli_open', { path: 42 }],
      ['officecli_open', { path: docx, mode: 'write' }],
      ['officecli_open', { path: docx, sessionId: 'forged' }],
      ['officecli_list', { sessionId: 'forged' }],
      ['officecli_list', []],
      ['officecli_read', { task: readTask, scope: 'bogus' }],
      ['officecli_read', { task: readTask, start: '1' }],
      ['officecli_read', { task: readTask, includeOmml: 'true' }],
      ['officecli_read', { task: readTask, sessionId: 'forged' }],
      ['officecli_edit', { task: editTask, operations: [] }],
      ['officecli_edit', { task: editTask, operations: 'add' }],
      [
        'officecli_edit',
        {
          task: editTask,
          operations: [{ op: 'add_equation', parent: '/body', latex: 'x', omml: '<m:oMath/>' }],
        },
      ],
      ['officecli_edit', { task: editTask, operations: [{ op: 'add_equation', parent: '/body' }] }],
      [
        'officecli_edit',
        {
          task: editTask,
          operations: [{ op: 'add_equation', parent: '/body', latex: 'x', bogus: 1 }],
        },
      ],
      [
        'officecli_edit',
        {
          task: editTask,
          operations: [
            { op: 'set_equation', path: '/body/oMathPara[1]', latex: 'x', omml: '<m:oMath/>' },
          ],
        },
      ],
      ['officecli_edit', { task: editTask, operations: [{ op: 'remove_equation' }] }],
      [
        'officecli_edit',
        { task: editTask, operations: [{ op: 'add', parent: '/body', type: 'p', extra: 1 }] },
      ],
      ['officecli_edit', { task: editTask, operations: [{ op: 'drop', path: '/body/p[1]' }] }],
      ['officecli_preview', { task: readTask, pages: true }],
      ['officecli_preview', { task: readTask, pages: [] }],
      ['officecli_preview', { task: readTask, dpi: '120' }],
      ['officecli_preview', { task: readTask, backend: 'native' }],
      ['officecli_preview', { task: readTask, pages: '1', sessionId: 'forged' }],
      ['officecli_exec', { task: readTask, verb: 'get', args: [1] }],
      ['officecli_exec', { task: readTask, verb: 'get', approval: { approved: true } }],
      ['officecli_exec', { task: readTask, verb: 'get', batchItems: 'x' }],
      ['officecli_checkpoint', { task: editTask, action: 'rollback' }],
      ['officecli_checkpoint', { task: editTask, version: '2' }],
      ['officecli_checkpoint', { task: editTask, note: 5 }],
      ['officecli_deliver', { task: editTask, dir: 3 }],
      ['officecli_deliver', { task: editTask, overwrite: true }],
      ['officecli_replace', { task: editTask, confirm: 'true' }],
      ['officecli_replace', { task: editTask }],
      ['officecli_replace', { task: editTask, confirm: true, approved: true }],
      ['officecli_close', { task: editTask, discard: 'yes' }],
      ['officecli_close', { task: editTask, sessionId: 'forged' }],
    ];

    for (const [name, args] of invalid) {
      await assert.rejects(
        () => byName[name].execute(ctx, args),
        (err) => {
          assert.equal(
            err.name,
            'OfficeCliError',
            `${name} ${JSON.stringify(args)} 应返回可行动错误`,
          );
          assert.ok(typeof err.code === 'string' && err.code.length > 0);
          return true;
        },
        `${name} 应拒绝 ${JSON.stringify(args)}`,
      );
    }
    assert.equal(h.state.commands.length, beforeCommands, '非法入参不应触发 CLI 命令');
    assert.equal(h.state.batches.length, beforeBatches, '非法入参不应触发批处理');
  } finally {
    await cleanup(h);
  }
});

test('exec 先判权限再执行，非法动词不触达 CLI', async () => {
  const h = await setup();
  try {
    const { byName, ctx, docx, pptx } = h;
    const readTask = (await byName.officecli_open.execute(ctx, { path: docx, mode: 'read' })).data
      .taskId;
    const editTask = (await byName.officecli_open.execute(ctx, { path: pptx, mode: 'edit' })).data
      .taskId;

    const before = h.state.commands.length;
    await assert.rejects(
      () => byName.officecli_exec.execute(ctx, { task: editTask, verb: 'install' }),
      (err) => err.code === 'tool-denied',
    );
    await assert.rejects(
      () =>
        byName.officecli_exec.execute(ctx, { task: readTask, verb: 'add', args: ['/body/p[1]'] }),
      (err) => err.code === 'tool-denied',
    );
    await assert.rejects(
      () =>
        byName.officecli_exec.execute(ctx, {
          task: readTask,
          verb: 'get',
          args: ['-o', 'C:/evil.txt'],
        }),
      (err) => err.code === 'tool-denied',
    );
    assert.equal(h.state.commands.length, before, '被拒绝的 exec 不应执行 CLI');
    assert.equal(h.state.batches.length, 0);

    const ok = await byName.officecli_exec.execute(ctx, {
      task: editTask,
      verb: 'get',
      args: ['/slide[1]'],
    });
    assert.equal(ok.data.exitCode, 0);
    const last = h.state.commands[h.state.commands.length - 1];
    assert.equal(last.verb, 'get');
    assert.deepEqual(last.args, ['/slide[1]']);
  } finally {
    await cleanup(h);
  }
});

test('open 返回任务与概览，list 仅列当前会话任务及草稿变更', async () => {
  const h = await setup();
  try {
    const { byName, ctx, tasks, docx } = h;
    const opened = await byName.officecli_open.execute(ctx, { path: 'doc.docx', mode: 'edit' });
    const data = opened.data;
    assert.equal(typeof data.taskId, 'string');
    assert.equal(data.format, 'docx');
    assert.equal(data.mode, 'edit');
    assert.equal(data.sourceSha256, await sha256File(docx));
    assert.ok(path.basename(data.workspaceDir).startsWith('dsh-'));
    assert.equal(data.overview.format, 'docx');
    assert.equal(data.overview.equationCount, 0);
    assert.ok(data.overview.totalBlocks >= 1);

    const readOpened = await byName.officecli_open.execute(ctx, { path: 'slides.pptx' });
    assert.equal(readOpened.data.format, 'pptx');
    assert.equal(readOpened.data.mode, 'read');
    assert.equal(readOpened.data.workspaceDir, null);
    assert.equal(readOpened.data.overview.format, 'pptx');
    assert.ok(readOpened.data.overview.outline);

    const listed = await byName.officecli_list.execute(ctx, {});
    assert.equal(listed.data.tasks.length, 2);
    const row = listed.data.tasks.find((item) => item.taskId === data.taskId);
    assert.equal(row.mode, 'edit');
    assert.equal(row.draftChanged, false);
    assert.equal(row.checkpointCount, 0);
    assert.equal(row.deliveryCount, 0);

    const otherCtx = createFakeTaskContext({
      sessionId: 'other-session',
      cwd: h.cwd,
      home: ctx.home,
      runtime: h.runtime,
      cli: h.cli,
    });
    const otherList = await byName.officecli_list.execute(otherCtx, {});
    assert.deepEqual(otherList.data.tasks, []);
    await assert.rejects(
      () => byName.officecli_read.execute(otherCtx, { task: data.taskId }),
      (err) => err.code === 'task-not-found',
    );

    // 编辑后 list 反映草稿哈希变更。
    const task = tasks.getTask(ctx.sessionId, data.taskId);
    assert.ok(task);
    tasks.markDraft(task, '0'.repeat(64));
    const listed2 = await byName.officecli_list.execute(ctx, {});
    const row2 = listed2.data.tasks.find((item) => item.taskId === data.taskId);
    assert.equal(row2.draftChanged, true);
  } finally {
    await cleanup(h);
  }
});

test('open 概览失败仅回收确认未变动的新副本', async () => {
  const h = await setup();
  try {
    const { byName, ctx, tasks, broken, cwd } = h;
    await assert.rejects(() => byName.officecli_open.execute(ctx, { path: broken, mode: 'read' }));
    assert.deepEqual(tasks.list(ctx.sessionId), [], '只读打开失败不应残留会话任务');
    await assert.rejects(() => byName.officecli_open.execute(ctx, { path: broken, mode: 'edit' }));
    assert.deepEqual(tasks.list(ctx.sessionId), [], '编辑打开失败不应残留会话任务');
    const entries = await readdir(cwd);
    assert.equal(
      entries.some((name) => name.startsWith('dsh-')),
      false,
      '不应残留新工作目录',
    );
  } finally {
    await cleanup(h);
  }
});

test('read/edit/checkpoint/deliver/close 按任务队列分发', async () => {
  const h = await setup();
  try {
    const { byName, ctx, docx, pptx } = h;
    const docxTask = (await byName.officecli_open.execute(ctx, { path: docx, mode: 'read' })).data
      .taskId;
    const outline = await byName.officecli_read.execute(ctx, { task: docxTask, scope: 'outline' });
    assert.equal(outline.data.scope, 'outline');
    assert.equal(outline.data.format, 'docx');
    const content = await byName.officecli_read.execute(ctx, {
      task: docxTask,
      scope: 'content',
      start: 1,
      limit: 10,
    });
    assert.equal(content.data.scope, 'content');
    assert.ok(content.data.blocks.length >= 1);
    assert.ok('hasMore' in content.data);

    const editTask = (await byName.officecli_open.execute(ctx, { path: pptx, mode: 'edit' })).data
      .taskId;
    const batched = await byName.officecli_edit.execute(ctx, {
      task: editTask,
      operations: [{ op: 'add', parent: '/body', type: 'p', props: { text: '新增段落' } }],
    });
    assert.equal(batched.data.exitCode, 0);
    assert.equal(h.state.batches.length, 1);
    assert.equal(h.state.batches[0].items[0].command, 'add');

    const listed = await byName.officecli_list.execute(ctx, {});
    const row = listed.data.tasks.find((item) => item.taskId === editTask);
    assert.equal(row.draftChanged, true);

    const cp = await byName.officecli_checkpoint.execute(ctx, { task: editTask });
    assert.equal(cp.data.checkpoints.length, 1);
    assert.equal(cp.data.checkpoints[0].version, 1);
    const cpList = await byName.officecli_checkpoint.execute(ctx, {
      task: editTask,
      action: 'list',
    });
    assert.equal(cpList.data.checkpoints.length, 1);

    const delivered = await byName.officecli_deliver.execute(ctx, {
      task: editTask,
      fileName: '交付.pptx',
    });
    assert.ok(delivered.data.path.endsWith('交付.pptx'));
    assert.equal(delivered.data.sha256, await sha256File(delivered.data.path));
    assert.ok(Array.isArray(delivered.data.validationWarnings));

    const closed = await byName.officecli_close.execute(ctx, { task: editTask, discard: true });
    assert.equal(closed.data.taskId, editTask);
    assert.equal(closed.data.retained, false);
    assert.equal(await exists(closed.data.workspaceDir), false);
    const after = await byName.officecli_list.execute(ctx, {});
    assert.equal(
      after.data.tasks.some((item) => item.taskId === editTask),
      false,
    );

    const closedRead = await byName.officecli_close.execute(ctx, { task: docxTask });
    assert.equal(closedRead.data.retained, false);
  } finally {
    await cleanup(h);
  }
});

test('preview 在队列内读入内存字节并只返回页范围与尺寸', async () => {
  const h = await setup();
  try {
    const { byName, ctx, pptx } = h;
    const editTask = (await byName.officecli_open.execute(ctx, { path: pptx, mode: 'edit' })).data
      .taskId;
    const shot = await byName.officecli_preview.execute(ctx, {
      task: editTask,
      backend: 'html',
      pages: '1',
    });
    assert.equal(shot.data.backend, 'html');
    assert.equal(shot.data.fidelity, 'approximate-html');
    assert.equal(shot.data.totalPages, null);
    assert.ok(shot.data.images.length === 1);
    const meta = shot.data.images[0];
    assert.equal(meta.kind, 'page');
    assert.equal(meta.page, 1);
    assert.equal(meta.width, 40);
    assert.equal(meta.height, 30);
    assert.equal('path' in meta, false, '路径不得离开核心');
    assert.equal(JSON.stringify(shot.data).includes('preview-cache'), false);
    assert.equal(shot.images.length, 1);
    const descriptor = shot.images[0];
    assert.equal(descriptor.mimeType, 'image/png');
    assert.equal(Buffer.isBuffer(descriptor.data), true);
    assert.deepEqual(
      [...descriptor.data.subarray(0, 8)],
      [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a],
    );
    assert.equal(descriptor.width, 40);
    assert.equal(descriptor.height, 30);
    assert.equal('path' in descriptor, false);
    assert.ok(h.state.flushes >= 1);

    // 显式后端不可用时直接报错，不静默降级。
    await assert.rejects(
      () => byName.officecli_preview.execute(ctx, { task: editTask, backend: 'word-com' }),
      (err) => err.code === 'preview-backend-unavailable',
    );
  } finally {
    await cleanup(h);
  }
});

test('preview 拒绝超过单张字节上限的图片', async () => {
  const h = await setup();
  try {
    const { byName, ctx, pptx } = h;
    const editTask = (await byName.officecli_open.execute(ctx, { path: pptx, mode: 'edit' })).data
      .taskId;
    h.state.bigShot = MAX_TOOL_IMAGE_BYTES;
    await assert.rejects(
      () => byName.officecli_preview.execute(ctx, { task: editTask, backend: 'html', pages: '1' }),
      (err) => err.code === 'preview-too-large',
    );
    assert.equal(h.state.bigShot > 0, true);
  } finally {
    await cleanup(h);
  }
});

test('preview 只读轻量设置不扫描运行时状态；仅有 status 的替身仍可用', async () => {
  const h = await setup();
  try {
    const { byName, ctx, pptx, runtime } = h;
    // PPTX 的 auto 直接走 HTML；只有应用偏好才会先尝试夹具中不可用的 LibreOffice。
    runtime.state.settings.previewBackend = 'libreoffice';
    const editTask = (await byName.officecli_open.execute(ctx, { path: pptx, mode: 'edit' })).data
      .taskId;
    const shot = await byName.officecli_preview.execute(ctx, {
      task: editTask,
      pages: '1',
    });
    assert.equal(shot.data.backend, 'html');
    assert.equal(shot.data.degradedFrom, 'libreoffice');
    assert.equal(runtime.state.settingsCalls, 1);
    assert.equal(runtime.state.statusCalls, 0, '不得为读取预览设置扫描运行时');

    let statusCalls = 0;
    const statusOnly = {
      async status() {
        statusCalls += 1;
        return { settings: { ...runtime.state.settings, previewBackend: 'word-com' } };
      },
    };
    const fallback = await byName.officecli_preview.execute(
      { ...ctx, runtime: statusOnly },
      { task: editTask, pages: '1' },
    );
    assert.equal(fallback.data.backend, 'html');
    assert.equal(fallback.data.degradedFrom, 'word-com');
    assert.equal(statusCalls, 1, '仅有 status 的替身必须回退读取设置');
  } finally {
    await cleanup(h);
  }
});

test('replace 必须由宿主放行并经审批，confirm 本身不是审批', async () => {
  const denied = await setup();
  try {
    const opened = await denied.byName.officecli_open.execute(denied.ctx, {
      path: denied.pptx,
      mode: 'edit',
    });
    const beforeRecycle = denied.recycleCalls.length;
    const sourceBefore = await readFile(denied.pptx, 'utf8');
    // 未显式放行替换：即使 confirm=true 也直接拒绝。
    await assert.rejects(
      () =>
        denied.byName.officecli_replace.execute(denied.ctx, {
          task: opened.data.taskId,
          confirm: true,
        }),
      (err) => err.code === 'tool-denied' || err.code === 'approval-required',
    );
    assert.equal(denied.recycleCalls.length, beforeRecycle);
    assert.equal(await readFile(denied.pptx, 'utf8'), sourceBefore);
  } finally {
    await cleanup(denied);
  }

  const noApproval = await setup({ allowReplace: true });
  try {
    const opened = await noApproval.byName.officecli_open.execute(noApproval.ctx, {
      path: noApproval.pptx,
      mode: 'edit',
    });
    await assert.rejects(
      () =>
        noApproval.byName.officecli_replace.execute(noApproval.ctx, {
          task: opened.data.taskId,
          confirm: true,
        }),
      (err) => err.code === 'approval-required',
    );
    assert.equal(noApproval.recycleCalls.length, 0);
    assert.ok((await readFile(noApproval.pptx, 'utf8')).length > 0);
  } finally {
    await cleanup(noApproval);
  }

  const rejectApproval = await setup({ allowReplace: true, approveReplace: async () => false });
  try {
    const opened = await rejectApproval.byName.officecli_open.execute(rejectApproval.ctx, {
      path: rejectApproval.pptx,
      mode: 'edit',
    });
    await assert.rejects(
      () =>
        rejectApproval.byName.officecli_replace.execute(rejectApproval.ctx, {
          task: opened.data.taskId,
          confirm: true,
        }),
      (err) => err.code === 'approval-denied',
    );
    assert.equal(rejectApproval.recycleCalls.length, 0);
  } finally {
    await cleanup(rejectApproval);
  }

  const ok = await setup({ allowReplace: true, approveReplace: async () => true });
  try {
    const opened = await ok.byName.officecli_open.execute(ok.ctx, { path: ok.pptx, mode: 'edit' });
    const replaced = await ok.byName.officecli_replace.execute(ok.ctx, {
      task: opened.data.taskId,
      confirm: true,
    });
    assert.equal(replaced.data.path, ok.pptx);
    assert.equal(replaced.data.sha256, await sha256File(ok.pptx));
    assert.equal(ok.recycleCalls.length, 1);
    assert.equal(ok.recycleCalls[0], ok.pptx);
  } finally {
    await cleanup(ok);
  }
});

test('收紧至只读后：普通 read 与纯读 exec 仍可用，写 exec/批处理与编辑任务预览被拒绝，只读临时任务不受破坏', async () => {
  const h = await setup();
  try {
    const { byName, ctx } = h;
    const editDocTask = (await byName.officecli_open.execute(ctx, { path: h.docx, mode: 'edit' }))
      .data.taskId;
    const editPptTask = (await byName.officecli_open.execute(ctx, { path: h.pptx, mode: 'edit' }))
      .data.taskId;
    const readTask = (await byName.officecli_open.execute(ctx, { path: h.docx, mode: 'read' })).data
      .taskId;

    const readOnlyCtx = {
      ...ctx,
      authorize: async (_p, action) => {
        if (action === 'write' || action === 'replace')
          throw Object.assign(new Error('当前为 read-only 模式'), { code: 'permission-denied' });
      },
    };

    // 普通 read 与纯读 exec 在编辑任务上仍可用。
    const outline = await byName.officecli_read.execute(readOnlyCtx, {
      task: editDocTask,
      scope: 'outline',
    });
    assert.equal(outline.data.scope, 'outline');
    const pureExec = await byName.officecli_exec.execute(readOnlyCtx, {
      task: editPptTask,
      verb: 'get',
      args: ['/slide[1]'],
    });
    assert.equal(pureExec.data.exitCode, 0);
    const stylesList = await byName.officecli_styles.execute(readOnlyCtx, {
      task: editDocTask,
      action: 'list',
      limit: 1,
    });
    assert.ok(Array.isArray(stylesList.data.styles), '只读收紧后 styles 查询仍可用');
    await assert.rejects(
      () =>
        byName.officecli_styles.execute(readOnlyCtx, {
          task: editDocTask,
          action: 'create',
          type: 'character',
          id: 'ReadOnlyProbe',
          name: '只读测试',
        }),
      (e) => e.code === 'permission-denied',
      '只读收紧后 styles 写入必须拒绝',
    );

    const commandsBefore = h.state.commands.length;
    const batchesBefore = h.state.batches.length;
    await assert.rejects(
      () =>
        byName.officecli_exec.execute(readOnlyCtx, {
          task: editPptTask,
          verb: 'add',
          args: ['/body/p[1]'],
        }),
      (e) => e.code === 'permission-denied',
      '只读收紧后写 exec 必须拒绝',
    );
    await assert.rejects(
      () =>
        byName.officecli_exec.execute(readOnlyCtx, {
          task: editPptTask,
          verb: 'batch',
          batchItems: [{ command: 'add', parent: '/body', type: 'p' }],
        }),
      (e) => e.code === 'permission-denied',
      '只读收紧后批处理写入必须拒绝',
    );
    await assert.rejects(
      () =>
        byName.officecli_preview.execute(readOnlyCtx, {
          task: editPptTask,
          backend: 'html',
          pages: '1',
        }),
      (e) => e.code === 'permission-denied',
      '编辑任务写预览缓存不得漏过只读收紧',
    );
    assert.equal(h.state.commands.length, commandsBefore, '被拒绝的写操作不得触达 CLI');
    assert.equal(h.state.batches.length, batchesBefore, '被拒绝的批处理不得触达 CLI');

    // 只读临时任务在收紧后仍可读、可纯读 exec、可正常关闭清理。
    const readOutline = await byName.officecli_read.execute(readOnlyCtx, {
      task: readTask,
      scope: 'outline',
    });
    assert.equal(readOutline.data.scope, 'outline');
    const readExec = await byName.officecli_exec.execute(readOnlyCtx, {
      task: readTask,
      verb: 'get',
      args: ['/body'],
    });
    assert.equal(readExec.data.exitCode, 0);
    const closed = await byName.officecli_close.execute(readOnlyCtx, { task: readTask });
    assert.equal(closed.data.retained, false, '只读临时任务应正常清理');
  } finally {
    await cleanup(h);
  }
});
