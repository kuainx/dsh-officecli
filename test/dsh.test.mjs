// T21：DSH 生命周期、原生附件引用与替换审批绑定。
import test from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, readFileSync } from 'node:fs';
import {
  mkdtemp,
  mkdir,
  readdir,
  readFile,
  rename,
  rm,
  rmdir,
  symlink,
  writeFile,
} from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import * as plugin from '../lib/src/index.js';
import { apply, Config } from '../lib/src/index.js';
import { sha256File } from '../lib/src/core/paths.js';
import { createTasks } from '../lib/src/core/tasks.js';
import { createFakeRuntime } from './fixtures/task.mjs';
import { buildDocx } from './fixtures/docx.mjs';
import { makePngBuffer } from './fixtures/render.mjs';
import { createHost } from './fixtures/host.mjs';

const EXPECTED_TOOLS = [
  'officecli_open',
  'officecli_list',
  'officecli_read',
  'officecli_edit',
  'officecli_styles',
  'officecli_preview',
  'officecli_exec',
  'officecli_checkpoint',
  'officecli_deliver',
  'officecli_replace',
  'officecli_close',
];

function makeCli(state, shots) {
  return {
    async runCommand(file, verb, args = []) {
      state.commands.push({ file, verb, args: [...args] });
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
      if (verb === 'validate') {
        return { exitCode: 0, data: { valid: true }, warnings: [], items: [] };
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

function previewDeps() {
  return {
    env: {},
    platform: 'win32',
    pythonPath: 'C:/definitely-missing/python.exe',
    toolPath: {
      soffice: 'C:/definitely-missing/soffice.exe',
      pdfinfo: 'C:/definitely-missing/pdfinfo.exe',
      pdftoppm: 'C:/definitely-missing/pdftoppm.exe',
    },
  };
}

async function setup(overrides = {}) {
  const root = await mkdtemp(path.join(os.tmpdir(), 'dsh-plugin-'));
  const cwd = path.join(root, 'work');
  await mkdir(cwd, { recursive: true });
  const docx = path.join(cwd, 'doc.docx');
  const docxBytes = await buildDocx({ body: '<w:p><w:r><w:t>你好</w:t></w:r></w:p>' });
  await writeFile(docx, docxBytes);
  const pptx = path.join(cwd, 'slides.pptx');
  await writeFile(pptx, 'pptx-source-bytes');

  const state = { commands: [], batches: [] };
  const shots = [];
  const cli = makeCli(state, shots);
  const runtime = createFakeRuntime({ previewBackend: 'auto' });
  const tasks = createTasks();
  const host = createHost(overrides.host);
  const recycleCalls = [];
  const deps = {
    home: path.join(root, 'home'),
    runtime,
    tasks,
    preview: previewDeps(),
    makeExecutor: () => cli,
    platform: 'win32',
    recycle: async (p) => {
      recycleCalls.push(p);
      await rm(p, { force: true });
    },
  };
  const sandboxPolicy =
    overrides.sandboxPolicy === undefined
      ? {
          resolve: ({ session }) => ({
            mode: 'workspace-write',
            workspaceRoot: session.header.cwd,
          }),
        }
      : overrides.sandboxPolicy;
  if (sandboxPolicy !== null) host.services.sandboxPolicy = sandboxPolicy;
  apply(host.ctx, overrides.config, deps);
  const agent = await host.createAgent({
    sessionId: overrides.sessionId ?? 'sess-1',
    cwd,
    model: overrides.model ?? 'vision',
  });
  return {
    root,
    cwd,
    docx,
    docxBytes,
    pptx,
    state,
    shots,
    cli,
    runtime,
    tasks,
    host,
    deps,
    recycleCalls,
    agent,
  };
}

async function cleanup(h) {
  await h.host.unload().catch(() => undefined);
  await rm(h.root, { recursive: true, force: true });
}

async function openTask(h, agent, file, mode = 'read') {
  const opened = await h.host.runTool(agent, 'officecli_open', { path: file, mode });
  assert.equal(opened.isError, false, opened.text);
  return opened.value.taskId;
}

test('DSH 入口与清单声明完整，注册工具名与共享契约一致', () => {
  assert.equal(plugin.name, 'officecli');
  assert.equal(typeof plugin.apply, 'function');
  assert.equal(typeof plugin.registerTools, 'function');
  assert.ok(Config);
  assert.equal(typeof Config, 'function');

  const pkg = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8'));
  assert.equal(pkg.main, 'lib/src/index.js');
  assert.equal(pkg.types, 'lib/src/index.d.ts');
  assert.equal(pkg.exports['.'].default, './lib/src/index.js');
  assert.equal(pkg.exports['.'].types, './lib/src/index.d.ts');
  for (const peer of ['@deepseek-ai/cordis', '@deepseek-ai/schemastery', '@hyzyn/dsh-kit']) {
    assert.equal(typeof pkg.peerDependencies[peer], 'string');
    assert.equal(pkg.peerDependenciesMeta[peer].optional, true);
    assert.equal(typeof pkg.devDependencies[peer], 'string');
  }
  assert.equal(pkg.dsh.manifestVersion, 1);
  assert.equal(pkg.dsh.bundle.patch, './cordis.patch.yml');
  assert.equal(existsSync(new URL('../lib/src/index.js', import.meta.url)), true);
  const patch = readFileSync(new URL('../cordis.patch.yml', import.meta.url), 'utf8');
  assert.match(patch, /insert:/);
  assert.match(patch, /id:\s*officecli/);
  assert.match(patch, /name:\s*['"]?dsh-officecli['"]?/);
});

test('附件引用不落 base64', async () => {
  // 新宿主批量 saveImages：引用按请求页顺序返回，正文事件不含 base64。
  {
    const h = await setup();
    try {
      const task = await openTask(h, h.agent, 'slides.pptx');
      const preview = await h.host.runTool(h.agent, 'officecli_preview', {
        task,
        pages: '1-2',
        backend: 'html',
      });
      assert.equal(preview.isError, false, preview.text);
      const { blocks, event } = preview;
      assert.deepEqual(
        blocks.map((block) => block.type),
        ['text', 'image', 'image'],
      );
      const meta = JSON.parse(blocks[0].text);
      assert.equal(meta.backend, 'html');
      assert.equal(meta.fidelity, 'approximate-html');
      assert.deepEqual(
        meta.images.map((image) => image.page),
        [1, 2],
      );
      assert.equal(blocks[1].attachment.attachmentId, 'p1');
      assert.equal(blocks[2].attachment.attachmentId, 'p2');
      assert.equal(blocks[1].attachment.mediaType, 'image/png');
      assert.equal(blocks[1].attachment.width, 25);
      assert.equal(blocks[2].attachment.width, 26);
      const png1 = makePngBuffer(25, 18, [30, 20, 30]);
      const png2 = makePngBuffer(26, 18, [60, 20, 30]);
      const saved = h.host.attachments.state.saved;
      assert.equal(saved.length, 2);
      assert.equal(saved[0].data.equals(png1), true);
      assert.equal(saved[1].data.equals(png2), true);
      assert.equal(h.host.attachments.state.calls.saveImages, 1);
      assert.equal(h.host.attachments.state.calls.saveImage, 0);
      assert.equal(event.value.attachments.length, 2);
      const eventText = JSON.stringify(event);
      assert.equal(eventText.includes(png1.toString('base64')), false);
      assert.equal(eventText.includes(png2.toString('base64')), false);
      assert.equal(eventText.includes('data:image'), false);
      assert.equal(eventText.includes('preview-cache'), false);
      for (const savedRef of h.host.attachments.state.saved) {
        assert.equal(JSON.stringify(event).includes(savedRef.data.toString('base64')), false);
      }
    } finally {
      await cleanup(h);
    }
  }

  // 旧宿主仅 saveImage：逐张保存仍按请求顺序匹配图片块。
  {
    const h = await setup({ host: { attachmentOptions: { legacyOnly: true } } });
    try {
      const task = await openTask(h, h.agent, 'slides.pptx');
      const preview = await h.host.runTool(h.agent, 'officecli_preview', {
        task,
        pages: '1-2',
        backend: 'html',
      });
      assert.equal(preview.isError, false, preview.text);
      assert.deepEqual(
        preview.blocks.map((block) => block.type),
        ['text', 'image', 'image'],
      );
      assert.deepEqual(
        preview.blocks.slice(1).map((block) => block.attachment.attachmentId),
        ['p1', 'p2'],
      );
      assert.deepEqual(
        preview.blocks.slice(1).map((block) => block.attachment.width),
        [25, 26],
      );
      assert.equal(h.host.attachments.state.calls.saveImages, 0);
      assert.equal(h.host.attachments.state.calls.saveImage, 2);
      assert.equal(
        h.host.attachments.state.saved[0].data.equals(makePngBuffer(25, 18, [30, 20, 30])),
        true,
      );
      assert.equal(
        h.host.attachments.state.saved[1].data.equals(makePngBuffer(26, 18, [60, 20, 30])),
        true,
      );
    } finally {
      await cleanup(h);
    }
  }

  // 纯文本模型：不保存图片，只给中文诊断与元数据，且不声称已看图。
  {
    const h = await setup({ model: 'text-only' });
    try {
      const task = await openTask(h, h.agent, 'slides.pptx');
      const preview = await h.host.runTool(h.agent, 'officecli_preview', {
        task,
        pages: '1-2',
        backend: 'html',
      });
      assert.equal(preview.isError, false, preview.text);
      assert.equal(preview.blocks.length, 1);
      assert.equal(preview.blocks[0].type, 'text');
      assert.match(preview.blocks[0].text, /当前模型.*不支持.*图片/);
      assert.match(preview.blocks[0].text, /"fidelity": "approximate-html"/);
      assert.match(preview.blocks[0].text, /"page": 1/);
      assert.equal(/已(查看|看到|读取).*图/.test(preview.blocks[0].text), false);
      assert.equal(h.host.attachments.state.calls.saveImage, 0);
      assert.equal(h.host.attachments.state.calls.saveImages, 0);
      assert.deepEqual(preview.value.attachments, []);
      assert.equal(preview.value.metadata.images.length, 2);
      assert.equal(JSON.stringify(preview.event).includes('data:image'), false);
    } finally {
      await cleanup(h);
    }
  }

  // 附件存储拒绝：优雅降级为诊断 + 元数据，不抛未捕获异常。
  {
    const h = await setup({ host: { attachmentOptions: { fail: true } } });
    try {
      const task = await openTask(h, h.agent, 'slides.pptx');
      const preview = await h.host.runTool(h.agent, 'officecli_preview', {
        task,
        pages: '1-2',
        backend: 'html',
      });
      assert.equal(preview.isError, false, preview.text);
      assert.equal(preview.blocks.length, 1);
      assert.equal(preview.blocks[0].type, 'text');
      assert.match(preview.blocks[0].text, /附件.*(拒绝|失败|无法保存)/);
      assert.match(preview.blocks[0].text, /"fidelity": "approximate-html"/);
      assert.deepEqual(preview.value.attachments, []);
    } finally {
      await cleanup(h);
    }
  }

  // 超出宿主单张/总字节/数量限制：保存前明确要求分批或降低 DPI。
  {
    const h = await setup();
    try {
      const task = await openTask(h, h.agent, 'slides.pptx');
      const png1 = makePngBuffer(25, 18, [30, 20, 30]);
      const png2 = makePngBuffer(26, 18, [60, 20, 30]);
      const limits = h.host.attachments.imageLimits;

      limits.maxImagesPerMessage = 1;
      const tooMany = await h.host.runTool(h.agent, 'officecli_preview', {
        task,
        pages: '1-2',
        backend: 'html',
      });
      assert.equal(tooMany.isError, true);
      assert.equal(tooMany.code, 'preview-too-large');
      assert.match(tooMany.text, /分批/);
      assert.match(tooMany.text, /dpi/i);
      assert.equal(h.host.attachments.state.calls.saveImages, 0);

      limits.maxImagesPerMessage = 8;
      limits.maxImageBytes = png1.length - 1;
      const tooBig = await h.host.runTool(h.agent, 'officecli_preview', {
        task,
        pages: '1',
        backend: 'html',
      });
      assert.equal(tooBig.isError, true);
      assert.equal(tooBig.code, 'preview-too-large');
      assert.match(tooBig.text, /降低 dpi/i);
      assert.equal(h.host.attachments.state.calls.saveImages, 0);

      limits.maxImageBytes = 8 * 1024 * 1024;
      limits.maxMessageImageBytes = png1.length + png2.length - 1;
      const tooTotal = await h.host.runTool(h.agent, 'officecli_preview', {
        task,
        pages: '1-2',
        backend: 'html',
      });
      assert.equal(tooTotal.isError, true);
      assert.equal(tooTotal.code, 'preview-too-large');
      assert.match(tooTotal.text, /分批|总大小/);
      assert.match(tooTotal.text, /降低 dpi/i);
      assert.equal(h.host.attachments.state.calls.saveImages, 0);
    } finally {
      await cleanup(h);
    }
  }
});

test('confirm 本身不是审批', async () => {
  // 审批通道缺失：pre-execute 的 ask 没有审批服务即被拒绝。
  {
    const h = await setup({ host: { approval: false } });
    try {
      const task = await openTask(h, h.agent, h.pptx, 'edit');
      const before = await readFile(h.pptx, 'utf8');
      const replaced = await h.host.runTool(h.agent, 'officecli_replace', { task, confirm: true });
      assert.equal(replaced.isError, true);
      assert.equal(replaced.denied, true);
      assert.match(replaced.text, /approval|审批/);
      assert.equal(h.recycleCalls.length, 0);
      assert.equal(await readFile(h.pptx, 'utf8'), before);
    } finally {
      await cleanup(h);
    }
  }

  // 无审批凭证直接执行工具：confirm=true 仍被拒绝。
  {
    const h = await setup();
    try {
      const task = await openTask(h, h.agent, h.pptx, 'edit');
      const def = h.agent.tools.definitions.get('officecli_replace');
      await assert.rejects(
        () =>
          def.execute(
            { task, confirm: true },
            { agent: h.agent, callId: 'call-forged', signal: new AbortController().signal },
          ),
        (err) => err.code === 'approval-denied' || err.code === 'approval-required',
      );
      assert.equal(h.recycleCalls.length, 0);
    } finally {
      await cleanup(h);
    }
  }

  // 用户拒绝审批：不执行替换。
  {
    const h = await setup({ host: { approvalOptions: { outcome: 'rejected' } } });
    try {
      const task = await openTask(h, h.agent, h.pptx, 'edit');
      const before = await readFile(h.pptx, 'utf8');
      const replaced = await h.host.runTool(h.agent, 'officecli_replace', { task, confirm: true });
      assert.equal(replaced.isError, true);
      assert.equal(replaced.denied, true);
      assert.match(replaced.text, /rejected/);
      assert.equal(h.host.approval.state.requests.length, 1);
      assert.equal(h.recycleCalls.length, 0);
      assert.equal(await readFile(h.pptx, 'utf8'), before);
    } finally {
      await cleanup(h);
    }
  }

  // 跨会话重放：A 会话拿到的审批票据不能给 B 会话使用。
  {
    const h = await setup();
    try {
      const taskA = await openTask(h, h.agent, h.pptx, 'edit');
      const summary = await h.tasks.getTask('sess-1', taskA);
      const sourceHash = await sha256File(summary.source.path);
      const draftHash = await sha256File(summary.workFile);
      const pre = await h.host.preExecute(
        h.agent,
        'officecli_replace',
        { task: taskA, confirm: true },
        { callId: 'call-replay' },
      );
      assert.equal(pre.decision.kind, 'allow');
      assert.equal(h.host.approval.state.requests.length, 1);
      const request = h.host.approval.state.requests[0];
      assert.ok(
        request.reason.includes(`源：${sourceHash.slice(0, 8)}`),
        '审批文案应含源哈希前 8 位',
      );
      assert.ok(
        request.reason.includes(`候选：${draftHash.slice(0, 8)}`),
        '审批文案应含候选哈希前 8 位',
      );
      assert.ok(!request.reason.includes('前 8 位'), '审批文案不应向用户暴露截断说明');
      assert.ok(!request.reason.includes('SHA256'), '审批文案不应展示 SHA256 字样');
      assert.ok(!request.reason.includes(sourceHash), '审批文案不应展示完整源哈希');
      assert.ok(!request.reason.includes(draftHash), '审批文案不应展示完整候选哈希');

      const agentB = await h.host.createAgent({ sessionId: 'sess-2', cwd: h.cwd });
      const taskB = await openTask(h, agentB, h.pptx, 'edit');
      const defB = agentB.tools.definitions.get('officecli_replace');
      await assert.rejects(
        () =>
          defB.execute(
            { task: taskB, confirm: true },
            { agent: agentB, callId: 'call-replay', signal: new AbortController().signal },
          ),
        (err) => err.code === 'approval-denied' || err.code === 'approval-required',
      );
      assert.equal(h.recycleCalls.length, 0);
    } finally {
      await cleanup(h);
    }
  }

  // 批准后换稿：候选哈希变化后旧批准失效。
  {
    const h = await setup();
    try {
      const task = await openTask(h, h.agent, h.docx, 'edit');
      const opened = await h.host.runTool(h.agent, 'officecli_list', {});
      const row = opened.value.tasks.find((item) => item.taskId === task);
      const draftPath = path.join(row.workspaceDir, 'draft', 'doc.docx');
      const pre = await h.host.preExecute(
        h.agent,
        'officecli_replace',
        { task, confirm: true },
        { callId: 'call-changed' },
      );
      assert.equal(pre.decision.kind, 'allow');

      const changed = await buildDocx({ body: '<w:p><w:r><w:t>批准后被换稿</w:t></w:r></w:p>' });
      await writeFile(draftPath, changed);
      const def = h.agent.tools.definitions.get('officecli_replace');
      await assert.rejects(
        () =>
          def.execute(
            { task, confirm: true },
            { agent: h.agent, callId: 'call-changed', signal: new AbortController().signal },
          ),
        (err) => err.code === 'approval-denied' || err.code === 'approval-required',
      );
      assert.equal(h.recycleCalls.length, 0);
      assert.equal(Buffer.from(await readFile(h.docx)).equals(h.docxBytes), true);
    } finally {
      await cleanup(h);
    }
  }

  // 一次批准只释放一次替换；重放同一执行身份被拒绝。
  {
    const h = await setup();
    try {
      const task = await openTask(h, h.agent, h.pptx, 'edit');
      const replaced = await h.host.runTool(
        h.agent,
        'officecli_replace',
        { task, confirm: true },
        { callId: 'call-once' },
      );
      assert.equal(replaced.isError, false, replaced.text);
      assert.equal(h.recycleCalls.length, 1);
      assert.equal(h.recycleCalls[0], h.pptx);
      assert.equal(replaced.value.path, h.pptx);
      assert.equal(replaced.value.sha256, await sha256File(h.pptx));
      assert.equal(h.host.approval.state.requests.length, 1);

      const def = h.agent.tools.definitions.get('officecli_replace');
      await assert.rejects(
        () =>
          def.execute(
            { task, confirm: true },
            { agent: h.agent, callId: 'call-once', signal: new AbortController().signal },
          ),
        (err) => err.code === 'approval-denied' || err.code === 'approval-required',
      );
      assert.equal(h.recycleCalls.length, 1);
    } finally {
      await cleanup(h);
    }
  }
});

test('审批消费后校验期间换稿：回收前拒绝且不发布、不残留事务', async () => {
  const h = await setup();
  try {
    const task = await openTask(h, h.agent, h.docx, 'edit');
    const opened = await h.host.runTool(h.agent, 'officecli_list', {});
    const row = opened.value.tasks.find((item) => item.taskId === task);
    const draftPath = path.join(row.workspaceDir, 'draft', 'doc.docx');
    const originalRun = h.cli.runCommand.bind(h.cli);
    let changed = false;
    h.cli.runCommand = async (file, verb, args = []) => {
      if (verb === 'validate' && !changed) {
        changed = true;
        const changedDoc = await buildDocx({
          body: '<w:p><w:r><w:t>审批消费后被换稿</w:t></w:r></w:p>',
        });
        await writeFile(draftPath, changedDoc);
      }
      return originalRun(file, verb, args);
    };

    const replaced = await h.host.runTool(h.agent, 'officecli_replace', { task, confirm: true });
    assert.equal(changed, true, '应在校验期间改写草稿');
    assert.equal(replaced.isError, true, replaced.text);
    assert.equal(replaced.code, 'candidate-changed');
    assert.equal(h.recycleCalls.length, 0, '换稿后必须在回收前拒绝');
    assert.equal(Buffer.from(await readFile(h.docx)).equals(h.docxBytes), true);
    const txDirs = (await readdir(path.join(h.deps.home, 'commits')).catch(() => [])).filter((x) =>
      x.startsWith('tx-'),
    );
    assert.deepEqual(txDirs, [], '未写事务日志前失败不应残留临时目录');
  } finally {
    await cleanup(h);
  }
});

test('每个 Agent 注册一次，取实时 cwd，最后一个会话使用者离开才回收', async () => {
  const h = await setup();
  try {
    assert.deepEqual(h.agent.tools.registrations, EXPECTED_TOOLS);
    assert.equal(h.agent.tools.definitions.size, 11);

    // 同一 Agent 重复收到 agent/created 不重复注册。
    await h.host.ctx.emit('agent/created', { agent: h.agent });
    assert.deepEqual(h.agent.tools.registrations, EXPECTED_TOOLS);

    // 同一会话的第二个 Agent：各自注册工具，共享会话任务。
    const agent2 = await h.host.createAgent({ sessionId: 'sess-1', cwd: h.cwd });
    assert.deepEqual(agent2.tools.registrations, EXPECTED_TOOLS);
    assert.equal(agent2.tools.definitions.size, 11);

    // 实时 cwd：注册后切换会话工作目录，相对路径按新目录解析。
    const moved = path.join(h.root, 'moved');
    await mkdir(moved, { recursive: true });
    const movedPptx = path.join(moved, 'moved.pptx');
    await writeFile(movedPptx, 'moved-pptx-bytes');
    h.agent.session.header.cwd = moved;
    const opened = await h.host.runTool(h.agent, 'officecli_open', {
      path: 'moved.pptx',
      mode: 'read',
    });
    assert.equal(opened.isError, false, opened.text);
    assert.equal(opened.value.taskId.length > 0, true);
    assert.equal(h.tasks.list('sess-1').length, 1);

    // 先离开一个使用者：只卸载其工具，不回收会话任务。
    await h.host.disposeAgent(agent2);
    assert.equal(agent2.tools.definitions.size, 0);
    assert.equal(h.tasks.list('sess-1').length, 1);

    // 最后一个使用者离开：卸载工具并关闭会话清理任务。
    await h.host.disposeAgent(h.agent);
    assert.equal(h.agent.tools.definitions.size, 0);
    assert.equal(h.tasks.list('sess-1').length, 0);
    assert.equal(existsSync(movedPptx), true);
  } finally {
    await cleanup(h);
  }
});

test('插件卸载释放监听器、工具注册与会话任务', async () => {
  const h = await setup();
  try {
    const task = await openTask(h, h.agent, h.pptx, 'edit');
    assert.equal(h.tasks.list('sess-1').length, 1);
    assert.equal(task.length > 0, true);
    assert.ok(h.host.listenerCount('tools/pre-execute') >= 1);
    assert.ok(h.host.listenerCount('agent/created') >= 1);
    assert.ok(h.host.listenerCount('agent/disposed') >= 1);

    await h.host.unload();
    assert.equal(h.host.listenerCount('tools/pre-execute'), 0);
    assert.equal(h.host.listenerCount('agent/created'), 0);
    assert.equal(h.host.listenerCount('agent/disposed'), 0);
    assert.equal(h.agent.tools.definitions.size, 0);
    assert.equal(h.tasks.list('sess-1').length, 0);
  } finally {
    await cleanup(h);
  }
});

test('沙箱策略缺失时拒绝写入，不产生编辑任务', async () => {
  const h = await setup({ sandboxPolicy: null });
  try {
    const opened = await h.host.runTool(h.agent, 'officecli_open', { path: h.pptx, mode: 'edit' });
    assert.equal(opened.isError, true, opened.text);
    assert.equal(h.tasks.list('sess-1').length, 0);
    assert.equal(await readFile(h.pptx, 'utf8'), 'pptx-source-bytes');
  } finally {
    await cleanup(h);
  }
});

test('read-only 策略拒绝编辑但允许读取', async () => {
  const h = await setup({
    sandboxPolicy: {
      resolve: () => ({ mode: 'read-only' }),
    },
  });
  try {
    const edited = await h.host.runTool(h.agent, 'officecli_open', { path: h.pptx, mode: 'edit' });
    assert.equal(edited.isError, true, edited.text);
    assert.equal(h.tasks.list('sess-1').length, 0);
    const read = await openTask(h, h.agent, h.pptx, 'read');
    assert.ok(read.length > 0);
  } finally {
    await cleanup(h);
  }
});

test('workspace-write 策略拒绝根外编辑、允许根内编辑', async () => {
  const h = await setup();
  try {
    const outsideDir = path.join(h.root, 'elsewhere');
    const outside = path.join(outsideDir, 'outside.pptx');
    await mkdir(outsideDir, { recursive: true });
    await writeFile(outside, 'pptx-source-bytes');
    const denied = await h.host.runTool(h.agent, 'officecli_open', { path: outside, mode: 'edit' });
    assert.equal(denied.isError, true, denied.text);
    assert.equal(h.tasks.list('sess-1').length, 0);
    const inside = await openTask(h, h.agent, h.pptx, 'edit');
    assert.ok(inside.length > 0);
    assert.equal(h.tasks.list('sess-1').length, 1);
  } finally {
    await cleanup(h);
  }
});

test('沙箱策略实时生效：切换后下一次调用按新策略判定', async () => {
  let mode = 'read-only';
  const h = await setup({
    sandboxPolicy: {
      resolve: ({ session }) => ({ mode, workspaceRoot: session.header.cwd }),
    },
  });
  try {
    const denied = await h.host.runTool(h.agent, 'officecli_open', { path: h.pptx, mode: 'edit' });
    assert.equal(denied.isError, true, denied.text);
    mode = 'workspace-write';
    const allowed = await openTask(h, h.agent, h.pptx, 'edit');
    assert.ok(allowed.length > 0);
    mode = 'read-only';
    const deniedAgain = await h.host.runTool(h.agent, 'officecli_open', {
      path: h.pptx,
      mode: 'edit',
    });
    assert.equal(deniedAgain.isError, true, deniedAgain.text);
    const deniedCheckpoint = await h.host.runTool(h.agent, 'officecli_checkpoint', {
      task: allowed,
    });
    assert.equal(deniedCheckpoint.isError, true, deniedCheckpoint.text);
  } finally {
    await cleanup(h);
  }
});

test('替换预审批：授权后复核源文件与草稿真实路径，重定向时拒绝且不弹审批', async () => {
  const h = await setup();
  let junction;
  try {
    const task = await openTask(h, h.agent, h.pptx, 'edit');
    const opened = await h.host.runTool(h.agent, 'officecli_list', {});
    const row = opened.value.tasks.find((item) => item.taskId === task);
    const draftDir = path.join(row.workspaceDir, 'draft');
    const movedDraft = path.join(row.workspaceDir, 'draft-moved');
    const outDraft = path.join(h.root, 'outside-draft');
    await mkdir(outDraft, { recursive: true });
    await writeFile(path.join(outDraft, 'slides.pptx'), 'outside-draft-bytes');

    let linked = true;
    try {
      await rename(draftDir, movedDraft);
      await symlink(outDraft, draftDir, process.platform === 'win32' ? 'junction' : 'dir');
      junction = draftDir;
    } catch {
      linked = false;
    }
    if (!linked) return;

    const beforeRequests = h.host.approval.state.requests.length;
    const denied = await h.host.runTool(h.agent, 'officecli_replace', { task, confirm: true });
    assert.equal(denied.isError, true, denied.text);
    assert.match(denied.text, /重定向|链接|联接|真实路径/);
    assert.equal(
      h.host.approval.state.requests.length,
      beforeRequests,
      '草稿路径重定向时不得弹审批',
    );
    assert.equal(h.recycleCalls.length, 0, '不得回收原件');
    assert.equal(await readFile(h.pptx, 'utf8'), 'pptx-source-bytes');
  } finally {
    if (junction) await rmdir(junction).catch(() => undefined);
    await cleanup(h);
  }
});

test('替换预审批：源文件祖先换目录联接时拒绝且不弹审批', async () => {
  const h = await setup();
  let junction;
  try {
    const task = await openTask(h, h.agent, h.pptx, 'edit');
    const outside = path.join(h.root, 'outside-src');
    await mkdir(outside, { recursive: true });
    await writeFile(path.join(outside, 'slides.pptx'), 'outside-source-bytes');
    let linked = true;
    try {
      await rename(h.cwd, `${h.cwd}-moved`);
      await symlink(outside, h.cwd, process.platform === 'win32' ? 'junction' : 'dir');
      junction = h.cwd;
    } catch {
      linked = false;
    }
    if (!linked) return;

    const beforeRequests = h.host.approval.state.requests.length;
    const denied = await h.host.runTool(h.agent, 'officecli_replace', { task, confirm: true });
    assert.equal(denied.isError, true, denied.text);
    assert.match(denied.text, /重定向|链接|联接|真实路径/);
    assert.equal(
      h.host.approval.state.requests.length,
      beforeRequests,
      '源文件路径重定向时不得弹审批',
    );
    assert.equal(h.recycleCalls.length, 0, '不得回收原件');
  } finally {
    if (junction) await rmdir(junction).catch(() => undefined);
    await cleanup(h);
  }
});

test('替换预审批：路径授权后、弹审批前核验台账，损坏/身份不符时拒绝且不生成票据', async () => {
  for (const kind of ['corrupt', 'mismatch', 'missing']) {
    const h = await setup();
    try {
      const task = await openTask(h, h.agent, h.pptx, 'edit');
      const summary = await h.tasks.getTask('sess-1', task);
      const ledgerPath = path.join(summary.workspaceDir, '.officecli-task.json');
      const validLedger = await readFile(ledgerPath, 'utf8');
      if (kind === 'missing') {
        await rm(ledgerPath, { force: true });
      } else if (kind === 'corrupt') {
        await writeFile(ledgerPath, '{broken-ledger');
      } else {
        const ledger = JSON.parse(validLedger);
        ledger.taskId = `${ledger.taskId}-other`;
        await writeFile(ledgerPath, `${JSON.stringify(ledger, null, 2)}\n`);
      }

      const callId = `call-ledger-${kind}`;
      const beforeRequests = h.host.approval.state.requests.length;
      const denied = await h.host.runTool(
        h.agent,
        'officecli_replace',
        { task, confirm: true },
        { callId },
      );
      assert.equal(denied.isError, true, `${kind} 应拒绝`);
      assert.equal(denied.denied, true, `${kind} 应由 pre-execute 拒绝`);
      assert.match(denied.text, /台账/, `${kind} 应说明台账问题`);
      assert.equal(h.host.approval.state.requests.length, beforeRequests, `${kind} 不得弹出审批`);
      assert.equal(h.recycleCalls.length, 0, `${kind} 不得回收原件`);
      assert.equal(await readFile(h.pptx, 'utf8'), 'pptx-source-bytes');

      // 恢复有效台账后，以同一执行身份直接执行工具：失败的预审批不得留下授权票据。
      await writeFile(ledgerPath, validLedger);
      const def = h.agent.tools.definitions.get('officecli_replace');
      await assert.rejects(
        () =>
          def.execute(
            { task, confirm: true },
            { agent: h.agent, callId, signal: new AbortController().signal },
          ),
        (err) => err.code === 'approval-denied' || err.code === 'approval-required',
        `${kind} 不得生成授权票据`,
      );
      assert.equal(h.recycleCalls.length, 0);
    } finally {
      await cleanup(h);
    }
  }

  // 路径授权期间台账被换坏：授权必须先发生，随后读取台账并拒绝，不能弹审批或留票据。
  const h = await setup();
  try {
    const task = await openTask(h, h.agent, h.pptx, 'edit');
    const summary = await h.tasks.getTask('sess-1', task);
    const ledgerPath = path.join(summary.workspaceDir, '.officecli-task.json');
    const validLedger = await readFile(ledgerPath, 'utf8');
    const authCalls = [];
    h.deps.authorize = async (filePath, action) => {
      authCalls.push({ filePath, action });
      await writeFile(ledgerPath, '{broken-after-authorize');
    };

    const callId = 'call-ledger-after-authorize';
    const beforeRequests = h.host.approval.state.requests.length;
    const denied = await h.host.runTool(
      h.agent,
      'officecli_replace',
      { task, confirm: true },
      { callId },
    );
    assert.deepEqual(
      authCalls,
      [{ filePath: h.pptx, action: 'replace' }],
      '台账核验必须发生在路径授权之后',
    );
    assert.equal(denied.isError, true);
    assert.equal(denied.denied, true);
    assert.match(denied.text, /台账/);
    assert.equal(h.host.approval.state.requests.length, beforeRequests);
    assert.equal(h.recycleCalls.length, 0);
    assert.equal(await readFile(h.pptx, 'utf8'), 'pptx-source-bytes');

    await writeFile(ledgerPath, validLedger);
    const def = h.agent.tools.definitions.get('officecli_replace');
    await assert.rejects(
      () =>
        def.execute(
          { task, confirm: true },
          { agent: h.agent, callId, signal: new AbortController().signal },
        ),
      (err) => err.code === 'approval-denied' || err.code === 'approval-required',
    );
    assert.equal(h.recycleCalls.length, 0);
  } finally {
    await cleanup(h);
  }
});
