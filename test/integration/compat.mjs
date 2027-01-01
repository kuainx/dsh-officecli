import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { createRuntime } from '../../lib/src/core/runtime.js';
import { createTasks } from '../../lib/src/core/tasks.js';
import { createTools } from '../../lib/src/core/tools.js';
import { inspectCompat, stageCompatFixture } from '../fixtures/compat.mjs';
import { sha256File } from '../fixtures/documents.mjs';

// Independent test oracle: compare all observed fields, allowing only documented aliases.
function semantic(snapshot) {
  const directions = new Map([
    ['btLr', 'lr'],
    ['lrTb', 'tb'],
    ['lrTbV', 'tbV'],
    ['tbLrV', 'lrV'],
    ['tbRl', 'rl'],
    ['tbRlV', 'rlV'],
  ]);
  const edge = (value) => (value === 'left' ? 'start' : value === 'right' ? 'end' : value);
  for (const p of [
    ...snapshot.document.paragraphs.map((x) => x.paragraph),
    ...snapshot.styles.styles.map((x) => x.pPr),
    snapshot.styles.docDefaults?.paragraph,
  ]) {
    if (!p) continue;
    if (p.textDirection) p.textDirection = directions.get(p.textDirection) ?? p.textDirection;
    if (p.jc) p.jc = edge(p.jc);
    for (const tab of p.tabs ?? []) tab.val = edge(tab.val);
    for (const [old, modern] of [
      ['left', 'start'],
      ['right', 'end'],
      ['leftChars', 'startChars'],
      ['rightChars', 'endChars'],
    ]) {
      if (p.ind && Object.hasOwn(p.ind, old) && !Object.hasOwn(p.ind, modern)) {
        p.ind[modern] = p.ind[old];
        delete p.ind[old];
      }
    }
  }
  return snapshot;
}

async function exercise(call, staged, mode) {
  const { taskId: task, workspaceDir } = await call('open', { path: staged.path, mode: 'edit' });
  const file = path.join(workspaceDir, 'draft', staged.name);
  const baseline = semantic(await inspectCompat(staged.path));
  const target = '/body/p[1]/r[1]';
  const next = '兼容验证';
  const set = { path: target, props: { text: next } };
  const styles = (action, opts = {}) =>
    call('styles', { task, action, id: 'CompatProbe', ...opts });
  const start = performance.now();
  try {
    const [cp] = (await call('checkpoint', { task, action: 'create' })).checkpoints;
    const restore = async () => {
      await call('checkpoint', { task, action: 'restore', version: cp.version });
      assert.equal(await sha256File(file), staged.sha256);
    };
    const edit = () => call('edit', { task, operations: [{ op: 'set', ...set }] });
    const create = () => styles('create', { name: '兼容测试', type: 'character' });
    if (mode === 'conflict') {
      await assert.rejects(create, (e) => e.code === 'write-unverified');
      assert.equal(await sha256File(file), staged.sha256);
      return;
    }
    const expected = structuredClone(baseline);
    expected.document.paragraphs[0].text = next;
    expected.document.paragraphs[0].runs[0].text = next;
    const verify = async (source = file) =>
      assert.deepEqual(semantic(await inspectCompat(source)), expected);
    if (mode === 'new') {
      // Each entry must survive the very first save, not benefit from an earlier repair.
      for (const req of [
        { verb: 'set', args: [target, '--prop', `text=${next}`] },
        { verb: 'batch', batchItems: [{ command: 'set', ...set }] },
        {
          verb: 'raw-set',
          args: [
            '/document',
            '--xpath',
            '/w:document/w:body/w:p[1]/w:r[1]/w:t[1]',
            '--action',
            'replace',
            '--xml',
            `<w:t xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${next}</w:t>`,
          ],
        },
      ]) {
        await call('exec', { task, ...req });
        await verify();
        await restore();
      }
      await styles('update', { id: 'Case2', run: { color: '#663399' } });
      await styles('copy', { id: 'Case2', newId: 'CaseCopy', name: '方向样式副本' });
      const copied = semantic(await inspectCompat(file));
      for (const id of ['Case2', 'CaseCopy']) {
        assert.deepEqual(
          copied.styles.styles.find((s) => s.id === id).pPr,
          baseline.styles.styles.find((s) => s.id === 'Case2').pPr,
        );
      }
      await restore();
      await call('edit', { task, operations: [{ op: 'remove', path: '/body/p[1]' }] });
      const shifted = semantic(await inspectCompat(file));
      assert.deepEqual(
        shifted.document.paragraphs.map((p) => p.paragraph),
        baseline.document.paragraphs.slice(1).map((p) => p.paragraph),
      );
      await restore();
      await create();
      await styles('remove');
      assert.deepEqual(semantic(await inspectCompat(file)), baseline);
      await restore();
    }
    await edit();
    await verify();
    await create();
    await styles('update', { run: { color: '#663399' } });
    await styles('copy', { newId: 'CompatCopy', name: '兼容副本' });
    await styles('remove', { id: 'CompatCopy' });
    await styles('remove');
    await verify();
    const delivered = await call('deliver', { task, fileName: `${mode}-out.docx` });
    await verify(delivered.path);
    const read = await call('open', { path: delivered.path, mode: 'read' });
    try {
      assert.equal(read.sourceSha256, delivered.sha256);
    } finally {
      await call('close', { task: read.taskId });
    }
    await restore();
  } finally {
    await call('close', { task, discard: true });
    assert.equal(await sha256File(staged.path), staged.sha256);
  }
  console.log(mode, 'OK', Math.round(performance.now() - start), 'ms');
}

if (!process.env.OFFICECLI_BIN) throw new Error('OFFICECLI_BIN is required');
for (const bin of [process.env.OFFICECLI_BIN, process.env.OFFICECLI_ALT_BIN].filter(Boolean)) {
  const cwd = await mkdtemp(path.resolve(process.env.OFFICECLI_SMOKE_TMP || tmpdir(), 'compat-'));
  try {
    const binary = await createRuntime(cwd).resolve('mcp', bin);
    console.log('OfficeCLI', binary.version);
    const runtime = {
      home: cwd,
      resolve: async () => binary,
      status: async () => ({ settings: { cleanupMode: 'auto' } }),
    };
    const ctx = {
      cwd,
      home: cwd,
      runtime,
      sessionId: 'compat',
      entry: 'mcp',
      authorize: async () => {},
    };
    const tools = new Map(createTools(createTasks()).map((t) => [t.name, t]));
    const call = async (name, args) =>
      (await tools.get(`officecli_${name}`).execute(ctx, args)).data;
    for (const mode of ['new', 'old', 'mixed', 'conflict']) {
      await exercise(call, await stageCompatFixture(`${mode}.docx`, cwd), mode);
      if (mode === 'conflict') console.log('conflict rejected without changes');
    }
  } finally {
    await rm(cwd, { recursive: true, force: true });
  }
}
