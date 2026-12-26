// T14：编辑与执行主链路——有损覆盖所有入口门禁、整批事务/重定位、纯样式与三格式普通操作。
import test from 'node:test';
import assert from 'node:assert/strict';
import { indexDocx } from '../lib/src/core/docx/index.js';
import { edit, exec } from '../lib/src/core/edit.js';
import { sha256File } from '../lib/src/core/paths.js';
import { createFakeTaskContext } from './fixtures/task.mjs';
import { setupEditorEnv, editorFixtureDocument, EDITOR_W_NS } from './fixtures/editor.mjs';

async function setup(options = {}, envOptions = {}) {
  const fx = editorFixtureDocument();
  const env = await setupEditorEnv({
    documentXml: fx.documentXml,
    queryNodes: fx.queryNodes,
    options,
    ...envOptions,
  });
  env.ctx = createFakeTaskContext({ sessionId: 'sess-1', cwd: env.root });
  env.fx = fx;
  return env;
}

const lossyPath = '/body/p[2]/oMath[1]';
const lossless1 = '/body/p[3]/oMath[1]';
const lossless2 = '/body/p[3]/oMath[2]';

test('任何入口均不能静默覆盖有损公式', async () => {
  const env = await setup();
  try {
    const before = await sha256File(env.task.workFile);
    const attempts = [
      () => edit(env.ctx, env.task, [{ op: 'set_equation', path: lossyPath, latex: 'x+y>0' }]),
      () => edit(env.ctx, env.task, [{ op: 'set', path: lossyPath, props: { formula: 'x+y>0' } }]),
      () =>
        exec(env.ctx, env.task, {
          task: env.task.taskId,
          verb: 'batch',
          batchItems: [{ command: 'set', path: lossyPath, props: { formula: 'x+y>0' } }],
        }),
      () =>
        edit(env.ctx, env.task, [{ op: 'set', path: '/body/p[2]', props: { text: '改写段落' } }]),
      () =>
        exec(env.ctx, env.task, {
          task: env.task.taskId,
          verb: 'raw-set',
          args: [
            '/document',
            '--xpath',
            '/w:document/w:body/w:p[2]',
            '--action',
            'replace',
            '--xml',
            `<w:p xmlns:w="${EDITOR_W_NS}"><w:r><w:t>删掉公式</w:t></w:r></w:p>`,
          ],
        }),
    ];
    for (const attempt of attempts) {
      await assert.rejects(attempt(), (e) => e.code === 'lossy-overwrite');
      assert.equal(await sha256File(env.task.workFile), before);
      assert.equal(env.state.targetBatches.length, 0, '拒绝后不得发起任何目标写入批处理');
    }
  } finally {
    await env.cleanup();
  }
});

test('前插段后按原始身份改第二个同文公式；锚点冲突与整批回滚', async () => {
  const env = await setup();
  try {
    const res = await edit(env.ctx, env.task, [
      {
        op: 'add',
        parent: '/body',
        before: '/body/p[1]',
        type: 'paragraph',
        props: { text: '前插段' },
      },
      { op: 'set_equation', path: lossless2, latex: 'y>0' },
    ]);
    assert.equal(res.exitCode, 0);

    const idx = await indexDocx(env.task);
    assert.deepEqual(
      idx.equations.map((e) => e.path),
      ['/body/p[3]/oMath[1]', '/body/p[4]/oMath[1]', '/body/p[4]/oMath[2]'],
    );
    assert.ok(idx.equations[0].omml.includes('<m:box>'));
    const firstSame = idx.equations[1];
    const secondSame = idx.equations[2];
    assert.ok(firstSame.omml.includes('x&gt;0'), '第一个同文公式应保持不变');
    assert.equal(firstSame.omml.includes('y&gt;0'), false);
    assert.ok(secondSame.omml.includes('y&gt;0'), '第二个同文公式应被修改');
    const firstBlock = idx.blocks[0];
    assert.equal(firstBlock.path, '/body/p[1]');
    assert.equal(firstBlock.segments.map((s) => s.text).join(''), '前插段');

    // 锚点冲突：拒绝且不改变草稿哈希。
    const afterSuccess = await sha256File(env.task.workFile);
    await assert.rejects(
      edit(env.ctx, env.task, [
        {
          op: 'add_equation',
          parent: '/body',
          latex: 'a',
          before: '/body/p[1]',
          after: '/body/p[2]',
        },
      ]),
      (e) => e.code === 'anchor-conflict',
    );
    assert.equal(await sha256File(env.task.workFile), afterSuccess);
  } finally {
    await env.cleanup();
  }
});

test('批处理中途失败整批回滚并恢复草稿哈希', async () => {
  const env = await setup({ failBatchAt: 1 });
  try {
    const before = await sha256File(env.task.workFile);
    await assert.rejects(
      edit(env.ctx, env.task, [
        { op: 'set_equation', path: lossless1, latex: 'a=1' },
        { op: 'set_equation', path: lossless2, latex: 'b=2' },
      ]),
    );
    assert.equal(await sha256File(env.task.workFile), before);
    const idx = await indexDocx(env.task);
    assert.ok(idx.equations[1].omml.includes('x&gt;0'));
    assert.ok(idx.equations[2].omml.includes('x&gt;0'));
  } finally {
    await env.cleanup();
  }
});

test('旧告警保留而新增损坏回滚；失败草稿哈希不变', async () => {
  const legacy = await setup({ validateWarnings: [['legacy-warning'], ['legacy-warning']] });
  try {
    const res = await edit(legacy.ctx, legacy.task, [
      { op: 'set', path: '/body/p[4]', props: { text: '新文字' } },
    ]);
    assert.equal(res.exitCode, 0);
    const idx = await indexDocx(legacy.task);
    assert.equal(idx.blocks[3].segments.map((s) => s.text).join(''), '新文字');
  } finally {
    await legacy.cleanup();
  }

  const damaged = await setup({
    validateWarnings: [['legacy-warning'], ['legacy-warning', 'new-damage']],
  });
  try {
    const before = await sha256File(damaged.task.workFile);
    await assert.rejects(
      edit(damaged.ctx, damaged.task, [
        { op: 'set', path: '/body/p[4]', props: { text: '新文字' } },
      ]),
      (e) => e.code === 'mutation-warning',
    );
    assert.equal(await sha256File(damaged.task.workFile), before);
  } finally {
    await damaged.cleanup();
  }
});

test('纯样式编辑、允许的有损替换、OMML 修改与添加删除公式', async () => {
  const env = await setup();
  try {
    await edit(env.ctx, env.task, [
      { op: 'set_equation', path: lossyPath, mathFont: 'Times New Roman', fontSizePt: 14 },
    ]);
    let idx = await indexDocx(env.task);
    let eq = idx.equations.find((e) => e.path === lossyPath);
    assert.ok(eq);
    assert.ok(eq.omml.includes('<m:box>'));
    assert.ok(eq.omml.includes('w:ascii="Times New Roman"'));
    assert.ok(eq.omml.includes('w:val="28"'));
    assert.ok(eq.omml.includes('w:val="C00000"'));

    await edit(env.ctx, env.task, [
      { op: 'set_equation', path: lossyPath, latex: 'z=9', allowLossyOverwrite: true },
    ]);
    idx = await indexDocx(env.task);
    eq = idx.equations.find((e) => e.path === lossyPath);
    assert.ok(eq);
    assert.equal(eq.omml.includes('<m:box>'), false);
    assert.match(eq.omml, /<m:t[^>]*>z=9<\/m:t>/);
    assert.ok(eq.omml.includes('w:ascii="Times New Roman"'));
    assert.ok(eq.omml.includes('w:val="28"'));
    assert.ok(eq.omml.includes('w:val="C00000"'));

    await edit(env.ctx, env.task, [
      {
        op: 'set_equation',
        path: lossyPath,
        omml: `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:box><m:boxPr/><m:e><m:r><m:t>keep</m:t></m:r></m:e></m:box></m:oMath>`,
      },
    ]);
    idx = await indexDocx(env.task);
    eq = idx.equations.find((e) => e.path === lossyPath);
    assert.ok(eq.omml.includes('<m:box>'));
    assert.ok(eq.omml.includes('keep'));

    await edit(env.ctx, env.task, [
      { op: 'add_equation', parent: '/body/p[1]', latex: 'q=1' },
      { op: 'add_equation', parent: '/body', latex: 'E=mc^2', align: 'center' },
    ]);
    idx = await indexDocx(env.task);
    const inlineAdded = idx.equations.find((e) => e.path === '/body/p[1]/oMath[1]');
    assert.ok(inlineAdded);
    assert.equal(inlineAdded.mode, 'inline');
    assert.match(inlineAdded.omml, /<m:t[^>]*>q=1<\/m:t>/);
    assert.ok(inlineAdded.omml.includes('w:ascii="Cambria Math"'));
    const displayAdded = idx.equations.find((e) => e.mode === 'display');
    assert.ok(displayAdded);
    assert.equal(displayAdded.path, '/body/oMathPara[1]');
    assert.match(displayAdded.omml, /<m:jc[^>]*m:val="center"/);
    assert.match(displayAdded.omml, /<m:t[^>]*>E=mc\^2<\/m:t>/);

    await edit(env.ctx, env.task, [{ op: 'remove_equation', path: displayAdded.path }]);
    idx = await indexDocx(env.task);
    assert.equal(
      idx.equations.some((e) => e.mode === 'display'),
      false,
    );

    await edit(env.ctx, env.task, [{ op: 'set', path: '/body/p[4]', props: { text: '新文字' } }]);
    idx = await indexDocx(env.task);
    assert.equal(idx.blocks[3].segments.map((s) => s.text).join(''), '新文字');
  } finally {
    await env.cleanup();
  }
});

test('exec 只读不进写事务；普通 raw-set 与三格式普通操作通过', async () => {
  const env = await setup();
  try {
    const before = await sha256File(env.task.workFile);
    const readRes = await exec(env.ctx, env.task, {
      task: env.task.taskId,
      verb: 'query',
      args: ['equation'],
    });
    assert.equal(readRes.exitCode, 0);
    assert.equal(env.state.targetBatches.length, 0);
    assert.equal(await sha256File(env.task.workFile), before);

    const rawRes = await exec(env.ctx, env.task, {
      task: env.task.taskId,
      verb: 'raw-set',
      args: [
        '/document',
        '--xpath',
        '/w:document/w:body/w:p[4]',
        '--action',
        'replace',
        '--xml',
        `<w:p xmlns:w="${EDITOR_W_NS}"><w:r><w:t xml:space="preserve">原始替换</w:t></w:r></w:p>`,
      ],
    });
    assert.equal(rawRes.exitCode, 0);
    const idx = await indexDocx(env.task);
    assert.equal(idx.blocks[3].segments.map((s) => s.text).join(''), '原始替换');

    const batchRes = await exec(env.ctx, env.task, {
      task: env.task.taskId,
      verb: 'batch',
      batchItems: [{ command: 'set', path: '/body/p[1]', props: { text: '批改' } }],
    });
    assert.equal(batchRes.exitCode, 0);
    const idx2 = await indexDocx(env.task);
    assert.equal(idx2.blocks[0].segments.map((s) => s.text).join(''), '批改');
  } finally {
    await env.cleanup();
  }

  const pptx = await setup({ noopWrites: true }, { format: 'pptx' });
  try {
    const res = await edit(pptx.ctx, pptx.task, [
      { op: 'set', path: '/slide[1]', props: { title: 'T' } },
    ]);
    assert.equal(res.exitCode, 0);
  } finally {
    await pptx.cleanup();
  }

  const xlsx = await setup({ noopWrites: true }, { format: 'xlsx' });
  try {
    const res = await exec(xlsx.ctx, xlsx.task, {
      task: xlsx.task.taskId,
      verb: 'batch',
      batchItems: [{ command: 'set', path: '/Sheet1/A1', props: { value: '1' } }],
    });
    assert.equal(res.exitCode, 0);
  } finally {
    await xlsx.cleanup();
  }
});
