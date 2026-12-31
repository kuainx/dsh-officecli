// T14：编辑与执行主链路——有损覆盖所有入口门禁、整批事务/重定位、纯样式与三格式普通操作。
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile, writeFile } from 'node:fs/promises';
import { indexDocx } from '../lib/src/core/docx/index.js';
import { edit, exec } from '../lib/src/core/edit.js';
import { sha256File } from '../lib/src/core/paths.js';
import { createFakeTaskContext } from './fixtures/task.mjs';
import {
  setupEditorEnv,
  editorFixtureDocument,
  EDITOR_W_NS,
  EDITOR_M_NS,
} from './fixtures/editor.mjs';
import { REL_TYPE, partXml } from './fixtures/docx.mjs';

const insertBeforeP2 = (text) => ({
  op: 'add',
  parent: '/body',
  before: '/body/p[2]',
  type: 'paragraph',
  props: { text },
});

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

test('公式重建期间外部保存草稿：取消或继续均不覆盖外部内容', async () => {
  for (const cancel of [true, false]) {
    const env = await setup();
    const controller = new AbortController();
    const batch = env.cli.runBatch;
    try {
      env.cli.runBatch = async (file, items, signal) => {
        assert.notEqual(file, env.workFile);
        assert.equal(signal, controller.signal);
        const result = await batch(file, items, signal);
        await writeFile(env.workFile, 'external-save');
        if (cancel) controller.abort();
        return result;
      };
      await assert.rejects(
        edit({ ...env.ctx, signal: controller.signal }, env.task, [
          { op: 'add_equation', parent: '/body/p[1]', latex: 'q=1' },
        ]),
        { code: cancel ? 'aborted' : 'draft-changed' },
      );
      assert.equal(env.state.targetBatches.length, 0);
      assert.equal(await readFile(env.workFile, 'utf8'), 'external-save');
    } finally {
      await env.cleanup();
    }
  }
});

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

/** X = 原 p[2] 的单个有损 box 公式；Y = 原 p[3] 的单个普通公式（由双同文压成单公式）。 */
async function setupXY(options = {}) {
  const base = editorFixtureDocument();
  return await setup(options, {
    documentXml: base.documentXml.replace(base.simpleOmml.repeat(2), base.simpleOmml),
    queryNodes: base.queryNodes.slice(0, 2),
  });
}

for (const n of [1, 2]) {
  for (const kind of ['remove', 'remove_equation']) {
    test(`${n} 次前插后通用/专用删除按原始身份命中 X（${kind}）并保留 Y`, async () => {
      const env = await setupXY();
      try {
        const before = await indexDocx(env.task);
        const x = before.equations[0];
        const y = before.equations[1];
        assert.equal(x.path, '/body/p[2]/oMath[1]');
        assert.ok(x.omml.includes('<m:box>'));
        assert.equal(y.path, '/body/p[3]/oMath[1]');

        const ops = [
          ...Array.from({ length: n }, (_, i) => insertBeforeP2(`前插${i}`)),
          { op: kind, path: x.path },
        ];
        const res = await edit(env.ctx, env.task, ops);
        assert.equal(res.exitCode, 0);

        const items = env.state.targetBatches[0].items;
        const removal = items.find((i) => i.command === 'raw-set' && i.action === 'remove');
        assert.ok(removal, '删除必须落到受控 raw-set');
        assert.equal(removal.xpath, `/w:document/w:body/w:p[${2 + n}]/m:oMath[1]`);

        const idx = await indexDocx(env.task);
        assert.equal(idx.equations.length, 1);
        assert.equal(idx.equations[0].path, `/body/p[${3 + n}]/oMath[1]`);
        assert.equal(idx.equations[0].omml, y.omml, '未修改的 Y 必须逐字节保留');
      } finally {
        await env.cleanup();
      }
    });
  }
}

test('等价 XPath 不能删除含公式父段', async () => {
  const env = await setupXY();
  try {
    const before = await sha256File(env.task.workFile);
    const paraId = /w14:paraId="([^"]+)"/.exec(env.fx.documentXml);
    assert.ok(paraId);
    for (const item of [
      { xp: '/w:document[1]/w:body[1]/w:p[2]', code: 'lossy-overwrite' },
      { xp: `/w:document/w:body/w:p[@w14:paraId="${paraId[1]}"]`, code: 'tool-denied' },
      { xp: '/w:document/w:body/w:p', code: 'tool-denied' },
    ]) {
      await assert.rejects(
        exec(env.ctx, env.task, {
          task: env.task.taskId,
          verb: 'raw-set',
          args: ['/document', '--xpath', item.xp, '--action', 'remove'],
        }),
        (e) => e.code === item.code,
        `XPath ${item.xp} 必须以 ${item.code} 拒绝`,
      );
      assert.equal(await sha256File(env.task.workFile), before);
      assert.equal(
        env.state.commandCalls.some((c) => c.verb === 'raw-set'),
        false,
        '拒绝后不得调用 raw-set',
      );
    }
  } finally {
    await env.cleanup();
  }
});

test('普通 raw-set 删前段按预测位移保留全部公式', async () => {
  const env = await setup();
  try {
    const before = await indexDocx(env.task);
    const res = await exec(env.ctx, env.task, {
      task: env.task.taskId,
      verb: 'raw-set',
      args: ['/document', '--xpath', '/w:document/w:body/w:p[1]', '--action', 'remove'],
    });
    assert.equal(res.exitCode, 0);
    const after = await indexDocx(env.task);
    assert.equal(after.equations.length, before.equations.length);
    assert.deepEqual(
      after.equations.map((e) => e.omml),
      before.equations.map((e) => e.omml),
      '删前段后原公式顺序与完整 OMML 必须保留',
    );
    assert.deepEqual(
      after.equations.map((e) => e.path),
      before.equations.map((e) =>
        e.path.replace(/^\/body\/p\[(\d+)\]/, (_, n) => `/body/p[${Number(n) - 1}]`),
      ),
    );
  } finally {
    await env.cleanup();
  }
});

test('普通 raw-set 前插首段按预测位移保留全部公式', async () => {
  const env = await setup();
  try {
    const before = await indexDocx(env.task);
    const res = await exec(env.ctx, env.task, {
      task: env.task.taskId,
      verb: 'raw-set',
      args: [
        '/document',
        '--xpath',
        '/w:document/w:body/w:p[1]',
        '--action',
        'insertbefore',
        '--xml',
        `<w:p xmlns:w="${EDITOR_W_NS}"><w:r><w:t>插前</w:t></w:r></w:p>`,
      ],
    });
    assert.equal(res.exitCode, 0);
    const after = await indexDocx(env.task);
    assert.deepEqual(
      after.equations.map((e) => e.omml),
      before.equations.map((e) => e.omml),
    );
    assert.deepEqual(
      after.equations.map((e) => e.path),
      before.equations.map((e) =>
        e.path.replace(/^\/body\/p\[(\d+)\]/, (_, n) => `/body/p[${Number(n) + 1}]`),
      ),
    );
  } finally {
    await env.cleanup();
  }
});

for (const target of [
  { xp: '/w:document/w:body/w:p[1]/w:r[1]', paragraph: 1 },
  { xp: '/w:document/w:body/w:p[3]/w:r[1]', paragraph: 3 },
]) {
  for (const action of ['remove', 'replace']) {
    test(`raw-set ${action} 段内 w:r（${target.xp}）保留公式原位并实际改动文字`, async () => {
      const env = await setup();
      try {
        const before = await indexDocx(env.task);
        const args = ['/document', '--xpath', target.xp, '--action', action];
        if (action === 'replace') {
          args.push('--xml', `<w:r xmlns:w="${EDITOR_W_NS}"><w:t>替换文字</w:t></w:r>`);
        }
        const res = await exec(env.ctx, env.task, { task: env.task.taskId, verb: 'raw-set', args });
        assert.equal(res.exitCode, 0);
        const after = await indexDocx(env.task);
        assert.deepEqual(
          after.equations.map((e) => `${e.part}\u0000${e.xpath}\u0000${e.omml}`),
          before.equations.map((e) => `${e.part}\u0000${e.xpath}\u0000${e.omml}`),
          '公式部件、位置与完整 OMML 必须原位保留',
        );
        const block = after.blocks.find((b) => b.path === `/body/p[${target.paragraph}]`);
        assert.ok(block, '改动后的段落仍应可索引');
        const text = block.segments.map((s) => s.text ?? '').join('');
        assert.equal(
          text,
          action === 'replace' ? '替换文字' : '',
          '文字必须按 raw-set 动作实际变化',
        );
      } finally {
        await env.cleanup();
      }
    });
  }
}

for (const redirect of [
  { from: '/w:document/w:body/w:p[1]', to: '/w:document/w:body/w:p[4]' },
  { from: '/w:document/w:body/w:p[4]', to: '/w:document/w:body/w:p[1]' },
]) {
  test(`raw-set 前插被替身改到别的段时按预测位移拒绝并回滚（${redirect.from} → ${redirect.to}）`, async () => {
    const env = await setup({ rawSetRedirect: redirect });
    try {
      const before = await sha256File(env.task.workFile);
      const beforeIdx = await indexDocx(env.task);
      await assert.rejects(
        exec(env.ctx, env.task, {
          task: env.task.taskId,
          verb: 'raw-set',
          args: [
            '/document',
            '--xpath',
            redirect.from,
            '--action',
            'insertbefore',
            '--xml',
            `<w:p xmlns:w="${EDITOR_W_NS}"><w:r><w:t>误插</w:t></w:r></w:p>`,
          ],
        }),
        (e) => e.code === 'write-unverified',
      );
      assert.equal(await sha256File(env.task.workFile), before, '误插必须回滚草稿哈希');
      const afterIdx = await indexDocx(env.task);
      assert.deepEqual(
        afterIdx.equations.map((e) => e.omml),
        beforeIdx.equations.map((e) => e.omml),
      );
    } finally {
      await env.cleanup();
    }
  });
}

test('公式内相邻空书签不能保真时拒绝覆盖并保持哈希', async () => {
  const bookmarked =
    `<w:p w14:paraId="CCCC3333"><w:r><w:t xml:space="preserve">带书签：</w:t></w:r>` +
    `<m:oMath><w:bookmarkStart w:id="3" w:name="eq_mark"/><w:bookmarkEnd w:id="3"/><m:r><m:t>a=1</m:t></m:r></m:oMath></w:p>`;
  const base = editorFixtureDocument();
  const env = await setupEditorEnv({
    documentXml: base.documentXml.replace('</w:body>', `${bookmarked}</w:body>`),
    queryNodes: [...base.queryNodes, { path: '/body/p[5]/oMath[1]', mode: 'inline', text: 'a=1' }],
  });
  env.ctx = createFakeTaskContext({ sessionId: 'sess-1', cwd: env.root });
  try {
    const before = await sha256File(env.task.workFile);
    const beforeIdx = await indexDocx(env.task);
    await assert.rejects(
      edit(env.ctx, env.task, [{ op: 'set_equation', path: '/body/p[5]/oMath[1]', latex: 'b=2' }]),
      (e) => e.code === 'lossy-overwrite',
      '无法保留书签时必须显式拒绝覆盖',
    );
    assert.equal(await sha256File(env.task.workFile), before, '拒绝时草稿哈希不变');
    assert.equal(env.state.targetBatches.length, 0, '拒绝后不得发起目标写入');
    const afterIdx = await indexDocx(env.task);
    assert.equal(
      afterIdx.equations[afterIdx.equations.length - 1].omml,
      beforeIdx.equations[beforeIdx.equations.length - 1].omml,
      '拒绝后原公式（含书签标记）必须逐字节保留',
    );
  } finally {
    await env.cleanup();
  }
});

test('普通 raw-set 被替身误写到含公式段时写后验出并回滚哈希', async () => {
  const env = await setupXY({
    rawSetRedirect: {
      from: '/w:document/w:body/w:p[4]',
      to: '/w:document/w:body/w:p[2]',
    },
  });
  try {
    const before = await sha256File(env.task.workFile);
    const beforeIdx = await indexDocx(env.task);
    await assert.rejects(
      exec(env.ctx, env.task, {
        task: env.task.taskId,
        verb: 'raw-set',
        args: [
          '/document',
          '--xpath',
          '/w:document/w:body/w:p[4]',
          '--action',
          'replace',
          '--xml',
          `<w:p xmlns:w="${EDITOR_W_NS}"><w:r><w:t>误写目标</w:t></w:r></w:p>`,
        ],
      }),
      (e) => e.code === 'write-unverified',
    );
    assert.equal(await sha256File(env.task.workFile), before, '意外损坏公式必须回滚草稿哈希');
    const afterIdx = await indexDocx(env.task);
    assert.deepEqual(
      afterIdx.equations.map((e) => e.omml),
      beforeIdx.equations.map((e) => e.omml),
      '回滚后原公式必须完整保留',
    );
  } finally {
    await env.cleanup();
  }
});

test('raw-set 在末尾分节属性前插普通段不误报且公式不变', async () => {
  const base = editorFixtureDocument();
  const env = await setup(
    {},
    { documentXml: base.documentXml.replace('</w:body>', '<w:sectPr/></w:body>') },
  );
  try {
    const before = await indexDocx(env.task);
    const res = await exec(env.ctx, env.task, {
      task: env.task.taskId,
      verb: 'raw-set',
      args: [
        '/document',
        '--xpath',
        '/w:document/w:body/w:sectPr[1]',
        '--action',
        'insertbefore',
        '--xml',
        `<w:p xmlns:w="${EDITOR_W_NS}"><w:r><w:t>尾插段</w:t></w:r></w:p>`,
      ],
    });
    assert.equal(res.exitCode, 0);
    const after = await indexDocx(env.task);
    assert.deepEqual(
      after.equations.map((e) => `${e.part}\u0000${e.xpath}\u0000${e.omml}`),
      before.equations.map((e) => `${e.part}\u0000${e.xpath}\u0000${e.omml}`),
      '末尾异名锚点前插不得移动任何已有公式',
    );
    assert.equal(after.blocks[4].path, '/body/p[5]');
    assert.equal(after.blocks[4].segments.map((s) => s.text).join(''), '尾插段');
  } finally {
    await env.cleanup();
  }
});

const bookmarkOMML = (text = 'b=2', name = 'keep_me', id = '7') =>
  `<m:oMath xmlns:m="${EDITOR_M_NS}" xmlns:w="${EDITOR_W_NS}">` +
  `<w:bookmarkStart w:id="${id}" w:name="${name}"/><w:bookmarkEnd w:id="${id}"/>` +
  `<m:r><m:t>${text}</m:t></m:r></m:oMath>`;

function rewriteXmlBookmarks(xml, mode) {
  if (!xml.includes('bookmark')) return xml;
  if (mode === 'delete') return xml.replace(/<w:bookmark(?:Start|End)\b[^>]*\/>/g, '');
  if (mode === 'rename') {
    return xml.replace(/(<w:bookmarkStart\b[^>]*\b)w:name="[^"]*"/, '$1w:name="renamed_mark"');
  }
  if (mode === 'change-id') return xml.replace(/\bw:id="[^"]*"/g, 'w:id="99"');
  if (mode === 'move-anchor') {
    const tags = xml.match(/<w:bookmark(?:Start|End)\b[^>]*\/>/g) ?? [];
    const out = xml.replace(/<w:bookmark(?:Start|End)\b[^>]*\/>/g, '');
    const at = out.lastIndexOf('</m:oMath>');
    return at < 0 ? out : out.slice(0, at) + tags.join('') + out.slice(at);
  }
  if (mode === 'move-run') {
    const tags = xml.match(/<w:bookmark(?:Start|End)\b[^>]*\/>/g) ?? [];
    const out = xml.replace(/<w:bookmark(?:Start|End)\b[^>]*\/>/g, '');
    const first = out.indexOf('<m:r>');
    const second = first < 0 ? -1 : out.indexOf('<m:r>', first + 5);
    if (second < 0) return out;
    const at = second + '<m:r>'.length;
    return out.slice(0, at) + tags.join('') + out.slice(at);
  }
  if (mode === 'prefix') {
    let added = false;
    let out = xml.replace(/xmlns:w="([^"]*)"/, (whole, ns) => {
      if (added) return whole;
      added = true;
      return `xmlns:w="${ns}" xmlns:w0="${ns}"`;
    });
    out = out.replace(/<w:bookmark(Start|End)\b/g, '<w0:bookmark$1');
    return out.replace(/ w:(id|name)="/g, ' w0:$1="');
  }
  if (mode === 'attr-order') {
    return xml.replace(
      /(<w:bookmarkStart\b[^>]*)\bw:id="([^"]*)"(\s+)w:name="([^"]*)"/,
      '$1w:name="$4"$3w:id="$2"',
    );
  }
  return xml;
}

function rewriteItems(mode, only) {
  return (item) => {
    const apply = (xml) => (only && !xml.includes(only) ? xml : rewriteXmlBookmarks(xml, mode));
    if (item.command === 'raw-set' && typeof item.xml === 'string') {
      return { ...item, xml: apply(item.xml) };
    }
    if (item.command === 'add' && typeof item.props?.xml === 'string') {
      return { ...item, props: { ...item.props, xml: apply(item.props.xml) } };
    }
    return item;
  };
}

const bookmarkOMMLInRun = (text = 'a=1', name = 'keep_me', id = '7') =>
  `<m:oMath xmlns:m="${EDITOR_M_NS}" xmlns:w="${EDITOR_W_NS}"><m:r>` +
  `<w:bookmarkStart w:id="${id}" w:name="${name}"/><w:bookmarkEnd w:id="${id}"/>` +
  `<m:t>${text}</m:t></m:r><m:r><m:t>second</m:t></m:r></m:oMath>`;

const unicodeBookmarkOMML = (text = 'b=2', name = 'keep_me', id = '7') =>
  `<m:oMath xmlns:m="${EDITOR_M_NS}" xmlns:标="${EDITOR_W_NS}">` +
  `<标:bookmarkStart 标:id="${id}" 标:name="${name}"/><标:bookmarkEnd 标:id="${id}"/>` +
  `<m:r><m:t>${text}</m:t></m:r></m:oMath>`;

function rewriteUnicodeItems(mode) {
  return (item) => {
    const apply = (xml) =>
      mode === 'delete' ? xml.replace(/<标:bookmark(?:Start|End)\b[^>]*\/>/g, '') : xml;
    if (item.command === 'raw-set' && typeof item.xml === 'string') {
      return { ...item, xml: apply(item.xml) };
    }
    if (item.command === 'add' && typeof item.props?.xml === 'string') {
      return { ...item, props: { ...item.props, xml: apply(item.props.xml) } };
    }
    return item;
  };
}

for (const mutation of ['delete', 'rename', 'change-id', 'move-anchor']) {
  for (const form of ['add', 'set']) {
    test(`写回书签被${mutation}（${form}）时验出并回滚哈希`, async () => {
      const env = await setup({ mutateItem: rewriteItems(mutation) });
      try {
        const before = await sha256File(env.task.workFile);
        const op =
          form === 'add'
            ? { op: 'add_equation', parent: '/body/p[1]', omml: bookmarkOMML() }
            : { op: 'set_equation', path: lossyPath, omml: bookmarkOMML() };
        await assert.rejects(
          edit(env.ctx, env.task, [op]),
          (e) => e.code === 'write-unverified',
          '书签结构被改动必须判为写回未验证',
        );
        assert.ok(env.state.targetBatches.length > 0, '替身应已收到写入');
        assert.equal(await sha256File(env.task.workFile), before, '回滚后草稿哈希等于写前');
      } finally {
        await env.cleanup();
      }
    });
  }
}

for (const form of ['add', 'set']) {
  test(`书签在同公式内换 m:r 兄弟位置（${form}）时验出并回滚哈希`, async () => {
    const env = await setup({ mutateItem: rewriteItems('move-run') });
    try {
      const before = await sha256File(env.task.workFile);
      const op =
        form === 'add'
          ? { op: 'add_equation', parent: '/body/p[1]', omml: bookmarkOMMLInRun() }
          : { op: 'set_equation', path: lossyPath, omml: bookmarkOMMLInRun() };
      await assert.rejects(
        edit(env.ctx, env.task, [op]),
        (e) => e.code === 'write-unverified',
        '同一公式内换 m:r 兄弟仍须判为书签位置改变',
      );
      assert.ok(env.state.targetBatches.length > 0, '替身应已收到写入');
      assert.equal(await sha256File(env.task.workFile), before, '回滚后草稿哈希等于写前');
    } finally {
      await env.cleanup();
    }
  });
}

test('写回仅删除无关 proofErr 不误判书签移动', async () => {
  const env = await setup({
    mutateItem: (item) => {
      if (item.command === 'raw-set' && typeof item.xml === 'string') {
        return { ...item, xml: item.xml.replace(/<w:proofErr\b[^>]*\/>/g, '') };
      }
      return item;
    },
  });
  const omml =
    `<m:oMath xmlns:m="${EDITOR_M_NS}" xmlns:w="${EDITOR_W_NS}">` +
    `<w:proofErr w:type="spellStart"/><w:proofErr w:type="spellEnd"/>` +
    `<m:r><w:bookmarkStart w:id="7" w:name="keep_me"/><w:bookmarkEnd w:id="7"/>` +
    `<m:t>X</m:t></m:r></m:oMath>`;
  try {
    await edit(env.ctx, env.task, [{ op: 'set_equation', path: lossyPath, omml }]);
    const idx = await indexDocx(env.task);
    const eq = idx.equations.find((e) => e.path === lossyPath);
    assert.ok(eq);
    assert.match(eq.omml, /bookmarkStart/);
    assert.doesNotMatch(eq.omml, /proofErr/);
  } finally {
    await env.cleanup();
  }
});

for (const form of ['add', 'set']) {
  test(`非 ASCII 前缀书签被删（${form}）时验出并回滚哈希`, async () => {
    const env = await setup({ mutateItem: rewriteUnicodeItems('delete') });
    try {
      const before = await sha256File(env.task.workFile);
      const op =
        form === 'add'
          ? { op: 'add_equation', parent: '/body/p[1]', omml: unicodeBookmarkOMML() }
          : { op: 'set_equation', path: lossyPath, omml: unicodeBookmarkOMML() };
      await assert.rejects(
        edit(env.ctx, env.task, [op]),
        (e) => e.code === 'write-unverified',
        '非 ASCII 前缀书签不能绕过写回校验',
      );
      assert.ok(env.state.targetBatches.length > 0, '替身应已收到写入');
      assert.equal(await sha256File(env.task.workFile), before, '回滚后草稿哈希等于写前');
    } finally {
      await env.cleanup();
    }
  });

  test(`合法非 ASCII 前缀书签保留（${form}）时通过`, async () => {
    const env = await setup();
    try {
      const op =
        form === 'add'
          ? { op: 'add_equation', parent: '/body/p[1]', omml: unicodeBookmarkOMML() }
          : { op: 'set_equation', path: lossyPath, omml: unicodeBookmarkOMML() };
      await edit(env.ctx, env.task, [op]);
      const idx = await indexDocx(env.task);
      const marked = idx.equations.filter((e) => /bookmarkStart/.test(e.omml));
      assert.equal(marked.length, 1, '非 ASCII 前缀书签原样保留');
    } finally {
      await env.cleanup();
    }
  });
}

test('写回保留书签时命名空间前缀与属性顺序变化仍通过', async () => {
  for (const rewrite of ['prefix', 'attr-order']) {
    const env = await setup({ mutateItem: rewriteItems(rewrite) });
    try {
      await edit(env.ctx, env.task, [
        { op: 'add_equation', parent: '/body/p[1]', omml: bookmarkOMML() },
        { op: 'set_equation', path: lossyPath, omml: bookmarkOMML() },
      ]);
      const idx = await indexDocx(env.task);
      const marked = idx.equations.filter((e) => /bookmark(Start|End)/.test(e.omml));
      assert.equal(marked.length, 2, `${rewrite} 后书签结构仍被保留`);
    } finally {
      await env.cleanup();
    }
  }
});

test('新增时已有完全相同的书签公式不能冒充新增成功', async () => {
  const existing =
    `<w:p w14:paraId="CCCC3333"><m:oMath><w:bookmarkStart w:id="7" w:name="keep_me"/>` +
    `<w:bookmarkEnd w:id="7"/><m:r><m:t>b=2</m:t></m:r></m:oMath></w:p>`;
  const base = editorFixtureDocument();
  const env = await setupEditorEnv({
    documentXml: base.documentXml.replace('</w:body>', `${existing}</w:body>`),
    queryNodes: [...base.queryNodes, { path: '/body/p[5]/oMath[1]', mode: 'inline', text: 'b=2' }],
    options: { mutateItem: rewriteItems('delete') },
  });
  env.ctx = createFakeTaskContext({ sessionId: 'sess-1', cwd: env.root });
  try {
    const before = await sha256File(env.task.workFile);
    await assert.rejects(
      edit(env.ctx, env.task, [{ op: 'add_equation', parent: '/body/p[1]', omml: bookmarkOMML() }]),
      (e) => e.code === 'write-unverified',
      '不能拿已有同书签公式充数',
    );
    assert.equal(await sha256File(env.task.workFile), before);
  } finally {
    await env.cleanup();
  }
});

test('连加两份相同书签仅一份损坏时不能互相冒充', async () => {
  const env = await setup({ mutateItem: rewriteItems('delete', 'second_mark') });
  try {
    const before = await sha256File(env.task.workFile);
    await assert.rejects(
      edit(env.ctx, env.task, [
        { op: 'add_equation', parent: '/body/p[1]', omml: bookmarkOMML('c=3', 'keep_me', '7') },
        { op: 'add_equation', parent: '/body/p[1]', omml: bookmarkOMML('c=3', 'second_mark', '8') },
      ]),
      (e) => e.code === 'write-unverified',
      '每份新增都必须各自消耗一次匹配',
    );
    assert.equal(await sha256File(env.task.workFile), before);
  } finally {
    await env.cleanup();
  }
});

test('锚点插入的 display 公式带 w:p 包装丢书签也被验出', async () => {
  const env = await setup({ mutateItem: rewriteItems('delete') });
  try {
    const before = await sha256File(env.task.workFile);
    await assert.rejects(
      edit(env.ctx, env.task, [
        { op: 'add_equation', parent: '/body', before: '/body/p[2]', omml: bookmarkOMML() },
      ]),
      (e) => e.code === 'write-unverified',
      'w:p 包装中的公式书签同样受校验',
    );
    assert.equal(await sha256File(env.task.workFile), before);
  } finally {
    await env.cleanup();
  }
});

test('删除公式仅去掉书签残留数学内容仍判未验证并回滚', async () => {
  const bookmarked =
    `<w:p w14:paraId="CCCC3333"><w:r><w:t xml:space="preserve">带书签：</w:t></w:r>` +
    `<m:oMath><w:bookmarkStart w:id="3" w:name="eq_mark"/><w:bookmarkEnd w:id="3"/><m:r><m:t>a=1</m:t></m:r></m:oMath></w:p>`;
  const base = editorFixtureDocument();
  const env = await setupEditorEnv({
    documentXml: base.documentXml.replace('</w:body>', `${bookmarked}</w:body>`),
    queryNodes: [...base.queryNodes, { path: '/body/p[5]/oMath[1]', mode: 'inline', text: 'a=1' }],
    options: {
      mutateItem: (item) => {
        if (item.command === 'raw-set' && item.action === 'remove') {
          return {
            ...item,
            action: 'replace',
            xml: `<m:oMath xmlns:m="${EDITOR_M_NS}"><m:r><m:t>a=1</m:t></m:r></m:oMath>`,
          };
        }
        if (item.command === 'swap') {
          return {
            command: 'raw-set',
            part: '/document',
            xpath: '/w:document/w:body/w:p[1]',
            action: 'replace',
            xml: `<w:p xmlns:w="${EDITOR_W_NS}"><w:r><w:t>noop</w:t></w:r></w:p>`,
          };
        }
        return item;
      },
    },
  });
  env.ctx = createFakeTaskContext({ sessionId: 'sess-1', cwd: env.root });
  try {
    const before = await sha256File(env.task.workFile);
    await assert.rejects(
      edit(env.ctx, env.task, [
        { op: 'remove_equation', path: '/body/p[5]/oMath[1]' },
        { op: 'swap', path: '/body/p[1]', path2: '/body/p[4]' },
      ]),
      (e) => e.code === 'write-unverified',
      '只去掉书签仍残留同数学公式不能冒充删除成功',
    );
    assert.equal(await sha256File(env.task.workFile), before, '回滚后草稿哈希等于写前');
  } finally {
    await env.cleanup();
  }
});

for (const action of ['insertbefore', 'insertafter', 'replace']) {
  test(`raw-set 居中异名锚点 ${action} 仅后移插入点之后的同名兄弟`, async () => {
    const base = editorFixtureDocument();
    const env = await setup(
      {},
      {
        documentXml: base.documentXml.replace(
          '<w:p w14:paraId="BBBB2222">',
          '<w:proofErr w:type="spellStart"/><w:p w14:paraId="BBBB2222">',
        ),
      },
    );
    try {
      const before = await indexDocx(env.task);
      assert.deepEqual(
        before.equations.map((e) => e.path),
        ['/body/p[2]/oMath[1]', '/body/p[3]/oMath[1]', '/body/p[3]/oMath[2]'],
      );
      const res = await exec(env.ctx, env.task, {
        task: env.task.taskId,
        verb: 'raw-set',
        args: [
          '/document',
          '--xpath',
          '/w:document/w:body/w:proofErr[1]',
          '--action',
          action,
          '--xml',
          `<w:p xmlns:w="${EDITOR_W_NS}"><w:r><w:t>异名${action}</w:t></w:r></w:p>`,
        ],
      });
      assert.equal(res.exitCode, 0);
      const after = await indexDocx(env.task);
      assert.deepEqual(
        after.equations.map((e) => e.path),
        ['/body/p[2]/oMath[1]', '/body/p[4]/oMath[1]', '/body/p[4]/oMath[2]'],
        '只有插入点之后的同名兄弟 w:p 位移',
      );
      assert.deepEqual(
        after.equations.map((e) => `${e.part}\u0000${e.omml}`),
        before.equations.map((e) => `${e.part}\u0000${e.omml}`),
        '公式部件与完整 OMML 保持不变',
      );
      assert.equal(after.blocks[2].path, '/body/p[3]');
      assert.equal(after.blocks[2].segments.map((s) => s.text).join(''), `异名${action}`);
    } finally {
      await env.cleanup();
    }
  });
}

test('多 w:body 未编号路径时 raw-set 拒绝且不调用后端', async () => {
  const base = editorFixtureDocument();
  const table = '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>表</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
  const documentXml = base.documentXml
    .replace('</w:body>', `${table}</w:body>`)
    .replace('</w:document>', `<w:body>${table}</w:body></w:document>`);
  const env = await setup({}, { documentXml });
  try {
    const before = await sha256File(env.task.workFile);
    await assert.rejects(
      exec(env.ctx, env.task, {
        task: env.task.taskId,
        verb: 'raw-set',
        args: [
          '/document',
          '--xpath',
          '/w:document/w:body/w:tbl[1]',
          '--action',
          'insertbefore',
          '--xml',
          `<w:p xmlns:w="${EDITOR_W_NS}"><w:r><w:t>插入</w:t></w:r></w:p>`,
        ],
      }),
      (err) => err.code === 'write-unverified',
      '两个 w:body 下未编号的 body 路径不唯一，必须拒绝',
    );
    assert.equal(
      env.state.commandCalls.filter((call) => call.verb === 'raw-set').length,
      0,
      '锚点不唯一时不得调用 raw-set 后端',
    );
    assert.equal(await sha256File(env.task.workFile), before, '拒绝后草稿哈希不变');
  } finally {
    await env.cleanup();
  }
});

for (const action of ['remove', 'replace']) {
  test(`重复 w:body 自身为未编号目标时 ${action} 拒绝且不调用 raw-set 后端`, async () => {
    const documentXml =
      `<w:document xmlns:w="${EDITOR_W_NS}">` +
      `<w:body><w:p/></w:body><w:body><w:p/></w:body></w:document>`;
    const env = await setup({}, { documentXml });
    try {
      const before = await sha256File(env.task.workFile);
      const args = ['/document', '--xpath', '/w:document/w:body', '--action', action];
      if (action === 'replace') {
        args.push(
          '--xml',
          `<w:body xmlns:w="${EDITOR_W_NS}"><w:p><w:r><w:t>新正文</w:t></w:r></w:p></w:body>`,
        );
      }
      await assert.rejects(
        exec(env.ctx, env.task, { task: env.task.taskId, verb: 'raw-set', args }),
        (err) => err.code === 'write-unverified',
        '两个 w:body 时未编号 body 自身目标不唯一',
      );
      assert.equal(
        env.state.commandCalls.filter((call) => call.verb === 'raw-set').length,
        0,
        '锚点不唯一时不得调用 raw-set 后端',
      );
      assert.equal(await sha256File(env.task.workFile), before, '拒绝后草稿哈希不变');
    } finally {
      await env.cleanup();
    }
  });
}

test('唯一 w:body 下插入同名 body 保持唯一性并拒绝', async () => {
  const env = await setup();
  try {
    const before = await sha256File(env.task.workFile);
    await assert.rejects(
      exec(env.ctx, env.task, {
        task: env.task.taskId,
        verb: 'raw-set',
        args: [
          '/document',
          '--xpath',
          '/w:document/w:body',
          '--action',
          'insertafter',
          '--xml',
          `<w:body xmlns:w="${EDITOR_W_NS}"><w:p><w:r><w:t>第二正文</w:t></w:r></w:p></w:body>`,
        ],
      }),
      (err) => err.code === 'write-unverified',
      '插入第二个 w:body 必须被拒绝',
    );
    assert.equal(
      env.state.commandCalls.filter((call) => call.verb === 'raw-set').length,
      0,
      '唯一性校验失败时不得调用 raw-set 后端',
    );
    assert.equal(await sha256File(env.task.workFile), before, '拒绝后草稿哈希不变');
  } finally {
    await env.cleanup();
  }
});

test('单段根 replace 写入两个 w:body 时预检拒绝且不调用后端', async () => {
  let hits = 0;
  const env = await setupEditorEnv({
    body: '<w:p/>',
    options: {
      onCommand: async ({ verb }) => {
        if (verb !== 'raw-set') return undefined;
        hits += 1;
        return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
      },
    },
  });
  env.ctx = createFakeTaskContext({ sessionId: 'sess-1', cwd: env.root });
  try {
    await assert.rejects(
      exec(env.ctx, env.task, {
        task: env.task.taskId,
        verb: 'raw-set',
        args: [
          '/document',
          '--xpath',
          '/w:document',
          '--action',
          'replace',
          '--xml',
          `<w:document xmlns:w="${EDITOR_W_NS}"><w:body><w:p/></w:body><w:body><w:p/></w:body></w:document>`,
        ],
      }),
      (err) => err.code === 'write-unverified',
      '根 replace 不能产生两个 w:body',
    );
    assert.equal(hits, 0, '重复 body 的结果不得调用 raw-set 后端');
  } finally {
    await env.cleanup();
  }
});

test('replace 背景为第二个 w:body 时预检拒绝且不调用后端', async () => {
  let hits = 0;
  const env = await setupEditorEnv({
    documentXml:
      `<w:document xmlns:w="${EDITOR_W_NS}"><w:background/>` +
      `<w:body><w:p/></w:body></w:document>`,
    options: {
      onCommand: async ({ verb }) => {
        if (verb !== 'raw-set') return undefined;
        hits += 1;
        return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
      },
    },
  });
  env.ctx = createFakeTaskContext({ sessionId: 'sess-1', cwd: env.root });
  try {
    await assert.rejects(
      exec(env.ctx, env.task, {
        task: env.task.taskId,
        verb: 'raw-set',
        args: [
          '/document',
          '--xpath',
          '/w:document/w:background[1]',
          '--action',
          'replace',
          '--xml',
          `<w:body xmlns:w="${EDITOR_W_NS}"><w:p/></w:body>`,
        ],
      }),
      (err) => err.code === 'write-unverified',
      '替换背景为 body 不能产生第二个 w:body',
    );
    assert.equal(hits, 0, '重复 body 的结果不得调用 raw-set 后端');
  } finally {
    await env.cleanup();
  }
});

test('单段部件根路径合法 replace 通过预检并调用后端，错误根拒绝', async () => {
  let hits = 0;
  const env = await setupEditorEnv({
    body: '<w:p/>',
    options: {
      onCommand: async ({ verb }) => {
        if (verb !== 'raw-set') return undefined;
        hits += 1;
        return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
      },
    },
  });
  env.ctx = createFakeTaskContext({ sessionId: 'sess-1', cwd: env.root });
  try {
    const res = await exec(env.ctx, env.task, {
      task: env.task.taskId,
      verb: 'raw-set',
      args: [
        '/document',
        '--xpath',
        '/w:document',
        '--action',
        'replace',
        '--xml',
        `<w:document xmlns:w="${EDITOR_W_NS}"><w:body><w:p/></w:body></w:document>`,
      ],
    });
    assert.equal(res.exitCode, 0);
    assert.equal(hits, 1, '合法根 replace 应通过预检并调用后端');
    await assert.rejects(
      exec(env.ctx, env.task, {
        task: env.task.taskId,
        verb: 'raw-set',
        args: [
          '/document',
          '--xpath',
          '/w:hdr',
          '--action',
          'replace',
          '--xml',
          `<w:hdr xmlns:w="${EDITOR_W_NS}"><w:p/></w:hdr>`,
        ],
      }),
      (err) => err.code === 'write-unverified',
      '与部件根不匹配的单段路径不得放行',
    );
    assert.equal(hits, 1, '错误根不得调用后端');
  } finally {
    await env.cleanup();
  }
});

test('单段根 replace 仍受公式祖先保护', async () => {
  const env = await setup();
  try {
    const before = await sha256File(env.task.workFile);
    await assert.rejects(
      exec(env.ctx, env.task, {
        task: env.task.taskId,
        verb: 'raw-set',
        args: [
          '/document',
          '--xpath',
          '/w:document',
          '--action',
          'replace',
          '--xml',
          `<w:document xmlns:w="${EDITOR_W_NS}"><w:body><w:p><w:r><w:t>清空</w:t></w:r></w:p></w:body></w:document>`,
        ],
      }),
      (err) => err.code === 'lossy-overwrite',
      '根 replace 不能放宽公式保护',
    );
    assert.equal(
      env.state.commandCalls.filter((call) => call.verb === 'raw-set').length,
      0,
      '拒绝后不得调用 raw-set 后端',
    );
    assert.equal(await sha256File(env.task.workFile), before, '拒绝后草稿哈希不变');
  } finally {
    await env.cleanup();
  }
});

test('页眉 add_equation 按真实部件校验书签', async () => {
  const rels = [{ id: 'rIdH1', type: REL_TYPE.header, target: 'header1.xml' }];
  const parts = {
    'word/header1.xml': partXml('<w:p><w:r><w:t>页眉</w:t></w:r></w:p>', 'hdr'),
  };
  const env = await setupEditorEnv({
    body: '<w:p><w:r><w:t>正文</w:t></w:r></w:p>',
    rels,
    parts,
  });
  env.ctx = createFakeTaskContext({ sessionId: 'sess-1', cwd: env.root });
  try {
    const before = await indexDocx(env.task);
    assert.equal(before.equations.length, 0);
    await edit(env.ctx, env.task, [
      {
        op: 'add_equation',
        parent: '/header[1]/p[1]',
        omml: bookmarkOMML('h=1', 'head_mark', '11'),
      },
    ]);
    const after = await indexDocx(env.task);
    const headerEq = after.equations.find((eq) => eq.part === '/header[1]');
    assert.ok(headerEq, '页眉中应索引到新增公式');
    assert.match(headerEq.omml, /bookmarkStart/);
    assert.equal(after.equations.length, 1);
  } finally {
    await env.cleanup();
  }
});

test('raw-set 插入根用等价命名空间前缀时按 URI/本地名归一化', async () => {
  const base = editorFixtureDocument();
  const table = '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>表</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
  const documentXml = base.documentXml
    .replace('<w:document', `<w:document xmlns:x="${EDITOR_W_NS}"`)
    .replace('<w:body>', `<w:body>${table}`);
  const env = await setup({}, { documentXml });
  try {
    const before = await indexDocx(env.task);
    const res = await exec(env.ctx, env.task, {
      task: env.task.taskId,
      verb: 'raw-set',
      args: [
        '/document',
        '--xpath',
        '/w:document/w:body/w:tbl[1]',
        '--action',
        'insertbefore',
        '--xml',
        `<x:p xmlns:x="${EDITOR_W_NS}"><x:r><x:t>等价前缀</x:t></x:r></x:p>`,
      ],
    });
    assert.equal(res.exitCode, 0);
    const after = await indexDocx(env.task);
    assert.deepEqual(
      after.equations.map((e) => e.path),
      ['/body/p[3]/oMath[1]', '/body/p[4]/oMath[1]', '/body/p[4]/oMath[2]'],
      '等价命名空间前缀的 w:p 前插仍须正确后移公式位置',
    );
    assert.deepEqual(
      after.equations.map((e) => `${e.part}\u0000${e.omml}`),
      before.equations.map((e) => `${e.part}\u0000${e.omml}`),
      '公式部件与完整 OMML 保持不变',
    );
  } finally {
    await env.cleanup();
  }
});

test('indexDocx 默认结果可序列化，raw-set 目标定位仅返回小型结果', async () => {
  const base = editorFixtureDocument();
  const env = await setup(
    {},
    { documentXml: base.documentXml.replace('</w:body>', '<w:sectPr/></w:body>') },
  );
  try {
    const index = await indexDocx(env.task);
    assert.equal('domParts' in index, false, '默认索引不得保留 DOM 引用');
    assert.doesNotThrow(() => JSON.stringify(index), '默认索引必须可序列化');
    const probed = await indexDocx(env.task, {
      part: '/document',
      xpath: '/w:document/w:body/w:sectPr[1]',
      action: 'insertbefore',
      xml: `<w:p xmlns:w="${EDITOR_W_NS}"/>`,
    });
    assert.deepEqual(probed.rawSetAnchor, {
      parentPath: '/w:document/w:body',
      targetQName: 'w:sectPr',
      targetOrdinal: 1,
      insertedQName: 'w:p',
      insertedOrdinal: 5,
    });
    assert.doesNotThrow(() => JSON.stringify(probed), '带小型定位结果的索引仍可序列化');
  } finally {
    await env.cleanup();
  }
});
