// T14：编辑与执行主链路——有损覆盖所有入口门禁、整批事务/重定位、纯样式与三格式普通操作。
import test from 'node:test';
import assert from 'node:assert/strict';
import { indexDocx } from '../lib/src/core/docx/index.js';
import { edit, exec } from '../lib/src/core/edit.js';
import { sha256File } from '../lib/src/core/paths.js';
import { createFakeTaskContext } from './fixtures/task.mjs';
import { setupEditorEnv, editorFixtureDocument, EDITOR_W_NS } from './fixtures/editor.mjs';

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
