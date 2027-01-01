// T14：公式写入规划（formulaItems）——批量重建、字体字号回填、锚点/精确 XPath、双态门禁与校验。
import test from 'node:test';
import assert from 'node:assert/strict';
import { DOMParser } from '@xmldom/xmldom';
import { indexDocx } from '../lib/src/core/docx/index.js';
import { formulaItems } from '../lib/src/core/docx/write.js';
import { sha256File } from '../lib/src/core/paths.js';
import { setupEditorEnv, editorFixtureDocument } from './fixtures/editor.mjs';
import { M_NS, W_NS, wrapBody } from './fixtures/docx.mjs';

function setup(options = {}) {
  const fx = editorFixtureDocument();
  return setupEditorEnv({ documentXml: fx.documentXml, queryNodes: fx.queryNodes, options });
}

test('显示公式：缺省不强加居中，裸公式继承原对齐，完整包装和显式设置优先', async () => {
  const formula = (v) => `<m:oMath xmlns:m="${M_NS}"><m:r><m:t>${v}</m:t></m:r></m:oMath>`;
  const display = (v, align) =>
    `<m:oMathPara xmlns:m="${M_NS}">${align ? `<m:oMathParaPr><m:jc m:val="${align}"/></m:oMathParaPr>` : ''}${formula(v)}</m:oMathPara>`;
  const env = await setupEditorEnv({
    documentXml: wrapBody(`<w:p>${display('a')}</w:p><w:p>${display('b', 'right')}</w:p>`),
  });
  try {
    const index = await indexDocx(env.task);
    const set = async (i, options) => {
      const [item] = await formulaItems(env.task, index, [
        { op: 'set_equation', path: `/body/oMathPara[${i}]`, ...options },
      ]);
      const doc = new DOMParser().parseFromString(item.xml, 'application/xml');
      assert.equal(doc.getElementsByTagNameNS(M_NS, 't')[0].textContent, '新');
      return doc.getElementsByTagNameNS(M_NS, 'jc')[0]?.getAttributeNS(M_NS, 'val');
    };
    assert.equal(await set(1, { omml: formula('新') }), undefined);
    assert.equal(await set(2, { omml: formula('新') }), 'right');
    assert.equal(await set(2, { omml: display('新', 'left') }), 'left');
    assert.equal(await set(2, { omml: display('新', 'left'), align: 'center' }), 'center');
    for (const i of [1, 2])
      assert.equal(
        await set(i, { latex: '新', allowLossyOverwrite: true }),
        i === 1 ? undefined : 'right',
      );
  } finally {
    await env.cleanup();
  }
});

test('原生 OMML 增改删规划不调用 LaTeX 提取或重建', async () => {
  const env = await setup();
  try {
    const index = await indexDocx(env.task);
    const omml = `<m:oMath xmlns:m="${M_NS}"><m:r><m:t>中文</m:t></m:r></m:oMath>`;
    const items = await formulaItems(env.task, index, [
      { op: 'set_equation', path: '/body/p[2]/oMath[1]', omml },
      { op: 'remove_equation', path: '/body/p[3]/oMath[2]' },
      { op: 'add_equation', parent: '/body', mode: 'display', omml },
    ]);
    assert.equal(items.length, 3);
    assert.deepEqual(env.state.commandCalls, []);
    assert.deepEqual(env.state.rebuildCalls, []);
  } finally {
    await env.cleanup();
  }
});

test('LaTeX 批量生成、字体字号回填与精确部件 XPath', async () => {
  const env = await setup();
  try {
    const index = await indexDocx(env.task);
    const before = await sha256File(env.task.workFile);
    const ops = [
      {
        op: 'add_equation',
        parent: '/body',
        mode: 'display',
        latex: 'a+b',
        align: 'center',
        mathFont: 'Times New Roman',
        fontSizePt: 14,
      },
      {
        op: 'add_equation',
        parent: '/body/p[1]',
        mode: 'inline',
        latex: 'c',
        before: '/body/p[1]/r[1]',
      },
      { op: 'set_equation', path: '/body/p[2]/oMath[1]', latex: 'z=9', allowLossyOverwrite: true },
      { op: 'remove_equation', path: '/body/p[3]/oMath[2]' },
    ];
    const items = await formulaItems(env.task, index, ops);
    assert.equal(items.length, 4);

    const [addAppend, addAnchored, setItem, removeItem] = items;
    assert.equal(addAppend.command, 'add');
    assert.equal(addAppend.parent, '/body');
    assert.equal(addAppend.type, 'equation');
    assert.equal(addAppend.props.mode, 'display');
    assert.ok(typeof addAppend.props.formula === 'string' && addAppend.props.formula.length > 0);
    const displayXml = String(addAppend.props.xml);
    assert.match(displayXml, /^<m:oMathPara[\s>]/);
    assert.match(displayXml, /<m:jc[^>]*m:val="center"/);
    assert.ok(displayXml.includes('w:ascii="Times New Roman"'));
    assert.ok(displayXml.includes('w:hAnsi="Times New Roman"'));
    assert.ok(displayXml.includes('w:val="28"'));
    assert.match(displayXml, /<m:t[^>]*>a\+b<\/m:t>/);

    assert.equal(addAnchored.command, 'raw-set');
    assert.equal(addAnchored.part, '/document');
    assert.equal(addAnchored.action, 'insertbefore');
    assert.equal(addAnchored.xpath, '/w:document/w:body/w:p[1]/w:r[1]');
    const anchorXml = String(addAnchored.xml);
    assert.match(anchorXml, /^<m:oMath[\s>]/);
    assert.ok(anchorXml.includes('w:ascii="Cambria Math"'));
    assert.ok(anchorXml.includes('w:val="22"'));
    assert.match(anchorXml, /<m:t[^>]*>c<\/m:t>/);

    assert.equal(setItem.command, 'raw-set');
    assert.equal(setItem.action, 'replace');
    assert.equal(setItem.xpath, '/w:document/w:body/w:p[2]/m:oMath[1]');
    const setXml = String(setItem.xml);
    assert.match(setXml, /^<m:oMath[\s>]/);
    assert.ok(setXml.includes('w:ascii="Cambria Math"'));
    assert.ok(setXml.includes('w:val="22"'));
    assert.match(setXml, /<w:color[^>]*w:val="C00000"/);
    assert.match(setXml, /<m:t[^>]*>z=9<\/m:t>/);

    assert.equal(removeItem.command, 'raw-set');
    assert.equal(removeItem.action, 'remove');
    assert.equal(removeItem.xpath, '/w:document/w:body/w:p[3]/m:oMath[2]');
    assert.equal('xml' in removeItem, false);

    // 三项 LaTeX 输入（新增 2 + 修改 1）合并为同一次重建批处理；不触碰目标文件。
    const lastRebuild = env.state.rebuildCalls.at(-1);
    assert.ok(lastRebuild, '应发生转换器重建批处理');
    assert.equal(lastRebuild.items.length, 3);
    assert.equal(env.state.targetBatches.length, 0);
    assert.equal(await sha256File(env.task.workFile), before);
  } finally {
    await env.cleanup();
  }
});

test('OMML 校验、锚点约束、有损门禁与纯样式编辑', async () => {
  const env = await setup();
  try {
    const index = await indexDocx(env.task);
    const before = await sha256File(env.task.workFile);
    const lossyPath = '/body/p[2]/oMath[1]';
    const losslessPath = '/body/p[3]/oMath[1]';
    const build = (ops) => formulaItems(env.task, index, ops);
    const rejects = (ops, code, pattern) =>
      assert.rejects(build(ops), (e) => e.code === code && (!pattern || pattern.test(e.message)));

    await rejects([{ op: 'add_equation', parent: '/body' }], 'invalid-argument');
    await rejects(
      [
        {
          op: 'add_equation',
          parent: '/body',
          latex: 'a',
          omml: `<m:oMath xmlns:m="${M_NS}"><m:r><m:t>a</m:t></m:r></m:oMath>`,
        },
      ],
      'invalid-argument',
    );
    await rejects(
      [{ op: 'add_equation', parent: '/body', latex: 'a', mode: 'block' }],
      'invalid-argument',
    );
    await rejects(
      [{ op: 'add_equation', parent: '/body', latex: 'a', align: 'middle' }],
      'invalid-argument',
    );
    await rejects([{ op: 'set_equation', path: losslessPath }], 'invalid-argument');

    // 有损门禁：默认拒绝，消息给出原因与原 OMML；显式布尔允许后才可覆盖。
    await rejects(
      [{ op: 'set_equation', path: lossyPath, latex: 'x+y>0' }],
      'lossy-overwrite',
      /m:box/,
    );
    assert.equal(await sha256File(env.task.workFile), before);

    // 该标志不能放过转换错误/未识别命令。
    const warnEnv = await setup({
      rebuildWarnings: [
        {
          index: 0,
          code: 'unrecognized_latex_command',
          message: 'unrecognized_latex_command: \\badcmd',
        },
      ],
    });
    try {
      const warnIndex = await indexDocx(warnEnv.task);
      await assert.rejects(
        formulaItems(warnEnv.task, warnIndex, [
          { op: 'set_equation', path: lossyPath, latex: '\\badcmd x', allowLossyOverwrite: true },
        ]),
        (e) => e.code === 'invalid-latex',
      );
    } finally {
      await warnEnv.cleanup();
    }

    // OMML 严格校验：错误命名空间、非法 XML、DTD 拒绝；合法 &amp; 不重复转义。
    await rejects(
      [
        {
          op: 'add_equation',
          parent: '/body',
          omml: '<m:oMath xmlns:m="http://example.com/wrong"><m:r><m:t>x</m:t></m:r></m:oMath>',
        },
      ],
      'invalid-omml',
    );
    await rejects(
      [
        {
          op: 'add_equation',
          parent: '/body',
          omml: `<m:oMath xmlns:m="${M_NS}"><m:r><m:t>x</m:t></m:r>`,
        },
      ],
      'invalid-omml',
    );
    await rejects(
      [
        {
          op: 'add_equation',
          parent: '/body',
          omml: `<!DOCTYPE x><m:oMath xmlns:m="${M_NS}"><m:r><m:t>x</m:t></m:r></m:oMath>`,
        },
      ],
      'invalid-omml',
    );
    const ampItems = await build([
      {
        op: 'add_equation',
        parent: '/body/p[1]',
        mode: 'inline',
        omml: `<m:oMath xmlns:m="${M_NS}"><m:r><m:t>A &amp; B</m:t></m:r></m:oMath>`,
      },
    ]);
    const ampXml = String(ampItems[0].props.xml);
    assert.ok(ampXml.includes('A &amp; B'));
    assert.equal(ampXml.includes('&amp;amp;'), false);

    const [chinese] = await build([
      {
        op: 'add_equation',
        parent: '/body/p[1]',
        mode: 'inline',
        mathFont: 'Cambria Math',
        fontSizePt: 12,
        omml: `<m:oMath xmlns:m="${M_NS}"><m:r><m:rPr><m:nor/></m:rPr><m:t>总价</m:t></m:r></m:oMath>`,
      },
    ]);
    const run = new DOMParser()
      .parseFromString(chinese.props.xml, 'application/xml')
      .getElementsByTagNameNS(M_NS, 'r')[0];
    assert.deepEqual(
      Array.from(run.childNodes)
        .filter((n) => n.nodeType === 1)
        .map((n) => [n.namespaceURI, n.localName]),
      [
        [M_NS, 'rPr'],
        [W_NS, 'rPr'],
        [M_NS, 't'],
      ],
    );
    assert.equal(run.textContent, '总价');

    // 模式归一：display + oMath 自动包 oMathPara 并保留 align；inline + oMathPara 取内部 oMath。
    const displayItems = await build([
      {
        op: 'add_equation',
        parent: '/body',
        mode: 'display',
        align: 'left',
        omml: `<m:oMath xmlns:m="${M_NS}"><m:r><m:t>d</m:t></m:r></m:oMath>`,
      },
    ]);
    assert.match(String(displayItems[0].props.xml), /^<m:oMathPara[\s>]/);
    assert.match(String(displayItems[0].props.xml), /<m:jc[^>]*m:val="left"/);
    const inlineItems = await build([
      {
        op: 'add_equation',
        parent: '/body/p[1]',
        mode: 'inline',
        omml: `<m:oMathPara xmlns:m="${M_NS}"><m:oMath><m:r><m:t>i</m:t></m:r></m:oMath></m:oMathPara>`,
      },
    ]);
    assert.match(String(inlineItems[0].props.xml), /^<m:oMath[\s>]/);

    // 锚点互斥、必须同父；缺失锚点报 path-not-found。
    await rejects(
      [
        {
          op: 'add_equation',
          parent: '/body',
          latex: 'a',
          before: '/body/p[2]',
          after: '/body/p[3]',
        },
      ],
      'anchor-conflict',
    );
    await rejects(
      [{ op: 'add_equation', parent: '/body/p[1]', latex: 'a', before: '/body/p[2]' }],
      'anchor-conflict',
    );
    await rejects(
      [{ op: 'add_equation', parent: '/body', latex: 'a', before: '/body/p[99]' }],
      'path-not-found',
    );

    // 纯样式编辑直接改原树：有损公式无需 allowLossyOverwrite，保留 m:box 与颜色。
    const styleItems = await build([
      {
        op: 'set_equation',
        path: lossyPath,
        mathFont: 'Times New Roman',
        fontSizePt: 14,
      },
    ]);
    assert.equal(styleItems[0].action, 'replace');
    const styleXml = String(styleItems[0].xml);
    assert.ok(styleXml.includes('<m:box>'));
    assert.ok(styleXml.includes('w:ascii="Times New Roman"'));
    assert.ok(styleXml.includes('w:val="28"'));
    assert.ok(styleXml.includes('w:val="C00000"'));

    // OMML 精确修改有损公式允许（无需 allowLossyOverwrite）。
    const ommlItems = await build([
      {
        op: 'set_equation',
        path: lossyPath,
        omml: `<m:oMath xmlns:m="${M_NS}"><m:box><m:boxPr/><m:e><m:r><m:t>keep</m:t></m:r></m:e></m:box></m:oMath>`,
      },
    ]);
    assert.equal(ommlItems[0].action, 'replace');
    assert.ok(String(ommlItems[0].xml).includes('keep'));
    assert.equal(await sha256File(env.task.workFile), before);
    void W_NS;
  } finally {
    await env.cleanup();
  }
});
