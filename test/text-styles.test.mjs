import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { indexDocx } from '../lib/src/core/docx/index.js';
import {
  DOCUMENTS_DIR,
  DOCUMENT_FIXTURES,
  verifyDocumentFixture,
  readDocumentManifest,
  sha256File,
} from './fixtures/documents.mjs';
import { W_NS, M_NS, REL_TYPE, buildDocx, partXml } from './fixtures/docx.mjs';
import { readPart } from './fixtures/office-xml.mjs';

const file = path.join(DOCUMENTS_DIR, DOCUMENT_FIXTURES.styles);
const all = (node, tag) => Array.from(node.getElementsByTagNameNS(W_NS, tag));
const attr = (node, tag, key = 'val') => all(node, tag)[0]?.getAttributeNS(W_NS, key);

test('Word 直接格式：高亮与底纹独立，颜色和粗斜体不跨 run 或公式串用', async () => {
  const manifest = await readDocumentManifest();
  await verifyDocumentFixture(DOCUMENT_FIXTURES.styles, manifest);
  assert.equal(
    await sha256File(new URL('./generators/text-styles.mjs', import.meta.url)),
    manifest.source.stylesGeneratorSha256,
  );
  const { blocks, equations } = await indexDocx({ workFile: file });
  assert.equal(blocks.length, 28);
  const seg = (n, i = 0) => blocks[n - 1].segments[i];
  for (let n = 1; n <= 28; n++)
    assert(seg(n).text.startsWith(`STYLE-${String(n).padStart(2, '0')} `));
  assert.equal(seg(1).color, undefined);
  assert.equal(seg(2).color, '#FF0000');
  assert.equal(seg(3).color, '#0000FF');
  assert.equal(seg(4).fill, '#FFFF00');
  assert.equal(seg(4).highlight, undefined);
  assert.equal(seg(5).highlight, 'green');
  assert.equal(seg(5).fill, '#00FF00');
  assert.equal(seg(6).bold, true);
  assert.equal(seg(7).italic, true);
  assert.equal(seg(15).bold, true);
  assert.equal(seg(15).italic, true);
  assert.equal(seg(17).color, '#FF0000');
  assert.equal(seg(17).fill, '#FFFF00');
  assert.equal(seg(20).highlight, 'green');
  assert.equal(seg(20).fill, '#FFFF00');
  assert.equal(seg(21, 1).bold, true);
  assert.equal(seg(21, 1).italic, true);
  assert.equal(seg(21, 2).color, '#0000FF');
  assert.equal(seg(21, 2).bold, undefined);
  assert.deepEqual(
    blocks[21].segments.map((s) => s.type),
    ['text', 'equation', 'text'],
  );
  assert.equal(equations.length, 1);
  assert.equal(seg(22, 2).highlight, 'green');
  assert.notEqual(seg(26).bold, true);
  assert.notEqual(seg(27).italic, true);
});

test('Word 固定样本：文字修饰、字号、上下标、公式属性和继承来源', async () => {
  const doc = await readPart(file, 'word/document.xml');
  const ps = all(doc, 'p');
  const p = (n) => ps[n - 1];
  assert.equal(attr(p(8), 'u'), 'single');
  assert.equal(attr(p(9), 'u'), 'double');
  for (const tag of ['strike', 'dstrike']) assert.equal(all(p(10), tag).length, 1);
  assert.equal(attr(p(11), 'rFonts', 'eastAsia'), '宋体');
  assert.equal(attr(p(11), 'rFonts', 'ascii'), 'Calibri');
  assert.deepEqual(
    all(p(12), 'sz').map((n) => n.getAttributeNS(W_NS, 'val')),
    ['21', '24', '32'],
  );
  for (const [id, value] of [
    [13, 'subscript'],
    [14, 'superscript'],
  ]) {
    const digit = all(p(id), 'r')[1];
    assert.equal(digit.textContent, '2');
    assert.equal(attr(digit, 'vertAlign'), value);
  }
  for (const id of [16, 18, 21]) {
    assert.equal(attr(p(id), 'u'), 'single');
    assert.equal(all(p(id), 'b').length, 1);
  }
  assert.equal(attr(p(19), 'sz'), '28');
  assert.equal(attr(p(19), 'color'), 'FF0000');
  const eq = p(22).getElementsByTagNameNS(M_NS, 'oMath')[0];
  assert.equal(eq.getElementsByTagNameNS(M_NS, 'sty')[0].getAttributeNS(M_NS, 'val'), 'bi');
  assert.equal(attr(eq, 'color'), 'FF0000');
  assert.equal(attr(eq, 'u'), 'single');
  assert.equal(attr(eq, 'shd', 'fill'), 'FFFF00');
  const styles = await readPart(file, 'word/styles.xml');
  const style = (id) => all(styles, 'style').find((n) => n.getAttributeNS(W_NS, 'styleId') === id);
  assert.equal(attr(style('BlueText'), 'color'), '0000FF');
  for (const n of [23, 25, 28]) assert.equal(attr(p(n), 'pStyle'), 'BlueText');
  assert.equal(attr(p(23), 'color'), undefined);
  assert.equal(attr(p(25), 'color'), 'FF0000');
  assert.equal(attr(p(24), 'rStyle'), 'StrongText');
  assert.equal(all(p(24), 'b').length, 0);
  for (const [id, ref, tag] of [
    [26, 'StrongText', 'b'],
    [27, 'ItalicText', 'i'],
  ]) {
    assert.equal(all(style(ref), tag).length, 1);
    assert.equal(attr(p(id), 'rStyle'), ref);
    assert.equal(attr(p(id), tag), '0');
  }
  const [inherited, direct] = all(p(28), 'r');
  assert.equal(attr(inherited, 'color'), undefined);
  assert.equal(attr(direct, 'color'), 'FF0000');
});

test('Word 固定样本：formatDetail direct 提取显式直接格式与字符样式引用', async () => {
  const manifest = await readDocumentManifest();
  await verifyDocumentFixture(DOCUMENT_FIXTURES.styles, manifest);
  const basic = await indexDocx({ workFile: file });
  assert.equal(
    basic.blocks.every((block) =>
      (block.segments ?? []).every((segment) => !('format' in segment)),
    ),
    true,
    '默认 basic 不输出 format 字段',
  );
  const { blocks } = await indexDocx({ workFile: file }, undefined, { formatDetail: 'direct' });
  assert.equal(blocks.length, 28);
  const seg = (n, i = 0) => blocks[n - 1].segments[i];

  // 01 普通文字：无显式直接属性时仍有空的 direct 对象，不臆造任何字段。
  assert.deepEqual(seg(1).format, { direct: {} });
  assert.equal('characterStyle' in seg(1).format, false);
  // 02/03 颜色。
  assert.equal(seg(2).format.direct.color, '#FF0000');
  assert.equal(seg(3).format.direct.color, '#0000FF');
  // 04 真实底纹；05 高亮不得伪造底纹，二者分离。
  assert.deepEqual(seg(4).format.direct.shading, { pattern: 'clear', fill: '#FFFF00' });
  assert.equal(seg(4).format.direct.highlight, undefined);
  assert.equal(seg(5).format.direct.highlight, 'green');
  assert.equal(seg(5).format.direct.shading, undefined);
  // 06/07 粗体与斜体显式 true；未声明的属性缺省。
  assert.equal(seg(6).format.direct.bold, true);
  assert.equal(seg(6).format.direct.italic, undefined);
  assert.equal(seg(7).format.direct.italic, true);
  // 08/09 下划线样式。
  assert.deepEqual(seg(8).format.direct.underline, { style: 'single' });
  assert.deepEqual(seg(9).format.direct.underline, { style: 'double' });
  // 10 删除线与双删除线，两个 run 互不串用。
  assert.equal(seg(10).format.direct.strike, true);
  assert.equal(seg(10).format.direct.doubleStrike, undefined);
  assert.equal(seg(10, 1).format.direct.doubleStrike, true);
  assert.equal(seg(10, 1).format.direct.strike, undefined);
  // 11 字体。
  assert.deepEqual(seg(11).format.direct.fonts, {
    ascii: 'Calibri',
    hAnsi: 'Calibri',
    eastAsia: '宋体',
  });
  // 12 半磅换算：21→10.5pt、24→12pt、32→16pt。
  assert.equal(seg(12).format.direct.fontSizePt, 10.5);
  assert.equal(seg(12, 1).format.direct.fontSizePt, 12);
  assert.equal(seg(12, 2).format.direct.fontSizePt, 16);
  // 13/14 上下标。
  assert.equal(seg(13, 1).format.direct.verticalAlign, 'subscript');
  assert.equal(seg(14, 1).format.direct.verticalAlign, 'superscript');
  // 15 组合属性。
  assert.equal(seg(15).format.direct.bold, true);
  assert.equal(seg(15).format.direct.italic, true);
  assert.equal(seg(16).format.direct.bold, true);
  assert.equal(seg(16).format.direct.underline.style, 'single');
  // 17 颜色与底纹同时存在。
  assert.equal(seg(17).format.direct.color, '#FF0000');
  assert.deepEqual(seg(17).format.direct.shading, { pattern: 'clear', fill: '#FFFF00' });
  // 18 多项组合；19 字体、颜色、字号。
  assert.equal(seg(18).format.direct.bold, true);
  assert.equal(seg(18).format.direct.italic, true);
  assert.equal(seg(18).format.direct.color, '#0000FF');
  assert.equal(seg(18).format.direct.underline.style, 'single');
  assert.deepEqual(seg(19).format.direct.fonts, {
    ascii: 'Calibri',
    hAnsi: 'Calibri',
    eastAsia: '宋体',
  });
  assert.equal(seg(19).format.direct.color, '#FF0000');
  assert.equal(seg(19).format.direct.fontSizePt, 14);
  // 20 高亮与真实底纹并存，互不覆盖。
  assert.equal(seg(20).format.direct.highlight, 'green');
  assert.deepEqual(seg(20).format.direct.shading, { pattern: 'clear', fill: '#FFFF00' });
  // 21 相邻 run 与公式；中间 run 的组合格式不串到两侧。
  assert.equal(seg(21).format.direct.color, '#FF0000');
  assert.deepEqual(seg(21, 1).format.direct.fonts, {
    ascii: 'Calibri',
    hAnsi: 'Calibri',
    eastAsia: '宋体',
  });
  assert.equal(seg(21, 1).format.direct.bold, true);
  assert.equal(seg(21, 1).format.direct.italic, true);
  assert.equal(seg(21, 1).format.direct.color, '#FF0000');
  assert.equal(seg(21, 1).format.direct.fontSizePt, 14);
  assert.equal(seg(21, 1).format.direct.underline.style, 'single');
  assert.deepEqual(seg(21, 1).format.direct.shading, { pattern: 'clear', fill: '#FFFF00' });
  assert.equal(seg(21, 2).format.direct.color, '#0000FF');
  assert.equal(seg(21, 2).format.direct.bold, undefined);
  assert.equal(seg(21, 2).format.direct.italic, undefined);
  // 22 公式两侧文字与公式节点。
  assert.equal(seg(22).format.direct.bold, true);
  assert.equal(seg(22).format.direct.italic, true);
  assert.equal(seg(22).format.direct.color, '#0000FF');
  assert.equal(seg(22, 2).format.direct.highlight, 'green');
  // 23/25 段落样式不属于 run 直接格式，也不来自 rStyle。
  assert.deepEqual(seg(23).format, { direct: {} });
  assert.equal(seg(25).format.direct.color, '#FF0000');
  assert.equal('characterStyle' in seg(25).format, false);
  // 24/26/27 字符样式引用与显式关闭。
  assert.equal(seg(24).format.characterStyle, 'StrongText');
  assert.equal(seg(24).format.direct.bold, undefined);
  assert.equal(seg(26).format.characterStyle, 'StrongText');
  assert.equal(seg(26).format.direct.bold, false);
  assert.equal(seg(27).format.characterStyle, 'ItalicText');
  assert.equal(seg(27).format.direct.italic, false);
  // 28 继承与直接设置的对照：仅直接设置给出直接属性。
  assert.deepEqual(seg(28).format, { direct: {} });
  assert.equal(seg(28, 1).format.direct.color, '#FF0000');
});

test('直接格式边界：显式关闭、auto、色彩归一、双删除线、cs 字体/字号与默认值', async () => {
  const run = (text, props, ns = '') => `<w:r><w:rPr${ns}>${props}</w:rPr><w:t>${text}</w:t></w:r>`;
  const body =
    '<w:p>' +
    run(
      '甲',
      '<w:b w:val="0"/><w:i w:val="false"/><w:strike w:val="off"/><w:dstrike w:val="0"/>' +
        '<w:bCs/><w:iCs w:val="1"/><w:color w:val="auto"/>',
    ) +
    run(
      '乙',
      '<w:shd w:val="pct25" w:fill="aabbcc" w:color="auto"/>' +
        '<w:u w:color="FF0000"/><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="宋体" w:cs="Arial"/>' +
        '<w:sz w:val="25"/><w:szCs w:val="26"/><w:vertAlign w:val="baseline"/>',
    ) +
    run('丙', '<w:highlight w:val="yellow"/>') +
    run('丁', '<w:color w:val="not-a-color"/><w:u w:val="none"/>') +
    run('戊', '<w:rStyle w:val="Edge"/><w:b w:val="on"/><w:iCs w:val="off"/>') +
    '<w:r><w:t>己</w:t></w:r>' +
    run('庚', '<w:u/>') +
    run(
      '辛',
      '<w:rStyle x:val="Ext"/><w:b x:val="0"/><w:i x:val="0"/><w:color x:val="FF0000"/>' +
        '<w:shd x:val="solid" x:fill="00FF00"/><w:u x:val="double" x:color="00FF00"/>' +
        '<w:sz x:val="48"/><w:szCs x:val="48"/>',
      ' xmlns:x="urn:example:ext"',
    ) +
    run(
      '壬',
      '<w:b w:val="maybe"/><w:i w:val="maybe"/><w:strike w:val="maybe"/>' +
        '<w:dstrike w:val="maybe"/><w:bCs w:val="maybe"/><w:iCs w:val="maybe"/>',
    ) +
    run('癸', '<w:sz w:val="0x20"/><w:szCs w:val="23.5"/>') +
    run(
      '子',
      '<w:sz w:val="0024"/><w:szCs w:val="0"/><w:u w:val="double" x:color="FF0000"/>',
      ' xmlns:x="urn:example:ext"',
    ) +
    run('丑', '<w:sz w:val="0"/><w:szCs w:val="9007199254740992"/>') +
    '</w:p>';
  const fixture = await buildDocx({ body });
  const dir = await mkdtemp(path.join(os.tmpdir(), 'dsh-direct-'));
  try {
    const workFile = path.join(dir, 'draft.docx');
    await writeFile(workFile, fixture);
    const { blocks } = await indexDocx({ workFile }, undefined, { formatDetail: 'direct' });
    const seg = (i) => blocks[0].segments[i];
    assert.deepEqual(seg(0).format.direct, {
      bold: false,
      italic: false,
      strike: false,
      doubleStrike: false,
      boldCs: true,
      italicCs: true,
      color: 'auto',
    });
    assert.deepEqual(seg(1).format.direct, {
      shading: { pattern: 'pct25', fill: '#AABBCC', color: 'auto' },
      underline: { color: '#FF0000' },
      fonts: { ascii: 'Arial', hAnsi: 'Arial', eastAsia: '宋体', cs: 'Arial' },
      fontSizePt: 12.5,
      fontSizeCsPt: 13,
      verticalAlign: 'baseline',
    });
    assert.deepEqual(seg(2).format.direct, { highlight: 'yellow' });
    assert.equal(seg(2).format.direct.shading, undefined, '仅高亮不得伪造底纹');
    assert.equal(seg(3).format.direct.color, undefined, '非法颜色值不输出');
    assert.deepEqual(seg(3).format.direct.underline, { style: 'none' });
    assert.equal(seg(4).format.characterStyle, 'Edge');
    assert.equal(seg(4).format.direct.bold, true);
    assert.equal(seg(4).format.direct.italicCs, false);
    assert.equal(seg(4).format.direct.italic, undefined);
    assert.deepEqual(seg(5).format, { direct: {} });
    // 下划线缺 val 不补 single；无任何有效 W_NS 属性时省略 underline。
    assert.deepEqual(seg(6).format, { direct: {} });
    // 扩展命名空间 x:val/x:color 不参与读取；开关缺少 W_NS val 时按默认 true。
    assert.deepEqual(seg(7).format.direct, { bold: true, italic: true });
    assert.equal('characterStyle' in seg(7).format, false);
    assert.equal(seg(7).format.direct.underline, undefined);
    assert.equal(seg(7).format.direct.color, undefined);
    assert.equal(seg(7).format.direct.shading, undefined);
    assert.equal(seg(7).format.direct.fontSizePt, undefined);
    // 非法开关值不输出。
    assert.deepEqual(seg(8).format, { direct: {} });
    // 半磅仅接受正十进制安全整数：0x20、23.5、0、超大值均忽略。
    assert.deepEqual(seg(9).format, { direct: {} });
    assert.deepEqual(seg(10).format.direct, {
      fontSizePt: 12,
      underline: { style: 'double' },
    });
    assert.deepEqual(seg(11).format, { direct: {} });
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

const STYLES_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';
const stylesDoc = (inner) => `<w:styles xmlns:w="${W_NS}">${inner}</w:styles>`;
const run = (text, rPr = '') =>
  `<w:r>${rPr === '' ? '' : `<w:rPr>${rPr}</w:rPr>`}<w:t>${text}</w:t></w:r>`;
const para = (inner, pStyle) =>
  `<w:p>${pStyle === undefined ? '' : `<w:pPr><w:pStyle w:val="${pStyle}"/></w:pPr>`}${inner}</w:p>`;

/**
 * styles 省略：无样式关系与部件；null：有关系但部件缺失；字符串：原样写入 styles.xml。
 */
async function indexStyles({
  body = '',
  styles,
  parts = {},
  rels = [],
  stylesRelType = STYLES_TYPE,
  detail = 'effective',
  workFile: existing,
} = {}) {
  let workFile = existing;
  let dir;
  if (workFile === undefined) {
    const fixture = await buildDocx({
      body,
      rels: [
        ...rels,
        ...(styles === undefined
          ? []
          : [{ id: 'rIdStyles', type: stylesRelType, target: 'styles.xml' }]),
      ],
      parts: { ...(typeof styles === 'string' ? { 'word/styles.xml': styles } : {}), ...parts },
    });
    dir = await mkdtemp(path.join(os.tmpdir(), 'dsh-styles-'));
    workFile = path.join(dir, 'draft.docx');
    await writeFile(workFile, fixture);
  }
  try {
    return await indexDocx({ workFile }, undefined, { formatDetail: detail });
  } finally {
    if (dir !== undefined) await rm(dir, { recursive: true, force: true });
  }
}

test('Word 固定样本：formatDetail effective/full 继承样式并逐字段标注来源', async () => {
  const manifest = await readDocumentManifest();
  await verifyDocumentFixture(DOCUMENT_FIXTURES.styles, manifest);
  const effective = await indexDocx({ workFile: file }, undefined, {
    formatDetail: 'effective',
  });
  const full = await indexDocx({ workFile: file }, undefined, { formatDetail: 'full' });
  const eseg = (n, i = 0) => effective.blocks[n - 1].segments[i];
  const fseg = (n, i = 0) => full.blocks[n - 1].segments[i];
  for (let n = 1; n <= 28; n++) {
    const format = eseg(n).format;
    assert.deepEqual(Object.keys(format).sort(), ['effective', 'resolution']);
    assert.equal(format.resolution, 'complete');
    assert.deepEqual(eseg(n).format.effective, fseg(n).format.effective);
  }
  // 01：无任何显式声明，不猜测 Word 隐式默认值。
  assert.deepEqual(eseg(1).format.effective, {});
  assert.deepEqual(fseg(1).format, {
    direct: {},
    effective: {},
    resolution: 'complete',
    sources: {},
  });
  // 23：段落样式蓝字。
  assert.deepEqual(eseg(23).format.effective, { color: '#0000FF' });
  assert.deepEqual(fseg(23).format, {
    direct: {},
    effective: { color: '#0000FF' },
    resolution: 'complete',
    sources: { color: { kind: 'paragraphStyle', styleId: 'BlueText' } },
  });
  // 24：字符样式粗体。
  assert.deepEqual(eseg(24).format.effective, { bold: true });
  assert.deepEqual(fseg(24).format, {
    direct: {},
    effective: { bold: true },
    resolution: 'complete',
    characterStyle: 'StrongText',
    sources: { bold: { kind: 'characterStyle', styleId: 'StrongText' } },
  });
  // 25：直接红字覆盖段落样式蓝字。
  assert.deepEqual(fseg(25).format, {
    direct: { color: '#FF0000' },
    effective: { color: '#FF0000' },
    resolution: 'complete',
    sources: { color: { kind: 'direct' } },
  });
  // 26/27：字符样式 toggle 后由直接格式显式关闭。
  assert.deepEqual(fseg(26).format, {
    direct: { bold: false },
    effective: { bold: false },
    resolution: 'complete',
    characterStyle: 'StrongText',
    sources: { bold: { kind: 'direct' } },
  });
  assert.deepEqual(eseg(26).format.effective, { bold: false });
  assert.deepEqual(fseg(27).format, {
    direct: { italic: false },
    effective: { italic: false },
    resolution: 'complete',
    characterStyle: 'ItalicText',
    sources: { italic: { kind: 'direct' } },
  });
  // 28：同一段落内继承蓝字与直接红字逐 run 独立。
  assert.deepEqual(eseg(28, 0).format.effective, { color: '#0000FF' });
  assert.deepEqual(eseg(28, 1).format.effective, { color: '#FF0000' });
  assert.deepEqual(fseg(28, 0).format.sources, {
    color: { kind: 'paragraphStyle', styleId: 'BlueText' },
  });
  assert.deepEqual(fseg(28, 1).format, {
    direct: { color: '#FF0000' },
    effective: { color: '#FF0000' },
    resolution: 'complete',
    sources: { color: { kind: 'direct' } },
  });
});

test('样式继承：docDefaults、默认/指定样式、多级 basedOn、toggle 与字体分槽', async () => {
  const styles = stylesDoc(`
    <w:docDefaults><w:rPrDefault><w:rPr>
      <w:rFonts w:ascii="BaseAscii" w:eastAsia="BaseEA"/>
      <w:sz w:val="20"/><w:color w:val="111111"/><w:b/>
    </w:rPr></w:rPrDefault></w:docDefaults>
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>
      <w:rPr><w:rFonts w:hAnsi="NormalHAnsi" w:cs="NormalCS"/><w:b/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="Mid"><w:basedOn w:val="Normal"/>
      <w:rPr><w:i/><w:color w:val="222222"/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="Leaf"><w:basedOn w:val="Mid"/>
      <w:rPr><w:rFonts w:ascii="LeafAscii"/><w:b/></w:rPr>
    </w:style>
    <w:style w:type="character" w:default="1" w:styleId="DefChar">
      <w:rPr><w:u w:val="single"/></w:rPr>
    </w:style>
    <w:style w:type="character" w:styleId="CharBase">
      <w:rPr><w:strike/><w:sz w:val="30"/></w:rPr>
    </w:style>
    <w:style w:type="character" w:styleId="CharLeaf"><w:basedOn w:val="CharBase"/>
      <w:rPr><w:color w:val="333333"/><w:strike w:val="0"/></w:rPr>
    </w:style>
  `);
  const body =
    para(run('甲', '<w:rStyle w:val="CharLeaf"/>'), 'Leaf') + para(run('乙')) + para(run('丙'));
  const { blocks } = await indexStyles({ styles, body, detail: 'full' });
  const p1 = blocks[0].segments[0].format;
  assert.equal(p1.resolution, 'complete');
  assert.equal('warnings' in p1, false);
  assert.deepEqual(p1.effective, {
    bold: true,
    italic: true,
    strike: true,
    color: '#333333',
    fontSizePt: 15,
    fonts: {
      ascii: 'LeafAscii',
      hAnsi: 'NormalHAnsi',
      eastAsia: 'BaseEA',
      cs: 'NormalCS',
    },
  });
  assert.deepEqual(p1.sources, {
    bold: { kind: 'paragraphStyle', styleId: 'Leaf' },
    italic: { kind: 'paragraphStyle', styleId: 'Mid' },
    strike: { kind: 'characterStyle', styleId: 'CharBase' },
    color: { kind: 'characterStyle', styleId: 'CharLeaf' },
    fontSizePt: { kind: 'characterStyle', styleId: 'CharBase' },
    fonts: {
      ascii: { kind: 'paragraphStyle', styleId: 'Leaf' },
      hAnsi: { kind: 'paragraphStyle', styleId: 'Normal' },
      eastAsia: { kind: 'documentDefaults' },
      cs: { kind: 'paragraphStyle', styleId: 'Normal' },
    },
  });
  assert.equal(p1.characterStyle, 'CharLeaf');
  assert.equal(p1.effective.underline, undefined, '显式字符样式不叠加默认字符样式');
  // 乙/丙：默认段落与默认字符样式；toggle 后粗体关闭。
  for (const index of [1, 2]) {
    assert.deepEqual(blocks[index].segments[0].format.effective, {
      bold: false,
      color: '#111111',
      fontSizePt: 10,
      fonts: {
        ascii: 'BaseAscii',
        hAnsi: 'NormalHAnsi',
        eastAsia: 'BaseEA',
        cs: 'NormalCS',
      },
      underline: { style: 'single' },
    });
    assert.deepEqual(blocks[index].segments[0].format.sources.bold, {
      kind: 'paragraphStyle',
      styleId: 'Normal',
    });
    assert.deepEqual(blocks[index].segments[0].format.sources.underline, {
      style: { kind: 'characterStyle', styleId: 'DefChar' },
    });
  }
});

test('样式 toggle：false 不切换、true 反转，直接格式与 docDefaults 为明确赋值', async () => {
  const styles = stylesDoc(`
    <w:docDefaults><w:rPrDefault><w:rPr><w:b/></w:rPr></w:rPrDefault></w:docDefaults>
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
    <w:style w:type="paragraph" w:styleId="NoToggle"><w:basedOn w:val="Normal"/>
      <w:rPr><w:b w:val="0"/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="Toggle"><w:basedOn w:val="Normal"/>
      <w:rPr><w:b/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="ToggleTwice"><w:basedOn w:val="Toggle"/>
      <w:rPr><w:b/></w:rPr>
    </w:style>
  `);
  const body =
    para(run('无切换'), 'NoToggle') +
    para(run('反转一次'), 'Toggle') +
    para(run('反转两次'), 'ToggleTwice') +
    para(run('直接开', '<w:b w:val="1"/>'), 'NoToggle') +
    para(run('直接关', '<w:b w:val="0"/>'), 'Toggle') +
    para(run('无样式直接开', '<w:b w:val="1"/>'));
  const { blocks } = await indexStyles({ styles, body, detail: 'full' });
  const formats = blocks.map((block) => block.segments[0].format);
  assert.deepEqual(formats[0].effective, { bold: true });
  assert.deepEqual(formats[0].sources.bold, { kind: 'documentDefaults' });
  assert.deepEqual(formats[1].effective, { bold: false });
  assert.deepEqual(formats[1].sources.bold, { kind: 'paragraphStyle', styleId: 'Toggle' });
  assert.deepEqual(formats[2].effective, { bold: true });
  assert.deepEqual(formats[2].sources.bold, {
    kind: 'paragraphStyle',
    styleId: 'ToggleTwice',
  });
  assert.deepEqual(formats[3].effective, { bold: true });
  assert.deepEqual(formats[3].sources.bold, { kind: 'direct' });
  assert.deepEqual(formats[4].effective, { bold: false });
  assert.deepEqual(formats[4].sources.bold, { kind: 'direct' });
  assert.deepEqual(formats[5].effective, { bold: true });
  assert.deepEqual(formats[5].sources.bold, { kind: 'direct' });
  for (const format of formats) assert.equal(format.resolution, 'complete');

  // 无 docDefaults 基线：样式 true 从隐式 false 反转；false 不产生字段。
  const noBaseline = stylesDoc(`
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
    <w:style w:type="paragraph" w:styleId="NoDefaultToggle"><w:basedOn w:val="Normal"/>
      <w:rPr><w:b/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="ExplicitFalse"><w:basedOn w:val="Normal"/>
      <w:rPr><w:b w:val="0"/></w:rPr>
    </w:style>
    <w:style w:type="character" w:default="1" w:styleId="DefItalic">
      <w:rPr><w:i/></w:rPr>
    </w:style>
    <w:style w:type="character" w:styleId="Ioff">
      <w:rPr><w:i w:val="0"/></w:rPr>
    </w:style>
  `);
  const second = await indexStyles({
    styles: noBaseline,
    body:
      para(run('甲'), 'NoDefaultToggle') +
      para(run('乙'), 'ExplicitFalse') +
      para(run('丙', '<w:b w:val="1"/>'), 'ExplicitFalse') +
      para(run('丁', '<w:rStyle w:val="Ioff"/>'), 'ExplicitFalse'),
    detail: 'full',
  });
  const secondFormats = second.blocks.map((block) => block.segments[0].format);
  assert.deepEqual(secondFormats[0].effective, { bold: true, italic: true });
  assert.deepEqual(secondFormats[0].sources.bold, {
    kind: 'paragraphStyle',
    styleId: 'NoDefaultToggle',
  });
  assert.deepEqual(secondFormats[0].sources.italic, {
    kind: 'characterStyle',
    styleId: 'DefItalic',
  });
  assert.deepEqual(secondFormats[1].effective, { italic: true });
  assert.equal('bold' in secondFormats[1].effective, false);
  assert.deepEqual(secondFormats[2].effective, { bold: true, italic: true });
  assert.deepEqual(secondFormats[2].sources.bold, { kind: 'direct' });
  assert.deepEqual(secondFormats[3].effective, {});
  assert.equal(secondFormats[3].characterStyle, 'Ioff');
  for (const format of secondFormats) {
    assert.equal(format.resolution, 'complete');
    assert.equal('warnings' in format, false);
  }
});

test('样式继承：显式 auto/none/nil、字体分槽覆盖与下划线/底纹子字段合并', async () => {
  const styles = stylesDoc(`
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>
      <w:rPr>
        <w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="宋体"/>
        <w:color w:val="FF0000"/>
        <w:u w:val="single" w:color="FF0000"/>
        <w:shd w:val="clear" w:fill="FFFF00"/>
        <w:b/><w:i/><w:sz w:val="24"/><w:highlight w:val="green"/>
      </w:rPr>
    </w:style>
  `);
  const body =
    para(
      run(
        '甲',
        '<w:rFonts w:eastAsia="黑体"/><w:color w:val="auto"/><w:u w:val="none"/>' +
          '<w:shd w:val="nil"/><w:b w:val="0"/><w:i w:val="0"/><w:highlight w:val="none"/>' +
          '<w:szCs w:val="20"/>',
      ),
    ) +
    para(run('乙', '<w:u w:color="00FF00"/><w:shd w:fill="00FFFF"/>')) +
    para(run('丙'));
  const { blocks } = await indexStyles({ styles, body, detail: 'full' });
  const first = blocks[0].segments[0].format;
  assert.deepEqual(first.effective, {
    bold: false,
    italic: false,
    color: 'auto',
    highlight: 'none',
    fontSizePt: 12,
    fontSizeCsPt: 10,
    fonts: { ascii: 'Arial', hAnsi: 'Arial', eastAsia: '黑体' },
    underline: { style: 'none' },
    shading: { pattern: 'nil' },
  });
  assert.deepEqual(first.sources, {
    bold: { kind: 'direct' },
    italic: { kind: 'direct' },
    color: { kind: 'direct' },
    highlight: { kind: 'direct' },
    fontSizePt: { kind: 'paragraphStyle', styleId: 'Normal' },
    fontSizeCsPt: { kind: 'direct' },
    fonts: {
      ascii: { kind: 'paragraphStyle', styleId: 'Normal' },
      hAnsi: { kind: 'paragraphStyle', styleId: 'Normal' },
      eastAsia: { kind: 'direct' },
    },
    underline: { style: { kind: 'direct' } },
    shading: { pattern: { kind: 'direct' } },
  });
  const second = blocks[1].segments[0].format;
  assert.deepEqual(second.effective, {
    bold: true,
    italic: true,
    color: '#FF0000',
    highlight: 'green',
    fontSizePt: 12,
    fonts: { ascii: 'Arial', hAnsi: 'Arial', eastAsia: '宋体' },
    underline: { style: 'single', color: '#00FF00' },
    shading: { pattern: 'clear', fill: '#00FFFF' },
  });
  assert.deepEqual(second.sources.underline, {
    style: { kind: 'paragraphStyle', styleId: 'Normal' },
    color: { kind: 'direct' },
  });
  assert.deepEqual(second.sources.shading, {
    pattern: { kind: 'paragraphStyle', styleId: 'Normal' },
    fill: { kind: 'direct' },
  });
  assert.deepEqual(blocks[2].segments[0].format.effective, {
    bold: true,
    italic: true,
    color: '#FF0000',
    highlight: 'green',
    fontSizePt: 12,
    fonts: { ascii: 'Arial', hAnsi: 'Arial', eastAsia: '宋体' },
    underline: { style: 'single', color: '#FF0000' },
    shading: { pattern: 'clear', fill: '#FFFF00' },
  });
  for (const block of blocks) assert.equal(block.segments[0].format.resolution, 'complete');
});

test('样式降级：缺失/异常/重复/循环/超深样式有界 partial，直接格式不丢失', async () => {
  const colorRun = run('甲', '<w:color w:val="FF0000"/>');
  const missing = await indexStyles({ body: para(colorRun), detail: 'full' });
  assert.deepEqual(missing.blocks[0].segments[0].format, {
    direct: { color: '#FF0000' },
    effective: { color: '#FF0000' },
    resolution: 'partial',
    warnings: ['styles-part-missing'],
    sources: { color: { kind: 'direct' } },
  });
  assert.deepEqual(missing.blocks[0].segments[0].color, '#FF0000');
  const missingPart = await indexStyles({ body: para(colorRun), styles: null });
  assert.deepEqual(missingPart.blocks[0].segments[0].format.warnings, ['styles-part-missing']);
  assert.equal(missingPart.blocks[0].segments[0].format.resolution, 'partial');
  assert.deepEqual(missingPart.blocks[0].segments[0].format.effective, { color: '#FF0000' });
  const malformed = await indexStyles({
    body: para(colorRun),
    styles: `<w:styles xmlns:w="${W_NS}"><w:style>`,
  });
  assert.deepEqual(malformed.blocks[0].segments[0].format.warnings, ['styles-part-invalid']);
  assert.equal(malformed.blocks[0].segments[0].format.resolution, 'partial');
  assert.deepEqual(malformed.blocks[0].segments[0].format.effective, { color: '#FF0000' });
  const wrongRoot = await indexStyles({
    body: para(colorRun),
    styles: `<w:notStyles xmlns:w="${W_NS}"/>`,
  });
  assert.deepEqual(wrongRoot.blocks[0].segments[0].format.warnings, ['styles-part-invalid']);
  assert.deepEqual(wrongRoot.blocks[0].segments[0].format.effective, { color: '#FF0000' });

  const brokenRefs = stylesDoc(`
    <w:style w:type="paragraph" w:default="1" w:styleId="Dup">
      <w:rPr><w:color w:val="111111"/><w:b/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="Dup">
      <w:rPr><w:color w:val="222222"/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="Dup">
      <w:rPr><w:color w:val="333333"/></w:rPr>
    </w:style>
    <w:style w:type="character" w:styleId="Strong">
      <w:rPr><w:color w:val="333333"/></w:rPr>
    </w:style>
    ${['UnusedA', 'UnusedB', 'UnusedC']
      .map(
        (id) =>
          `<w:style w:type="paragraph" w:styleId="${id}"><w:rPr><w:color w:val="444444"/></w:rPr></w:style>` +
          `<w:style w:type="paragraph" w:styleId="${id}"><w:rPr><w:color w:val="555555"/></w:rPr></w:style>`,
      )
      .join('')}
  `);
  const refs = await indexStyles({
    styles: brokenRefs,
    detail: 'full',
    body:
      para(run('甲')) +
      para(run('乙', '<w:rStyle w:val="MissingChar"/>'), 'Ghost') +
      para(run('丙'), 'Strong') +
      para(run('丁', '<w:rStyle w:val="Strong"/>'), 'Dup') +
      para(run('戊', '<w:color w:val="FF0000"/>'), 'Ghost'),
  });
  const r0 = refs.blocks[0].segments[0].format;
  assert.deepEqual(r0.effective, { bold: true, color: '#111111' });
  assert.equal(r0.resolution, 'partial');
  assert.deepEqual(r0.warnings, ['style-duplicate:Dup']);
  const r1 = refs.blocks[1].segments[0].format;
  assert.deepEqual(r1.effective, {});
  assert.equal(r1.resolution, 'partial');
  assert.deepEqual(r1.warnings, ['style-not-found:Ghost', 'style-not-found:MissingChar']);
  const r2 = refs.blocks[2].segments[0].format;
  assert.deepEqual(r2.effective, {});
  assert.deepEqual(r2.warnings, ['style-invalid:Strong']);
  const r3 = refs.blocks[3].segments[0].format;
  assert.deepEqual(r3.effective, { bold: true, color: '#333333' });
  assert.deepEqual(r3.sources.color, { kind: 'characterStyle', styleId: 'Strong' });
  assert.deepEqual(r3.warnings, ['style-duplicate:Dup']);
  const r4 = refs.blocks[4].segments[0].format;
  assert.deepEqual(r4.effective, { color: '#FF0000' });
  assert.deepEqual(r4.warnings, ['style-not-found:Ghost']);

  // 未命中的重复样式不产生 warning；大量重复样式 × 多 run 不会逐 run 膨胀。
  const manyDup = Array.from({ length: 40 }, (_, i) => `Many${i}`);
  const manyDupStyles = stylesDoc(
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr><w:color w:val="111111"/></w:rPr></w:style>` +
      manyDup
        .map(
          (id) =>
            `<w:style w:type="paragraph" w:styleId="${id}"><w:rPr><w:color w:val="111111"/></w:rPr></w:style>` +
            `<w:style w:type="paragraph" w:styleId="${id}"><w:rPr><w:color w:val="222222"/></w:rPr></w:style>`,
        )
        .join(''),
  );
  const untouched = await indexStyles({
    styles: manyDupStyles,
    body: Array.from({ length: 6 }, (_, i) => para(run(`甲${i}`))).join(''),
  });
  for (const block of untouched.blocks) {
    const format = block.segments[0].format;
    assert.deepEqual(format.effective, { color: '#111111' });
    assert.equal(format.resolution, 'complete');
    assert.equal('warnings' in format, false);
  }
  const hitDup = await indexStyles({
    styles: stylesDoc(
      `<w:style w:type="paragraph" w:default="1" w:styleId="Hit"><w:rPr><w:color w:val="111111"/></w:rPr></w:style>` +
        `<w:style w:type="paragraph" w:styleId="Hit"><w:rPr><w:color w:val="222222"/></w:rPr></w:style>`,
    ),
    body: Array.from({ length: 6 }, (_, i) => para(run(`乙${i}`))).join(''),
  });
  for (const block of hitDup.blocks) {
    const format = block.segments[0].format;
    assert.deepEqual(format.effective, { color: '#111111' });
    assert.equal(format.resolution, 'partial');
    assert.deepEqual(format.warnings, ['style-duplicate:Hit']);
  }

  const cyclic = stylesDoc(`
    <w:style w:type="paragraph" w:styleId="A"><w:basedOn w:val="B"/>
      <w:rPr><w:color w:val="AA0000"/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="B"><w:basedOn w:val="A"/>
      <w:rPr><w:color w:val="BB0000"/></w:rPr>
    </w:style>
  `);
  const cycle = await indexStyles({ styles: cyclic, body: para(run('甲'), 'A') });
  const c = cycle.blocks[0].segments[0].format;
  assert.deepEqual(c.effective, { color: '#AA0000' });
  assert.equal(c.resolution, 'partial');
  assert.deepEqual(c.warnings, ['style-cycle:A']);

  const deepStyles = Array.from(
    { length: 40 },
    (_, i) =>
      `<w:style w:type="paragraph"${i === 0 ? ' w:default="1"' : ''} w:styleId="s${i}">` +
      `${i === 0 ? '' : `<w:basedOn w:val="s${i - 1}"/>`}` +
      `<w:rPr><w:color w:val="${i.toString(16).padStart(6, '0')}"/></w:rPr></w:style>`,
  ).join('');
  const deep = await indexStyles({
    styles: stylesDoc(deepStyles),
    body: para(run('甲'), 's39'),
  });
  const d = deep.blocks[0].segments[0].format;
  assert.deepEqual(d.effective, { color: '#000027' });
  assert.equal(d.resolution, 'partial');
  assert.deepEqual(d.warnings, ['style-chain-too-deep:s39']);
});

test('样式 partial：主题字体/颜色/底纹不猜测，直接格式可补全；表格条件格式', async () => {
  const themeStyles = stylesDoc(`
    <w:docDefaults><w:rPrDefault><w:rPr>
      <w:rFonts w:asciiTheme="minorHAnsi" w:eastAsia="宋体"/>
    </w:rPr></w:rPrDefault></w:docDefaults>
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>
      <w:rPr>
        <w:color w:themeColor="accent1"/>
        <w:shd w:val="clear" w:themeFill="accent2" w:themeColor="accent3"/>
      </w:rPr>
    </w:style>
  `);
  const theme = await indexStyles({
    styles: themeStyles,
    body:
      para(run('甲')) +
      para(
        run(
          '乙',
          '<w:rFonts w:ascii="Arial"/><w:color w:val="00FF00"/>' +
            '<w:shd w:val="clear" w:fill="00FFFF" w:color="0000FF"/>',
        ),
      ),
    detail: 'full',
  });
  const t1 = theme.blocks[0].segments[0].format;
  assert.deepEqual(t1.effective, {
    fonts: { eastAsia: '宋体' },
    shading: { pattern: 'clear' },
  });
  assert.equal('color' in t1.effective, false);
  assert.equal('fill' in t1.effective.shading, false);
  assert.equal(t1.resolution, 'partial');
  assert.deepEqual(t1.warnings, ['theme-not-resolved']);
  assert.deepEqual(t1.sources.shading, {
    pattern: { kind: 'paragraphStyle', styleId: 'Normal' },
  });
  const t2 = theme.blocks[1].segments[0].format;
  assert.deepEqual(t2.effective, {
    color: '#00FF00',
    fonts: { ascii: 'Arial', eastAsia: '宋体' },
    shading: { pattern: 'clear', fill: '#00FFFF', color: '#0000FF' },
  });
  assert.equal(t2.resolution, 'complete');
  assert.equal('warnings' in t2, false);

  const table = await indexStyles({
    styles: stylesDoc(`
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>
        <w:rPr><w:color w:val="FF0000"/></w:rPr>
      </w:style>
    `),
    body:
      `<w:tbl><w:tblPr><w:tblStyle w:val="TableNormal"/></w:tblPr>` +
      `<w:tr><w:tc>${para(run('甲'), 'Normal')}</w:tc></w:tr></w:tbl>` +
      `<w:tbl><w:tr><w:tc>${para(run('乙'))}</w:tc></w:tr></w:tbl>`,
  });
  const styledCell = table.blocks[0].children[0].segments[0].format;
  assert.deepEqual(styledCell.effective, { color: '#FF0000' });
  assert.equal(styledCell.resolution, 'partial');
  assert.deepEqual(styledCell.warnings, ['table-conditional-not-resolved']);
  const plainCell = table.blocks[1].children[0].segments[0].format;
  assert.deepEqual(plainCell.effective, { color: '#FF0000' });
  assert.equal(plainCell.resolution, 'complete');
  assert.equal('warnings' in plainCell, false);
});

test('样式继承：正文、超链接、表格、页眉页脚、脚注尾注一致', async () => {
  const styles = stylesDoc(`
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
    <w:style w:type="paragraph" w:styleId="BlueText"><w:basedOn w:val="Normal"/>
      <w:rPr><w:color w:val="0000FF"/></w:rPr>
    </w:style>
    <w:style w:type="character" w:styleId="StrongText">
      <w:rPr><w:b/></w:rPr>
    </w:style>
  `);
  const strongRun = (text) => run(text, '<w:rStyle w:val="StrongText"/>');
  const body =
    `<w:p><w:hyperlink r:id="rIdLink">${strongRun('链接')}</w:hyperlink></w:p>` +
    `<w:tbl><w:tr><w:tc>${para(run('单元格'), 'BlueText')}</w:tc></w:tr></w:tbl>`;
  const parts = {
    'word/header1.xml': partXml(para(run('页眉'), 'BlueText'), 'hdr'),
    'word/footer1.xml': partXml(para(strongRun('页脚')), 'ftr'),
    'word/footnotes.xml': partXml(
      `<w:footnote w:id="1">${para(run('脚注'), 'BlueText')}</w:footnote>`,
      'footnotes',
    ),
    'word/endnotes.xml': partXml(
      `<w:endnote w:id="1">${para(strongRun('尾注'))}</w:endnote>`,
      'endnotes',
    ),
  };
  const rels = [
    { id: 'rIdLink', type: REL_TYPE.hyperlink, target: 'https://example.test/', mode: 'External' },
    { id: 'rIdH', type: REL_TYPE.header, target: 'header1.xml' },
    { id: 'rIdF', type: REL_TYPE.footer, target: 'footer1.xml' },
    { id: 'rIdFN', type: REL_TYPE.footnotes, target: 'footnotes.xml' },
    { id: 'rIdEN', type: REL_TYPE.endnotes, target: 'endnotes.xml' },
  ];
  const { blocks, parts: indexedParts } = await indexStyles({
    styles,
    body,
    parts,
    rels,
    detail: 'full',
  });
  const linkRun = blocks[0].segments[0].segments[0].format;
  assert.deepEqual(linkRun.effective, { bold: true });
  assert.deepEqual(linkRun.sources, {
    bold: { kind: 'characterStyle', styleId: 'StrongText' },
  });
  assert.equal(linkRun.characterStyle, 'StrongText');
  assert.equal(linkRun.resolution, 'complete');
  const cell = blocks[1].children[0].segments[0].format;
  assert.deepEqual(cell.effective, { color: '#0000FF' });
  assert.deepEqual(cell.sources, {
    color: { kind: 'paragraphStyle', styleId: 'BlueText' },
  });
  const header = indexedParts['/header[1]'][0].segments[0].format;
  assert.deepEqual(header.effective, { color: '#0000FF' });
  assert.deepEqual(header.sources.color, { kind: 'paragraphStyle', styleId: 'BlueText' });
  const footer = indexedParts['/footer[1]'][0].segments[0].format;
  assert.deepEqual(footer.effective, { bold: true });
  assert.deepEqual(footer.sources.bold, { kind: 'characterStyle', styleId: 'StrongText' });
  const footnote = indexedParts['/footnotes'][0].segments[0].format;
  assert.deepEqual(footnote.effective, { color: '#0000FF' });
  assert.deepEqual(footnote.sources.color, { kind: 'paragraphStyle', styleId: 'BlueText' });
  const endnote = indexedParts['/endnotes'][0].segments[0].format;
  assert.deepEqual(endnote.effective, { bold: true });
  assert.deepEqual(endnote.sources.bold, { kind: 'characterStyle', styleId: 'StrongText' });
  for (const part of [header, footer, footnote, endnote]) {
    assert.equal(part.resolution, 'complete');
    assert.equal('warnings' in part, false);
  }
});

test('样式默认值：省略 type 默认段落、同类型多 default 后者胜、dstrike 直接赋值', async () => {
  const styles = stylesDoc(`
    <w:style w:type="paragraph" w:default="1" w:styleId="First">
      <w:rPr><w:color w:val="111111"/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:default="1" w:styleId="Second">
      <w:rPr><w:color w:val="222222"/></w:rPr>
    </w:style>
    <w:style w:default="1" w:styleId="Omitted">
      <w:rPr><w:color w:val="333333"/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="Child">
      <w:basedOn w:val="Omitted"/><w:rPr><w:i/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="StrikeBase"><w:rPr><w:dstrike/></w:rPr></w:style>
    <w:style w:type="paragraph" w:styleId="StrikeOn">
      <w:basedOn w:val="StrikeBase"/><w:rPr><w:dstrike/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="StrikeOff">
      <w:basedOn w:val="StrikeOn"/><w:rPr><w:dstrike w:val="0"/></w:rPr>
    </w:style>
  `);
  const { blocks } = await indexStyles({
    styles,
    detail: 'full',
    body:
      para(run('默认')) +
      para(run('第二'), 'Second') +
      para(run('省略'), 'Omitted') +
      para(run('继承'), 'Child') +
      para(run('基'), 'StrikeBase') +
      para(run('双开'), 'StrikeOn') +
      para(run('关闭'), 'StrikeOff') +
      para(run('直接关', '<w:dstrike w:val="0"/>'), 'StrikeOn') +
      para(run('直接开', '<w:dstrike/>'), 'StrikeOff'),
  });
  const formats = blocks.map((block) => block.segments[0].format);
  assert.deepEqual(formats[0].effective, { color: '#333333' });
  assert.deepEqual(formats[0].sources.color, { kind: 'paragraphStyle', styleId: 'Omitted' });
  assert.deepEqual(formats[1].effective, { color: '#222222' });
  assert.deepEqual(formats[1].sources.color, { kind: 'paragraphStyle', styleId: 'Second' });
  assert.deepEqual(formats[2].effective, { color: '#333333' });
  assert.deepEqual(formats[3].effective, { color: '#333333', italic: true });
  assert.deepEqual(formats[3].sources.italic, { kind: 'paragraphStyle', styleId: 'Child' });
  assert.deepEqual(formats[3].sources.color, { kind: 'paragraphStyle', styleId: 'Omitted' });
  assert.deepEqual(formats[4].effective, { doubleStrike: true });
  assert.deepEqual(formats[4].sources.doubleStrike, {
    kind: 'paragraphStyle',
    styleId: 'StrikeBase',
  });
  // 派生样式再次声明 dstrike=true 不反转，仍为 true；false 也直接赋值。
  assert.deepEqual(formats[5].effective, { doubleStrike: true });
  assert.deepEqual(formats[5].sources.doubleStrike, {
    kind: 'paragraphStyle',
    styleId: 'StrikeOn',
  });
  assert.deepEqual(formats[6].effective, { doubleStrike: false });
  assert.deepEqual(formats[6].sources.doubleStrike, {
    kind: 'paragraphStyle',
    styleId: 'StrikeOff',
  });
  assert.deepEqual(formats[7].effective, { doubleStrike: false });
  assert.deepEqual(formats[7].sources.doubleStrike, { kind: 'direct' });
  assert.deepEqual(formats[8].effective, { doubleStrike: true });
  assert.deepEqual(formats[8].sources.doubleStrike, { kind: 'direct' });
  for (const format of formats) {
    assert.equal(format.resolution, 'complete');
    assert.equal('warnings' in format, false);
  }
});

test('样式主题：下划线主题色擦除继承/同层 fallback，themeColor/themeFill=none 不是主题', async () => {
  const styles = stylesDoc(`
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
      <w:rPr><w:u w:val="single" w:color="FF0000"/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="UnderTheme">
      <w:basedOn w:val="Normal"/>
      <w:rPr><w:u w:val="double" w:color="00FF00" w:themeColor="accent1"/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="UnderRestore">
      <w:basedOn w:val="UnderTheme"/><w:rPr><w:u w:color="0000FF"/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="ThemeNone">
      <w:basedOn w:val="Normal"/>
      <w:rPr>
        <w:color w:val="auto" w:themeColor="none"/>
        <w:u w:val="single" w:color="0000FF" w:themeColor="none"/>
        <w:shd w:val="clear" w:fill="FFFF00" w:color="00FF00" w:themeColor="none" w:themeFill="none"/>
      </w:rPr>
    </w:style>
  `);
  const { blocks } = await indexStyles({
    styles,
    detail: 'full',
    body:
      para(run('样式主题'), 'UnderTheme') +
      para(run('直接恢复', '<w:u w:color="0000FF"/>'), 'UnderTheme') +
      para(run('直接擦除', '<w:u w:themeColor="accent1"/>'), 'Normal') +
      para(
        run('同层擦除', '<w:u w:val="single" w:color="00FF00" w:themeColor="accent1"/>'),
        'Normal',
      ) +
      para(run('非主题'), 'ThemeNone') +
      para(run('直接 auto', '<w:color w:val="auto" w:themeColor="none"/>'), 'Normal') +
      para(
        run('直接 none', '<w:u w:val="single" w:color="00FF00" w:themeColor="none"/>'),
        'Normal',
      ) +
      para(run('直接主题色', '<w:color w:val="FF0000" w:themeColor="accent1"/>'), 'Normal') +
      para(run('样式恢复'), 'UnderRestore'),
  });
  const formats = blocks.map((block) => block.segments[0].format);

  // 下划线颜色主题未知：继承色被擦除、style 仍保留，字段缺失且 partial。
  assert.deepEqual(formats[0].effective, { underline: { style: 'double' } });
  assert.equal(formats[0].resolution, 'partial');
  assert.deepEqual(formats[0].warnings, ['theme-not-resolved']);
  assert.deepEqual(formats[0].sources.underline, {
    style: { kind: 'paragraphStyle', styleId: 'UnderTheme' },
  });

  // 更高优先级直接格式明确给色后恢复完整。
  assert.deepEqual(formats[1].effective, {
    underline: { style: 'double', color: '#0000FF' },
  });
  assert.equal(formats[1].resolution, 'complete');
  assert.equal('warnings' in formats[1], false);
  assert.deepEqual(formats[1].sources.underline, {
    style: { kind: 'paragraphStyle', styleId: 'UnderTheme' },
    color: { kind: 'direct' },
  });

  // 直接格式主题色擦除段落样式的显式色，来源中不残留。
  for (const format of [formats[2], formats[3]]) {
    assert.deepEqual(format.effective, { underline: { style: 'single' } });
    assert.equal(format.resolution, 'partial');
    assert.deepEqual(format.warnings, ['theme-not-resolved']);
    assert.equal('color' in format.sources.underline, false);
  }
  assert.deepEqual(formats[2].sources.underline, {
    style: { kind: 'paragraphStyle', styleId: 'Normal' },
  });
  // 同层 w:val 仍是显式下划线样式，其颜色 fallback 被主题引用擦除。
  assert.deepEqual(formats[3].sources.underline, { style: { kind: 'direct' } });

  // themeColor/themeFill=none 不是主题：显式 auto 与具体 fallback 原样保留。
  assert.deepEqual(formats[4].effective, {
    color: 'auto',
    underline: { style: 'single', color: '#0000FF' },
    shading: { pattern: 'clear', fill: '#FFFF00', color: '#00FF00' },
  });
  assert.equal(formats[4].resolution, 'complete');
  assert.equal('warnings' in formats[4], false);
  assert.deepEqual(formats[4].sources.color, {
    kind: 'paragraphStyle',
    styleId: 'ThemeNone',
  });

  // 直接格式的 auto 与 themeColor='none' 的具体颜色同样视为明确值。
  assert.deepEqual(formats[5].effective, {
    color: 'auto',
    underline: { style: 'single', color: '#FF0000' },
  });
  assert.equal(formats[5].resolution, 'complete');
  assert.deepEqual(formats[5].sources.color, { kind: 'direct' });
  assert.deepEqual(formats[6].effective, {
    underline: { style: 'single', color: '#00FF00' },
  });
  assert.equal(formats[6].resolution, 'complete');
  assert.deepEqual(formats[6].sources.underline, {
    style: { kind: 'direct' },
    color: { kind: 'direct' },
  });

  // 直接颜色是真实主题引用：擦除同层 fallback 与来源并标 partial。
  assert.deepEqual(formats[7].effective, {
    underline: { style: 'single', color: '#FF0000' },
  });
  assert.equal(formats[7].resolution, 'partial');
  assert.deepEqual(formats[7].warnings, ['theme-not-resolved']);
  assert.equal('color' in formats[7].effective, false);
  assert.equal('color' in formats[7].sources, false);

  // 更高优先级派生样式明确给色后同样恢复完整。
  assert.deepEqual(formats[8].effective, {
    underline: { style: 'double', color: '#0000FF' },
  });
  assert.equal(formats[8].resolution, 'complete');
  assert.equal('warnings' in formats[8], false);
  assert.deepEqual(formats[8].sources.underline, {
    style: { kind: 'paragraphStyle', styleId: 'UnderTheme' },
    color: { kind: 'paragraphStyle', styleId: 'UnderRestore' },
  });
});

test('pStyle 继承只认 W_NS 属性，保留顶层 style 旧兼容；样式关系精确匹配', async () => {
  const styles = stylesDoc(`
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
      <w:rPr><w:color w:val="111111"/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="BlueText">
      <w:basedOn w:val="Normal"/><w:rPr><w:color w:val="0000FF"/></w:rPr>
    </w:style>
  `);
  const { blocks } = await indexStyles({
    styles,
    body:
      '<w:p xmlns:x="urn:example:ext"><w:pPr><w:pStyle x:val="BlueText"/></w:pPr>' +
      '<w:r><w:t>兼容</w:t></w:r></w:p>' +
      para(run('正常'), 'BlueText') +
      '<w:p xmlns:x="urn:example:ext"><w:pPr><w:pStyle x:val="BlueText" w:val="Ghost"/></w:pPr>' +
      '<w:r><w:t>冲突</w:t></w:r></w:p>',
  });
  // 旧顶层 style 仍兼容扩展命名空间；继承只认 W_NS 的 val（缺失时落到默认样式）。
  assert.equal(blocks[0].style, 'BlueText');
  assert.deepEqual(blocks[0].segments[0].format.effective, { color: '#111111' });
  assert.deepEqual(blocks[0].segments[0].format.resolution, 'complete');
  assert.equal(blocks[1].style, 'BlueText');
  assert.deepEqual(blocks[1].segments[0].format.effective, { color: '#0000FF' });
  // 同时存在 W_NS val 与扩展 val 时，继承按 W_NS 的 Ghost 查找。
  assert.equal(blocks[2].style, 'Ghost');
  assert.deepEqual(blocks[2].segments[0].format.effective, {});
  assert.deepEqual(blocks[2].segments[0].format.resolution, 'partial');
  assert.deepEqual(blocks[2].segments[0].format.warnings, ['style-not-found:Ghost']);

  // 仅精确匹配 R_NS + '/styles'，相似后缀关系不加载样式部件。
  const wrongRel = await indexStyles({
    styles,
    stylesRelType: 'urn:example/styles',
    body: para(run('甲')),
  });
  assert.deepEqual(wrongRel.blocks[0].segments[0].format.effective, {});
  assert.deepEqual(wrongRel.blocks[0].segments[0].format.resolution, 'partial');
  assert.deepEqual(wrongRel.blocks[0].segments[0].format.warnings, ['styles-part-missing']);
});
