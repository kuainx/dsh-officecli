import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { indexDocx } from '../lib/src/core/docx/index.js';
import { compactBlocks } from '../lib/src/core/docx/compact.js';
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
const THEME_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme';
const SETTINGS_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings';
const themeDoc = (inner) =>
  `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test"><a:themeElements>${inner}</a:themeElements></a:theme>`;
const settingsDoc = (inner) => `<w:settings xmlns:w="${W_NS}">${inner}</w:settings>`;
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
  theme,
  settings,
  parts = {},
  rels = [],
  stylesRelType = STYLES_TYPE,
  themeRelType = THEME_TYPE,
  settingsRelType = SETTINGS_TYPE,
  detail = 'effective',
  workFile: existing,
} = {}) {
  let workFile = existing;
  let dir;
  if (workFile === undefined) {
    const allRels = [
      ...rels,
      ...(styles === undefined
        ? []
        : [{ id: 'rIdStyles', type: stylesRelType, target: 'styles.xml' }]),
      ...(theme === undefined
        ? []
        : [{ id: 'rIdTheme', type: themeRelType, target: 'theme/theme1.xml' }]),
      ...(settings === undefined
        ? []
        : [{ id: 'rIdSettings', type: settingsRelType, target: 'settings.xml' }]),
    ];
    const allParts = {
      ...(typeof styles === 'string' ? { 'word/styles.xml': styles } : {}),
      ...(typeof theme === 'string' ? { 'word/theme/theme1.xml': theme } : {}),
      ...(typeof settings === 'string' ? { 'word/settings.xml': settings } : {}),
      ...parts,
    };
    const fixture = await buildDocx({
      body,
      rels: allRels,
      parts: allParts,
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
    para(run('丙')) +
    para(
      run(
        '关闭时的同层备用色仅保留在 direct',
        '<w:u w:val="none" w:color="FF0000" w:themeColor="accent1"/>' +
          '<w:shd w:val="nil" w:color="ABCDEF" w:fill="FFFF00" w:themeFill="accent2"/>',
      ),
    );
  const { blocks } = await indexStyles({ styles, body, detail: 'full' });
  const off = blocks[3].segments[0].format;
  assert.equal(off.resolution, 'complete');
  assert.equal(off.direct.underline.color, '#FF0000');
  assert.equal(off.direct.shading.fill, '#FFFF00');
  assert.deepEqual(off.effective.underline, { style: 'none' });
  assert.deepEqual(off.effective.shading, { pattern: 'nil' });
  assert.deepEqual(off.sources.underline, { style: { kind: 'direct' } });
  assert.deepEqual(off.sources.shading, { pattern: { kind: 'direct' } });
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
  assert.deepEqual(t1.warnings, [
    'theme-not-resolved',
    'theme-not-resolved:color:theme-part-missing',
    'theme-not-resolved:fonts.ascii:theme-part-missing',
    'theme-not-resolved:shading.color:theme-part-missing',
    'theme-not-resolved:shading.fill:theme-part-missing',
  ]);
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
  assert.deepEqual(formats[0].warnings, [
    'theme-not-resolved',
    'theme-not-resolved:underline.color:theme-part-missing',
  ]);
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
    assert.deepEqual(format.warnings, [
      'theme-not-resolved',
      'theme-not-resolved:underline.color:theme-part-missing',
    ]);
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
  assert.deepEqual(formats[7].warnings, [
    'theme-not-resolved',
    'theme-not-resolved:color:theme-part-missing',
  ]);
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

const colorScheme = (inner) => `<a:clrScheme name="Test">${inner}</a:clrScheme>`;
const fontScheme = (major, minor) =>
  `<a:fontScheme name="Test"><a:majorFont>${major}</a:majorFont><a:minorFont>${minor}</a:minorFont></a:fontScheme>`;
const fontEntry = (script, typeface) => `<a:font script="${script}" typeface="${typeface}"/>`;

test('样式主题：颜色角色/映射/tint/shade/sysClr 解析，fallback 被主题覆盖并保留来源元数据', async () => {
  const theme = themeDoc(
    colorScheme(
      `<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>` +
        `<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>` +
        `<a:dk2><a:srgbClr val="1F497D"/></a:dk2>` +
        `<a:lt2><a:srgbClr val="EEECE1"/></a:lt2>` +
        `<a:accent1><a:srgbClr val="4472C4"/></a:accent1>` +
        `<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>` +
        `<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>` +
        `<a:hlink><a:srgbClr val="0563C1"/></a:hlink>` +
        `<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>`,
    ),
  );
  const settings = settingsDoc(`<w:clrSchemeMapping w:t1="dark2" w:hyperlink="accent2"/>`);
  const styles = stylesDoc(`
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>
    <w:style w:type="paragraph" w:styleId="ThemeColor">
      <w:rPr><w:color w:themeColor="accent1"/></w:rPr>
    </w:style>
  `);
  const colorRun = (rPr) => para(run('色', rPr), 'ThemeColor');
  const body =
    para(run('tint', '<w:color w:val="FF0000" w:themeColor="accent1" w:themeTint="99"/>')) +
    para(run('shade', '<w:color w:val="FF0000" w:themeColor="accent1" w:themeShade="BF"/>')) +
    para(
      run(
        'tintShade',
        '<w:color w:val="FF0000" w:themeColor="accent1" w:themeTint="99" w:themeShade="00"/>',
      ),
    ) +
    para(run('text1', '<w:color w:val="FF0000" w:themeColor="text1"/>')) +
    para(run('background1', '<w:color w:val="FF0000" w:themeColor="background1"/>')) +
    para(run('hyperlink', '<w:color w:val="FF0000" w:themeColor="hyperlink"/>')) +
    para(run('followed', '<w:color w:val="FF0000" w:themeColor="followedHyperlink"/>')) +
    para(run('underline', '<w:u w:val="single" w:color="00FF00" w:themeColor="accent2"/>')) +
    para(
      run(
        'shading',
        '<w:shd w:val="clear" w:fill="FFFF00" w:themeFill="accent1" w:themeFillTint="99" ' +
          'w:color="00FF00" w:themeColor="accent2" w:themeShade="BF"/>',
      ),
    ) +
    para(run('directOverride', '<w:color w:val="123456"/>'), 'ThemeColor') +
    colorRun('<w:color w:val="FF0000" w:themeColor="accent3"/>') +
    para(run('underlineOnly', '<w:u w:themeColor="accent1"/>')) +
    para(run('fillOnly', '<w:shd w:val="clear" w:themeFill="accent1"/>'));
  const { blocks } = await indexStyles({
    styles,
    theme,
    settings,
    detail: 'full',
    body,
  });
  const seg = (n) => blocks[n].segments[0];
  const fmt = (n) => seg(n).format;
  const themeColor = (ref, scheme, extra = {}) => ({
    kind: 'color',
    ref,
    scheme,
    ...extra,
  });

  assert.deepEqual(fmt(0).effective, { color: '#8FAADC' });
  assert.deepEqual(fmt(0).sources.color, {
    kind: 'direct',
    theme: themeColor('accent1', 'accent1', { tint: '99' }),
  });
  assert.equal(fmt(0).resolution, 'complete');
  assert.equal('warnings' in fmt(0), false);
  // 同层 concrete fallback 不被当作有效值；shade 被 tint 忽略。
  assert.deepEqual(fmt(1).effective, { color: '#2F5496' });
  assert.deepEqual(fmt(1).sources.color, {
    kind: 'direct',
    theme: themeColor('accent1', 'accent1', { shade: 'BF' }),
  });
  assert.deepEqual(fmt(2).effective, { color: '#8FAADC' });
  assert.deepEqual(fmt(2).sources.color, {
    kind: 'direct',
    theme: themeColor('accent1', 'accent1', { tint: '99' }),
  });
  // clrSchemeMapping：t1→dark2、hyperlink→accent2；其余缺省用标准映射。
  assert.deepEqual(fmt(3).effective, { color: '#1F497D' });
  assert.deepEqual(fmt(3).sources.color, {
    kind: 'direct',
    theme: themeColor('text1', 'dk2'),
  });
  assert.deepEqual(fmt(4).effective, { color: '#FFFFFF' });
  assert.deepEqual(fmt(4).sources.color, {
    kind: 'direct',
    theme: themeColor('background1', 'lt1'),
  });
  assert.deepEqual(fmt(5).effective, { color: '#ED7D31' });
  assert.deepEqual(fmt(5).sources.color, {
    kind: 'direct',
    theme: themeColor('hyperlink', 'accent2'),
  });
  assert.deepEqual(fmt(6).effective, { color: '#954F72' });
  assert.deepEqual(fmt(6).sources.color, {
    kind: 'direct',
    theme: themeColor('followedHyperlink', 'folHlink'),
  });
  assert.deepEqual(fmt(7).effective, { underline: { style: 'single', color: '#ED7D31' } });
  assert.deepEqual(fmt(7).sources.underline, {
    style: { kind: 'direct' },
    color: { kind: 'direct', theme: themeColor('accent2', 'accent2') },
  });
  assert.deepEqual(fmt(8).effective, {
    shading: { pattern: 'clear', fill: '#8FAADC', color: '#C55A11' },
  });
  assert.deepEqual(fmt(8).sources.shading, {
    pattern: { kind: 'direct' },
    fill: {
      kind: 'direct',
      theme: themeColor('accent1', 'accent1', { tint: '99' }),
    },
    color: {
      kind: 'direct',
      theme: themeColor('accent2', 'accent2', { shade: 'BF' }),
    },
  });
  // 更高优先级直接具体值覆盖样式主题色并恢复完整。
  assert.deepEqual(fmt(9).effective, { color: '#123456' });
  assert.deepEqual(fmt(9).sources.color, { kind: 'direct' });
  assert.equal(fmt(9).resolution, 'complete');
  assert.equal('warnings' in fmt(9), false);
  assert.deepEqual(fmt(10).effective, { color: '#A5A5A5' });
  assert.deepEqual(fmt(10).sources.color, {
    kind: 'direct',
    theme: themeColor('accent3', 'accent3'),
  });
  assert.deepEqual(fmt(11).effective, { underline: { color: '#4472C4' } });
  assert.deepEqual(fmt(12).effective, { shading: { pattern: 'clear', fill: '#4472C4' } });

  const compact = compactBlocks(blocks, () => undefined);
  assert.deepEqual(compact[0].styleHints, ['color:#8FAADC']);
  assert.deepEqual(compact[7].styleHints, ['underline:single']);
  assert.deepEqual(compact[8].styleHints, ['shading:clear', 'shading:#8FAADC']);
  assert.deepEqual(compact[11].styleHints, ['underlineColor:#4472C4']);
  assert.deepEqual(compact[12].styleHints, ['shading:clear', 'shading:#4472C4']);
});

test('样式主题：未解析颜色/字体不泄漏 fallback，字段诊断可定位且被明确覆盖后清除', async () => {
  const theme = themeDoc(
    colorScheme(
      `<a:accent1><a:srgbClr val="4472C4"/></a:accent1>` +
        `<a:accent2><a:srgbClr val="XYZ"/></a:accent2>` +
        `<a:accent3><a:sysClr val="windowText"/></a:accent3>`,
    ),
  );
  const settings = settingsDoc(`<w:clrSchemeMapping w:accent4="bogusRole"/>`);
  const styles = stylesDoc(`
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>
    <w:style w:type="paragraph" w:styleId="ThemeBad">
      <w:basedOn w:val="Normal"/>
      <w:rPr><w:color w:val="FF0000" w:themeColor="accent5"/></w:rPr>
    </w:style>
  `);
  const { blocks } = await indexStyles({
    styles,
    theme,
    settings,
    detail: 'full',
    body:
      para(run('badTint', '<w:color w:val="FF0000" w:themeColor="accent1" w:themeTint="GG"/>')) +
      para(run('missingRole', '<w:color w:val="FF0000" w:themeColor="accent5"/>')) +
      para(run('badSrgb', '<w:color w:val="FF0000" w:themeColor="accent2"/>')) +
      para(run('noLastClr', '<w:color w:val="FF0000" w:themeColor="accent3"/>')) +
      para(run('badMapping', '<w:color w:val="FF0000" w:themeColor="accent4"/>')) +
      para(run('unknownToken', '<w:color w:val="FF0000" w:themeColor="bogus"/>')) +
      para(run('underline', '<w:u w:val="single" w:color="00FF00" w:themeColor="accent5"/>')) +
      para(run('fill', '<w:shd w:val="clear" w:fill="FFFF00" w:themeFill="accent5"/>')) +
      para(run('overridden', '<w:color w:val="010203"/>'), 'ThemeBad') +
      para(run('resolvedOverride', '<w:color w:val="00FF00" w:themeColor="accent1"/>'), 'ThemeBad'),
  });
  const fmt = (n) => blocks[n].segments[0].format;
  const expectUnresolved = (n, field, reason) => {
    assert.equal(fmt(n).resolution, 'partial');
    assert.deepEqual(fmt(n).warnings, [
      'theme-not-resolved',
      `theme-not-resolved:${field}:${reason}`,
    ]);
  };

  assert.deepEqual(fmt(0).effective, {});
  expectUnresolved(0, 'color', 'tint-invalid:GG');
  assert.deepEqual(fmt(1).effective, {});
  expectUnresolved(1, 'color', 'color-role-missing:accent5');
  assert.deepEqual(fmt(2).effective, {});
  expectUnresolved(2, 'color', 'color-invalid:accent2');
  assert.deepEqual(fmt(3).effective, {});
  expectUnresolved(3, 'color', 'color-invalid:accent3');
  assert.deepEqual(fmt(4).effective, {});
  expectUnresolved(4, 'color', 'mapping-invalid:bogusRole');
  assert.deepEqual(fmt(5).effective, {});
  expectUnresolved(5, 'color', 'color-role-missing:bogus');
  assert.deepEqual(fmt(6).effective, { underline: { style: 'single' } });
  expectUnresolved(6, 'underline.color', 'color-role-missing:accent5');
  assert.equal('color' in fmt(6).sources.underline, false);
  assert.deepEqual(fmt(7).effective, { shading: { pattern: 'clear' } });
  expectUnresolved(7, 'shading.fill', 'color-role-missing:accent5');
  assert.equal('fill' in fmt(7).sources.shading, false);
  // 直接具体值/成功主题值覆盖后不再保留过期诊断。
  assert.deepEqual(fmt(8).effective, { color: '#010203' });
  assert.equal(fmt(8).resolution, 'complete');
  assert.equal('warnings' in fmt(8), false);
  assert.deepEqual(fmt(9).effective, { color: '#4472C4' });
  assert.equal(fmt(9).resolution, 'complete');
  assert.equal('warnings' in fmt(9), false);

  // 主题部件异常/关系不匹配：有界降级，不阻断正文，也不泄漏 fallback。
  const invalidTheme = await indexStyles({
    styles,
    theme: '<w:notTheme xmlns:w="urn:not-theme"/>',
    body: para(run('invalid', '<w:color w:val="FF0000" w:themeColor="accent1"/>')),
  });
  assert.deepEqual(invalidTheme.blocks[0].segments[0].format.effective, {});
  assert.deepEqual(invalidTheme.blocks[0].segments[0].format.warnings, [
    'theme-not-resolved',
    'theme-not-resolved:color:theme-part-invalid',
  ]);
  const wrongRel = await indexStyles({
    styles,
    theme,
    themeRelType: 'urn:example/theme',
    body: para(run('wrongRel', '<w:color w:val="FF0000" w:themeColor="accent1"/>')),
  });
  assert.deepEqual(wrongRel.blocks[0].segments[0].format.effective, {});
  assert.deepEqual(wrongRel.blocks[0].segments[0].format.warnings, [
    'theme-not-resolved',
    'theme-not-resolved:color:theme-part-missing',
  ]);
  // 缺少 settings 时颜色映射使用 Word 标准默认值。
  const defaultMapping = await indexStyles({
    styles,
    theme,
    body: para(run('default', '<w:color w:val="FF0000" w:themeColor="accent1"/>')),
  });
  assert.deepEqual(defaultMapping.blocks[0].segments[0].format.effective, { color: '#4472C4' });
});

test('样式主题：显式空白映射/主题引用与缺失 settings 部件不泄漏 fallback', async () => {
  const styles = stylesDoc('<w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>');
  const theme = themeDoc(
    colorScheme(
      '<a:dk1><a:srgbClr val="111111"/></a:dk1>' +
        '<a:accent1><a:srgbClr val="4472C4"/></a:accent1>',
    ) +
      fontScheme(
        '<a:latin typeface="Major Latin"/><a:ea typeface="Major EA"/>',
        '<a:latin typeface="Minor Latin"/>',
      ),
  );
  const { blocks } = await indexStyles({
    styles,
    theme,
    settings: settingsDoc('<w:clrSchemeMapping w:t1="" w:t2="   "/>'),
    detail: 'full',
    body:
      para(run('emptyColor', '<w:color w:val="FF0000" w:themeColor=""/>')) +
      para(run('emptyFill', '<w:shd w:val="clear" w:fill="FFFF00" w:themeFill=""/>')) +
      para(run('spaceColor', '<w:u w:val="single" w:color="00FF00" w:themeColor="   "/>')) +
      para(run('emptyFont', '<w:rFonts w:ascii="Fallback" w:asciiTheme=""/>')) +
      para(run('emptyText1', '<w:color w:val="FF0000" w:themeColor="text1"/>')) +
      para(run('spaceText2', '<w:color w:val="FF0000" w:themeColor="text2"/>')),
  });
  const fmt = (n) => blocks[n].segments[0].format;
  const expectUnresolved = (n, field, reason) => {
    assert.equal(fmt(n).resolution, 'partial');
    assert.deepEqual(fmt(n).warnings, [
      'theme-not-resolved',
      `theme-not-resolved:${field}:${reason}`,
    ]);
  };

  assert.deepEqual(fmt(0).effective, {});
  expectUnresolved(0, 'color', 'color-role-missing:themeColor');
  assert.deepEqual(fmt(1).effective, { shading: { pattern: 'clear' } });
  expectUnresolved(1, 'shading.fill', 'color-role-missing:themeColor');
  assert.equal('fill' in fmt(1).sources.shading, false);
  assert.deepEqual(fmt(2).effective, { underline: { style: 'single' } });
  expectUnresolved(2, 'underline.color', 'color-role-missing:themeColor');
  assert.equal('color' in fmt(2).sources.underline, false);
  assert.deepEqual(fmt(3).effective, {});
  expectUnresolved(3, 'fonts.ascii', 'font-role-missing:themeFont');
  assert.deepEqual(fmt(4).effective, {});
  expectUnresolved(4, 'color', 'mapping-invalid:empty');
  assert.deepEqual(fmt(5).effective, {});
  expectUnresolved(5, 'color', 'mapping-invalid:empty');

  // settings 关系存在但目标部件缺失：按 invalid 处理，不套缺省映射也不猜脚本。
  const noEaTheme = themeDoc(
    colorScheme('<a:dk1><a:srgbClr val="111111"/></a:dk1>') +
      fontScheme('<a:latin typeface="Major Latin"/>', '<a:latin typeface="Minor Latin"/>'),
  );
  const missingSettings = await indexStyles({
    styles,
    theme: noEaTheme,
    settings: null,
    detail: 'full',
    body:
      para(run('missingMapping', '<w:color w:val="FF0000" w:themeColor="text1"/>')) +
      para(run('missingLang', '<w:rFonts w:eastAsiaTheme="majorEastAsia"/>')),
  });
  const missingFmt = (n) => missingSettings.blocks[n].segments[0].format;
  assert.deepEqual(missingFmt(0).effective, {});
  assert.deepEqual(missingFmt(0).warnings, [
    'theme-not-resolved',
    'theme-not-resolved:color:settings-part-invalid',
  ]);
  assert.deepEqual(missingFmt(1).effective, {});
  assert.deepEqual(missingFmt(1).warnings, [
    'theme-not-resolved',
    'theme-not-resolved:fonts.eastAsia:settings-part-invalid',
  ]);
});

test('样式主题：字体 major/minor 分槽、themeFontLang 脚本映射与未知语言不猜测', async () => {
  const theme = themeDoc(
    fontScheme(
      '<a:latin typeface="Major Latin"/><a:ea typeface="Major EA"/><a:cs typeface="Major CS"/>' +
        fontEntry('Hans', '思源宋体') +
        fontEntry('Hant', '思源宋體') +
        fontEntry('Hang', '맑은 고딕'),
      '<a:latin typeface="Minor Latin"/><a:ea typeface="Minor EA"/><a:cs typeface="Minor CS"/>' +
        fontEntry('Hans', '等线'),
    ),
  );
  const lang = (eastAsia) =>
    settingsDoc(
      (eastAsia === undefined ? '' : `<w:themeFontLang w:val="en-US" w:eastAsia="${eastAsia}"/>`) +
        `<w:clrSchemeMapping w:t1="dark1"/>`,
    );
  const styles = stylesDoc(`
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>
    <w:style w:type="paragraph" w:styleId="ThemeAscii">
      <w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/></w:rPr>
    </w:style>
  `);
  const { blocks } = await indexStyles({
    styles,
    theme,
    settings: lang('zh-CN'),
    detail: 'full',
    body:
      para(
        run(
          'major',
          '<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" ' +
            'w:eastAsiaTheme="majorEastAsia" w:cstheme="majorBidi"/>',
        ),
      ) +
      para(run('minorHans', '<w:rFonts w:eastAsiaTheme="minorEastAsia"/>')) +
      para(run('directOverride', '<w:rFonts w:ascii="Arial"/>'), 'ThemeAscii') +
      para(run('crossLatinSlot', '<w:rFonts w:eastAsiaTheme="majorHAnsi"/>')) +
      para(run('minorCs', '<w:rFonts w:cstheme="minorBidi"/>')) +
      para(run('asciiLatin', '<w:rFonts w:asciiTheme="majorAscii"/>')) +
      para(run('minorLatin', ''), 'ThemeAscii') +
      para(run('badRole', '<w:rFonts w:asciiTheme="majorFoo"/>')) +
      para(run('minorAscii', '<w:rFonts w:asciiTheme="minorAscii"/>')) +
      para(run('crossSlots', '<w:rFonts w:asciiTheme="majorEastAsia" w:cstheme="majorHAnsi"/>')),
  });
  const fmt = (n) => blocks[n].segments[0].format;
  const themeFont = (ref, family, extra = {}) => ({
    kind: 'font',
    ref,
    family,
    ...extra,
  });
  const latin = { kind: 'direct', theme: themeFont('majorHAnsi', 'major') };

  assert.deepEqual(fmt(0).effective, {
    fonts: {
      ascii: 'Major Latin',
      hAnsi: 'Major Latin',
      eastAsia: '思源宋体',
      cs: 'Major CS',
    },
  });
  assert.deepEqual(fmt(0).sources.fonts, {
    ascii: latin,
    hAnsi: latin,
    eastAsia: {
      kind: 'direct',
      theme: themeFont('majorEastAsia', 'major', { script: 'Hans' }),
    },
    cs: { kind: 'direct', theme: themeFont('majorBidi', 'major') },
  });
  assert.equal(fmt(0).resolution, 'complete');
  assert.deepEqual(fmt(1).effective, { fonts: { eastAsia: '等线' } });
  assert.deepEqual(fmt(1).sources.fonts.eastAsia, {
    kind: 'direct',
    theme: themeFont('minorEastAsia', 'minor', { script: 'Hans' }),
  });
  // 直接具体字体覆盖样式主题字体后恢复完整。
  assert.deepEqual(fmt(2).effective, { fonts: { ascii: 'Arial' } });
  assert.equal(fmt(2).resolution, 'complete');
  assert.equal('warnings' in fmt(2), false);
  // 任一合法 ST_Theme 都可以引用到任一目标槽：token 决定取哪种字体。
  assert.deepEqual(fmt(3).effective, { fonts: { eastAsia: 'Major Latin' } });
  assert.deepEqual(fmt(3).sources.fonts.eastAsia, {
    kind: 'direct',
    theme: themeFont('majorHAnsi', 'major'),
  });
  assert.equal(fmt(3).resolution, 'complete');
  assert.deepEqual(fmt(4).effective, { fonts: { cs: 'Minor CS' } });
  assert.deepEqual(fmt(4).sources.fonts.cs, {
    kind: 'direct',
    theme: themeFont('minorBidi', 'minor'),
  });
  assert.equal(fmt(4).resolution, 'complete');
  // ST_Theme 的 majorAscii/minorAscii 映射到 latin 槽位。
  assert.deepEqual(fmt(5).effective, { fonts: { ascii: 'Major Latin' } });
  assert.deepEqual(fmt(5).sources.fonts.ascii, {
    kind: 'direct',
    theme: themeFont('majorAscii', 'major'),
  });
  assert.equal(fmt(5).resolution, 'complete');
  assert.deepEqual(fmt(6).effective, { fonts: { ascii: 'Minor Latin' } });
  assert.deepEqual(fmt(6).sources.fonts.ascii, {
    kind: 'paragraphStyle',
    styleId: 'ThemeAscii',
    theme: themeFont('minorHAnsi', 'minor'),
  });
  assert.deepEqual(fmt(7).effective, {});
  assert.deepEqual(fmt(7).warnings, [
    'theme-not-resolved',
    'theme-not-resolved:fonts.ascii:font-role-missing:majorFoo',
  ]);
  assert.deepEqual(fmt(8).effective, { fonts: { ascii: 'Minor Latin' } });
  assert.deepEqual(fmt(8).sources.fonts.ascii, {
    kind: 'direct',
    theme: themeFont('minorAscii', 'minor'),
  });
  assert.equal(fmt(8).resolution, 'complete');
  assert.deepEqual(fmt(9).effective, {
    fonts: { ascii: '思源宋体', cs: 'Major Latin' },
  });
  assert.deepEqual(fmt(9).sources.fonts.ascii, {
    kind: 'direct',
    theme: themeFont('majorEastAsia', 'major', { script: 'Hans' }),
  });
  assert.deepEqual(fmt(9).sources.fonts.cs, {
    kind: 'direct',
    theme: themeFont('majorHAnsi', 'major'),
  });
  assert.equal(fmt(9).resolution, 'complete');

  const hant = await indexStyles({
    styles,
    theme,
    settings: lang('zh-TW'),
    body: para(run('hant', '<w:rFonts w:eastAsiaTheme="majorEastAsia"/>')),
  });
  assert.deepEqual(hant.blocks[0].segments[0].format.effective, {
    fonts: { eastAsia: '思源宋體' },
  });
  const hang = await indexStyles({
    styles,
    theme,
    settings: lang('ko-KR'),
    body: para(run('hang', '<w:rFonts w:eastAsiaTheme="majorEastAsia"/>')),
  });
  assert.deepEqual(hang.blocks[0].segments[0].format.effective, {
    fonts: { eastAsia: '맑은 고딕' },
  });
  // 已知语言但无脚本项：退回显式 a:ea，不猜测脚本。
  const langFallback = await indexStyles({
    styles,
    theme,
    settings: lang('ja-JP'),
    body: para(run('langFallback', '<w:rFonts w:eastAsiaTheme="majorEastAsia"/>')),
  });
  assert.deepEqual(langFallback.blocks[0].segments[0].format.effective, {
    fonts: { eastAsia: 'Major EA' },
  });
  // 未知语言且 a:ea 为空：不猜测脚本，字段省略并给可定位诊断。
  const bareTheme = themeDoc(
    fontScheme(
      '<a:latin typeface="Only Latin"/>' + fontEntry('Hans', '思源宋体'),
      '<a:latin typeface="Minor Latin"/>',
    ),
  );
  const unknownLang = await indexStyles({
    styles,
    theme: bareTheme,
    settings: lang('xx-YY'),
    body: para(run('unknown', '<w:rFonts w:eastAsiaTheme="majorEastAsia"/>')),
  });
  assert.deepEqual(unknownLang.blocks[0].segments[0].format.effective, {});
  assert.deepEqual(unknownLang.blocks[0].segments[0].format.warnings, [
    'theme-not-resolved',
    'theme-not-resolved:fonts.eastAsia:font-script-unknown:xx-YY',
  ]);
  const noLang = await indexStyles({
    styles,
    theme: bareTheme,
    body: para(run('noLang', '<w:rFonts w:eastAsiaTheme="majorEastAsia"/>')),
  });
  assert.deepEqual(noLang.blocks[0].segments[0].format.warnings, [
    'theme-not-resolved',
    'theme-not-resolved:fonts.eastAsia:font-lang-missing',
  ]);
  const missingScript = await indexStyles({
    styles,
    theme: bareTheme,
    settings: lang('ja-JP'),
    body: para(run('missingScript', '<w:rFonts w:eastAsiaTheme="majorEastAsia"/>')),
  });
  assert.deepEqual(missingScript.blocks[0].segments[0].format.warnings, [
    'theme-not-resolved',
    'theme-not-resolved:fonts.eastAsia:font-script-missing:Jpan',
  ]);
});

test('样式主题：严格属性命名空间、DrawingML 变换与损坏 settings 不猜测', async () => {
  const styles = stylesDoc('<w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>');
  const colorPara = (rPr) => para(run('色', rPr));
  // 仅带命名空间的 x:val 不是合法的 DrawingML 值。
  const namespaced = await indexStyles({
    styles,
    theme: themeDoc(
      colorScheme('<a:accent1><a:srgbClr xmlns:x="urn:x-test" x:val="4472C4"/></a:accent1>'),
    ),
    body: colorPara('<w:color w:val="FF0000" w:themeColor="accent1"/>'),
  });
  assert.deepEqual(namespaced.blocks[0].segments[0].format.effective, {});
  assert.deepEqual(namespaced.blocks[0].segments[0].format.warnings, [
    'theme-not-resolved',
    'theme-not-resolved:color:color-invalid:accent1',
  ]);

  // 颜色项内的 DrawingML 子变换（如 a:lumMod）未支持时不得按原色给出 complete。
  const transformed = await indexStyles({
    styles,
    theme: themeDoc(
      colorScheme(
        '<a:accent1><a:srgbClr val="4472C4"/></a:accent1>' +
          '<a:accent2><a:srgbClr val="4472C4"><a:lumMod val="60000"/></a:srgbClr></a:accent2>',
      ),
    ),
    body:
      colorPara('<w:color w:val="FF0000" w:themeColor="accent1"/>') +
      colorPara('<w:color w:val="00FF00" w:themeColor="accent2"/>'),
  });
  assert.deepEqual(transformed.blocks[0].segments[0].format.effective, { color: '#4472C4' });
  assert.equal(transformed.blocks[0].segments[0].format.resolution, 'complete');
  assert.deepEqual(transformed.blocks[1].segments[0].format.effective, {});
  assert.deepEqual(transformed.blocks[1].segments[0].format.warnings, [
    'theme-not-resolved',
    'theme-not-resolved:color:color-transform-unsupported:lumMod',
  ]);

  // settings 错误根或损坏：不套用默认映射、不按主题字体猜中文脚本；无需映射的角色仍可解析。
  const theme = themeDoc(
    colorScheme('<a:dk1><a:srgbClr val="111111"/></a:dk1>') +
      fontScheme(
        '<a:latin typeface="Major Latin"/>' + fontEntry('Hans', '思源宋体'),
        '<a:latin typeface="Minor Latin"/>',
      ),
  );
  const body =
    colorPara('<w:color w:val="FF0000" w:themeColor="text1"/>') +
    para(run('字', '<w:rFonts w:eastAsiaTheme="majorEastAsia"/>')) +
    colorPara('<w:color w:val="FF0000" w:themeColor="dark1"/>');
  for (const settings of [
    `<w:notSettings xmlns:w="${W_NS}"><w:clrSchemeMapping w:t1="dark2"/>` +
      '<w:themeFontLang w:val="en-US" w:eastAsia="zh-CN"/></w:notSettings>',
    `<w:settings xmlns:w="${W_NS}"><w:clrSchemeMapping w:t1="dark2">`,
  ]) {
    const { blocks } = await indexStyles({ styles, theme, settings, body });
    const mapping = blocks[0].segments[0].format;
    assert.deepEqual(mapping.effective, {});
    assert.deepEqual(mapping.warnings, [
      'theme-not-resolved',
      'theme-not-resolved:color:settings-part-invalid',
    ]);
    const script = blocks[1].segments[0].format;
    assert.deepEqual(script.effective, {});
    assert.deepEqual(script.warnings, [
      'theme-not-resolved',
      'theme-not-resolved:fonts.eastAsia:settings-part-invalid',
    ]);
    const direct = blocks[2].segments[0].format;
    assert.deepEqual(direct.effective, { color: '#111111' });
    assert.equal(direct.resolution, 'complete');
  }
});

test('高级字符属性：spacingPt/scalePercent/caps/smallCaps/hidden 直接、toggle 继承与 compact 提示', async () => {
  const styles = stylesDoc(`
    <w:docDefaults><w:rPrDefault><w:rPr>
      <w:spacing w:val="20"/><w:caps/><w:smallCaps w:val="1"/><w:w w:val="120"/>
    </w:rPr></w:rPrDefault></w:docDefaults>
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
      <w:rPr><w:caps/><w:smallCaps/><w:vanish/><w:w w:val="150"/></w:rPr>
    </w:style>
  `);
  const body =
    para(run('继承', ''), 'Normal') +
    para(
      run(
        '关闭',
        '<w:caps w:val="0"/><w:smallCaps w:val="false"/><w:vanish w:val="0"/>' +
          '<w:spacing w:val="-10"/><w:w w:val="600"/>',
      ),
      'Normal',
    );
  const { blocks } = await indexStyles({ styles, detail: 'full', body });
  const fmt = (n) => blocks[n].segments[0].format;
  assert.deepEqual(fmt(0).effective, {
    spacingPt: 1,
    scalePercent: 150,
    caps: false,
    smallCaps: false,
    hidden: true,
  });
  assert.deepEqual(fmt(0).sources, {
    spacingPt: { kind: 'documentDefaults' },
    scalePercent: { kind: 'paragraphStyle', styleId: 'Normal' },
    caps: { kind: 'paragraphStyle', styleId: 'Normal' },
    smallCaps: { kind: 'paragraphStyle', styleId: 'Normal' },
    hidden: { kind: 'paragraphStyle', styleId: 'Normal' },
  });
  assert.equal(fmt(0).resolution, 'complete');
  assert.deepEqual(fmt(1).effective, {
    spacingPt: -0.5,
    scalePercent: 600,
    caps: false,
    smallCaps: false,
    hidden: false,
  });
  assert.deepEqual(fmt(1).direct, {
    spacingPt: -0.5,
    scalePercent: 600,
    caps: false,
    smallCaps: false,
    hidden: false,
  });
  assert.deepEqual(fmt(1).sources, {
    spacingPt: { kind: 'direct' },
    scalePercent: { kind: 'direct' },
    caps: { kind: 'direct' },
    smallCaps: { kind: 'direct' },
    hidden: { kind: 'direct' },
  });

  const compact = compactBlocks(blocks, () => undefined);
  assert.deepEqual(compact[0].styleHints, [
    'caps:off',
    'smallCaps:off',
    'hidden',
    'spacing:1pt',
    'scale:150%',
  ]);
  assert.deepEqual(compact[1].styleHints, [
    'caps:off',
    'smallCaps:off',
    'hidden:off',
    'spacing:-0.5pt',
    'scale:600%',
    'explicitOff',
  ]);

  // direct 模式保留显式声明；非法数值/开关值不输出。
  const direct = await indexStyles({
    detail: 'direct',
    body:
      para(
        run(
          'direct',
          '<w:spacing w:val="-10"/><w:w w:val="600"/><w:caps/><w:smallCaps w:val="0"/>' +
            '<w:vanish w:val="true"/>',
        ),
      ) +
      para(
        run(
          'invalid',
          '<w:spacing w:val="23.5"/><w:w w:val="601"/><w:w w:val="0"/>' +
            '<w:caps w:val="maybe"/><w:smallCaps w:val="0"/>',
        ),
      ),
  });
  assert.deepEqual(direct.blocks[0].segments[0].format, {
    direct: {
      spacingPt: -0.5,
      scalePercent: 600,
      caps: true,
      smallCaps: false,
      hidden: true,
    },
  });
  assert.deepEqual(direct.blocks[1].segments[0].format, {
    direct: { smallCaps: false },
  });
});

test('高级字符属性：caps 与 smallCaps 互斥时保留 direct、省略 effective/来源并告警', async () => {
  const styles = stylesDoc(`
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>
    <w:style w:type="paragraph" w:styleId="Conflict">
      <w:rPr><w:caps/><w:smallCaps/><w:color w:val="123456"/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:styleId="SmallOnly">
      <w:rPr><w:smallCaps/></w:rPr>
    </w:style>
  `);
  const { blocks } = await indexStyles({
    styles,
    detail: 'full',
    body:
      para(run('directConflict', '<w:caps/><w:smallCaps/><w:color w:val="FF0000"/>')) +
      para(run('inheritedConflict', ''), 'Conflict') +
      para(run('mixedConflict', '<w:caps/>'), 'SmallOnly'),
  });
  const fmt = (n) => blocks[n].segments[0].format;

  // 直接声明互斥：direct 原始两项保留，effective/来源均不输出两项。
  assert.deepEqual(fmt(0).direct, {
    caps: true,
    smallCaps: true,
    color: '#FF0000',
  });
  assert.deepEqual(fmt(0).effective, { color: '#FF0000' });
  assert.deepEqual(fmt(0).sources, { color: { kind: 'direct' } });
  assert.equal(fmt(0).resolution, 'partial');
  assert.deepEqual(fmt(0).warnings, ['caps-smallcaps-conflict']);

  // 继承冲突：direct 为空，同样省略 effective 两项及其来源。
  assert.deepEqual(fmt(1).direct, {});
  assert.deepEqual(fmt(1).effective, { color: '#123456' });
  assert.deepEqual(fmt(1).sources, { color: { kind: 'paragraphStyle', styleId: 'Conflict' } });
  assert.equal(fmt(1).resolution, 'partial');
  assert.deepEqual(fmt(1).warnings, ['caps-smallcaps-conflict']);

  // 直接声明与继承结果冲突：仅保留直接原始 caps，最终两项均不可确定。
  assert.deepEqual(fmt(2).direct, { caps: true });
  assert.deepEqual(fmt(2).effective, {});
  assert.deepEqual(fmt(2).sources, {});
  assert.equal(fmt(2).resolution, 'partial');
  assert.deepEqual(fmt(2).warnings, ['caps-smallcaps-conflict']);

  const compact = compactBlocks(blocks, () => undefined);
  assert.deepEqual(compact[0].styleHints, ['color:#FF0000']);
  assert.deepEqual(compact[1].styleHints, ['color:#123456']);
  assert.equal(compact[2].styleHints, undefined);
});
