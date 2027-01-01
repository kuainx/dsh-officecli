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
import { W_NS, M_NS, buildDocx } from './fixtures/docx.mjs';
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
