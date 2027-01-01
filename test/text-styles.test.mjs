import assert from 'node:assert/strict';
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
import { W_NS, M_NS } from './fixtures/docx.mjs';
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
