import assert from 'node:assert/strict';
import path from 'node:path';
import test from 'node:test';
import { read } from '../lib/src/core/read.js';
import {
  DOCUMENTS_DIR,
  DOCUMENT_FIXTURES,
  readDocumentManifest,
  sha256File,
  verifyDocumentFixture,
} from './fixtures/documents.mjs';
import { W_NS } from './fixtures/docx.mjs';
import { readPart } from './fixtures/office-xml.mjs';
import { STYLE_INHERITANCE } from './fixtures/style-inheritance.mjs';

const file = path.join(DOCUMENTS_DIR, DOCUMENT_FIXTURES.inheritance);
const task = { source: { format: 'docx' }, workFile: file };
const all = (node, tag) => Array.from(node.getElementsByTagNameNS(W_NS, tag));
const attr = (node, tag, key = 'val') => all(node, tag)[0]?.getAttributeNS(W_NS, key);
const readContent = (formatDetail) =>
  read(task, { scope: 'content', includeFormatting: true, formatDetail, limit: 100 });

test('样式继承样本：清单与生成器一致，XML 含 docDefaults、多级样式和同段混合', async () => {
  const manifest = await readDocumentManifest();
  await verifyDocumentFixture(DOCUMENT_FIXTURES.inheritance, manifest);
  assert.equal(
    await sha256File(new URL('./generators/style-inheritance.mjs', import.meta.url)),
    manifest.source.styleInheritanceGeneratorSha256,
  );
  const doc = await readPart(file, 'word/document.xml');
  const ps = all(doc, 'p');
  assert.equal(ps.length, 8);
  for (let n = 1; n <= 8; n++) {
    assert.equal(
      all(ps[n - 1], 't')[0].textContent.startsWith(`INHERIT-${String(n).padStart(2, '0')} `),
      true,
    );
  }
  assert.equal(attr(ps[0], 'pStyle'), undefined);
  for (const n of [2, 3, 4, 5, 6, 7]) assert.equal(attr(ps[n - 1], 'pStyle'), 'Leaf');
  assert.equal(attr(ps[7], 'pStyle'), 'Bare');
  assert.equal(all(ps[6], 'r').length, 3);
  assert.equal(attr(all(ps[6], 'r')[2], 'color'), 'FF0000');

  const styles = await readPart(file, 'word/styles.xml');
  const defaults = all(styles, 'docDefaults')[0];
  const defaultsRPr = all(defaults, 'rPr')[0];
  for (const [key, value] of [
    ['ascii', 'BaseAscii'],
    ['hAnsi', 'BaseHAnsi'],
    ['eastAsia', '宋体'],
    ['cs', 'BaseCS'],
  ]) {
    assert.equal(attr(defaultsRPr, 'rFonts', key), value);
  }
  const style = (id) => all(styles, 'style').find((n) => n.getAttributeNS(W_NS, 'styleId') === id);
  assert.equal(attr(style('Mid'), 'basedOn'), 'Normal');
  assert.equal(attr(style('Leaf'), 'basedOn'), 'Mid');
  assert.equal(attr(style('Leaf'), 'rFonts', 'eastAsia'), '黑体');
  assert.equal(attr(style('CharLeaf'), 'basedOn'), 'CharBase');
  assert.equal(all(style('CharBase'), 'strike').length, 1);
  assert.equal(all(style('CharBase'), 'sz').length, 1);
});

test('样式继承样本：effective 只给有效值，full 另给直接格式、字符样式与逐字段来源', async () => {
  const effective = await readContent('effective');
  const full = await readContent('full');
  assert.equal(effective.totalBlocks, 8);
  assert.equal(full.totalBlocks, 8);
  STYLE_INHERITANCE.forEach((expected, index) => {
    const block = full.blocks[index];
    assert.equal(block.segments.length, expected.formats.length, `INHERIT-${index + 1} run 数`);
    block.segments.forEach((segment, run) => {
      const want = expected.formats[run];
      assert.deepEqual(segment.format, want, `INHERIT-${index + 1} run ${run + 1} full`);
      const short = effective.blocks[index].segments[run].format;
      assert.deepEqual(
        short,
        { effective: want.effective, resolution: want.resolution },
        `INHERIT-${index + 1} run ${run + 1} effective`,
      );
      assert.equal('direct' in short, false);
      assert.equal('sources' in short, false);
      assert.equal('characterStyle' in short, false);
    });
  });
});

test('样式继承样本：compact 投影继承与直接格式为 styleHints，混合段标注字体字号差异', async () => {
  const compact = await read(task, { scope: 'content', view: 'compact', limit: 100 });
  assert.equal(compact.view, 'compact');
  assert.equal(compact.totalBlocks, 8);
  STYLE_INHERITANCE.forEach((expected, index) => {
    const block = compact.blocks[index];
    assert.equal(block.text.startsWith(`INHERIT-${String(index + 1).padStart(2, '0')} `), true);
    assert.deepEqual(block.styleHints, expected.hints, `INHERIT-${index + 1} styleHints`);
    assert.equal('segments' in block, false);
    assert.equal('annotatedPreview' in block, false);
  });
});
