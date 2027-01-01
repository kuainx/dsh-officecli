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
import { THEME_STYLES } from './fixtures/theme-styles.mjs';

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const file = path.join(DOCUMENTS_DIR, DOCUMENT_FIXTURES.themeStyles);
const task = { source: { format: 'docx' }, workFile: file };
const all = (node, tag, ns = W_NS) => Array.from(node.getElementsByTagNameNS(ns, tag));
const attr = (node, tag, key = 'val', ns = W_NS) => all(node, tag, ns)[0]?.getAttributeNS(ns, key);
const readContent = (formatDetail) =>
  read(task, { scope: 'content', includeFormatting: true, formatDetail, limit: 100 });

test('主题样式样本：XML 含独立主题/映射/脚本/高级属性，生成器与清单一致', async () => {
  const manifest = await readDocumentManifest();
  assert.equal(
    await sha256File(new URL('./generators/theme-styles.mjs', import.meta.url)),
    manifest.source.themeStylesGeneratorSha256,
  );
  await verifyDocumentFixture(DOCUMENT_FIXTURES.themeStyles, manifest);

  const doc = await readPart(file, 'word/document.xml');
  const ps = all(doc, 'p');
  assert.equal(ps.length, 15);
  ps.forEach((p, index) => {
    const prefix = index === 9 ? 'THEME-10a' : `THEME-${String(index + 1).padStart(2, '0')}`;
    assert.equal(all(p, 't')[0].textContent.startsWith(prefix), true, `段落 ${prefix}`);
  });
  const styleOf = (p) => all(p, 'pStyle')[0]?.getAttributeNS(W_NS, 'val');
  assert.equal(styleOf(ps[0]), undefined);
  assert.equal(styleOf(ps[11]), 'Advanced');
  assert.equal(styleOf(ps[12]), 'Advanced');
  assert.equal(all(ps[9], 'r').length, 2);
  const underlineTint = all(ps[9], 'u')[1];
  assert.equal(underlineTint.getAttributeNS(W_NS, 'val'), 'double');
  assert.equal(underlineTint.getAttributeNS(W_NS, 'themeColor'), 'accent1');
  assert.equal(underlineTint.getAttributeNS(W_NS, 'themeTint'), '99');
  const fonts = all(ps[8], 'rFonts')[0];
  for (const [key, value] of [
    ['asciiTheme', 'majorAscii'],
    ['hAnsiTheme', 'minorAscii'],
    ['eastAsiaTheme', 'majorEastAsia'],
    ['cstheme', 'majorBidi'],
  ]) {
    assert.equal(fonts.getAttributeNS(W_NS, key), value);
  }
  const shd = all(ps[10], 'shd')[0];
  assert.equal(shd.getAttributeNS(W_NS, 'themeFill'), 'accent1');
  assert.equal(shd.getAttributeNS(W_NS, 'themeFillTint'), '99');
  assert.equal(shd.getAttributeNS(W_NS, 'themeColor'), 'accent2');
  const overrideRPr = all(ps[12], 'rPr')[0];
  assert.equal(all(overrideRPr, 'caps')[0].getAttributeNS(W_NS, 'val'), '0');
  assert.equal(all(overrideRPr, 'smallCaps')[0].getAttributeNS(W_NS, 'val'), '1');
  assert.equal(all(overrideRPr, 'vanish')[0].getAttributeNS(W_NS, 'val'), '0');
  assert.equal(all(overrideRPr, 'spacing')[0].getAttributeNS(W_NS, 'val'), '-10');
  assert.equal(all(overrideRPr, 'w')[0].getAttributeNS(W_NS, 'val'), '80');

  const theme = await readPart(file, 'word/theme/theme1.xml');
  const scheme = all(theme, 'clrScheme', A_NS)[0];
  const accent1 = all(scheme, 'accent1', A_NS)[0];
  assert.equal(all(accent1, 'srgbClr', A_NS)[0].getAttribute('val'), '4472C4');
  const dk1 = all(scheme, 'dk1', A_NS)[0];
  assert.equal(all(dk1, 'sysClr', A_NS)[0].getAttribute('lastClr'), '111111');
  const major = all(theme, 'majorFont', A_NS)[0];
  const hans = all(major, 'font', A_NS).find((n) => n.getAttribute('script') === 'Hans');
  assert.equal(hans?.getAttribute('typeface'), '思源宋体');
  const minor = all(theme, 'minorFont', A_NS)[0];
  assert.equal(all(minor, 'latin', A_NS)[0].getAttribute('typeface'), 'Minor Latin Sans');

  const settings = await readPart(file, 'word/settings.xml');
  assert.equal(attr(settings, 'themeFontLang', 'val'), 'en-US');
  assert.equal(attr(settings, 'themeFontLang', 'eastAsia'), 'zh-CN');
  assert.equal(attr(settings, 'clrSchemeMapping', 't1'), 'dark2');
  assert.equal(attr(settings, 'clrSchemeMapping', 'bg1'), 'light2');
  assert.equal(attr(settings, 'clrSchemeMapping', 'hyperlink'), 'accent3');
  assert.equal(attr(settings, 'clrSchemeMapping', 'followedHyperlink'), 'accent4');

  const styles = await readPart(file, 'word/styles.xml');
  const advanced = all(styles, 'style').find(
    (n) => n.getAttributeNS(W_NS, 'styleId') === 'Advanced',
  );
  const rPr = all(advanced, 'rPr')[0];
  assert.equal(all(rPr, 'caps').length, 1);
  assert.equal(all(rPr, 'vanish').length, 1);
  assert.equal(attr(rPr, 'smallCaps'), '0');
  assert.equal(attr(rPr, 'color', 'themeColor'), 'accent1');
  assert.equal(attr(rPr, 'spacing'), '40');
  assert.equal(attr(rPr, 'w'), '150');
});

test('主题样式样本：effective 只给有效值，full 含主题来源与完整直接格式', async () => {
  const effective = await readContent('effective');
  const full = await readContent('full');
  assert.equal(effective.totalBlocks, THEME_STYLES.length);
  assert.equal(full.totalBlocks, THEME_STYLES.length);
  THEME_STYLES.forEach((expected, index) => {
    const block = full.blocks[index];
    assert.equal(block.segments.length, expected.formats.length, `THEME 段落 ${index + 1} run 数`);
    block.segments.forEach((segment, run) => {
      const want = expected.formats[run];
      assert.deepEqual(segment.format, want, `THEME 段落 ${index + 1} run ${run + 1} full`);
      const short = effective.blocks[index].segments[run].format;
      assert.deepEqual(
        short,
        { effective: want.effective, resolution: want.resolution },
        `THEME 段落 ${index + 1} run ${run + 1} effective`,
      );
      assert.equal('direct' in short, false);
      assert.equal('sources' in short, false);
      assert.equal('warnings' in short, false);
    });
  });
});

test('主题样式样本：compact 投影解析后的主题颜色/底纹与高级字符提示', async () => {
  const compact = await read(task, { scope: 'content', view: 'compact', limit: 100 });
  assert.equal(compact.view, 'compact');
  assert.equal(compact.totalBlocks, THEME_STYLES.length);
  THEME_STYLES.forEach((expected, index) => {
    const block = compact.blocks[index];
    const prefix = index === 9 ? 'THEME-10a' : `THEME-${String(index + 1).padStart(2, '0')}`;
    assert.equal(block.text.startsWith(prefix), true);
    assert.deepEqual(block.styleHints, expected.hints, `THEME 段落 ${index + 1} styleHints`);
    assert.equal('segments' in block, false);
    assert.equal('annotatedPreview' in block, false);
  });
});
