// 中文自定义段落/字符样式固定样本：XML、继承后的有效格式与来源、段落层次和 compact 提示。
import assert from 'node:assert/strict';
import path from 'node:path';
import test from 'node:test';
import { read } from '../lib/src/core/read.js';
import {
  DOCUMENTS_DIR,
  readDocumentManifest,
  sha256File,
  verifyDocumentFixture,
} from './fixtures/documents.mjs';
import { W_NS } from './fixtures/docx.mjs';
import { readPart } from './fixtures/office-xml.mjs';

const fixtureName = 'chinese-styles.docx';
const file = path.join(DOCUMENTS_DIR, fixtureName);
const task = { source: { format: 'docx' }, workFile: file };
const all = (node, tag, ns = W_NS) => Array.from(node.getElementsByTagNameNS(ns, tag));
const attr = (node, tag, key = 'val', ns = W_NS) => all(node, tag, ns)[0]?.getAttributeNS(ns, key);
const readContent = (formatDetail) =>
  read(task, { scope: 'content', includeFormatting: true, formatDetail, limit: 100 });

const PLAIN_RUN_TEXT = '任何写作辅助工具的使用都应以作者的真实参与为前提';
const DIRECT_COLOR_RUN_TEXT = '对超出辅助范围的内容应主动说明并承担相应责任';

const PARAGRAPH_STYLES = {
  PaperTitle: '论文标题',
  PaperAuthor: '作者',
  PaperAffiliation: '作者单位',
  PaperAbstract: '论文摘要',
  PaperKeywords: '论文关键词',
  PaperHeading: '一级标题',
  PaperBody: '论文正文',
  PaperQuote: '引文',
  PaperReferenceHeading: '参考文献标题',
  PaperReference: '参考文献条目',
};
const CHARACTER_STYLES = {
  PaperEmphasis: '重点强调',
  PaperKeyTerm: '关键术语',
  PaperCitation: '文献引用',
  PaperLatin: '西文标题',
};
const PARAGRAPH_IDS = [
  'PaperTitle',
  'PaperAuthor',
  'PaperAffiliation',
  'PaperAbstract',
  'PaperKeywords',
  'PaperHeading',
  'PaperBody',
  'PaperBody',
  'PaperHeading',
  'PaperBody',
  'PaperQuote',
  'PaperBody',
  'PaperReferenceHeading',
  'PaperReference',
  'PaperReference',
  'PaperReference',
];

test('中文样式样本：清单与生成器摘要、真实 customStyle、显式 EastAsia 与 run 结构', async () => {
  const manifest = await readDocumentManifest();
  assert.equal(
    await sha256File(new URL('./generators/chinese-styles.mjs', import.meta.url)),
    manifest.source.chineseStylesGeneratorSha256,
  );
  await verifyDocumentFixture(fixtureName, manifest);

  const doc = await readPart(file, 'word/document.xml');
  const ps = all(doc, 'p');
  assert.equal(ps.length, 16);
  const reference = all(ps[15], 't')[0];
  assert.equal(reference.textContent, '[3] UNESCO. ');
  assert.equal(reference.getAttribute('xml:space'), 'preserve');
  ps.forEach((p, index) => {
    assert.equal(attr(p, 'pStyle'), PARAGRAPH_IDS[index], `P${index + 1} 段落样式`);
  });
  const runs = (n) => all(ps[n - 1], 'r');
  const texts = (n) =>
    runs(n).map((run) =>
      all(run, 't')
        .map((t) => t.textContent)
        .join(''),
    );

  // A4 与页面留白；正文位于同一节，无分页符。
  assert.equal(attr(doc, 'pgSz', 'w'), '11906');
  assert.equal(attr(doc, 'pgSz', 'h'), '16838');
  for (const [key, value] of [
    ['top', '1134'],
    ['right', '1418'],
    ['bottom', '1134'],
    ['left', '1418'],
  ]) {
    assert.equal(attr(doc, 'pgMar', key), value, `页边距 ${key}`);
  }
  assert.equal(all(doc, 'br').length, 0);
  assert.equal(all(doc, 'sectPr').length, 1);

  // 标题、作者与单位：各一段一 run，文字完整。
  assert.deepEqual(texts(1), ['人工智能辅助学术写作的规范与边界']);
  assert.deepEqual(texts(2), ['李明　张华　王芳']);
  assert.deepEqual(texts(3), ['（清源大学计算机学院，北京 100084）']);
  assert.equal(all(runs(1)[0], 'rPr').length, 0, '标题格式来自段落样式');

  // 摘要与关键词：引导标签使用 PaperEmphasis，其余为无字符样式文本。
  for (const n of [4, 5]) {
    assert.equal(runs(n).length, 2);
    assert.equal(attr(runs(n)[0], 'rStyle'), 'PaperEmphasis');
    assert.equal(all(runs(n)[1], 'rPr').length, 0);
  }
  assert.equal(texts(4)[0], '摘　要：');
  assert.equal(texts(5)[0], '关键词：');

  // 一、引言：引文上标与关键术语分别使用字符样式。
  assert.deepEqual(
    runs(7).map((run) => attr(run, 'rStyle')),
    [undefined, 'PaperCitation', undefined, 'PaperKeyTerm', undefined],
  );
  assert.deepEqual(
    runs(8).map((run) => attr(run, 'rStyle')),
    [undefined, 'PaperCitation', undefined, 'PaperEmphasis', undefined],
  );
  assert.equal(attr(runs(7)[1], 'color'), undefined, '引用颜色来自字符样式，不写直接色');
  assert.equal(attr(runs(7)[1], 'vertAlign'), undefined, '上标来自字符样式，不写直接格式');
  assert.equal(texts(7)[3], '可用与不可用的边界');
  assert.equal(texts(8)[3], '透明披露、实质参与和可复核');

  // 二、规范建议：关键术语 + 引文段落（左边框），结构清晰。
  assert.deepEqual(
    runs(10).map((run) => attr(run, 'rStyle')),
    [undefined, 'PaperKeyTerm', undefined],
  );
  assert.equal(texts(10)[1], '简单检测');
  assert.deepEqual(
    runs(11).map((run) => attr(run, 'rStyle')),
    [undefined, 'PaperCitation', undefined],
  );

  // P12：r2 为完全无 rPr 的普通文本 run；r4 仅含直接色 C00000，无 rStyle/字体/粗体。
  assert.equal(runs(12).length, 5);
  assert.equal(texts(12)[1], PLAIN_RUN_TEXT);
  assert.equal(all(runs(12)[1], 'rPr').length, 0);
  assert.equal(all(runs(12)[1], 'rStyle').length, 0);
  assert.equal(texts(12)[3], DIRECT_COLOR_RUN_TEXT);
  const directRun = runs(12)[3];
  assert.equal(all(directRun, 'rPr').length, 1);
  assert.equal(all(directRun, 'rStyle').length, 0);
  assert.equal(attr(directRun, 'color'), 'C00000');
  assert.equal(all(directRun, 'rPr')[0].childNodes.length, 1, '直接格式对照仅有 w:color');
  assert.equal(all(directRun, 'b').length, 0);
  assert.equal(all(directRun, 'rFonts').length, 0);

  // 参考文献：三条条目；英文报告名使用 PaperLatin，其余无字符样式。
  assert.equal(attr(ps[12], 'pStyle'), 'PaperReferenceHeading');
  assert.deepEqual(
    runs(16).map((run) => attr(run, 'rStyle')),
    [undefined, 'PaperLatin', undefined],
  );
  assert.equal(texts(16)[1], 'Guidance for generative AI in education and research');

  // styles.xml：docDefaults、Normal、默认字符样式与 14 个自定义样式。
  const styles = await readPart(file, 'word/styles.xml');
  const docDefaults = all(styles, 'rPrDefault')[0];
  assert.equal(attr(docDefaults, 'rFonts', 'eastAsia'), '宋体');
  assert.equal(attr(docDefaults, 'rFonts', 'ascii'), 'Times New Roman');
  assert.equal(attr(docDefaults, 'sz'), '21');
  const styleEls = all(styles, 'style');
  assert.equal(styleEls.length, 16);
  const byId = new Map(styleEls.map((style) => [style.getAttributeNS(W_NS, 'styleId'), style]));
  const style = (id) => {
    const found = byId.get(id);
    assert.ok(found, `缺少样式 ${id}`);
    return found;
  };
  assert.equal(style('Normal').getAttributeNS(W_NS, 'customStyle'), null);
  assert.equal(style('Normal').getAttributeNS(W_NS, 'default'), '1');
  assert.equal(attr(style('Normal'), 'rFonts', 'eastAsia'), '宋体');
  assert.equal(style('DefaultParagraphFont').getAttributeNS(W_NS, 'customStyle'), null);
  assert.equal(style('DefaultParagraphFont').getAttributeNS(W_NS, 'type'), 'character');
  assert.equal(style('DefaultParagraphFont').getAttributeNS(W_NS, 'default'), '1');
  const customIds = styleEls
    .filter((node) => node.getAttributeNS(W_NS, 'customStyle') === '1')
    .map((node) => node.getAttributeNS(W_NS, 'styleId'));
  assert.deepEqual(
    customIds.sort(),
    [...Object.keys(PARAGRAPH_STYLES), ...Object.keys(CHARACTER_STYLES)].sort(),
  );
  for (const [id, name] of Object.entries(PARAGRAPH_STYLES)) {
    const node = style(id);
    assert.equal(node.getAttributeNS(W_NS, 'customStyle'), '1', `${id} customStyle`);
    assert.equal(node.getAttributeNS(W_NS, 'type'), 'paragraph', `${id} type`);
    assert.equal(attr(node, 'name'), name, `${id} 显示名`);
    assert.equal(attr(node, 'basedOn'), 'Normal', `${id} basedOn`);
    assert.ok(attr(node, 'rFonts', 'eastAsia'), `${id} 显式 eastAsia`);
    assert.equal(attr(node, 'rFonts', 'ascii'), 'Times New Roman', `${id} 西文字体`);
    assert.ok(attr(node, 'sz'), `${id} 显式字号`);
  }
  for (const [id, name] of Object.entries(CHARACTER_STYLES)) {
    const node = style(id);
    assert.equal(node.getAttributeNS(W_NS, 'customStyle'), '1', `${id} customStyle`);
    assert.equal(node.getAttributeNS(W_NS, 'type'), 'character', `${id} type`);
    assert.equal(attr(node, 'name'), name, `${id} 显示名`);
    assert.equal(attr(node, 'basedOn'), 'DefaultParagraphFont', `${id} basedOn`);
    assert.ok(attr(node, 'rFonts', 'eastAsia'), `${id} 显式 eastAsia`);
    assert.equal(attr(node, 'rFonts', 'ascii'), 'Times New Roman', `${id} 西文字体`);
  }

  // 段落/字符样式的关键排版与颜色定义。
  assert.equal(attr(style('PaperTitle'), 'rFonts', 'eastAsia'), '黑体');
  assert.equal(attr(style('PaperTitle'), 'sz'), '44');
  assert.equal(attr(style('PaperTitle'), 'color'), '1F3A5F');
  assert.equal(
    all(all(style('PaperTitle'), 'rPr')[0], 'spacing')[0].getAttributeNS(W_NS, 'val'),
    '20',
  );
  assert.equal(all(style('PaperTitle'), 'b').length, 1);
  assert.equal(attr(style('PaperTitle'), 'jc'), 'center');
  assert.equal(attr(style('PaperAuthor'), 'rFonts', 'eastAsia'), '楷体');
  assert.equal(attr(style('PaperAuthor'), 'color'), '444444');
  assert.equal(attr(style('PaperAffiliation'), 'color'), '666666');
  assert.equal(attr(style('PaperAbstract'), 'rFonts', 'eastAsia'), '楷体');
  assert.equal(attr(style('PaperAbstract'), 'ind', 'firstLineChars'), '200');
  assert.equal(attr(style('PaperAbstract'), 'sz'), '21');
  assert.equal(attr(style('PaperKeywords'), 'rFonts', 'eastAsia'), '楷体');
  assert.equal(attr(style('PaperHeading'), 'rFonts', 'eastAsia'), '黑体');
  assert.equal(attr(style('PaperHeading'), 'sz'), '28');
  assert.equal(attr(style('PaperHeading'), 'color'), '1F3A5F');
  assert.equal(attr(style('PaperHeading'), 'outlineLvl'), '0');
  assert.equal(all(style('PaperHeading'), 'b').length, 1);
  assert.equal(attr(style('PaperBody'), 'rFonts', 'eastAsia'), '宋体');
  assert.equal(attr(style('PaperBody'), 'sz'), '24');
  assert.equal(attr(style('PaperBody'), 'ind', 'firstLineChars'), '200');
  assert.equal(attr(style('PaperBody'), 'spacing', 'line'), '360');
  assert.equal(attr(style('PaperBody'), 'spacing', 'lineRule'), 'auto');
  assert.equal(attr(style('PaperQuote'), 'rFonts', 'eastAsia'), '楷体');
  assert.equal(attr(style('PaperQuote'), 'color'), '333333');
  assert.equal(attr(style('PaperQuote'), 'left', 'color'), '8EA9C1');
  assert.equal(attr(style('PaperQuote'), 'ind', 'startChars'), '200');
  assert.equal(attr(style('PaperQuote'), 'ind', 'endChars'), '200');
  assert.equal(attr(style('PaperReferenceHeading'), 'rFonts', 'eastAsia'), '黑体');
  assert.equal(attr(style('PaperReferenceHeading'), 'sz'), '24');
  assert.equal(attr(style('PaperReferenceHeading'), 'outlineLvl'), '9');
  assert.equal(attr(style('PaperReference'), 'rFonts', 'eastAsia'), '宋体');
  assert.equal(attr(style('PaperReference'), 'sz'), '18');
  assert.equal(attr(style('PaperReference'), 'ind', 'startChars'), '200');
  assert.equal(attr(style('PaperReference'), 'ind', 'hangingChars'), '200');
  assert.equal(attr(style('PaperEmphasis'), 'rFonts', 'eastAsia'), '黑体');
  assert.equal(attr(style('PaperEmphasis'), 'color'), '1F3A5F');
  assert.equal(all(style('PaperEmphasis'), 'b').length, 1);
  assert.equal(attr(style('PaperKeyTerm'), 'rFonts', 'eastAsia'), '楷体');
  assert.equal(attr(style('PaperKeyTerm'), 'color'), '8C2F1B');
  assert.equal(all(style('PaperKeyTerm'), 'b').length, 1);
  assert.equal(attr(style('PaperCitation'), 'rFonts', 'eastAsia'), '宋体');
  assert.equal(attr(style('PaperCitation'), 'color'), '1F3A5F');
  assert.equal(attr(style('PaperCitation'), 'vertAlign'), 'superscript');
  assert.equal(attr(style('PaperLatin'), 'rFonts', 'eastAsia'), '宋体');
  assert.equal(all(style('PaperLatin'), 'i').length, 1);
  assert.equal(attr(style('PaperLatin'), 'color'), undefined);
});

const directSource = { kind: 'direct' };
const paragraphSource = (styleId) => ({ kind: 'paragraphStyle', styleId });
const characterSource = (styleId) => ({ kind: 'characterStyle', styleId });
const fontsOf = (eastAsia) => ({
  ascii: 'Times New Roman',
  hAnsi: 'Times New Roman',
  eastAsia,
  cs: 'Times New Roman',
});
const fontSources = (source) => ({
  ascii: source,
  hAnsi: source,
  eastAsia: source,
  cs: source,
});

function paragraphFormat(styleId, { eastAsia, size, color, bold, spacingPt }) {
  const source = paragraphSource(styleId);
  const effective = { fontSizePt: size, fontSizeCsPt: size };
  const sources = { fontSizePt: source, fontSizeCsPt: source };
  if (color) {
    effective.color = color;
    sources.color = source;
  }
  if (bold) {
    effective.bold = true;
    sources.bold = source;
  }
  if (spacingPt) {
    effective.spacingPt = spacingPt;
    sources.spacingPt = source;
  }
  effective.fonts = fontsOf(eastAsia);
  sources.fonts = fontSources(source);
  return { effective, resolution: 'complete', direct: {}, sources };
}

function characterFormat(
  paragraphStyleId,
  styleId,
  paragraphSize,
  { eastAsia, color, bold, italic, verticalAlign },
) {
  const pSource = paragraphSource(paragraphStyleId);
  const cSource = characterSource(styleId);
  const effective = { fontSizePt: paragraphSize, fontSizeCsPt: paragraphSize };
  const sources = { fontSizePt: pSource, fontSizeCsPt: pSource };
  if (color) {
    effective.color = color;
    sources.color = cSource;
  }
  if (bold) {
    effective.bold = true;
    sources.bold = cSource;
  }
  if (italic) {
    effective.italic = true;
    sources.italic = cSource;
  }
  if (verticalAlign) {
    effective.verticalAlign = verticalAlign;
    sources.verticalAlign = cSource;
  }
  effective.fonts = fontsOf(eastAsia);
  sources.fonts = fontSources(cSource);
  return { effective, resolution: 'complete', direct: {}, characterStyle: styleId, sources };
}

function directColorFormat(paragraphStyleId, paragraphSize, eastAsia, hex) {
  const source = paragraphSource(paragraphStyleId);
  return {
    effective: {
      fontSizePt: paragraphSize,
      fontSizeCsPt: paragraphSize,
      color: hex,
      fonts: fontsOf(eastAsia),
    },
    resolution: 'complete',
    direct: { color: hex },
    sources: {
      fontSizePt: source,
      fontSizeCsPt: source,
      color: directSource,
      fonts: fontSources(source),
    },
  };
}

const title = paragraphFormat('PaperTitle', {
  eastAsia: '黑体',
  size: 22,
  color: '#1F3A5F',
  bold: true,
  spacingPt: 1,
});
const author = paragraphFormat('PaperAuthor', {
  eastAsia: '楷体',
  size: 12,
  color: '#444444',
});
const affiliation = paragraphFormat('PaperAffiliation', {
  eastAsia: '宋体',
  size: 9,
  color: '#666666',
});
const abstractLabel = characterFormat('PaperAbstract', 'PaperEmphasis', 10.5, {
  eastAsia: '黑体',
  color: '#1F3A5F',
  bold: true,
});
const abstractText = paragraphFormat('PaperAbstract', { eastAsia: '楷体', size: 10.5 });
const keywordsLabel = characterFormat('PaperKeywords', 'PaperEmphasis', 10.5, {
  eastAsia: '黑体',
  color: '#1F3A5F',
  bold: true,
});
const keywordsText = paragraphFormat('PaperKeywords', { eastAsia: '楷体', size: 10.5 });
const heading = paragraphFormat('PaperHeading', {
  eastAsia: '黑体',
  size: 14,
  color: '#1F3A5F',
  bold: true,
});
const bodyPlain = paragraphFormat('PaperBody', { eastAsia: '宋体', size: 12 });
const bodyCitation = characterFormat('PaperBody', 'PaperCitation', 12, {
  eastAsia: '宋体',
  color: '#1F3A5F',
  verticalAlign: 'superscript',
});
const bodyKeyTerm = characterFormat('PaperBody', 'PaperKeyTerm', 12, {
  eastAsia: '楷体',
  color: '#8C2F1B',
  bold: true,
});
const bodyEmphasis = characterFormat('PaperBody', 'PaperEmphasis', 12, {
  eastAsia: '黑体',
  color: '#1F3A5F',
  bold: true,
});
const quotePlain = paragraphFormat('PaperQuote', {
  eastAsia: '楷体',
  size: 10.5,
  color: '#333333',
});
const quoteCitation = characterFormat('PaperQuote', 'PaperCitation', 10.5, {
  eastAsia: '宋体',
  color: '#1F3A5F',
  verticalAlign: 'superscript',
});
const directColorRun = directColorFormat('PaperBody', 12, '宋体', '#C00000');
const referenceHeading = paragraphFormat('PaperReferenceHeading', {
  eastAsia: '黑体',
  size: 12,
  color: '#1F3A5F',
  bold: true,
});
const referencePlain = paragraphFormat('PaperReference', { eastAsia: '宋体', size: 9 });
const referenceLatin = characterFormat('PaperReference', 'PaperLatin', 9, {
  eastAsia: '宋体',
  italic: true,
});

// 36 个 run 的独立期望，不调用被测样式解析器推算。
const EXPECTED_FORMATS = [
  title,
  author,
  affiliation,
  abstractLabel,
  abstractText,
  keywordsLabel,
  keywordsText,
  heading,
  bodyPlain,
  bodyCitation,
  bodyPlain,
  bodyKeyTerm,
  bodyPlain,
  bodyPlain,
  bodyCitation,
  bodyPlain,
  bodyEmphasis,
  bodyPlain,
  heading,
  bodyPlain,
  bodyKeyTerm,
  bodyPlain,
  quotePlain,
  quoteCitation,
  quotePlain,
  bodyPlain,
  bodyPlain,
  bodyPlain,
  directColorRun,
  bodyPlain,
  referenceHeading,
  referencePlain,
  referencePlain,
  referencePlain,
  referenceLatin,
  referencePlain,
];

test('中文样式样本：full 输出直接格式、字符样式引用、有效值与来源；effective 不泄露来源', async () => {
  const full = await readContent('full');
  assert.equal(full.totalBlocks, 16);
  assert.equal(full.hasMore, false);
  const formats = full.blocks.flatMap((block) => block.segments.map((segment) => segment.format));
  assert.equal(formats.length, EXPECTED_FORMATS.length);
  formats.forEach((format, index) => {
    assert.deepEqual(format, EXPECTED_FORMATS[index], `run ${index + 1} full`);
  });
  // P12 无样式 run 纯继承段落样式；直接色对照只有 color 来源为 direct。
  const p12 = full.blocks[11].segments;
  assert.equal(p12[1].format.characterStyle, undefined);
  assert.deepEqual(p12[1].format.direct, {});
  assert.deepEqual(p12[1].format.sources, {
    fontSizePt: paragraphSource('PaperBody'),
    fontSizeCsPt: paragraphSource('PaperBody'),
    fonts: fontSources(paragraphSource('PaperBody')),
  });
  assert.equal(p12[3].format.characterStyle, undefined);
  assert.deepEqual(p12[3].format.direct, { color: '#C00000' });
  assert.deepEqual(p12[3].format.sources.color, directSource);
  assert.equal(p12[3].format.effective.color, '#C00000');
  assert.notEqual(p12[3].format.effective.color, p12[2].format.effective.color);

  const effective = await readContent('effective');
  assert.equal(effective.totalBlocks, 16);
  const shortFormats = effective.blocks.flatMap((block) =>
    block.segments.map((segment) => segment.format),
  );
  assert.equal(shortFormats.length, EXPECTED_FORMATS.length);
  shortFormats.forEach((format, index) => {
    const want = EXPECTED_FORMATS[index];
    assert.deepEqual(
      format,
      { effective: want.effective, resolution: want.resolution },
      `run ${index + 1} effective`,
    );
    assert.equal('direct' in format, false);
    assert.equal('characterStyle' in format, false);
    assert.equal('sources' in format, false);
    assert.equal('warnings' in format, false);
  });
});

test('中文样式样本：段落层次、留白与紧凑 styleHints', async () => {
  const paragraphRead = await read(task, {
    scope: 'content',
    paragraphDetail: 'effective',
    limit: 100,
  });
  assert.equal(paragraphRead.totalBlocks, 16);
  assert.deepEqual(
    paragraphRead.blocks.map((block) => block.headingLevel),
    [
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      1,
      undefined,
      undefined,
      1,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
    ],
  );
  const effectiveOf = (n) => paragraphRead.blocks[n - 1].paragraphFormat.effective;
  assert.equal(effectiveOf(1).align, 'center');
  assert.equal(effectiveOf(1).spacing.afterPt, 6);
  assert.equal(effectiveOf(4).align, 'both');
  assert.equal(effectiveOf(4).indent.firstLineChars, 2);
  assert.equal(effectiveOf(4).spacing.beforePt, 6);
  assert.equal(effectiveOf(4).spacing.afterPt, 3);
  assert.equal(effectiveOf(6).outlineLevel, 0);
  assert.equal(effectiveOf(6).keepNext, true);
  assert.equal(effectiveOf(7).indent.firstLineChars, 2);
  assert.equal(effectiveOf(7).spacing.line, 360);
  assert.equal(effectiveOf(7).spacing.lineMultiple, 1.5);
  assert.equal(effectiveOf(7).align, 'both');
  assert.equal(effectiveOf(11).indent.startChars, 2);
  assert.equal(effectiveOf(11).indent.endChars, 2);
  assert.equal(effectiveOf(11).borders.left.color, '#8EA9C1');
  assert.equal(effectiveOf(13).outlineLevel, 9);
  assert.equal(effectiveOf(13).keepNext, true);
  assert.equal(effectiveOf(14).indent.hangingChars, 2);
  assert.equal(effectiveOf(14).spacing.afterPt, 2);

  const compact = await read(task, { scope: 'content', view: 'compact', limit: 100 });
  assert.equal(compact.view, 'compact');
  assert.equal(compact.totalBlocks, 16);
  assert.deepEqual(
    compact.blocks.map((block) => block.styleHints ?? []),
    [
      ['bold', 'spacing:1pt', 'color:#1F3A5F'],
      ['color:#444444'],
      ['color:#666666'],
      ['characterStyle:PaperEmphasis', 'bold', 'color:#1F3A5F', 'mixedFont'],
      ['characterStyle:PaperEmphasis', 'bold', 'color:#1F3A5F', 'mixedFont'],
      ['bold', 'color:#1F3A5F'],
      [
        'characterStyle:PaperCitation',
        'superscript',
        'color:#1F3A5F',
        'characterStyle:PaperKeyTerm',
        'bold',
        'color:#8C2F1B',
        'mixedFont',
      ],
      [
        'characterStyle:PaperCitation',
        'superscript',
        'color:#1F3A5F',
        'characterStyle:PaperEmphasis',
        'bold',
        'mixedFont',
      ],
      ['bold', 'color:#1F3A5F'],
      ['characterStyle:PaperKeyTerm', 'bold', 'color:#8C2F1B', 'mixedFont'],
      [
        'color:#333333',
        'characterStyle:PaperCitation',
        'superscript',
        'color:#1F3A5F',
        'mixedFont',
      ],
      ['color:#C00000'],
      ['bold', 'color:#1F3A5F'],
      [],
      [],
      ['characterStyle:PaperLatin', 'italic'],
    ],
  );
  assert.equal(compact.blocks[5].headingLevel, 1);
  assert.equal(compact.blocks[8].headingLevel, 1);
  assert.equal(compact.blocks[12].headingLevel, undefined);
  for (const block of compact.blocks) {
    assert.equal('segments' in block, false);
    assert.equal('annotatedPreview' in block, false);
  }
});
