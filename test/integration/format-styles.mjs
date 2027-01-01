import assert from 'node:assert/strict';
import { readPart } from '../fixtures/office-xml.mjs';
import { tree } from './formulas.mjs';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

const all = (node, ns, name) => Array.from(node.getElementsByTagNameNS(ns, name));
const kids = (node, ns, name) => all(node, ns, name).filter((n) => n.parentNode === node);
const on = (value) => value === '1' || value === 'true';
const rgb = (node, name) => kids(node, X, name)[0]?.getAttribute('rgb');
const solid = (node, ns) =>
  kids(node, ns, 'solidFill')
    .flatMap((fill) => kids(fill, ns, 'srgbClr'))[0]
    ?.getAttribute('val');

async function verifyPptx(sourcePath, deliveredPath) {
  const [source, slide] = await Promise.all(
    [sourcePath, deliveredPath].map((file) => readPart(file, 'ppt/slides/slide1.xml')),
  );
  const shape = (doc, id) =>
    all(doc, P, 'sp').find((sp) =>
      all(sp, P, 'cNvPr').some((n) => n.getAttribute('id') === String(id)),
    );
  const target = shape(slide, 2);
  assert.ok(target, 'PPTX 缺少 shape id=2');
  const runs = all(target, A, 'r').filter((r) => all(r, A, 't').some((t) => t.textContent));
  assert.ok(runs.length > 0, 'PPTX shape id=2 无文字 run');
  for (const run of runs) {
    const rPr = kids(run, A, 'rPr')[0];
    assert.ok(on(rPr?.getAttribute('b')), 'PPTX 文字未加粗');
    assert.ok(on(rPr?.getAttribute('i')), 'PPTX 文字未倾斜');
    assert.equal(rPr?.getAttribute('u'), 'sng', 'PPTX 文字不是单下划线');
    assert.equal(solid(rPr, A), 'C00000', 'PPTX 文字颜色不是 C00000');
  }
  const paragraphs = all(target, A, 'p');
  assert.ok(paragraphs.length > 0, 'PPTX shape id=2 无段落');
  for (const p of paragraphs) {
    assert.equal(kids(p, A, 'pPr')[0]?.getAttribute('algn'), 'ctr', 'PPTX 段落未居中');
  }
  const spPr = kids(target, P, 'spPr')[0];
  assert.ok(spPr, 'PPTX shape id=2 缺少 spPr');
  assert.equal(solid(spPr, A), 'FFEE00', 'PPTX shape id=2 填充不是 FFEE00');
  const third = shape(slide, 3);
  assert.ok(third && shape(source, 3), 'PPTX 缺少 shape id=3');
  assert.deepEqual(tree(third), tree(shape(source, 3)), 'PPTX shape id=3 内容或属性发生变化');
}

async function verifyXlsx(sourcePath, deliveredPath) {
  const [source, sheet, styles] = await Promise.all([
    readPart(sourcePath, 'xl/worksheets/sheet1.xml'),
    readPart(deliveredPath, 'xl/worksheets/sheet1.xml'),
    readPart(deliveredPath, 'xl/styles.xml'),
  ]);
  const cell = (doc, ref) => {
    const node = all(doc, X, 'c').find((c) => c.getAttribute('r') === ref);
    assert.ok(node, `XLSX 缺少单元格 ${ref}`);
    return node;
  };
  const xf = (ref) => {
    const s = cell(sheet, ref).getAttribute('s');
    assert.match(s ?? '', /^\d+$/, `XLSX ${ref} 缺少样式索引`);
    const xfs = kids(all(styles, X, 'cellXfs')[0], X, 'xf');
    assert.ok(xfs[Number(s)], `XLSX ${ref} 样式索引越界`);
    return xfs[Number(s)];
  };
  const stylePart = (group, item, id) => {
    const node = kids(all(styles, X, group)[0], X, item)[Number(id)];
    assert.ok(node, `XLSX 缺少 ${item} ${String(id)}`);
    return node;
  };
  const fontOf = (ref) => stylePart('fonts', 'font', xf(ref).getAttribute('fontId'));
  const bold = (font) => kids(font, X, 'b').some((n) => on(n.getAttribute('val') ?? '1'));
  const fillColor = (ref) => {
    const fill = stylePart('fills', 'fill', xf(ref).getAttribute('fillId'));
    const pattern = kids(fill, X, 'patternFill')[0];
    assert.equal(pattern?.getAttribute('patternType'), 'solid', `XLSX ${ref} 填充不是实色`);
    return rgb(pattern, 'fgColor');
  };

  const b2 = xf('B2');
  assert.equal(b2.getAttribute('numFmtId'), '2', 'XLSX B2 数字格式 numFmtId 不是 2');
  const font = fontOf('B2');
  assert.ok(bold(font), 'XLSX B2 字体未加粗');
  assert.ok(
    kids(font, X, 'i').some((n) => on(n.getAttribute('val') ?? '1')),
    'XLSX B2 字体未倾斜',
  );
  assert.equal(rgb(font, 'color'), 'FFC00000', 'XLSX B2 字体颜色不是 FFC00000');
  assert.equal(fillColor('B2'), 'FFFFEE00', 'XLSX B2 填充不是 FFFFEE00');
  const border = stylePart('borders', 'border', b2.getAttribute('borderId'));
  for (const side of ['left', 'right', 'top', 'bottom']) {
    assert.equal(
      kids(border, X, side)[0]?.getAttribute('style'),
      'thin',
      `XLSX B2 ${side} 边框不是 thin`,
    );
  }
  for (const ref of ['A1', 'B1']) {
    assert.ok(bold(fontOf(ref)), `XLSX 表头 ${ref} 不再加粗`);
  }
  assert.equal(fillColor('A1'), 'FFD9E2F3', 'XLSX A1 蓝色填充发生变化');
  const formula = (doc) => kids(cell(doc, 'C2'), X, 'f')[0]?.textContent;
  assert.equal(formula(sheet), formula(source), 'XLSX C2 公式发生变化');
  assert.equal(formula(sheet), 'SUM(B2:B3)', 'XLSX C2 公式不是 SUM(B2:B3)');
}

export async function verifyFormatStyles(format, sourcePath, deliveredPath) {
  if (format === 'pptx') await verifyPptx(sourcePath, deliveredPath);
  else if (format === 'xlsx') await verifyXlsx(sourcePath, deliveredPath);
  else throw new Error(`不支持的格式：${format}`);
}
