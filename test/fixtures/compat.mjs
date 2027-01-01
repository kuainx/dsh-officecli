// DOCX 兼容性固定样本：独立、只读的结构检查器与清单/暂存工具。
//
// 本文件刻意不导入生产代码（src/lib）或 Word XML 读取实现，只依赖 Node 与原始 XML/ZIP 解析，
// 这样测试验证的是样本自身的可观察结构，而不是被测读取路径的回声。
import { createHash } from 'node:crypto';
import { constants as fsConstants } from 'node:fs';
import { copyFile, readdir, readFile, stat } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { DOMParser } from '@xmldom/xmldom';
import yauzl from 'yauzl';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const PROJECT_ROOT = path.resolve(HERE, '../..');
export const COMPAT_DIR = path.join(PROJECT_ROOT, 'test', 'fixtures', 'compat');
export const COMPAT_MANIFEST_NAME = 'manifest.json';
export const COMPAT_FIXTURES = Object.freeze([
  'old.docx',
  'new.docx',
  'mixed.docx',
  'conflict.docx',
]);

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const TRUE_VALUES = new Set(['true', '1', 'on']);
const FALSE_VALUES = new Set(['false', '0', 'off']);
const SIDES = ['top', 'left', 'start', 'bottom', 'right', 'end'];

const sha256 = (data) => createHash('sha256').update(data).digest('hex');
const localName = (node) =>
  node.localName || String(node.nodeName ?? node.tagName ?? '').replace(/^[^:]*:/, '');

function attr(el, name, ns = W) {
  if (!el) return null;
  if (ns) {
    return el.hasAttributeNS(ns, name) ? el.getAttributeNS(ns, name) : null;
  }
  return el.hasAttribute(name) ? el.getAttribute(name) : null;
}

function child(el, ns, local) {
  for (let node = el?.firstChild; node; node = node.nextSibling) {
    if (node.nodeType !== 1) continue;
    if (node.namespaceURI === ns && localName(node) === local) return node;
  }
  return null;
}

function children(el, ns, local) {
  const result = [];
  for (let node = el?.firstChild; node; node = node.nextSibling) {
    if (node.nodeType !== 1) continue;
    if (
      (ns === undefined || node.namespaceURI === ns) &&
      (local === undefined || localName(node) === local)
    ) {
      result.push(node);
    }
  }
  return result;
}

const num = (value) => (value === null || value === undefined ? null : Number(value));

function toggle(parent, name) {
  const el = child(parent, W, name);
  if (!el) return null;
  const value = attr(el, 'val');
  if (value === null) return true;
  const lower = String(value).toLowerCase();
  if (TRUE_VALUES.has(lower)) return true;
  if (FALSE_VALUES.has(lower)) return false;
  return true;
}

function boolAttr(el, name) {
  const value = attr(el, name);
  if (value === null) return false;
  return TRUE_VALUES.has(String(value).toLowerCase());
}

function allText(el) {
  const nodes = el.getElementsByTagNameNS(W, 't');
  let result = '';
  for (let i = 0; i < nodes.length; i += 1) result += nodes.item(i).textContent ?? '';
  return result;
}

function blocksText(el) {
  const paragraphs = children(el, W, 'p');
  if (paragraphs.length === 0) return allText(el);
  return paragraphs.map((paragraph) => allText(paragraph)).join('\n');
}

function attrsMap(el) {
  const map = {};
  for (let i = 0; i < (el?.attributes?.length ?? 0); i += 1) {
    const attribute = el.attributes.item(i);
    const name = attribute.name ?? '';
    if (name === 'xmlns' || name.startsWith('xmlns:')) continue;
    map[localName(attribute)] = attribute.value;
  }
  return map;
}

function inspectSpacing(el) {
  return {
    before: num(attr(el, 'before')),
    after: num(attr(el, 'after')),
    line: num(attr(el, 'line')),
    lineRule: attr(el, 'lineRule'),
  };
}

function inspectTabs(el) {
  const tabs = children(el, W, 'tab').map((tab) => ({
    val: attr(tab, 'val'),
    pos: num(attr(tab, 'pos')),
  }));
  tabs.sort((a, b) => (a.pos ?? 0) - (b.pos ?? 0));
  return tabs;
}

function inspectPPr(el) {
  if (!el) return null;
  const tabsEl = child(el, W, 'tabs');
  const indEl = child(el, W, 'ind');
  const jcEl = child(el, W, 'jc');
  const directionEl = child(el, W, 'textDirection');
  const outlineEl = child(el, W, 'outlineLvl');
  const spacingEl = child(el, W, 'spacing');
  return {
    styleId: attr(child(el, W, 'pStyle'), 'val'),
    bidi: toggle(el, 'bidi'),
    keepNext: toggle(el, 'keepNext'),
    keepLines: toggle(el, 'keepLines'),
    pageBreakBefore: toggle(el, 'pageBreakBefore'),
    tabs: tabsEl ? inspectTabs(tabsEl) : null,
    ind: indEl ? attrsMap(indEl) : null,
    jc: jcEl ? attr(jcEl, 'val') : null,
    textDirection: directionEl ? attr(directionEl, 'val') : null,
    outlineLvl: outlineEl ? num(attr(outlineEl, 'val')) : null,
    spacing: spacingEl ? inspectSpacing(spacingEl) : null,
  };
}

function inspectRPr(el) {
  if (!el) return null;
  const fontsEl = child(el, W, 'rFonts');
  const colorEl = child(el, W, 'color');
  const sizeEl = child(el, W, 'sz');
  const underlineEl = child(el, W, 'u');
  const highlightEl = child(el, W, 'highlight');
  const verticalEl = child(el, W, 'vertAlign');
  const spacingEl = child(el, W, 'spacing');
  const format = {
    rStyle: attr(child(el, W, 'rStyle'), 'val'),
    fonts: fontsEl
      ? {
          ascii: attr(fontsEl, 'ascii'),
          hAnsi: attr(fontsEl, 'hAnsi'),
          eastAsia: attr(fontsEl, 'eastAsia'),
          cs: attr(fontsEl, 'cs'),
        }
      : null,
    bold: toggle(el, 'b'),
    italic: toggle(el, 'i'),
    strike: toggle(el, 'strike'),
    doubleStrike: toggle(el, 'dstrike'),
    caps: toggle(el, 'caps'),
    smallCaps: toggle(el, 'smallCaps'),
    hidden: toggle(el, 'vanish'),
    color: colorEl ? (attr(colorEl, 'val') ?? '').toUpperCase() || null : null,
    size: sizeEl ? num(attr(sizeEl, 'val')) : null,
    underline: underlineEl ? (attr(underlineEl, 'val') ?? 'single') : null,
    highlight: highlightEl ? attr(highlightEl, 'val') : null,
    verticalAlign: verticalEl ? attr(verticalEl, 'val') : null,
    spacing: spacingEl ? num(attr(spacingEl, 'val')) : null,
    rtl: toggle(el, 'rtl'),
  };
  // 原生实现会给原本没有 rPr 的 run 补一个空 rPr；空 rPr 没有可观察语义，归一为 null。
  return Object.values(format).some((value) => value !== null) ? format : null;
}

function inspectRun(el) {
  const rPr = child(el, W, 'rPr');
  return {
    text: children(el, W, 't')
      .map((text) => text.textContent ?? '')
      .join(''),
    format: inspectRPr(rPr),
  };
}

function inspectRsid(el) {
  const rsid = {
    r: attr(el, 'rsidR'),
    rPr: attr(el, 'rsidRPr'),
    p: attr(el, 'rsidP'),
  };
  return Object.values(rsid).some((value) => value !== null) ? rsid : null;
}

function inspectParagraph(el, index) {
  const pPr = child(el, W, 'pPr');
  return {
    path: `/body/p[${index}]`,
    text: allText(el),
    rsid: inspectRsid(el),
    paragraph: inspectPPr(pPr),
    runs: children(el, W, 'r').map(inspectRun),
  };
}

function inspectBorder(el) {
  return {
    val: attr(el, 'val'),
    sz: num(attr(el, 'sz')),
    space: num(attr(el, 'space')),
    color: (attr(el, 'color') ?? '').toUpperCase() || null,
  };
}

function inspectBorderSet(el) {
  if (!el) return null;
  const result = Object.fromEntries(SIDES.map((side) => [side, null]));
  for (const sideEl of children(el, W)) {
    const side = localName(sideEl);
    if (SIDES.includes(side)) result[side] = inspectBorder(sideEl);
  }
  return result;
}

function inspectMarginSet(el) {
  if (!el) return null;
  const result = Object.fromEntries(SIDES.map((side) => [side, null]));
  for (const sideEl of children(el, W)) {
    const side = localName(sideEl);
    if (!SIDES.includes(side)) continue;
    result[side] = { w: num(attr(sideEl, 'w')), type: attr(sideEl, 'type') };
  }
  return result;
}

function inspectTableProperties(el) {
  if (!el) return null;
  const widthEl = child(el, W, 'tblW');
  const jcEl = child(el, W, 'jc');
  return {
    bidiVisual: toggle(el, 'bidiVisual'),
    jc: jcEl ? attr(jcEl, 'val') : null,
    width: widthEl ? { w: num(attr(widthEl, 'w')), type: attr(widthEl, 'type') } : null,
    borders: inspectBorderSet(child(el, W, 'tblBorders')),
    cellMar: inspectMarginSet(child(el, W, 'tblCellMar')),
  };
}

function inspectCell(el) {
  const tcPr = child(el, W, 'tcPr');
  const widthEl = tcPr ? child(tcPr, W, 'tcW') : null;
  return {
    properties: tcPr
      ? {
          width: widthEl ? { w: num(attr(widthEl, 'w')), type: attr(widthEl, 'type') } : null,
          borders: inspectBorderSet(child(tcPr, W, 'tcBorders')),
          margins: inspectMarginSet(child(tcPr, W, 'tcMar')),
        }
      : null,
    text: allText(el),
  };
}

function inspectTable(el, index) {
  const tblPr = child(el, W, 'tblPr');
  const rows = children(el, W, 'tr').map((tr) => ({
    cells: children(tr, W, 'tc').map(inspectCell),
  }));
  return {
    path: `/body/tbl[${index}]`,
    style: attr(child(tblPr, W, 'tblStyle'), 'val'),
    properties: inspectTableProperties(tblPr),
    rows,
  };
}

function inspectAlternateContent(el) {
  const choiceEl = child(el, MC, 'Choice');
  const fallbackEl = child(el, MC, 'Fallback');
  return {
    choice: choiceEl
      ? { requires: attr(choiceEl, 'Requires', null), text: blocksText(choiceEl) }
      : null,
    fallback: fallbackEl ? { text: blocksText(fallbackEl) } : null,
  };
}

function inspectStyle(el, index) {
  return {
    index,
    id: attr(el, 'styleId'),
    type: attr(el, 'type'),
    name: attr(child(el, W, 'name'), 'val'),
    basedOn: attr(child(el, W, 'basedOn'), 'val'),
    next: attr(child(el, W, 'next'), 'val'),
    link: attr(child(el, W, 'link'), 'val'),
    customStyle: boolAttr(el, 'customStyle'),
    styleDefault: boolAttr(el, 'default'),
    qFormat: child(el, W, 'qFormat') !== null,
    pPr: inspectPPr(child(el, W, 'pPr')),
    rPr: inspectRPr(child(el, W, 'rPr')),
    tblPr: inspectTableProperties(child(el, W, 'tblPr')),
  };
}

async function readZipPart(file, part) {
  const zip = await yauzl.openPromise(file);
  try {
    for await (const entry of zip.eachEntry()) {
      if (entry.fileName !== part) continue;
      const chunks = [];
      for await (const chunk of await zip.openReadStreamPromise(entry)) chunks.push(chunk);
      return Buffer.concat(chunks).toString('utf8');
    }
    throw new Error(`${file} 缺少部件 ${part}`);
  } finally {
    zip.close();
  }
}

function parseXml(text, label) {
  return new DOMParser({
    onError(level, message) {
      throw new Error(`${label} ${level}: ${message}`);
    },
  }).parseFromString(text, 'application/xml');
}

function stringList(value) {
  if (value === null || value === undefined) return null;
  return String(value).trim().split(/\s+/).filter(Boolean);
}

/** 独立读取固定样本的结构快照；只读，不启动 officecli，不导入生产实现。 */
export async function inspectCompat(file) {
  const [documentXml, stylesXml] = await Promise.all([
    readZipPart(file, 'word/document.xml'),
    readZipPart(file, 'word/styles.xml'),
  ]);
  const documentRoot = parseXml(documentXml, 'word/document.xml').documentElement;
  const stylesRoot = parseXml(stylesXml, 'word/styles.xml').documentElement;
  const body = child(documentRoot, W, 'body');
  if (!body) throw new Error(`${file} 的 word/document.xml 缺少 w:body`);

  const paragraphs = children(body, W, 'p').map((el, index) => inspectParagraph(el, index + 1));
  const tables = children(body, W, 'tbl').map((el, index) => inspectTable(el, index + 1));
  const alternateContent = children(body, MC, 'AlternateContent').map(inspectAlternateContent);
  const docDefaultsEl = child(stylesRoot, W, 'docDefaults');
  const styles = children(stylesRoot, W, 'style').map((el, index) => inspectStyle(el, index + 1));

  return {
    document: {
      ignorable: stringList(attr(documentRoot, 'Ignorable', MC)),
      paragraphs,
      tables,
      alternateContent,
    },
    styles: {
      docDefaults: {
        paragraph: inspectPPr(child(child(docDefaultsEl, W, 'pPrDefault'), W, 'pPr')),
        run: inspectRPr(child(child(docDefaultsEl, W, 'rPrDefault'), W, 'rPr')),
      },
      styles,
    },
  };
}

/** 比较两份 inspectCompat 快照，返回可读的路径级差异；完全一致返回 []。 */
export function diffCompat(before, after) {
  const differences = [];
  const push = (path, kind, oldValue, newValue) => {
    const entry = { path, kind };
    if (kind !== 'added') entry.before = oldValue;
    if (kind !== 'removed') entry.after = newValue;
    differences.push(entry);
  };
  const walk = (currentPath, oldValue, newValue) => {
    if (Object.is(oldValue, newValue)) return;
    if (
      oldValue === null ||
      newValue === null ||
      typeof oldValue !== 'object' ||
      typeof newValue !== 'object'
    ) {
      push(currentPath, 'changed', oldValue, newValue);
      return;
    }
    if (Array.isArray(oldValue) || Array.isArray(newValue)) {
      if (!Array.isArray(oldValue) || !Array.isArray(newValue)) {
        push(currentPath, 'changed', oldValue, newValue);
        return;
      }
      const length = Math.max(oldValue.length, newValue.length);
      for (let index = 0; index < length; index += 1) {
        const oldHas = index < oldValue.length;
        const newHas = index < newValue.length;
        if (!oldHas) push(`${currentPath}[${index}]`, 'added', undefined, newValue[index]);
        else if (!newHas) push(`${currentPath}[${index}]`, 'removed', oldValue[index], undefined);
        else walk(`${currentPath}[${index}]`, oldValue[index], newValue[index]);
      }
      return;
    }
    const keys = new Set([...Object.keys(oldValue), ...Object.keys(newValue)]);
    for (const key of keys) {
      const nextPath = currentPath ? `${currentPath}.${key}` : key;
      if (!Object.hasOwn(oldValue, key)) push(nextPath, 'added', undefined, newValue[key]);
      else if (!Object.hasOwn(newValue, key)) push(nextPath, 'removed', oldValue[key], undefined);
      else walk(nextPath, oldValue[key], newValue[key]);
    }
  };
  walk('', before, after);
  return differences;
}

export async function readCompatManifest() {
  const manifestPath = path.join(COMPAT_DIR, COMPAT_MANIFEST_NAME);
  let raw;
  try {
    raw = await readFile(manifestPath, 'utf8');
  } catch (error) {
    throw new Error(`无法读取兼容样本清单 ${manifestPath}: ${error.message}`);
  }
  let manifest;
  try {
    manifest = JSON.parse(raw);
  } catch (error) {
    throw new Error(`兼容样本清单不是合法 JSON: ${error.message}`);
  }
  if (!manifest || typeof manifest !== 'object' || manifest.schemaVersion !== 1) {
    throw new Error('兼容样本清单缺少受支持的 schemaVersion: 1');
  }
  return manifest;
}

/** 校验单个固定样本与清单中的大小、SHA-256；只读。 */
export async function verifyCompatFixture(name) {
  if (!COMPAT_FIXTURES.includes(name)) throw new Error(`未知兼容样本：${name}`);
  const manifest = await readCompatManifest();
  const entry = manifest.fixtures?.[name];
  if (!entry) throw new Error(`清单缺少样本条目：${name}`);
  if (typeof entry.sha256 !== 'string' || !/^[0-9a-f]{64}$/.test(entry.sha256)) {
    throw new Error(`清单中 ${name} 的 sha256 无效`);
  }
  const file = path.join(COMPAT_DIR, name);
  let data;
  try {
    data = await readFile(file);
  } catch (error) {
    throw new Error(`缺少固定样本 ${file}: ${error.message}`);
  }
  const actual = sha256(data);
  if (actual !== entry.sha256) {
    throw new Error(`固定样本 ${name} 的 SHA-256 不匹配：期望 ${entry.sha256}，实际 ${actual}`);
  }
  if (data.length !== entry.bytes) {
    throw new Error(`固定样本 ${name} 的大小不匹配：期望 ${entry.bytes}，实际 ${data.length}`);
  }
  return { name, path: file, sha256: actual, bytes: data.length };
}

/**
 * 校验清单、固定样本与生成来源，返回问题列表（无问题时为空数组）。
 * 只读，不重新生成样本，不修改任何文件。
 */
export async function compatFixtureProblems() {
  const problems = [];
  let manifest = null;
  try {
    manifest = await readCompatManifest();
  } catch (error) {
    problems.push(error.message);
  }
  if (manifest) {
    const names = Object.keys(manifest.fixtures ?? {});
    for (const name of COMPAT_FIXTURES) {
      if (!names.includes(name)) problems.push(`清单缺少固定样本条目：${name}`);
    }
    for (const name of names) {
      if (!COMPAT_FIXTURES.includes(name)) problems.push(`清单包含未知固定样本：${name}`);
    }
    const expected = {
      generator: 'test/generators/compat.mjs',
      base: 'assets/empty.docx',
    };
    const source = manifest.source ?? {};
    for (const [field, relative] of [
      ['generatorSha256', expected.generator],
      ['baseSha256', expected.base],
    ]) {
      const declared = source[field];
      if (typeof declared !== 'string') {
        problems.push(`清单 source.${field} 缺失`);
        continue;
      }
      try {
        const actual = sha256(await readFile(path.join(PROJECT_ROOT, relative)));
        if (actual !== declared) {
          problems.push(`清单 source.${field} 与当前 ${relative} 不一致；固定样本可能已过期`);
        }
      } catch (error) {
        problems.push(`无法读取 ${relative}: ${error.message}`);
      }
    }
    if (source.generator !== expected.generator)
      problems.push('清单 source.generator 不是 test/generators/compat.mjs');
    if (source.base !== expected.base) problems.push('清单 source.base 不是 assets/empty.docx');
  }
  for (const name of COMPAT_FIXTURES) {
    try {
      await verifyCompatFixture(name);
    } catch (error) {
      if (!problems.includes(error.message)) problems.push(error.message);
    }
  }
  try {
    const entries = await readdir(COMPAT_DIR);
    const allowed = new Set([...COMPAT_FIXTURES, COMPAT_MANIFEST_NAME]);
    for (const entry of entries) {
      if (!allowed.has(entry)) problems.push(`固定样本目录包含多余条目：${entry}`);
    }
  } catch (error) {
    problems.push(`无法读取固定样本目录 ${COMPAT_DIR}: ${error.message}`);
  }
  return problems;
}

/**
 * 校验固定样本后，以独占方式复制到已存在的 workDir，返回副本信息。
 * 永不写入固定样本源文件，也绝不覆盖目标目录中的同名文件。
 */
export async function stageCompatFixture(name, workDir) {
  const verified = await verifyCompatFixture(name);
  let directory;
  try {
    directory = await stat(workDir);
  } catch (error) {
    throw new Error(`暂存目录不可用 ${workDir}: ${error.message}`);
  }
  if (!directory.isDirectory()) throw new Error(`暂存路径不是目录：${workDir}`);
  const target = path.join(workDir, name);
  await copyFile(verified.path, target, fsConstants.COPYFILE_EXCL);
  const copied = await readFile(target);
  const copiedSha = sha256(copied);
  if (copiedSha !== verified.sha256) {
    throw new Error(
      `暂存后的 ${name} 内容与清单不一致：期望 ${verified.sha256}，实际 ${copiedSha}`,
    );
  }
  return { name, path: target, sha256: verified.sha256 };
}
