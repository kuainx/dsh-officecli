/**
 * DOCX 样式写入与引用分析（officecli_styles 写路径与 edit/exec 样式保护共用）。
 *
 * - 只操作主文档 /styles 部件中的段落/字符样式；保留原有子元素与命名空间，不重建整个样式部件。
 * - 写入前后校验：重复 ID、基于关系循环、变更/新增样式的悬挂/错类型关系；
 *   删除前扫描整个包（所有 XML 与关系目标完整性）及当前样式定义，引用或包不完整一律拒绝。
 * - 供 edit/exec 使用的保护快照比较样式定义的规范化语义树；内置/默认/非自定义样式
 *   被改写或删除时拒绝，允许新建样式与普通文档改动。
 */
import { XMLSerializer } from '@xmldom/xmldom';
import { compatProfile, paragraphAlias, legacyDirections } from './compat-profile.js';
import type { BatchItem } from '../cli.js';
import { fail } from '../errors.js';
import type {
  StyleParagraphInput,
  StyleRunInput,
  StyleUpdateOperation,
  StyleWriteOperation,
} from '../requests.js';
import { attr, childEls, localOf, nsOf, W_NS, R_NS, type XmlNodeLike } from './xml.js';
import {
  parseRels,
  parseXmlStrict,
  readZipXmlEntries,
  relsPathFor,
  loadThemeResolver,
} from './index.js';
import { createStyleResolver, type StyleResolver } from './styles.js';
import type { ThemeResolver } from './theme.js';

type AnyEl = XmlNodeLike & {
  cloneNode?: (deep?: boolean) => AnyEl;
  insertBefore?: (newNode: XmlNodeLike, ref: XmlNodeLike | null) => XmlNodeLike;
  appendChild?: (newNode: XmlNodeLike) => XmlNodeLike;
  removeChild?: (oldNode: XmlNodeLike) => XmlNodeLike;
  setAttributeNS?: (ns: string | null, name: string, value: string) => void;
  removeAttributeNS?: (ns: string | null, local: string) => void;
  removeAttribute?: (name: string) => void;
};

interface RelInfo {
  id: string;
  type: string;
  target: string;
}

export interface StyleSlot {
  id: string;
  type: string;
  name?: string;
  basedOn?: string;
  next?: string;
  link?: string;
  customStyle: boolean;
  isDefault: boolean;
  qFormat: boolean;
  el: AnyEl;
}

export interface StylesPackage {
  zip: { entries: Map<string, Buffer>; allNames: Set<string> };
  mainPart: string;
  mainDoc: any;
  mainRoot: AnyEl;
  mainRels: RelInfo[];
  stylesPart: string;
  stylesDoc: any;
  stylesRoot: AnyEl;
  theme: ThemeResolver;
  resolver: StyleResolver;
}

export interface StyleRefHit {
  styleId: string;
  kind: 'paragraph' | 'run' | 'table';
  part: string;
  path?: string;
  preview: string;
}

export interface ReferenceScan {
  hits: StyleRefHit[];
  complete: boolean;
  warnings: string[];
}

const STYLE_ID_PATTERN = /^[\p{L}\p{N}_][\p{L}\p{N}_.-]{0,63}$/u;
// oxlint-disable-next-line no-control-regex -- 拒绝样式名中的控制字符
const CONTROL_CHARS = /[\u0000-\u001f\u007f]/;

export function isValidStyleId(value: string): boolean {
  return STYLE_ID_PATTERN.test(value);
}

export function isValidStyleName(value: string): boolean {
  return value.trim() !== '' && value.length <= 255 && !CONTROL_CHARS.test(value);
}

export function isWritableStyleType(type: string): boolean {
  return type === 'paragraph' || type === 'character';
}

const BUILTIN_IDS = new Set([
  'normal',
  'defaultparagraphfont',
  'tablenormal',
  'nolist',
  'nospacing',
  'title',
  'subtitle',
  'caption',
  'quote',
  'intensequote',
  'listparagraph',
  'list',
  'listbullet',
  'listnumber',
  'header',
  'footer',
  'footnotetext',
  'endnotetext',
  'commenttext',
  'strong',
  'emphasis',
  'subtleemphasis',
  'intenseemphasis',
  'bookmark',
  'hyperlink',
  'followedhyperlink',
  'bodytext',
  'plaintext',
  'macro',
  'balloontext',
  'tablegrid',
  'lightshading',
  'lightlist',
  'lightgrid',
  'mediumshading1',
  'mediumshading2',
  'mediumlist1',
  'mediumlist2',
  'mediumgrid1',
  'mediumgrid2',
  'mediumgrid3',
  'darklist',
  'colorslist',
  'coloredshading',
  'colorgrid',
  'lightgridaccent1',
  'lightgridaccent2',
  'lightgridaccent3',
  'lightgridaccent4',
  'lightgridaccent5',
  'lightgridaccent6',
  'mediumshading1accent1',
  'mediumshading1accent2',
  'mediumshading1accent3',
  'mediumshading1accent4',
  'mediumshading1accent5',
  'mediumshading1accent6',
]);

const BUILTIN_NAMES = new Set([
  'normal',
  'default paragraph font',
  'table normal',
  'no list',
  'no spacing',
  'title',
  'subtitle',
  'caption',
  'quote',
  'intense quote',
  'list paragraph',
  'list',
  'list bullet',
  'list number',
  'header',
  'footer',
  'footnote text',
  'endnote text',
  'comment text',
  'strong',
  'emphasis',
  'subtle emphasis',
  'intense emphasis',
  'hyperlink',
  'followed hyperlink',
  'body text',
  'plain text',
  'macro text',
  'balloon text',
  'table grid',
  '正文',
  '标题',
  '副标题',
  '题注',
  '引用',
  '明显引用',
  '强调',
  '明显强调',
  '页眉',
  '页脚',
  '脚注文本',
  '尾注文本',
  '批注文本',
  '默认段落字体',
  '无间隔',
  '列表段落',
  '列表',
  '列表项目符号',
  '列表编号',
]);

const BUILTIN_NAME_PATTERNS = [
  /^(heading|标题)\s*[1-9](\s*(char|字符))?$/i,
  /^(toc|目录)\s*[1-9]$/i,
  /^(list (bullet|number)|列表(项目符号|编号))(\s*[1-9])?$/i,
  /^(light|medium|dark|colorful)\s+(shading|list|grid)(\s+accent\s*[1-6])?(\s*[1-3])?$/i,
];

export function isBuiltinStyle(id: string, name?: string): boolean {
  const idLower = id.trim().toLowerCase();
  if (BUILTIN_IDS.has(idLower)) return true;
  if (/^heading[1-9]$/.test(idLower)) return true;
  if (/^toc[1-9]$/.test(idLower)) return true;
  if (/^list(bullet|number)[1-9]?$/.test(idLower)) return true;
  if (name !== undefined) {
    const nameLower = name.trim().toLowerCase();
    if (BUILTIN_NAMES.has(nameLower)) return true;
    if (BUILTIN_NAME_PATTERNS.some((pattern) => pattern.test(name.trim()))) return true;
  }
  return false;
}

/* ------------------------------ DOM 工具 ------------------------------ */

function wAttr(node: XmlNodeLike, name: string): string | undefined {
  const value = attr(node, name);
  return value !== undefined && value.trim() !== '' ? value : undefined;
}

function setWAttr(el: AnyEl, name: string, value: string): void {
  el.setAttributeNS?.(W_NS, `w:${name}`, value);
}

function removeWAttr(el: AnyEl, name: string): void {
  el.removeAttributeNS?.(W_NS, name);
}

function wChild(parent: XmlNodeLike, local: string): AnyEl | undefined {
  const found = childEls(parent).find((child) => nsOf(child) === W_NS && localOf(child) === local);
  return found as AnyEl | undefined;
}

const PPR_ORDER = [
  'pStyle',
  'keepNext',
  'keepLines',
  'pageBreakBefore',
  'framePr',
  'widowControl',
  'numPr',
  'suppressLineNumbers',
  'pBdr',
  'shd',
  'tabs',
  'suppressAutoHyphens',
  'kinsoku',
  'wordWrap',
  'overflowPunct',
  'topLinePunct',
  'autoSpaceDE',
  'autoSpaceDN',
  'bidi',
  'adjustRightInd',
  'snapToGrid',
  'spacing',
  'ind',
  'contextualSpacing',
  'mirrorIndents',
  'suppressOverlap',
  'jc',
  'textDirection',
  'textAlignment',
  'textboxTightWrap',
  'outlineLvl',
  'divId',
  'cnfStyle',
  'rPr',
  'sectPr',
  'pPrChange',
] as const;

const RPR_ORDER = [
  'rStyle',
  'rFonts',
  'b',
  'bCs',
  'i',
  'iCs',
  'caps',
  'smallCaps',
  'strike',
  'dstrike',
  'outline',
  'shadow',
  'emboss',
  'imprint',
  'noProof',
  'snapToGrid',
  'vanish',
  'webHidden',
  'color',
  'spacing',
  'w',
  'kern',
  'position',
  'sz',
  'szCs',
  'highlight',
  'u',
  'effect',
  'bdr',
  'shd',
  'fitText',
  'vertAlign',
  'rtl',
  'cs',
  'em',
  'lang',
  'eastAsianLayout',
  'specVanish',
  'oMath',
] as const;

const STYLE_ORDER = [
  'name',
  'aliases',
  'basedOn',
  'next',
  'link',
  'autoRedefine',
  'hidden',
  'uiPriority',
  'semiHidden',
  'unhideWhenUsed',
  'qFormat',
  'locked',
  'personal',
  'personalCompose',
  'personalReply',
  'rsid',
  'pPr',
  'rPr',
  'tblPr',
  'trPr',
  'tcPr',
  'tblStylePr',
] as const;

function ensureOrderedChild(
  doc: any,
  parent: MaybeEl,
  local: string,
  order: readonly string[],
): AnyEl {
  const existing = wChild(parent, local);
  if (existing) return existing;
  const el = doc.createElementNS(W_NS, `w:${local}`) as AnyEl;
  const index = order.indexOf(local);
  const siblings = childEls(parent);
  let ref: XmlNodeLike | null = null;
  if (index >= 0) {
    for (const sibling of siblings) {
      if (nsOf(sibling) !== W_NS) continue;
      const siblingIndex = order.indexOf(localOf(sibling));
      if (siblingIndex > index) {
        ref = sibling;
        break;
      }
    }
  }
  (parent as AnyEl).insertBefore?.(el, ref);
  return el;
}

type MaybeEl = XmlNodeLike;

function removeWChild(parent: XmlNodeLike, local: string): void {
  const existing = wChild(parent, local);
  if (existing) (parent as AnyEl).removeChild?.(existing);
}

function serializedStyle(el: XmlNodeLike): string {
  return new XMLSerializer().serializeToString(el as never);
}

function canonicalChildren(node: XmlNodeLike, aliases: boolean): unknown[] {
  const out: unknown[] = [];
  const list = node.childNodes;
  if (!list) return out;
  let hasElement = false;
  for (let i = 0; i < list.length; i += 1) {
    if (list[i]?.nodeType === 1) {
      hasElement = true;
      break;
    }
  }
  for (let i = 0; i < list.length; i += 1) {
    const child = list[i];
    if (!child) continue;
    const type = child.nodeType;
    if (type === 1) {
      out.push(canonicalNode(child, aliases));
      continue;
    }
    if (type === 3 || type === 4) {
      const value = child.nodeValue ?? '';
      // 元素间的纯格式空白（缩进/换行）不算语义内容；有效文本与 CDATA 归一保留。
      if (hasElement && value.trim() === '') continue;
      const last = out[out.length - 1];
      if (Array.isArray(last) && last[0] === '#text') {
        last[1] = `${String(last[1])}${value}`;
      } else {
        out.push(['#text', value]);
      }
      continue;
    }
    if (type === 8) {
      out.push(['#comment', child.nodeValue ?? '']);
      continue;
    }
    if (type === 7) {
      out.push(['#pi', child.nodeName ?? '', child.nodeValue ?? '']);
      continue;
    }
    out.push([`#${type}`, child.nodeName ?? '', child.nodeValue ?? '']);
  }
  return out;
}

/** 规范化语义树：忽略命名空间声明、元素间格式空白、属性顺序；保留有效文本/CDATA、注释、PI 与命名空间语义。 */
function canonicalNode(node: XmlNodeLike, aliases = false): unknown {
  const attrs: Array<[string, string]> = [];
  const list = node.attributes;
  if (list) {
    for (let i = 0; i < list.length; i += 1) {
      const item = list[i];
      if (!item) continue;
      const rawName = item.name ?? '';
      if (rawName === 'xmlns' || rawName.startsWith('xmlns:')) continue;
      const local = item.localName ?? rawName.split(':').pop() ?? rawName;
      const value = item.value ?? '';
      const [key, normalized] =
        aliases && item.namespaceURI === W_NS ? paragraphAlias(node, local, value) : [local, value];
      attrs.push([`${item.namespaceURI ?? ''}|${key}`, normalized]);
    }
  }
  attrs.sort((a, b) =>
    a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : a[1] < b[1] ? -1 : a[1] > b[1] ? 1 : 0,
  );
  return [`${nsOf(node)}|${localOf(node)}`, attrs, canonicalChildren(node, aliases)];
}

export function canonicalStyleNode(el: XmlNodeLike): string {
  return JSON.stringify(canonicalNode(el));
}

export function canonicalStylesRoot(root: XmlNodeLike, version?: string): string {
  return JSON.stringify(canonicalNode(root, compatProfile(version)?.aliases));
}

/* ------------------------------ 读取/解析 ------------------------------ */

export function collectStyleSlots(root: XmlNodeLike): StyleSlot[] {
  const slots: StyleSlot[] = [];
  for (const child of childEls(root)) {
    if (nsOf(child) !== W_NS || localOf(child) !== 'style') continue;
    const id = wAttr(child, 'styleId');
    if (id === undefined) continue;
    const ref = (localName: string): string | undefined => {
      const node = wChild(child, localName);
      return node ? wAttr(node, 'val') : undefined;
    };
    const nameNode = wChild(child, 'name');
    const name = nameNode ? wAttr(nameNode, 'val') : undefined;
    const slot: StyleSlot = {
      id,
      type: wAttr(child, 'type') ?? 'paragraph',
      customStyle: isOn(wAttr(child, 'customStyle')),
      isDefault: isOn(wAttr(child, 'default')),
      qFormat:
        wChild(child, 'qFormat') !== undefined && qFormatOn(wChild(child, 'qFormat') as AnyEl),
      el: child as AnyEl,
    };
    if (name !== undefined) slot.name = name;
    const basedOn = ref('basedOn');
    if (basedOn !== undefined) slot.basedOn = basedOn;
    const next = ref('next');
    if (next !== undefined) slot.next = next;
    const link = ref('link');
    if (link !== undefined) slot.link = link;
    slots.push(slot);
  }
  return slots;
}

function isOn(value: string | undefined): boolean {
  if (value === undefined) return false;
  const normalized = value.trim().toLowerCase();
  return normalized === '1' || normalized === 'true' || normalized === 'on';
}

function qFormatOn(node: AnyEl): boolean {
  const value = wAttr(node, 'val');
  return value === undefined ? true : isOn(value);
}

function effectiveDefaults(slots: StyleSlot[]): Map<string, string> {
  const defaults = new Map<string, string>();
  for (const slot of slots) {
    if (slot.isDefault) defaults.set(slot.type, slot.id);
  }
  return defaults;
}

export function isWritableSlot(slot: StyleSlot, defaults: Map<string, string>): boolean {
  if (!isWritableStyleType(slot.type)) return false;
  if (!slot.customStyle) return false;
  if (isBuiltinStyle(slot.id, slot.name)) return false;
  if (slot.isDefault) return false;
  if (defaults.get(slot.type) === slot.id) return false;
  return true;
}

export async function loadStylesPackage(file: string): Promise<StylesPackage> {
  const zip = await readZipXmlEntries(file);
  const optionalEntry = (name: string): Buffer | undefined => zip.entries.get(name.toLowerCase());
  const rootRelsBytes = optionalEntry('_rels/.rels');
  if (!rootRelsBytes) throw fail('invalid-docx', 'DOCX 缺少 _rels/.rels');
  const rootRels = parseRels(parseXmlStrict(rootRelsBytes, '_rels/.rels'), '', '_rels/.rels');
  const officeRel = rootRels.find((rel) => rel.type === `${R_NS}/officeDocument`);
  if (!officeRel) throw fail('invalid-docx', 'DOCX 缺少 officeDocument 关系');
  const mainPart = officeRel.target;
  const mainBytes = optionalEntry(mainPart);
  if (!mainBytes) throw fail('missing-part', `DOCX 缺少主文档部件：${mainPart}`);
  const mainDoc = parseXmlStrict(mainBytes, mainPart);
  const mainRoot = mainDoc.documentElement as AnyEl;
  if (!(nsOf(mainRoot) === W_NS && localOf(mainRoot) === 'document')) {
    throw fail('invalid-docx', '主文档根元素不是 w:document');
  }
  const mainRelsBytes = optionalEntry(relsPathFor(mainPart));
  const mainRels = mainRelsBytes
    ? parseRels(
        parseXmlStrict(mainRelsBytes, relsPathFor(mainPart)),
        mainPart,
        relsPathFor(mainPart),
      )
    : [];
  const stylesRel = mainRels.find((rel) => rel.type === `${R_NS}/styles`);
  if (!stylesRel) throw fail('styles-part-missing', 'DOCX 缺少 /styles 关系，无法读取样式定义');
  const stylesPart = stylesRel.target;
  const stylesBytes = optionalEntry(stylesPart);
  if (!stylesBytes) {
    throw fail('styles-part-missing', `DOCX 样式部件缺失：${stylesPart}`);
  }
  let stylesDoc: any;
  try {
    stylesDoc = parseXmlStrict(stylesBytes, stylesPart);
  } catch {
    throw fail('styles-part-invalid', `DOCX 样式部件无法解析：${stylesPart}`);
  }
  const stylesRoot = stylesDoc.documentElement as AnyEl;
  if (!(nsOf(stylesRoot) === W_NS && localOf(stylesRoot) === 'styles')) {
    throw fail('styles-part-invalid', '样式部件根元素不是 w:styles');
  }
  const theme = loadThemeResolver(mainRels, optionalEntry);
  const resolver = createStyleResolver(stylesRoot, 'ok', theme);
  return {
    zip,
    mainPart,
    mainDoc,
    mainRoot,
    mainRels,
    stylesPart,
    stylesDoc,
    stylesRoot,
    theme,
    resolver,
  };
}

/* ------------------------------ 引用扫描 ------------------------------ */

function textPreview(node: XmlNodeLike): string {
  let out = '';
  const walk = (n: XmlNodeLike): void => {
    const nodeType = n.nodeType;
    if (nodeType === 3 || nodeType === 4) {
      out += n.nodeValue ?? '';
      return;
    }
    if (nodeType !== 1) return;
    const kids = n.childNodes;
    if (!kids) return;
    for (let i = 0; i < kids.length; i += 1) {
      const child = kids[i];
      if (!child) continue;
      const childType = child.nodeType;
      if (childType === 1 && nsOf(child) === W_NS && localOf(child) === 'p') continue;
      walk(child);
    }
  };
  walk(node);
  return out.replace(/\s+/g, ' ').trim().slice(0, 80);
}

function isWrapperParagraph(p: XmlNodeLike): boolean {
  const meaningful = childEls(p).filter(
    (child) => !(nsOf(child) === W_NS && localOf(child) === 'pPr'),
  );
  if (meaningful.length !== 1) return false;
  const only = meaningful[0];
  if (!only) return false;
  if (
    !(
      nsOf(only) === 'http://schemas.openxmlformats.org/officeDocument/2006/math' &&
      localOf(only) === 'oMathPara'
    )
  ) {
    return false;
  }
  return childEls(only).some(
    (child) =>
      nsOf(child) === 'http://schemas.openxmlformats.org/officeDocument/2006/math' &&
      localOf(child) === 'oMath',
  );
}

function pushRef(
  hits: StyleRefHit[],
  styleId: string | undefined,
  kind: StyleRefHit['kind'],
  part: string,
  path: string | undefined,
  preview: string,
): void {
  if (styleId === undefined || styleId.trim() === '') return;
  hits.push({
    styleId,
    kind,
    part,
    ...(path !== undefined ? { path } : {}),
    preview,
  });
}

function containsLocal(node: XmlNodeLike, localName: string): boolean {
  const stack = childEls(node);
  while (stack.length > 0) {
    const current = stack.pop() as XmlNodeLike;
    if (localOf(current) === localName) return true;
    for (const child of childEls(current)) stack.push(child);
  }
  return false;
}

function containsBlockElement(node: XmlNodeLike): boolean {
  const stack = childEls(node);
  while (stack.length > 0) {
    const current = stack.pop() as XmlNodeLike;
    if (nsOf(current) === W_NS && (localOf(current) === 'p' || localOf(current) === 'tbl')) {
      return true;
    }
    for (const child of childEls(current)) stack.push(child);
  }
  return false;
}

function scanParagraph(p: XmlNodeLike, path: string, state: ScanState): void {
  const preview = textPreview(p);
  const pPr = wChild(p, 'pPr');
  if (pPr) {
    const pStyle = wChild(pPr, 'pStyle');
    if (pStyle) {
      pushRef(state.hits, wAttr(pStyle, 'val'), 'paragraph', state.part, path, preview);
    }
  }
  const walkRuns = (node: XmlNodeLike, insideP: boolean): void => {
    const kids = node.childNodes;
    if (!kids) return;
    for (let i = 0; i < kids.length; i += 1) {
      const child = kids[i];
      if (!child || child.nodeType !== 1) continue;
      const ns = nsOf(child);
      const local = localOf(child);
      if (ns === W_NS && local === 'p') {
        if (!insideP) {
          scanDetached(child, state, 'nested-paragraph', preview);
          continue;
        }
      }
      if (ns === W_NS && (local === 'drawing' || local === 'pict' || local === 'object')) {
        const reason = containsLocal(child, 'txbxContent') ? 'textbox' : 'drawing';
        scanDetached(child, state, reason, preview);
        continue;
      }
      if (local === 'txbxContent') {
        scanDetached(child, state, 'textbox', preview);
        continue;
      }
      if (ns === W_NS && local === 'rStyle') {
        pushRef(state.hits, wAttr(child, 'val'), 'run', state.part, path, preview);
        continue;
      }
      walkRuns(child, false);
    }
  };
  walkRuns(p, true);
}

interface ScanState {
  hits: StyleRefHit[];
  part: string;
  warnings: string[];
  complete: boolean;
  pathCounts: Map<string, number>;
}

function createScanState(part: string): ScanState {
  return { hits: [], part, warnings: [], complete: true, pathCounts: new Map() };
}

function recordPath(state: ScanState, path: string): void {
  state.pathCounts.set(path, (state.pathCounts.get(path) ?? 0) + 1);
}

function scanDetached(
  node: XmlNodeLike,
  state: ScanState,
  reason: string,
  previewFallback = '',
): void {
  const before = state.hits.length;
  const walk = (current: XmlNodeLike, preview: string): void => {
    const ns = nsOf(current);
    const local = localOf(current);
    let nextPreview = preview;
    if (ns === W_NS && local === 'p') nextPreview = textPreview(current);
    if (ns === W_NS) {
      if (local === 'pStyle') {
        pushRef(state.hits, wAttr(current, 'val'), 'paragraph', state.part, undefined, nextPreview);
      } else if (local === 'rStyle') {
        pushRef(state.hits, wAttr(current, 'val'), 'run', state.part, undefined, nextPreview);
      } else if (local === 'tblStyle') {
        pushRef(
          state.hits,
          wAttr(current, 'val'),
          'table',
          state.part,
          undefined,
          nextPreview || '表格',
        );
      }
    }
    for (const child of childEls(current)) walk(child, nextPreview);
  };
  walk(node, previewFallback);
  if (state.hits.length > before) {
    state.complete = false;
    state.warnings.push(`content-partial:${reason}`);
  }
}

function scanTable(tbl: XmlNodeLike, tablePath: string, state: ScanState): void {
  recordPath(state, tablePath);
  const tblPr = wChild(tbl, 'tblPr');
  if (tblPr) {
    const tblStyle = wChild(tblPr, 'tblStyle');
    if (tblStyle) {
      pushRef(state.hits, wAttr(tblStyle, 'val'), 'table', state.part, tablePath, '表格');
    }
  }
  let rowCount = 0;
  for (const child of childEls(tbl)) {
    const ns = nsOf(child);
    const local = localOf(child);
    if (ns === W_NS && local === 'tr') {
      rowCount += 1;
      let cellCount = 0;
      for (const cell of childEls(child)) {
        const cellNs = nsOf(cell);
        const cellLocal = localOf(cell);
        if (cellNs === W_NS && cellLocal === 'tc') {
          cellCount += 1;
          scanContainer(cell, `${tablePath}/tr[${rowCount}]/tc[${cellCount}]`, state);
        } else if (
          cellNs === W_NS &&
          (cellLocal === 'trPr' || cellLocal === 'tblPrEx' || cellLocal === 'sdtPr')
        ) {
          continue;
        } else {
          // 行内包装（如 sdt 包裹单元格）不属于索引结构，扫描引用但不给路径。
          scanDetached(cell, state, 'table-wrapper', '表格');
        }
      }
    } else if (ns === W_NS && (local === 'tblPr' || local === 'tblGrid')) {
      continue;
    } else {
      // 包裹行/单元格的 sdt/customXml 等，以及未知表格包装。
      scanDetached(child, state, 'table-wrapper', '表格');
    }
  }
}

function scanContainer(container: XmlNodeLike, logicalBase: string, state: ScanState): void {
  let pCount = 0;
  let tblCount = 0;
  for (const child of childEls(container)) {
    const ns = nsOf(child);
    const local = localOf(child);
    if (ns === W_NS && local === 'p') {
      if (isWrapperParagraph(child)) {
        continue;
      }
      pCount += 1;
      const path = `${logicalBase}/p[${pCount}]`;
      recordPath(state, path);
      scanParagraph(child, path, state);
    } else if (ns === W_NS && local === 'tbl') {
      tblCount += 1;
      scanTable(child, `${logicalBase}/tbl[${tblCount}]`, state);
    } else if (
      ns === W_NS &&
      (local === 'sdt' || local === 'customXml' || local === 'ins' || local === 'del')
    ) {
      const content =
        childEls(child).find((entry) => nsOf(entry) === W_NS && localOf(entry) === 'sdtContent') ??
        child;
      scanContainer(content, logicalBase, state);
    } else if (local === 'AlternateContent') {
      scanDetached(child, state, 'alternate-content');
    } else if (containsBlockElement(child)) {
      // 未纳入索引结构的块级包装：扫描引用但不声称可唯一定位。
      scanDetached(child, state, 'unindexed-container');
    }
  }
}

function finalizeScanState(state: ScanState): void {
  for (const [path, count] of state.pathCounts) {
    if (count <= 1) continue;
    state.complete = false;
    state.warnings.push(`content-partial:ambiguous-path:${path}`);
    for (const hit of state.hits) {
      if (hit.path === path) delete hit.path;
    }
  }
}

function absorbScanState(target: ScanState, partState: ScanState): void {
  target.hits.push(...partState.hits);
  if (!partState.complete) target.complete = false;
  target.warnings.push(...partState.warnings);
}

function naturalCompare(a: string, b: string): number {
  return a.localeCompare(b, 'en', { numeric: true, sensitivity: 'base' });
}

function dedupeSorted(targets: string[]): string[] {
  return [...new Set(targets)].sort(naturalCompare);
}

export function scanContentReferences(pkg: StylesPackage): ReferenceScan {
  const optionalEntry = (name: string): Buffer | undefined =>
    pkg.zip.entries.get(name.toLowerCase());
  const warnings: string[] = [];
  let complete = true;
  const state: ScanState = createScanState('/document');
  // 主文档正文
  let body: XmlNodeLike | undefined;
  for (const child of childEls(pkg.mainRoot)) {
    if (nsOf(child) === W_NS && localOf(child) === 'body') {
      body = child;
      break;
    }
  }
  if (body) scanContainer(body, '/body', state);
  else {
    complete = false;
    warnings.push('content-part-invalid:main-body');
  }
  const contentRelTypes = new Set([
    `${R_NS}/header`,
    `${R_NS}/footer`,
    `${R_NS}/footnotes`,
    `${R_NS}/endnotes`,
    `${R_NS}/comments`,
  ]);
  const targetsByRel = new Map<string, string[]>();
  for (const rel of pkg.mainRels) {
    if (!contentRelTypes.has(rel.type)) continue;
    const list = targetsByRel.get(rel.type) ?? [];
    list.push(rel.target);
    targetsByRel.set(rel.type, list);
  }
  const loadPart = (target: string): XmlNodeLike | undefined => {
    const bytes = optionalEntry(target);
    if (!bytes) {
      complete = false;
      warnings.push(`content-part-missing:${target.toLowerCase()}`);
      return undefined;
    }
    try {
      const doc = parseXmlStrict(bytes, target);
      return doc.documentElement as XmlNodeLike;
    } catch {
      complete = false;
      warnings.push(`content-part-invalid:${target.toLowerCase()}`);
      return undefined;
    }
  };
  const headerTargets = dedupeSorted(targetsByRel.get(`${R_NS}/header`) ?? []);
  headerTargets.forEach((target, index) => {
    const label = `/header[${index + 1}]`;
    const root = loadPart(target);
    if (!root) return;
    const partState: ScanState = createScanState(label);
    scanContainer(root, label, partState);
    finalizeScanState(partState);
    absorbScanState(state, partState);
  });
  const footerTargets = dedupeSorted(targetsByRel.get(`${R_NS}/footer`) ?? []);
  footerTargets.forEach((target, index) => {
    const label = `/footer[${index + 1}]`;
    const root = loadPart(target);
    if (!root) return;
    const partState: ScanState = createScanState(label);
    scanContainer(root, label, partState);
    finalizeScanState(partState);
    absorbScanState(state, partState);
  });
  for (const kind of ['footnotes', 'endnotes'] as const) {
    const targets = dedupeSorted(targetsByRel.get(`${R_NS}/${kind}`) ?? []);
    let count = 0;
    for (const target of targets) {
      const root = loadPart(target);
      if (!root) continue;
      const localName = kind === 'footnotes' ? 'footnote' : 'endnote';
      const seg = kind === 'footnotes' ? 'footnote' : 'endnote';
      for (const child of childEls(root)) {
        if (!(nsOf(child) === W_NS && localOf(child) === localName)) continue;
        // 分隔符/延续提示类脚注不参与正文引用位置。
        const typeAttr = attr(child, 'type');
        if (typeAttr !== undefined && typeAttr.trim() !== '') continue;
        count += 1;
        const partState: ScanState = createScanState(`/${kind}`);
        scanContainer(child, `/${kind}/${seg}[${count}]`, partState);
        finalizeScanState(partState);
        absorbScanState(state, partState);
      }
    }
  }
  const commentTargets = dedupeSorted(targetsByRel.get(`${R_NS}/comments`) ?? []);
  let commentCount = 0;
  for (const target of commentTargets) {
    const root = loadPart(target);
    if (!root) continue;
    for (const child of childEls(root)) {
      if (!(nsOf(child) === W_NS && localOf(child) === 'comment')) continue;
      commentCount += 1;
      const partState: ScanState = createScanState('/comments');
      scanContainer(child, `/comments/comment[${commentCount}]`, partState);
      finalizeScanState(partState);
      absorbScanState(state, partState);
    }
  }
  finalizeScanState(state);
  if (!state.complete) complete = false;
  warnings.push(...state.warnings);
  return { hits: state.hits, complete, warnings: [...new Set(warnings)] };
}

export function derivedStyleIds(slots: StyleSlot[], targetId: string): string[] {
  const out: string[] = [];
  for (const slot of slots) {
    if (slot.id === targetId) continue;
    let current: string | undefined = slot.basedOn;
    const seen = new Set<string>();
    while (current !== undefined && !seen.has(current)) {
      if (current === targetId) {
        out.push(slot.id);
        break;
      }
      seen.add(current);
      const nextSlot = slots.find((entry) => entry.id === current);
      current = nextSlot?.basedOn;
    }
  }
  return out;
}

export function usageImpact(
  slots: StyleSlot[],
  scan: ReferenceScan,
  id: string,
): { directReferences: number; indirectReferences: number; derivedStyles: string[] } {
  const derived = derivedStyleIds(slots, id);
  const derivedSet = new Set(derived);
  const direct = scan.hits.filter((hit) => hit.styleId === id).length;
  const indirect = scan.hits.filter(
    (hit) => hit.styleId !== id && derivedSet.has(hit.styleId),
  ).length;
  return { directReferences: direct, indirectReferences: indirect, derivedStyles: derived };
}

/* ------------------------------ 删除引用完整检查 ------------------------------ */

const REF_LOCALS = [
  'pStyle',
  'rStyle',
  'tblStyle',
  'basedOn',
  'next',
  'link',
  'styleLink',
  'numStyleLink',
] as const;

interface PackageRefScan {
  byStyle: Map<string, Array<{ part: string; local: string }>>;
  complete: boolean;
  warnings: string[];
}

function scanPackageExternalRefs(pkg: StylesPackage): PackageRefScan {
  const byStyle = new Map<string, Array<{ part: string; local: string }>>();
  const warnings: string[] = [];
  let complete = true;
  const stylesKey = pkg.stylesPart.toLowerCase();
  for (const [key, bytes] of pkg.zip.entries) {
    if (!key.endsWith('.xml')) continue;
    if (key === stylesKey) continue;
    let root: XmlNodeLike;
    try {
      const doc = parseXmlStrict(bytes, key);
      root = doc.documentElement as XmlNodeLike;
    } catch {
      complete = false;
      warnings.push(`part-invalid:${key}`);
      continue;
    }
    const stack: XmlNodeLike[] = [root];
    while (stack.length > 0) {
      const node = stack.pop() as XmlNodeLike;
      if (nsOf(node) === W_NS) {
        const local = localOf(node);
        if (
          (REF_LOCALS as readonly string[]).includes(local) &&
          local !== 'basedOn' &&
          local !== 'next' &&
          local !== 'link'
        ) {
          const value = wAttr(node, 'val');
          if (value !== undefined) {
            const list = byStyle.get(value) ?? [];
            list.push({ part: key, local });
            byStyle.set(value, list);
          }
        }
      }
      for (const child of childEls(node)) stack.push(child);
    }
  }
  // 关系目标完整性与 rels 解析：任一缺失/异常都拒绝删除。
  for (const [key, bytes] of pkg.zip.entries) {
    if (!key.endsWith('.rels')) continue;
    let rels: Array<{ id: string; type: string; target: string }>;
    try {
      const sourcePart =
        key === '_rels/.rels' ? '' : key.replace('/_rels/', '/').replace(/\.rels$/, '');
      rels = parseRels(parseXmlStrict(bytes, key), sourcePart, key);
    } catch {
      complete = false;
      warnings.push(`rels-invalid:${key}`);
      continue;
    }
    for (const rel of rels) {
      if (!pkg.zip.allNames.has(rel.target.toLowerCase())) {
        complete = false;
        warnings.push(`part-missing:${rel.target.toLowerCase()}`);
      }
    }
  }
  return { byStyle, complete, warnings: [...new Set(warnings)] };
}

function styleRootRefs(root: XmlNodeLike, targetId: string, targetEl: XmlNodeLike): string[] {
  const found = new Set<string>();
  const visit = (node: XmlNodeLike, owner: string | undefined, section: string): void => {
    if (node === targetEl) return;
    let nextOwner = owner;
    let nextSection = section;
    const ns = nsOf(node);
    const local = localOf(node);
    if (ns === W_NS && local === 'style') {
      const styleId = wAttr(node, 'styleId');
      if (styleId !== undefined) {
        nextOwner = styleId;
        nextSection = `style:${styleId}`;
      }
    } else if (ns === W_NS && local === 'docDefaults') {
      nextSection = 'docDefaults';
    } else if (local === 'AlternateContent') {
      nextSection = `mc:${section}`;
    }
    if (
      ns === W_NS &&
      (REF_LOCALS as readonly string[]).includes(local) &&
      wAttr(node, 'val') === targetId
    ) {
      if (nextOwner !== undefined) {
        found.add(
          nextSection.includes('mc:') ? `style:${nextOwner}[${nextSection}]` : `style:${nextOwner}`,
        );
      } else {
        found.add(`stylesRoot:${nextSection}(${local})`);
      }
    }
    for (const child of childEls(node)) visit(child, nextOwner, nextSection);
  };
  for (const top of childEls(root)) {
    if (top === targetEl) continue;
    visit(top, undefined, localOf(top));
  }
  return [...found];
}

/* ------------------------------ 变更应用 ------------------------------ */

const PARAGRAPH_PROPERTY_ORDER = PPR_ORDER;
const RUN_PROPERTY_ORDER = RPR_ORDER;

interface ApplyContext {
  doc: any;
  slots: StyleSlot[];
  defaults: Map<string, string>;
  external?: PackageRefScan;
  scan?: ReferenceScan;
  results: StyleApplyResult[];
  changedIds: Set<string>;
}

export interface StyleApplyResult {
  action: StyleWriteOperation['action'];
  id: string;
  changedFields: string[];
}

export interface StyleApplyPlan {
  results: StyleApplyResult[];
  items: BatchItem[];
  expectedRoot: string;
}

function applyFonts(doc: any, rPr: AnyEl, fonts: NonNullable<StyleRunInput['fonts']>): void {
  const rFonts = ensureOrderedChild(doc, rPr, 'rFonts', RUN_PROPERTY_ORDER);
  const themeNames: Record<string, string> = {
    ascii: 'asciiTheme',
    hAnsi: 'hAnsiTheme',
    eastAsia: 'eastAsiaTheme',
    cs: 'cstheme',
  };
  for (const key of ['ascii', 'hAnsi', 'eastAsia', 'cs'] as const) {
    const value = fonts[key];
    if (value === undefined) continue;
    setWAttr(rFonts, key, value);
    const themeAttr = themeNames[key];
    if (themeAttr) removeWAttr(rFonts, themeAttr);
  }
}

function setToggle(
  doc: any,
  parent: AnyEl,
  local: string,
  value: boolean,
  order: readonly string[],
): void {
  const el = ensureOrderedChild(doc, parent, local, order);
  setWAttr(el, 'val', value ? '1' : '0');
}

function applyRunInput(doc: any, styleEl: AnyEl, input: StyleRunInput): void {
  const rPr = ensureOrderedChild(doc, styleEl, 'rPr', STYLE_ORDER);
  if (input.fonts) applyFonts(doc, rPr, input.fonts);
  const toggles: Array<[keyof StyleRunInput, string]> = [
    ['bold', 'b'],
    ['boldCs', 'bCs'],
    ['italic', 'i'],
    ['italicCs', 'iCs'],
    ['strike', 'strike'],
    ['doubleStrike', 'dstrike'],
    ['caps', 'caps'],
    ['smallCaps', 'smallCaps'],
    ['hidden', 'vanish'],
  ];
  for (const [key, local] of toggles) {
    const value = input[key];
    if (typeof value === 'boolean') {
      setToggle(doc, rPr, local, value, RUN_PROPERTY_ORDER);
    }
  }
  if (input.color !== undefined) {
    const color = ensureOrderedChild(doc, rPr, 'color', RUN_PROPERTY_ORDER);
    const raw = input.color.trim();
    const value =
      raw.toLowerCase() === 'auto'
        ? 'auto'
        : raw.startsWith('#')
          ? raw.slice(1).toUpperCase()
          : raw.toUpperCase();
    setWAttr(color, 'val', value);
    removeWAttr(color, 'themeColor');
    removeWAttr(color, 'themeTint');
    removeWAttr(color, 'themeShade');
  }
  if (input.sizePt !== undefined) {
    const halfPoints = String(Math.round(input.sizePt * 2));
    const sz = ensureOrderedChild(doc, rPr, 'sz', RUN_PROPERTY_ORDER);
    setWAttr(sz, 'val', halfPoints);
    const szCs = ensureOrderedChild(doc, rPr, 'szCs', RUN_PROPERTY_ORDER);
    setWAttr(szCs, 'val', halfPoints);
  }
  if (input.highlight !== undefined) {
    const highlight = ensureOrderedChild(doc, rPr, 'highlight', RUN_PROPERTY_ORDER);
    setWAttr(highlight, 'val', input.highlight);
  }
  if (input.underline !== undefined) {
    const u = ensureOrderedChild(doc, rPr, 'u', RUN_PROPERTY_ORDER);
    if (typeof input.underline === 'boolean') {
      setWAttr(u, 'val', input.underline ? 'single' : 'none');
    } else {
      setWAttr(u, 'val', input.underline);
    }
  }
  if (input.verticalAlign !== undefined) {
    const vertAlign = ensureOrderedChild(doc, rPr, 'vertAlign', RUN_PROPERTY_ORDER);
    setWAttr(vertAlign, 'val', input.verticalAlign);
  }
  if (input.spacingPt !== undefined) {
    const spacing = ensureOrderedChild(doc, rPr, 'spacing', RUN_PROPERTY_ORDER);
    setWAttr(spacing, 'val', String(Math.round(input.spacingPt * 20)));
  }
}

function applyParagraphInput(doc: any, styleEl: AnyEl, input: StyleParagraphInput): void {
  const pPr = ensureOrderedChild(doc, styleEl, 'pPr', STYLE_ORDER);
  if (input.align !== undefined) {
    const jc = ensureOrderedChild(doc, pPr, 'jc', PARAGRAPH_PROPERTY_ORDER);
    setWAttr(jc, 'val', input.align === 'justify' ? 'both' : input.align);
  }
  if (input.outlineLevel !== undefined) {
    const outlineLvl = ensureOrderedChild(doc, pPr, 'outlineLvl', PARAGRAPH_PROPERTY_ORDER);
    setWAttr(outlineLvl, 'val', String(input.outlineLevel));
  }
  for (const [key, local] of [
    ['keepNext', 'keepNext'],
    ['keepLines', 'keepLines'],
    ['pageBreakBefore', 'pageBreakBefore'],
    ['widowControl', 'widowControl'],
  ] as const) {
    const value = input[key];
    if (typeof value === 'boolean') {
      setToggle(doc, pPr, local, value, PARAGRAPH_PROPERTY_ORDER);
    }
  }
  if (input.spacing !== undefined) {
    const spacing = ensureOrderedChild(doc, pPr, 'spacing', PARAGRAPH_PROPERTY_ORDER);
    const s = input.spacing;
    if (s.beforePt !== undefined) {
      setWAttr(spacing, 'before', String(Math.round(s.beforePt * 20)));
      removeWAttr(spacing, 'beforeLines');
      removeWAttr(spacing, 'beforeAutospacing');
    }
    if (s.afterPt !== undefined) {
      setWAttr(spacing, 'after', String(Math.round(s.afterPt * 20)));
      removeWAttr(spacing, 'afterLines');
      removeWAttr(spacing, 'afterAutospacing');
    }
    if (s.beforeLines !== undefined) {
      setWAttr(spacing, 'beforeLines', String(Math.round(s.beforeLines)));
      removeWAttr(spacing, 'before');
      removeWAttr(spacing, 'beforeAutospacing');
    }
    if (s.afterLines !== undefined) {
      setWAttr(spacing, 'afterLines', String(Math.round(s.afterLines)));
      removeWAttr(spacing, 'after');
      removeWAttr(spacing, 'afterAutospacing');
    }
    if (s.lineMultiple !== undefined) {
      setWAttr(spacing, 'line', String(Math.round(s.lineMultiple * 240)));
      setWAttr(spacing, 'lineRule', 'auto');
    }
  }
}

function applyQFormat(doc: any, styleEl: AnyEl, qFormat: boolean): void {
  if (qFormat) {
    const el = ensureOrderedChild(doc, styleEl, 'qFormat', STYLE_ORDER);
    removeWAttr(el, 'val');
  } else {
    removeWChild(styleEl, 'qFormat');
  }
}

function findSlot(ctx: ApplyContext, id: string): StyleSlot | undefined {
  return ctx.slots.find((slot) => slot.id === id);
}

function flattenInputFields(prefix: string, value: unknown, out: string[]): string[] {
  if (value === undefined) return out;
  if (value !== null && typeof value === 'object' && !Array.isArray(value)) {
    const entries = Object.entries(value as Record<string, unknown>);
    if (entries.length === 0) {
      out.push(prefix);
      return out;
    }
    for (const [key, nested] of entries) {
      flattenInputFields(`${prefix}.${key}`, nested, out);
    }
    return out;
  }
  out.push(prefix);
  return out;
}

function updateChangedFields(input: StyleUpdateInputLike): string[] {
  const fields: string[] = [];
  if (input.name !== undefined) fields.push('name');
  if (input.basedOn !== undefined) fields.push('basedOn');
  if (input.next !== undefined) fields.push('next');
  if (input.qFormat !== undefined) fields.push('qFormat');
  if (input.run !== undefined) {
    fields.push(
      'run',
      ...flattenInputFields('run', input.run, []).filter((field) => field.includes('.')),
    );
  }
  if (input.paragraph !== undefined) {
    fields.push(
      'paragraph',
      ...flattenInputFields('paragraph', input.paragraph, []).filter((field) =>
        field.includes('.'),
      ),
    );
  }
  return [...new Set(fields)];
}

interface StyleUpdateInputLike {
  name?: string;
  basedOn?: string;
  next?: string;
  qFormat?: boolean;
  run?: StyleRunInput;
  paragraph?: StyleParagraphInput;
}

interface StyleCreateInputLike extends StyleUpdateInputLike {
  id: string;
  name: string;
  type: 'paragraph' | 'character';
}

function ensureStyleRelationsValid(slots: StyleSlot[], id: string, changedIds: Set<string>): void {
  const byId = new Map(slots.map((slot) => [slot.id, slot]));
  const target = byId.get(id);
  if (!target) return;
  if (target.basedOn !== undefined) {
    if (target.basedOn === id) throw fail('style-cycle', `样式 ${id} 不能基于自身`);
    const base = byId.get(target.basedOn);
    if (!base) {
      throw fail('style-dangling', `样式 ${id} 的 basedOn 指向不存在的样式：${target.basedOn}`);
    }
    if (base.type !== target.type) {
      throw fail('style-invalid-relation', `样式 ${id} 的 basedOn 类型不匹配：${target.basedOn}`);
    }
  }
  if (target.next !== undefined) {
    const next = byId.get(target.next);
    if (!next) {
      throw fail('style-dangling', `样式 ${id} 的 next 指向不存在的样式：${target.next}`);
    }
    if (target.type === 'character') {
      throw fail('style-invalid-relation', `字符样式 ${id} 不能声明 next`);
    }
    if (next.type !== 'paragraph') {
      throw fail('style-invalid-relation', `样式 ${id} 的 next 必须指向段落样式：${target.next}`);
    }
  }
  if (target.link !== undefined && !byId.has(target.link)) {
    throw fail('style-dangling', `样式 ${id} 的 link 指向不存在的样式：${target.link}`);
  }
  // 仅对本次变更/新增的样式检查悬挂关系；循环与重复在全图校验。
  void changedIds;
}

function validateStyleGraph(root: XmlNodeLike, changedIds: Set<string>): void {
  const slots = collectStyleSlots(root);
  const seen = new Set<string>();
  for (const slot of slots) {
    if (seen.has(slot.id)) throw fail('style-duplicate', `样式 ID 重复：${slot.id}`);
    seen.add(slot.id);
  }
  // 全局 basedOn 循环检测（包括本次未触及的既有循环）。
  for (const slot of slots) {
    const path = new Set<string>();
    let current: string | undefined = slot.id;
    let steps = 0;
    while (current !== undefined) {
      if (path.has(current)) throw fail('style-cycle', `样式 basedOn 关系存在循环：${slot.id}`);
      if (steps > slots.length + 1)
        throw fail('style-cycle', `样式 basedOn 关系存在循环：${slot.id}`);
      path.add(current);
      steps += 1;
      const def = slots.find((entry) => entry.id === current);
      current = def?.basedOn;
    }
  }
  for (const id of changedIds) ensureStyleRelationsValid(slots, id, changedIds);
}

function validateCreateInput(op: StyleCreateInputLike, slots: StyleSlot[]): void {
  if (!isValidStyleId(op.id))
    throw fail('invalid-argument', `样式 ID 不合法：${JSON.stringify(op.id)}`);
  if (!isValidStyleName(op.name))
    throw fail('invalid-argument', '样式 name 不能为空且不得含控制字符');
  if (isBuiltinStyle(op.id, op.name)) {
    throw fail('style-protected', '不能创建与内置样式同名或同 ID 的样式');
  }
  if (slots.some((slot) => slot.id === op.id)) {
    throw fail('style-duplicate', `样式 ID 已存在：${op.id}`);
  }
  if (op.type === 'character') {
    if (op.paragraph !== undefined) {
      throw fail('invalid-argument', '字符样式不支持 paragraph 段落属性');
    }
    if (op.next !== undefined) throw fail('invalid-argument', '字符样式不支持 next');
  }
  if (op.basedOn !== undefined && !isValidStyleId(op.basedOn)) {
    throw fail('invalid-argument', `basedOn 样式 ID 不合法：${JSON.stringify(op.basedOn)}`);
  }
  if (op.next !== undefined && !isValidStyleId(op.next)) {
    throw fail('invalid-argument', `next 样式 ID 不合法：${JSON.stringify(op.next)}`);
  }
}

function validateUpdateInput(op: StyleUpdateOperation): void {
  if (!isValidStyleId(op.id))
    throw fail('invalid-argument', `样式 ID 不合法：${JSON.stringify(op.id)}`);
  const keys = ['name', 'basedOn', 'next', 'qFormat', 'run', 'paragraph'] as const;
  if (!keys.some((key) => op[key] !== undefined)) {
    throw fail(
      'invalid-argument',
      'update 至少需要一个可更新字段（name/basedOn/next/qFormat/run/paragraph）',
    );
  }
  if (op.name !== undefined && !isValidStyleName(op.name)) {
    throw fail('invalid-argument', '样式 name 不能为空且不得含控制字符');
  }
  if (op.basedOn !== undefined && !isValidStyleId(op.basedOn)) {
    throw fail('invalid-argument', `basedOn 样式 ID 不合法：${JSON.stringify(op.basedOn)}`);
  }
  if (op.next !== undefined && !isValidStyleId(op.next)) {
    throw fail('invalid-argument', `next 样式 ID 不合法：${JSON.stringify(op.next)}`);
  }
}

function applyOperationsInternal(
  pkg: StylesPackage,
  operations: StyleWriteOperation[],
  version?: string,
): StyleApplyPlan {
  const doc = pkg.stylesDoc;
  const root = pkg.stylesRoot;
  // Changed styles and copies serialize their own fragments after the compatibility prefix.
  const profile = compatProfile(version);
  if (profile) {
    for (const el of Array.from(doc.getElementsByTagNameNS(W_NS, 'textDirection')) as AnyEl[]) {
      const value = attr(el, 'val') ?? '';
      const legacy = legacyDirections.get(value);
      if (
        legacy &&
        profile.lostDirections.has(value) &&
        el.parentNode &&
        nsOf(el.parentNode) === W_NS &&
        localOf(el.parentNode) === 'pPr'
      )
        el.setAttributeNS?.(W_NS, 'w:val', legacy);
    }
  }
  const originalSlots = collectStyleSlots(root);
  // 原文档重复 ID 直接拒绝任何写入（无法唯一定位目标）。
  const originalIds = new Set<string>();
  for (const slot of originalSlots) {
    if (originalIds.has(slot.id)) throw fail('style-duplicate', `样式 ID 重复：${slot.id}`);
    originalIds.add(slot.id);
  }
  const originalCanonical = new Map(
    originalSlots.map((slot) => [slot.id, canonicalStyleNode(slot.el)]),
  );
  const ctx: ApplyContext = {
    doc,
    slots: originalSlots,
    defaults: effectiveDefaults(originalSlots),
    results: [],
    changedIds: new Set(),
  };
  const refreshSlots = (): void => {
    ctx.slots = collectStyleSlots(root);
    ctx.defaults = effectiveDefaults(ctx.slots);
  };
  let externalScan: PackageRefScan | undefined;
  const getExternalScan = (): PackageRefScan => {
    if (!externalScan) externalScan = scanPackageExternalRefs(pkg);
    return externalScan;
  };
  const requireWritable = (slot: StyleSlot): void => {
    if (!isWritableStyleType(slot.type)) {
      throw fail('unsupported-style-type', `只允许修改段落或字符样式：${slot.id}（${slot.type}）`);
    }
    if (!isWritableSlot(slot, ctx.defaults)) {
      throw fail(
        'style-protected',
        `样式 ${slot.id} 不是可写自定义样式（必须是 customStyle 且非内置/非默认），拒绝修改或删除`,
      );
    }
  };

  for (const op of operations) {
    if (op.action === 'create') {
      validateCreateInput(op, ctx.slots);
      const el = doc.createElementNS(W_NS, 'w:style') as AnyEl;
      setWAttr(el, 'type', op.type);
      setWAttr(el, 'styleId', op.id);
      setWAttr(el, 'customStyle', '1');
      const nameEl = ensureOrderedChild(doc, el, 'name', STYLE_ORDER);
      setWAttr(nameEl, 'val', op.name);
      if (op.basedOn !== undefined) {
        const basedOn = ensureOrderedChild(doc, el, 'basedOn', STYLE_ORDER);
        setWAttr(basedOn, 'val', op.basedOn);
      }
      if (op.next !== undefined) {
        const next = ensureOrderedChild(doc, el, 'next', STYLE_ORDER);
        setWAttr(next, 'val', op.next);
      }
      if (op.qFormat === true) ensureOrderedChild(doc, el, 'qFormat', STYLE_ORDER);
      if (op.paragraph !== undefined) applyParagraphInput(doc, el, op.paragraph);
      if (op.run !== undefined) applyRunInput(doc, el, op.run);
      root.appendChild?.(el);
      ctx.changedIds.add(op.id);
      refreshSlots();
      const fields = ['type', 'name'];
      if (op.basedOn !== undefined) fields.push('basedOn');
      if (op.next !== undefined) fields.push('next');
      if (op.qFormat !== undefined) fields.push('qFormat');
      if (op.run !== undefined) {
        fields.push(
          'run',
          ...flattenInputFields('run', op.run, []).filter((field) => field.includes('.')),
        );
      }
      if (op.paragraph !== undefined) {
        fields.push(
          'paragraph',
          ...flattenInputFields('paragraph', op.paragraph, []).filter((field) =>
            field.includes('.'),
          ),
        );
      }
      ctx.results.push({ action: 'create', id: op.id, changedFields: [...new Set(fields)] });
      continue;
    }
    if (op.action === 'copy') {
      if (!isValidStyleId(op.newId)) {
        throw fail('invalid-argument', `newId 不合法：${JSON.stringify(op.newId)}`);
      }
      if (!isValidStyleName(op.name)) {
        throw fail('invalid-argument', '样式 name 不能为空且不得含控制字符');
      }
      if (isBuiltinStyle(op.newId, op.name)) {
        throw fail('style-protected', '不能以内置样式同名或同 ID 创建副本');
      }
      if (ctx.slots.some((slot) => slot.id === op.newId)) {
        throw fail('style-duplicate', `样式 ID 已存在：${op.newId}`);
      }
      const source = findSlot(ctx, op.id);
      if (!source) throw fail('style-not-found', `样式不存在：${op.id}`);
      if (!isWritableStyleType(source.type)) {
        throw fail(
          'unsupported-style-type',
          `只允许复制段落或字符样式：${op.id}（${source.type}）`,
        );
      }
      const clone = source.el.cloneNode?.(true) as AnyEl;
      if (!clone) throw fail('style-copy-failed', `无法复制样式定义：${op.id}`);
      setWAttr(clone, 'styleId', op.newId);
      setWAttr(clone, 'customStyle', '1');
      removeWAttr(clone, 'default');
      for (const local of [
        'link',
        'aliases',
        'rsid',
        'uiPriority',
        'semiHidden',
        'unhideWhenUsed',
      ]) {
        removeWChild(clone, local);
      }
      const nameEl = ensureOrderedChild(doc, clone, 'name', STYLE_ORDER);
      setWAttr(nameEl, 'val', op.name);
      root.appendChild?.(clone);
      ctx.changedIds.add(op.newId);
      refreshSlots();
      const copiedFields = ['name', 'styleId'];
      const newSlot = findSlot(ctx, op.newId);
      if (newSlot) {
        if (newSlot.basedOn !== undefined) copiedFields.push('basedOn');
        if (newSlot.next !== undefined) copiedFields.push('next');
        if (newSlot.qFormat) copiedFields.push('qFormat');
        if (wChild(clone, 'run') || wChild(clone, 'rPr')) copiedFields.push('run');
        if (wChild(clone, 'paragraph') || wChild(clone, 'pPr')) copiedFields.push('paragraph');
      }
      ctx.results.push({
        action: 'copy',
        id: op.newId,
        changedFields: [...new Set(copiedFields)],
      });
      continue;
    }
    if (op.action === 'update') {
      validateUpdateInput(op);
      const slot = findSlot(ctx, op.id);
      if (!slot) throw fail('style-not-found', `样式不存在：${op.id}`);
      requireWritable(slot);
      if (op.name !== undefined && isBuiltinStyle(slot.id, op.name)) {
        throw fail('style-protected', `不能将自定义样式 ${op.id} 改名为内置样式名称：${op.name}`);
      }
      if (slot.type === 'character') {
        if (op.paragraph !== undefined) {
          throw fail('invalid-argument', '字符样式不支持 paragraph 段落属性');
        }
        if (op.next !== undefined) throw fail('invalid-argument', '字符样式不支持 next');
      }
      if (op.name !== undefined) {
        const nameEl = ensureOrderedChild(doc, slot.el, 'name', STYLE_ORDER);
        setWAttr(nameEl, 'val', op.name);
      }
      if (op.basedOn !== undefined) {
        const basedOn = ensureOrderedChild(doc, slot.el, 'basedOn', STYLE_ORDER);
        setWAttr(basedOn, 'val', op.basedOn);
      }
      if (op.next !== undefined) {
        const next = ensureOrderedChild(doc, slot.el, 'next', STYLE_ORDER);
        setWAttr(next, 'val', op.next);
      }
      if (op.qFormat !== undefined) applyQFormat(doc, slot.el, op.qFormat);
      if (op.paragraph !== undefined) applyParagraphInput(doc, slot.el, op.paragraph);
      if (op.run !== undefined) applyRunInput(doc, slot.el, op.run);
      ctx.changedIds.add(op.id);
      refreshSlots();
      const changed = updateChangedFields(op);
      ctx.results.push({
        action: 'update',
        id: op.id,
        changedFields: changed,
      });
      continue;
    }
    if (op.action === 'remove') {
      const slot = findSlot(ctx, op.id);
      if (!slot) throw fail('style-not-found', `样式不存在：${op.id}`);
      requireWritable(slot);
      const external = getExternalScan();
      if (!external.complete) {
        throw fail(
          'style-references-incomplete',
          `包内引用无法完整扫描（${external.warnings.join(', ') || '未知原因'}），拒绝删除样式 ${op.id}`,
          '请先修复缺失/损坏的部件或关系，或手动确认无引用后再处理',
        );
      }
      const externalHits = external.byStyle.get(op.id) ?? [];
      const styleHits = styleRootRefs(root, op.id, slot.el);
      if (externalHits.length > 0 || styleHits.length > 0) {
        const where = [
          ...externalHits.map((hit) => `${hit.part}(${hit.local})`),
          ...styleHits,
        ].slice(0, 8);
        throw fail(
          'style-referenced',
          `样式 ${op.id} 仍被引用（${where.join(', ')}），拒绝删除；请先移除引用`,
        );
      }
      const parent = slot.el.parentNode as AnyEl | undefined;
      if (parent) parent.removeChild?.(slot.el);
      else root.removeChild?.(slot.el);
      ctx.changedIds.add(op.id);
      refreshSlots();
      ctx.results.push({ action: 'remove', id: op.id, changedFields: ['removed'] });
      continue;
    }
    throw fail('invalid-argument', `不支持的样式操作：${JSON.stringify(op)}`);
  }

  validateStyleGraph(root, ctx.changedIds);

  // 生成最小化 raw-set 批处理项：删除 → 替换 → 追加。
  const finalSlots = collectStyleSlots(root);
  const finalById = new Map(finalSlots.map((slot) => [slot.id, slot]));
  const items: BatchItem[] = [];
  const xpathFor = (id: string): string => `/w:styles/w:style[@w:styleId='${id}']`;
  for (const original of originalSlots) {
    if (!finalById.has(original.id)) {
      items.push({
        command: 'raw-set',
        part: '/styles',
        xpath: xpathFor(original.id),
        action: 'remove',
      });
    }
  }
  for (const slot of finalSlots) {
    const originalFingerprint = originalCanonical.get(slot.id);
    if (originalFingerprint === undefined) continue;
    if (originalFingerprint === canonicalStyleNode(slot.el)) continue;
    items.push({
      command: 'raw-set',
      part: '/styles',
      xpath: xpathFor(slot.id),
      action: 'replace',
      xml: serializedStyle(slot.el),
    });
  }
  for (const slot of finalSlots) {
    if (originalCanonical.has(slot.id)) continue;
    items.push({
      command: 'raw-set',
      part: '/styles',
      xpath: '/w:styles',
      action: 'append',
      xml: serializedStyle(slot.el),
    });
  }
  return { results: ctx.results, items, expectedRoot: canonicalStylesRoot(root, version) };
}

export function applyStyleOperations(
  pkg: StylesPackage,
  operations: StyleWriteOperation[],
  version?: string,
): StyleApplyPlan {
  return applyOperationsInternal(pkg, operations, version);
}

export function readStyleFingerprints(pkg: StylesPackage): Map<string, string> {
  const out = new Map<string, string>();
  for (const slot of collectStyleSlots(pkg.stylesRoot)) {
    if (!out.has(slot.id)) out.set(slot.id, canonicalStyleNode(slot.el));
  }
  return out;
}

/* ------------------------------ edit/exec 样式保护 ------------------------------ */

export interface StyleGuardDef {
  canonical: string;
  type: string;
  customStyle: boolean;
  isDefault: boolean;
  effectiveDefault: boolean;
  builtin: boolean;
  name?: string;
}

export interface StyleGuardSnapshot {
  present: boolean;
  valid: boolean;
  styles: Map<string, StyleGuardDef>;
  duplicates: string[];
}

export async function snapshotStyleGuard(
  file: string,
  version?: string,
  source?: StylesPackage['zip'],
): Promise<StyleGuardSnapshot> {
  const empty: StyleGuardSnapshot = {
    present: false,
    valid: false,
    styles: new Map(),
    duplicates: [],
  };
  const zip = source ?? (await readZipXmlEntries(file));
  const optionalEntry = (name: string): Buffer | undefined => zip.entries.get(name.toLowerCase());
  const rootRelsBytes = optionalEntry('_rels/.rels');
  if (!rootRelsBytes) return empty;
  let rootRels: RelInfo[];
  try {
    rootRels = parseRels(parseXmlStrict(rootRelsBytes, '_rels/.rels'), '', '_rels/.rels');
  } catch {
    return empty;
  }
  const officeRel = rootRels.find((rel) => rel.type === `${R_NS}/officeDocument`);
  if (!officeRel) return empty;
  const mainPart = officeRel.target;
  const mainRelsBytes = optionalEntry(relsPathFor(mainPart));
  if (!mainRelsBytes) return empty;
  let mainRels: RelInfo[];
  try {
    mainRels = parseRels(
      parseXmlStrict(mainRelsBytes, relsPathFor(mainPart)),
      mainPart,
      relsPathFor(mainPart),
    );
  } catch {
    return empty;
  }
  const stylesRel = mainRels.find((rel) => rel.type === `${R_NS}/styles`);
  if (!stylesRel) return { ...empty, present: false };
  const stylesBytes = optionalEntry(stylesRel.target);
  if (!stylesBytes) return { present: true, valid: false, styles: new Map(), duplicates: [] };
  let stylesRoot: XmlNodeLike;
  try {
    const doc = parseXmlStrict(stylesBytes, stylesRel.target);
    stylesRoot = doc.documentElement as XmlNodeLike;
    if (!(nsOf(stylesRoot) === W_NS && localOf(stylesRoot) === 'styles')) {
      return { present: true, valid: false, styles: new Map(), duplicates: [] };
    }
  } catch {
    return { present: true, valid: false, styles: new Map(), duplicates: [] };
  }
  const slots = collectStyleSlots(stylesRoot);
  const defaults = effectiveDefaults(slots);
  const styles = new Map<string, StyleGuardDef>();
  const duplicates: string[] = [];
  for (const slot of slots) {
    if (styles.has(slot.id)) {
      duplicates.push(slot.id);
      continue;
    }
    styles.set(slot.id, {
      canonical: canonicalStylesRoot(slot.el, version),
      type: slot.type,
      customStyle: slot.customStyle,
      isDefault: slot.isDefault,
      effectiveDefault: defaults.get(slot.type) === slot.id,
      builtin: isBuiltinStyle(slot.id, slot.name),
      ...(slot.name !== undefined ? { name: slot.name } : {}),
    });
  }
  return { present: true, valid: true, styles, duplicates };
}

function guardDefWritable(def: StyleGuardDef): boolean {
  return (
    def.customStyle &&
    !def.isDefault &&
    !def.effectiveDefault &&
    !def.builtin &&
    isWritableStyleType(def.type)
  );
}

export function enforceStyleGuard(
  before: StyleGuardSnapshot,
  after: StyleGuardSnapshot,
  context: string,
): void {
  // 原先没有样式部件：正常 CLI 可能创建新样式部件（含内建样式），不视为违规。
  if (!before.present) return;
  // 原先样式部件不可解析：无法判定受保护定义，不额外拦截普通编辑。
  if (!before.valid) return;
  if (!after.valid) {
    throw fail('style-protected', `${context}：写入后样式部件缺失或不可解析，已拒绝`);
  }
  for (const [id, oldDef] of before.styles) {
    const newDef = after.styles.get(id);
    if (!newDef) {
      throw fail(
        'style-protected',
        `${context}：禁止通过通用 edit/exec 删除既有样式或更改样式 ID（${id}）；请使用 officecli_styles 的 remove/update 专用入口`,
        '需要删除样式时请调用 officecli_styles 的 remove；需要改 ID 请复制为新的自定义样式后再处理',
      );
    }
    if (newDef.canonical === oldDef.canonical) continue;
    if (!guardDefWritable(oldDef)) {
      throw fail(
        'style-protected',
        `${context}：受保护样式 ${id}（内置/默认/非自定义）不能被修改或删除；请使用 officecli_styles 仅编辑自定义样式`,
      );
    }
    if (!guardDefWritable(newDef)) {
      throw fail(
        'style-protected',
        `${context}：自定义样式 ${id} 的修改不能使其成为受保护身份（内置/默认/非自定义或非段落/字符类型）；请保持自定义样式身份或使用 officecli_styles`,
      );
    }
  }
  const duplicateCounts = (list: string[]): Map<string, number> => {
    const out = new Map<string, number>();
    for (const id of list) out.set(id, (out.get(id) ?? 0) + 1);
    return out;
  };
  const beforeDuplicates = duplicateCounts(before.duplicates);
  const newDuplicates: string[] = [];
  for (const [id, count] of duplicateCounts(after.duplicates)) {
    if (count > (beforeDuplicates.get(id) ?? 0)) newDuplicates.push(id);
  }
  if (newDuplicates.length > 0) {
    throw fail(
      'style-protected',
      `${context}：写入产生了重复样式 ID（${newDuplicates.join(', ')}）；请使用 officecli_styles 管理样式定义`,
    );
  }
}
