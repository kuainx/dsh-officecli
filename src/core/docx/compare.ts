/**
 * DOCX 公式往返无损判定：对原始 OMML 与重建 OMML 对称执行六条轻量 DOM 规范化后逐节点比对（设计稿 §6.2 / T12）。
 *
 * 设计边界：
 * - 只比较副本树，绝不把规范化结果写回原始 Location.omml 或写入任何文件。
 * - 任何转换失败、告警、空输出、无法解析或不能证明等价的差异均判为有损；宁可退回安全 OMML，
 *   也不放过会丢失结构或样式的假阴性。
 * - 差异原因定位到首个节点/属性（如 `diff:/m:sPre`、`scope-diff:/m:nary/m:e`、`style-diff:w:rFonts`）。
 *
 * 【设计备注（§6.5，必须保留）】为什么忽略默认 `Cambria Math` 包装不会妨碍用户编辑公式字体？
 * - Word 创建任何原生公式时都会默认给每个 `<m:r>` 附上 `<w:rPr><w:rFonts w:ascii="Cambria Math"
 *   w:hAnsi="Cambria Math"/></w:rPr>` 及 `<m:ctrlPr>`。若不忽略这一默认包装，所有 Word 原生简单公式
 *   都会被误判为“有损”而退化成冗长 XML。这里只将默认 `Cambria Math`、默认语言及与宿主段落一致的
 *   统一基线字号视为无语义噪音消解。
 * - 一旦用户或原文档在公式内设置了非 `Cambria Math` 自定义字体、局部异构字号、底纹/高亮、下划线、
 *   删除线、边框或 `w:color` 等样式，规范化会原样保留并与重建侧比对（重建侧缺失即 `style-diff`），
 *   从而保护用户字体/样式不被默认 LaTeX 编辑路径静默抹除。
 * - 用户仍可通过 `omml` 精细编辑，或在 T14 写入器中使用 `mathFont` / `fontSizePt` 整体设置字体与字号；
 *   一旦设为非默认字体的公式下次读取会被判有损并展示 OMML + LaTeX 预览，这是符合预期的保护行为。
 */
import { DOMParser } from '@xmldom/xmldom';
import type { Location } from './index.js';
import type { RoundTrip } from './converter.js';

const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';

const MAX_OMML_XML = 2 * 1024 * 1024;
const MAX_OMML_DEPTH = 128;
const DEFAULT_BASELINE = 22;

export interface Verdict {
  lossless: boolean;
  lossyReasons: string[];
}

/* ------------------------------ DOM 类型与解析 ------------------------------ */

interface XmlNode {
  nodeType: number;
  localName?: string | null;
  namespaceURI?: string | null;
  prefix?: string | null;
  nodeName?: string;
  nodeValue?: string | null;
  childNodes?: { length: number; [index: number]: XmlNode };
  attributes?: { length: number; [index: number]: XmlAttr };
  documentElement?: XmlNode;
}

interface XmlAttr {
  localName?: string | null;
  namespaceURI?: string | null;
  prefix?: string | null;
  name?: string;
  value?: string;
}

function nsOf(node: XmlNode): string {
  return node.namespaceURI ?? '';
}

function localOf(node: XmlNode): string {
  return (
    node.localName ??
    String(node.nodeName ?? '')
      .split(':')
      .pop() ??
    ''
  );
}

function assertSafeOmmlXml(xml: string): void {
  if (xml.length > MAX_OMML_XML) throw new Error('OMML XML 体积超过上限');
  if (/<!DOCTYPE|<!ENTITY/i.test(xml)) throw new Error('拒绝含 DTD 或实体声明的 OMML');
  let depth = 0;
  let i = 0;
  while (i < xml.length) {
    const lt = xml.indexOf('<', i);
    if (lt < 0) break;
    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      if (end < 0) break;
      i = end + 3;
      continue;
    }
    if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9);
      if (end < 0) break;
      i = end + 3;
      continue;
    }
    if (xml.startsWith('<?', lt)) {
      const end = xml.indexOf('?>', lt + 2);
      if (end < 0) break;
      i = end + 2;
      continue;
    }
    const gt = xml.indexOf('>', lt + 1);
    if (gt < 0) break;
    const tag = xml.slice(lt + 1, gt).trim();
    if (tag.startsWith('/')) depth -= 1;
    else if (!tag.endsWith('/')) depth += 1;
    if (depth > MAX_OMML_DEPTH) throw new Error('OMML XML 嵌套深度超过上限');
    if (depth < -100) throw new Error('OMML 标签结构异常');
    i = gt + 1;
  }
}

/* ------------------------------ 原始树与规范化树 ------------------------------ */

interface RawAttr {
  ns: string;
  local: string;
  prefix: string;
  value: string;
}

interface RawText {
  kind: 'text';
  value: string;
}

interface RawEl {
  kind: 'el';
  ns: string;
  local: string;
  prefix: string;
  attrs: RawAttr[];
  children: RawNode[];
}

type RawNode = RawEl | RawText;

interface CAttr {
  ns: string;
  local: string;
  display: string;
  value: string;
}

interface CText {
  kind: 'text';
  value: string;
}

interface CElement {
  kind: 'el';
  ns: string;
  local: string;
  display: string;
  attrs: CAttr[];
  children: CNode[];
}

type CNode = CElement | CText;

function canonicalDisplay(ns: string, local: string, prefix = ''): string {
  if (ns === M_NS) return `m:${local}`;
  if (ns === W_NS) return `w:${local}`;
  if (ns === XML_NS) return `xml:${local}`;
  return prefix ? `${prefix}:${local}` : local;
}

function shouldDropRawElement(ns: string, local: string): boolean {
  if (ns !== W_NS) return false;
  if (local === 'proofErr' || local === 'bookmarkStart' || local === 'bookmarkEnd') return true;
  return /^rsid/i.test(local);
}

function buildRawNode(dom: XmlNode, preserveText: boolean): RawNode[] {
  if (dom.nodeType === 3 || dom.nodeType === 4) {
    const value = dom.nodeValue ?? '';
    if (preserveText) return value.length > 0 ? [{ kind: 'text', value }] : [];
    return /\S/.test(value) ? [{ kind: 'text', value }] : [];
  }
  if (dom.nodeType !== 1) return [];
  const ns = nsOf(dom);
  const local = localOf(dom);
  if (shouldDropRawElement(ns, local)) return [];
  const prefix = dom.prefix ?? '';
  const attrs: RawAttr[] = [];
  const list = dom.attributes;
  if (list) {
    for (let i = 0; i < list.length; i += 1) {
      const a = list[i];
      if (!a) continue;
      const rawName = a.name ?? '';
      const attrNs = a.namespaceURI ?? '';
      const attrLocal = a.localName ?? rawName.split(':').pop() ?? '';
      if (rawName === 'xmlns' || rawName.startsWith('xmlns:') || attrLocal === 'xmlns') continue;
      if (/^rsid/i.test(attrLocal)) continue;
      if (attrNs === XML_NS && attrLocal === 'space' && ns === M_NS && local === 't') continue;
      attrs.push({
        ns: attrNs,
        local: attrLocal,
        prefix: a.prefix ?? '',
        value: a.value ?? '',
      });
    }
  }
  const childPreserve =
    preserveText || (ns === M_NS && local === 't') || (ns === W_NS && local === 't');
  const children: RawNode[] = [];
  const kids = dom.childNodes;
  if (kids) {
    for (let i = 0; i < kids.length; i += 1) {
      const k = kids[i];
      if (!k) continue;
      for (const built of buildRawNode(k, childPreserve)) children.push(built);
    }
  }
  return [{ kind: 'el', ns, local, prefix, attrs, children }];
}

function parseOmml(xml: string): CElement {
  const text = xml.replace(/^\uFEFF/, '');
  assertSafeOmmlXml(text);
  let parseError: Error | undefined;
  let doc: XmlNode;
  try {
    const parser = new DOMParser({
      onError: (level: string, msg: string) => {
        if (level === 'error' || level === 'fatalError') parseError = new Error(`${level}: ${msg}`);
      },
    } as never);
    doc = parser.parseFromString(text, 'application/xml') as unknown as XmlNode;
  } catch (err) {
    throw new Error(err instanceof Error ? err.message : String(err));
  }
  if (parseError) throw parseError;
  const root = doc.documentElement;
  if (!root || root.nodeType !== 1) throw new Error('缺少根元素');
  const rawRoots = buildRawNode(root, false);
  if (rawRoots.length !== 1) throw new Error('根元素不可用');
  const ctx: NormalizeCtx = { baseline: DEFAULT_BASELINE };
  const normalized = normalizeNode(rawRoots[0] as RawNode, ctx);
  const rootEl = normalized.find((n): n is CElement => n.kind === 'el');
  if (!rootEl || normalized.length !== 1) throw new Error('规范化后根元素不可用');
  return rootEl;
}

/* ------------------------------ 属性与布尔元素 ------------------------------ */

const OMML_BOOLEAN_ELEMENTS = new Set([
  'aln',
  'brk',
  'degHide',
  'dispDef',
  'grow',
  'hideBot',
  'hideLeft',
  'hideRight',
  'hideTop',
  'lit',
  'nor',
  'smallFrac',
  'strikeBLTR',
  'strikeH',
  'strikeTLBR',
  'strikeV',
  'subHide',
  'supHide',
  'zeroWid',
]);

const WORD_BOOLEAN_ELEMENTS = new Set([
  'b',
  'bCs',
  'caps',
  'cs',
  'dstrike',
  'em',
  'i',
  'iCs',
  'noProof',
  'outline',
  'rtl',
  'shadow',
  'smallCaps',
  'specVanish',
  'strike',
  'vanish',
  'webHidden',
]);

function compareAttrKey(a: CAttr, b: CAttr): number {
  const ka = `${a.ns}|${a.local}`;
  const kb = `${b.ns}|${b.local}`;
  return ka < kb ? -1 : ka > kb ? 1 : 0;
}

function canonicalizeAttrs(rawAttrs: RawAttr[]): CAttr[] {
  const out: CAttr[] = rawAttrs.map((a) => ({
    ns: a.ns,
    local: a.local,
    display: canonicalDisplay(a.ns, a.local, a.prefix),
    value: a.value,
  }));
  out.sort(compareAttrKey);
  return out;
}

function findAttr(el: { attrs: CAttr[] }, local: string, preferredNs?: string): CAttr | undefined {
  if (preferredNs !== undefined) {
    const exact = el.attrs.find((a) => a.local === local && a.ns === preferredNs);
    if (exact) return exact;
  }
  return el.attrs.find((a) => a.local === local);
}

function attrValue(
  el: { attrs: CAttr[] },
  local: string,
  preferredNs?: string,
): string | undefined {
  return findAttr(el, local, preferredNs)?.value;
}

function removeValAttrs(attrs: CAttr[]): CAttr[] {
  return attrs.filter(
    (a) => !(a.local === 'val' && (a.ns === M_NS || a.ns === W_NS || a.ns === '')),
  );
}

function canonicalizeBooleanAttrs(el: CElement, ns: string): boolean | undefined {
  const raw = attrValue(el, 'val')?.trim().toLowerCase();
  if (raw === undefined || raw === '' || raw === '1' || raw === 'on' || raw === 'true') {
    el.attrs = removeValAttrs(el.attrs);
    el.attrs.push({ ns, local: 'val', display: canonicalDisplay(ns, 'val'), value: 'true' });
    el.attrs.sort(compareAttrKey);
    return true;
  }
  if (raw === '0' || raw === 'off' || raw === 'false') {
    el.attrs = removeValAttrs(el.attrs);
    return false;
  }
  return undefined;
}

/* ------------------------------ 规范化规则 ------------------------------ */

interface NormalizeCtx {
  baseline: number;
}

function rawTextOf(node: RawNode): string {
  if (node.kind === 'text') return node.value;
  let out = '';
  for (const child of node.children) out += rawTextOf(child);
  return out;
}

function isPrElement(el: { ns: string; local: string }): boolean {
  return el.local.endsWith('Pr');
}

/**
 * 规则 3：消解 <w:rPr> 中的默认 Cambria Math 字体、默认语言与统一基线字号；
 * 其余样式（自定义字体、异构字号、颜色、底纹、高亮、下划线、删除线、边框等）原样保留。
 */
function normalizeRunProperties(children: CNode[], ctx: NormalizeCtx): CNode[] {
  const out: CNode[] = [];
  for (const child of children) {
    if (child.kind !== 'el') {
      out.push(child);
      continue;
    }
    if (child.ns === W_NS && child.local === 'rFonts') {
      if (isDefaultCambriaFonts(child)) continue;
      out.push(child);
      continue;
    }
    if (child.ns === W_NS && child.local === 'lang') continue;
    if (child.ns === W_NS && (child.local === 'sz' || child.local === 'szCs')) {
      const val = attrValue(child, 'val', W_NS);
      const num = val === undefined ? Number.NaN : Number(val);
      if (val !== undefined && Number.isFinite(num) && num === ctx.baseline) continue;
      out.push(child);
      continue;
    }
    out.push(child);
  }
  return out;
}

function isDefaultCambriaFonts(el: CElement): boolean {
  const fontLocals = new Set(['ascii', 'hAnsi', 'eastAsia', 'cs']);
  for (const attr of el.attrs) {
    if (attr.local === 'hint') continue;
    if (!fontLocals.has(attr.local)) return false;
    if (attr.value.trim().toLowerCase() !== 'cambria math') return false;
  }
  return true;
}

function getTextOfElement(el: CElement): string {
  let out = '';
  for (const child of el.children) {
    if (child.kind === 'text') out += child.value;
    else out += getTextOfElement(child);
  }
  return out;
}

function makeTextElement(ns: string, local: string, text: string, attrs: CAttr[] = []): CElement {
  const children: CNode[] = text.length > 0 ? [{ kind: 'text', value: text }] : [];
  return {
    kind: 'el',
    ns,
    local,
    display: canonicalDisplay(ns, local),
    attrs,
    children,
  };
}

function isWordRPrEl(child: CNode): boolean {
  return child.kind === 'el' && child.ns === W_NS && child.local === 'rPr';
}

function normalizeMathRun(
  attrs: CAttr[],
  children: CNode[],
  ns: string,
  local: string,
  prefix: string,
): CNode[] {
  let rPr: CElement | undefined;
  let wRPr: CElement | undefined;
  let text = '';
  let mTCount = 0;
  let recognized = true;
  for (const child of children) {
    if (child.kind !== 'el') {
      if (child.kind === 'text' && child.value.trim() === '') continue;
      recognized = false;
      break;
    }
    if (child.ns === M_NS && child.local === 'rPr') {
      if (rPr) {
        recognized = false;
        break;
      }
      rPr = child;
      continue;
    }
    if (isWordRPrEl(child)) {
      if (wRPr) {
        recognized = false;
        break;
      }
      wRPr = child;
      continue;
    }
    if (child.ns === M_NS && child.local === 't') {
      if (child.attrs.length > 0 || !child.children.every((c) => c.kind === 'text')) {
        recognized = false;
        break;
      }
      mTCount += 1;
      text += getTextOfElement(child);
      continue;
    }
    recognized = false;
    break;
  }
  if (!recognized) {
    return [
      {
        kind: 'el',
        ns,
        local,
        display: canonicalDisplay(ns, local, prefix),
        attrs,
        children,
      },
    ];
  }
  // 规则 6：空文本 <m:r> 直接剔除。
  if (mTCount === 0 || text.length === 0) return [];
  const nextChildren: CNode[] = [];
  if (rPr) nextChildren.push(rPr);
  if (wRPr) nextChildren.push(wRPr);
  nextChildren.push(makeTextElement(M_NS, 't', text));
  return [
    {
      kind: 'el',
      ns,
      local,
      display: canonicalDisplay(ns, local, prefix),
      attrs,
      children: nextChildren,
    },
  ];
}

function isUprightRunProperty(rPr: CElement): boolean {
  if (rPr.attrs.length > 0) return false;
  const els = rPr.children.filter((c): c is CElement => c.kind === 'el');
  if (els.length !== 1 || els.length !== rPr.children.length) return false;
  const only = els[0];
  if (!only || only.ns !== M_NS || only.local !== 'nor') return false;
  return only.children.length === 0;
}

function makeUprightRun(name: string): CElement {
  const nor: CElement = {
    kind: 'el',
    ns: M_NS,
    local: 'nor',
    display: 'm:nor',
    attrs: [{ ns: M_NS, local: 'val', display: 'm:val', value: 'true' }],
    children: [],
  };
  return {
    kind: 'el',
    ns: M_NS,
    local: 'r',
    display: 'm:r',
    attrs: [],
    children: [
      { kind: 'el', ns: M_NS, local: 'rPr', display: 'm:rPr', attrs: [], children: [nor] },
      makeTextElement(M_NS, 't', name),
    ],
  };
}

/**
 * 规则 5：仅对无额外属性、参数边界明确的等价正体函数，把原生 <m:func> 归一为
 * 带 <m:nor/> 的单个 run 后接 <m:e> 子节点序列。
 */
function tryNormalizeFunc(attrs: CAttr[], children: CNode[]): CNode[] | null {
  if (attrs.length > 0) return null;
  if (children.length !== 2) return null;
  const [fName, arg] = children;
  if (!fName || !arg || fName.kind !== 'el' || arg.kind !== 'el') return null;
  if (fName.ns !== M_NS || fName.local !== 'fName' || arg.ns !== M_NS || arg.local !== 'e')
    return null;
  if (fName.attrs.length > 0 || arg.attrs.length > 0) return null;
  if (fName.children.length !== 1) return null;
  const nameRun = fName.children[0];
  if (!nameRun || nameRun.kind !== 'el' || nameRun.ns !== M_NS || nameRun.local !== 'r')
    return null;
  if (nameRun.attrs.length > 0) return null;
  let rPr: CElement | undefined;
  let text = '';
  for (const child of nameRun.children) {
    if (child.kind !== 'el' || child.ns !== M_NS) return null;
    if (child.local === 'rPr') {
      if (rPr) return null;
      rPr = child;
    } else if (child.local === 't') {
      if (child.attrs.length > 0) return null;
      text += getTextOfElement(child);
    } else {
      return null;
    }
  }
  if (!/^[A-Za-z]+$/.test(text)) return null;
  if (rPr && !isUprightRunProperty(rPr)) return null;
  return [makeUprightRun(text), ...arg.children];
}

function applyParentDefault(
  el: CElement,
  parent: { ns: string; local: string } | null,
): CElement | null {
  if (!parent || parent.ns !== M_NS) return el;
  if (el.ns !== M_NS) return el;
  const val = attrValue(el, 'val', M_NS)?.trim();
  if (parent.local === 'fPr' && el.local === 'type' && val === 'bar') return null;
  if (parent.local === 'dPr') {
    if (el.local === 'begChr' && val === '(') return null;
    if (el.local === 'endChr' && val === ')') return null;
    if (el.local === 'sepChr' && val === '|') return null;
  }
  if (parent.local === 'naryPr' && el.local === 'chr' && val === '∫') return null;
  if (parent.local === 'groupChrPr' && el.local === 'vertJc' && val === 'bot') return null;
  return el;
}

function runPropsKey(el: CElement): string {
  const props: CNode[] = [];
  for (const child of el.children) {
    if (child.kind === 'el' && child.local !== 't') props.push(child);
  }
  return stableKey({
    kind: 'el',
    ns: el.ns,
    local: el.local,
    display: el.display,
    attrs: el.attrs,
    children: props,
  });
}

function isMergeableRun(node: CNode): node is CElement {
  if (node.kind !== 'el' || node.ns !== M_NS || node.local !== 'r') return false;
  let seen = false;
  for (const child of node.children) {
    if (child.kind !== 'el' || child.ns !== M_NS) return false;
    if (child.local === 'rPr' || child.local === 't') {
      if (child.local === 't') seen = true;
      continue;
    }
    return false;
  }
  return seen;
}

function runText(el: CElement): string {
  let out = '';
  for (const child of el.children) {
    if (child.kind === 'el' && child.ns === M_NS && child.local === 't')
      out += getTextOfElement(child);
  }
  return out;
}

function mergeRunNodes(a: CElement, b: CElement): CElement {
  const text = runText(a) + runText(b);
  const children: CNode[] = [];
  for (const child of a.children) {
    if (child.kind === 'el' && child.ns === M_NS && child.local === 't') continue;
    if (child.kind === 'text') continue;
    children.push(child);
  }
  children.push(makeTextElement(M_NS, 't', text));
  return { ...a, children };
}

/** 规则 6：只在同一直接父节点内部合并相邻同样式 run，严禁跨越 m:e/m:num/m:den 等边界。 */
function mergeRuns(children: CNode[]): CNode[] {
  const out: CNode[] = [];
  for (const child of children) {
    const prev = out[out.length - 1];
    if (
      prev &&
      isMergeableRun(prev) &&
      isMergeableRun(child) &&
      runPropsKey(prev) === runPropsKey(child)
    ) {
      out[out.length - 1] = mergeRunNodes(prev, child);
    } else {
      out.push(child);
    }
  }
  return out;
}

function normalizeChildren(
  rawChildren: RawNode[],
  ctx: NormalizeCtx,
  parent: { ns: string; local: string } | null,
): CNode[] {
  const out: CNode[] = [];
  for (const raw of rawChildren) {
    for (const node of normalizeNode(raw, ctx)) {
      if (node.kind === 'el') {
        const folded = applyParentDefault(node, parent);
        if (!folded) continue;
        out.push(folded);
      } else {
        out.push(node);
      }
    }
  }
  return mergeRuns(out);
}

function normalizeNode(raw: RawNode, ctx: NormalizeCtx): CNode[] {
  if (raw.kind === 'text') {
    return raw.value.length > 0 ? [{ kind: 'text', value: raw.value }] : [];
  }
  const { ns, local, prefix } = raw;
  const attrs = canonicalizeAttrs(raw.attrs);

  if (ns === M_NS && local === 't') {
    const text = raw.children.map(rawTextOf).join('');
    return [makeTextElement(ns, local, text, attrs)];
  }
  if (ns === W_NS && local === 't') {
    const text = raw.children.map(rawTextOf).join('');
    return [makeTextElement(ns, local, text, attrs)];
  }

  if (ns === M_NS && OMML_BOOLEAN_ELEMENTS.has(local)) {
    const el: CElement = {
      kind: 'el',
      ns,
      local,
      display: canonicalDisplay(ns, local, prefix),
      attrs,
      children: [],
    };
    const boolValue = canonicalizeBooleanAttrs(el, M_NS);
    if (boolValue === false) return [];
    el.children = normalizeChildren(raw.children, ctx, { ns, local });
    return [el];
  }
  if (ns === W_NS && WORD_BOOLEAN_ELEMENTS.has(local)) {
    const el: CElement = {
      kind: 'el',
      ns,
      local,
      display: canonicalDisplay(ns, local, prefix),
      attrs,
      children: [],
    };
    const boolValue = canonicalizeBooleanAttrs(el, W_NS);
    if (boolValue === false) return [];
    el.children = normalizeChildren(raw.children, ctx, { ns, local });
    return [el];
  }

  if (ns === W_NS && local === 'rPr') {
    let children = normalizeChildren(raw.children, ctx, { ns, local });
    children = normalizeRunProperties(children, ctx);
    if (children.length === 0 && attrs.length === 0) return [];
    const el: CElement = {
      kind: 'el',
      ns,
      local,
      display: canonicalDisplay(ns, local, prefix),
      attrs,
      children,
    };
    return [el];
  }

  if (ns === M_NS && local === 'r') {
    const children = normalizeChildren(raw.children, ctx, { ns, local });
    return normalizeMathRun(attrs, children, ns, local, prefix);
  }

  if (ns === M_NS && local === 'func') {
    const children = normalizeChildren(raw.children, ctx, { ns, local });
    const normalized = tryNormalizeFunc(attrs, children);
    if (normalized) return normalized;
    return [
      {
        kind: 'el',
        ns,
        local,
        display: canonicalDisplay(ns, local, prefix),
        attrs,
        children,
      },
    ];
  }

  const children = normalizeChildren(raw.children, ctx, { ns, local });
  if (isPrElement({ ns, local }) && attrs.length === 0 && children.length === 0) return [];
  return [
    {
      kind: 'el',
      ns,
      local,
      display: canonicalDisplay(ns, local, prefix),
      attrs,
      children,
    },
  ];
}

/* ------------------------------ 树比对与差异定位 ------------------------------ */

const SCOPE_LOCALS = new Set(['e', 'num', 'den', 'sub', 'sup', 'lim', 'deg', 'fName']);
const STYLE_SEGMENTS = new Set([
  'm:rPr',
  'w:rPr',
  'm:ctrlPr',
  'w:rFonts',
  'w:color',
  'w:sz',
  'w:szCs',
  'w:shd',
  'w:highlight',
  'w:u',
  'w:strike',
  'w:dstrike',
  'w:b',
  'w:bCs',
  'w:i',
  'w:iCs',
  'w:caps',
  'w:smallCaps',
  'w:lang',
  'w:bdr',
  'w:em',
  'w:vertAlign',
  'w:spacing',
  'w:w',
  'w:kern',
  'w:position',
  'w:outline',
  'w:shadow',
  'w:specVanish',
  'w:noProof',
  'w:webHidden',
]);

function joinPath(parentPath: string, display: string): string {
  return parentPath ? `${parentPath}/${display}` : `/${display}`;
}

function isScopeElement(el: CElement): boolean {
  return el.ns === M_NS && SCOPE_LOCALS.has(el.local);
}

function isStylePath(path: string): boolean {
  for (const seg of path.split('/')) {
    if (seg && STYLE_SEGMENTS.has(seg)) return true;
  }
  return false;
}

function classifyReason(detailPath: string, scopePath: string | null): string {
  if (isStylePath(detailPath)) return `style-diff:${detailPath}`;
  if (scopePath) return `scope-diff:${scopePath}`;
  return `diff:${detailPath}`;
}

function firstDescendantPath(el: CElement, parentPath: string): string {
  const elPath = joinPath(parentPath, el.display);
  const child = el.children.find((c): c is CElement => c.kind === 'el');
  return child ? joinPath(elPath, child.display) : elPath;
}

function mismatchChildPath(a: CNode | undefined, b: CNode | undefined, parentPath: string): string {
  const presentEl = a?.kind === 'el' ? a : b?.kind === 'el' ? b : undefined;
  if (!presentEl) return parentPath || '/';
  if (isPrElement(presentEl)) return firstDescendantPath(presentEl, parentPath);
  return joinPath(parentPath, presentEl.display);
}

function compareElement(
  a: CElement,
  b: CElement,
  path: string,
  scopePath: string | null,
): string | null {
  const basePath = path; // 根元素传空串，其子元素路径形如 /m:sPre
  const elPath = basePath || `/${a.display}`;
  if (a.local === b.local) {
    if (a.ns !== b.ns) return `namespace-diff:${elPath}`;
  } else {
    const slash = basePath.lastIndexOf('/');
    const parentBase = basePath ? basePath.slice(0, slash) : '';
    if (isPrElement(a)) return classifyReason(firstDescendantPath(a, parentBase), scopePath);
    if (isPrElement(b)) return classifyReason(firstDescendantPath(b, parentBase), scopePath);
    return classifyReason(elPath, scopePath);
  }

  // 属性无序：按命名空间 + LocalName 键比对。
  const attrMapA = new Map<string, CAttr>();
  for (const attr of a.attrs) attrMapA.set(`${attr.ns}|${attr.local}`, attr);
  const attrMapB = new Map<string, CAttr>();
  for (const attr of b.attrs) attrMapB.set(`${attr.ns}|${attr.local}`, attr);
  const attrKeys = [...new Set([...attrMapA.keys(), ...attrMapB.keys()])].sort();
  for (const key of attrKeys) {
    const aa = attrMapA.get(key);
    const bb = attrMapB.get(key);
    if (aa && bb && aa.value === bb.value) continue;
    const attr = aa ?? bb;
    if (!attr) continue;
    const attrPath = `${elPath}/@${attr.display}`;
    return classifyReason(attrPath, scopePath);
  }

  const nextScope = isScopeElement(a) || isScopeElement(b) ? elPath : scopePath;

  const maxLen = Math.max(a.children.length, b.children.length);
  for (let i = 0; i < maxLen; i += 1) {
    const ca = a.children[i];
    const cb = b.children[i];
    if (ca && cb) {
      if (ca.kind === 'text' && cb.kind === 'text') {
        if (ca.value !== cb.value) return classifyReason(elPath, nextScope);
        continue;
      }
      if (ca.kind === 'el' && cb.kind === 'el') {
        const childPath = joinPath(basePath, ca.display);
        const diff = compareElement(ca, cb, childPath, nextScope);
        if (diff) return diff;
        continue;
      }
      const detail = mismatchChildPath(ca, cb, basePath);
      return classifyReason(detail, nextScope);
    }
    const detail = mismatchChildPath(ca, cb, basePath);
    return classifyReason(detail, nextScope);
  }
  return null;
}

/* ------------------------------ 对外接口 ------------------------------ */

function errorMessage(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

function truncateDiagnostic(text: string): string {
  const oneLine = String(text).replace(/\s+/g, ' ').trim();
  return oneLine.length > 200 ? `${oneLine.slice(0, 200)}…` : oneLine;
}

function stableKey(node: CNode): string {
  if (node.kind === 'text') return `t${node.value.length}:${node.value}`;
  const attrs = node.attrs.map((a) => `${a.ns}|${a.local}=${a.value}`).join(',');
  const kids = node.children.map(stableKey).join('');
  return `e(${node.ns}|${node.local})[${attrs}]{${kids}}`;
}

/**
 * 比对原始公式（Location.omml）与往返重建 OMML（RoundTrip.rebuilt），返回逐式无损判定。
 * 不修改入参对象与其 XML 字符串；首个差异以 `diff:` / `scope-diff:` / `style-diff:` 等原因输出。
 */
export function compareFormula(original: Location, rt: RoundTrip): Verdict {
  const preReasons: string[] = [];
  if (rt.error) preReasons.push(`conversion-error:${truncateDiagnostic(rt.error)}`);
  for (const warning of rt.warnings ?? []) {
    preReasons.push(`conversion-warning:${truncateDiagnostic(warning)}`);
  }
  if (preReasons.length > 0) return { lossless: false, lossyReasons: preReasons };

  if (typeof original.omml !== 'string' || original.omml.trim() === '') {
    return { lossless: false, lossyReasons: ['missing-original-omml'] };
  }
  if (rt.rebuilt === undefined) {
    return { lossless: false, lossyReasons: ['missing-rebuilt'] };
  }
  if (rt.rebuilt.trim() === '') {
    return { lossless: false, lossyReasons: ['empty-rebuilt'] };
  }
  if (typeof rt.latex !== 'string' || rt.latex.trim() === '') {
    return { lossless: false, lossyReasons: ['empty-latex'] };
  }
  if (original.mode && rt.mode && original.mode !== rt.mode) {
    return { lossless: false, lossyReasons: [`mode-mismatch:${original.mode}:${rt.mode}`] };
  }

  let origTree: CElement;
  try {
    origTree = parseOmml(original.omml);
  } catch (err) {
    return { lossless: false, lossyReasons: [`invalid-original-omml:${errorMessage(err)}`] };
  }
  let rebuiltTree: CElement;
  try {
    rebuiltTree = parseOmml(rt.rebuilt);
  } catch (err) {
    return { lossless: false, lossyReasons: [`invalid-rebuilt-omml:${errorMessage(err)}`] };
  }

  const diff = compareElement(origTree, rebuiltTree, '', null);
  return diff ? { lossless: false, lossyReasons: [diff] } : { lossless: true, lossyReasons: [] };
}
