/**
 * DOCX 结构化写入层（设计稿 §6.4 / §6.5 / §8.1 / T14）。
 *
 * - `formulaItems` 把 `add_equation` / `set_equation` / `remove_equation` 与通用 DOM 操作
 *   合成为单次 `officecli batch`（必要时含受控 `raw-set`）的 BatchItem 列表：
 *   LaTeX 统一经当前 `FormulaConverter` 批量生成，OMML 严格验根与命名空间；
 *   写入前完成有损防覆盖门禁，命中时返回原 OMML 与原因，绝不静默覆盖。
 * - 有损门禁只认显式布尔 `allowLossyOverwrite: true`；该标志不放过转换错误。
 * - LaTeX 生成后按 §6.5 为每个 `<m:r>` 补齐统一 `<w:rPr>`（字体/字号），并保留原公式颜色；
 *   纯样式编辑直接修改原 OMML 树（保留 `m:box` 等结构）。
 * - 批内先规划路径偏移：前插/删除段落时，后续按原始身份定位的公式 XPath 随之平移；
 *   锚点必须唯一同父，否则 `anchor-conflict`。通用 `add/set/remove/move/swap`、
 *   批项与受控 XML 写同样不得让父节点隐式吞掉公式。
 */
import { DOMParser } from '@xmldom/xmldom';
import type { BatchItem, Json } from '../cli.js';
import { fail, isAbortError } from '../errors.js';
import type { Operation } from '../requests.js';
import type { Task } from '../tasks.js';
import {
  M_NS,
  W_NS,
  normalizeLiteralXpath,
  serializeOmml,
  type Block,
  type DocIndex,
  type Location,
} from './index.js';
import { OfficeCliFormulaConverter, roundTrip } from './converter.js';
import { compareFormula, type Verdict } from './compare.js';

const ALLOWED_MODES: ReadonlySet<string> = new Set(['inline', 'display']);
const ALLOWED_ALIGNS: ReadonlySet<string> = new Set(['left', 'center', 'right', 'centerGroup']);
const MAX_OMML_XML = 2 * 1024 * 1024;
const DEFAULT_FONT = 'Cambria Math';
const DEFAULT_SIZE_HALF_POINTS = 22;
const FORMULA_OPS: ReadonlySet<string> = new Set([
  'add_equation',
  'set_equation',
  'remove_equation',
]);
const GENERIC_OPS: ReadonlySet<string> = new Set(['add', 'set', 'remove', 'move', 'swap']);

type DomNode = {
  nodeType: number;
  localName?: string | null;
  namespaceURI?: string | null;
  prefix?: string | null;
  nodeName?: string;
  nodeValue?: string | null;
  childNodes?: { length: number; [index: number]: DomNode };
  attributes?: { length: number; [index: number]: DomAttr };
  parentNode?: DomNode | null;
  firstChild?: DomNode | null;
  documentElement?: DomNode | null;
  createElementNS?: (ns: string | null, name: string) => DomNode;
  insertBefore?: (newNode: DomNode, refNode: DomNode | null) => DomNode;
  appendChild?: (newNode: DomNode) => DomNode;
  removeChild?: (oldNode: DomNode) => DomNode;
  replaceChild?: (newNode: DomNode, oldNode: DomNode) => DomNode;
  setAttributeNS?: (ns: string | null, name: string, value: string) => void;
  setAttribute?: (name: string, value: string) => void;
  getAttribute?: (name: string) => string | null;
  getAttributeNS?: (ns: string | null, local: string) => string | null;
  removeAttribute?: (name: string) => void;
};

type DomAttr = {
  localName?: string | null;
  name?: string;
  namespaceURI?: string | null;
  prefix?: string | null;
  value?: string;
};

interface ParsedOmml {
  doc: DomNode;
  root: DomNode;
}

interface RunStyle {
  font?: string;
  size?: number;
  color?: string;
}

interface ResolvedAnchor {
  xpath: string;
  parentLogical: string;
  kind: 'block' | 'run' | 'equation';
}

interface ShiftRule {
  threshold: number;
  delta: number;
}

export type WriteCheck =
  | {
      kind: 'present';
      part: string;
      xpath: string;
      expectedOmml: string;
      description: string;
    }
  | {
      kind: 'absent';
      part: string;
      xpath: string;
      removedOmml: string;
      description: string;
    };

export interface WritePlan {
  items: BatchItem[];
  checks: WriteCheck[];
  expectedDelta: number;
  /** 是否包含无法精确模拟的结构变化（如复杂 move/swap）；为真时编辑层只做有限校验。 */
  opaque: boolean;
}

interface EffectiveFormula {
  kind: 'formula';
  op: Record<string, unknown>;
  originalIndex: number;
}

interface EffectiveGeneric {
  kind: 'generic';
  item: BatchItem;
  originalIndex: number;
}

type EffectiveOp = EffectiveFormula | EffectiveGeneric;

interface FormulaPlanState {
  op: Record<string, unknown>;
  loc?: Location;
  mode?: 'inline' | 'display';
  anchor?: ResolvedAnchor;
  latexResult?: string;
  expectedDelta: number;
}

/* ------------------------------ 基础工具 ------------------------------ */

function isRecord(value: unknown): value is Record<string, unknown> {
  return Boolean(value) && typeof value === 'object' && !Array.isArray(value);
}

function localOf(node: DomNode): string {
  return (
    node.localName ??
    String(node.nodeName ?? '')
      .split(':')
      .pop() ??
    ''
  );
}

function nsOf(node: DomNode): string {
  return node.namespaceURI ?? '';
}

function isElement(node: DomNode | null | undefined): node is DomNode {
  return Boolean(node) && node?.nodeType === 1;
}

function childElements(node: DomNode): DomNode[] {
  const out: DomNode[] = [];
  const list = node.childNodes;
  if (!list) return out;
  for (let i = 0; i < list.length; i += 1) {
    const child = list[i] as DomNode;
    if (isElement(child)) out.push(child);
  }
  return out;
}

function descendants(node: DomNode, ns: string, local: string, out: DomNode[] = []): DomNode[] {
  for (const child of childElements(node)) {
    if (nsOf(child) === ns && localOf(child) === local) out.push(child);
    descendants(child, ns, local, out);
  }
  return out;
}

function findBlockInTree(blocks: Block[], target: string): Block | undefined {
  for (const block of blocks) {
    if (block.path === target) return block;
    if (block.children && block.children.length > 0) {
      const hit = findBlockInTree(block.children, target);
      if (hit) return hit;
    }
  }
  return undefined;
}

function findBlock(index: DocIndex, logical: string): Block | undefined {
  const inBody = findBlockInTree(index.blocks, logical);
  if (inBody) return inBody;
  if (index.parts[logical]) return undefined;
  for (const [key, blocks] of Object.entries(index.parts)) {
    if (key === '/document') continue;
    const hit = findBlockInTree(blocks, logical);
    if (hit) return hit;
  }
  return undefined;
}

function logicalParent(logical: string): string {
  const at = logical.lastIndexOf('/');
  if (at <= 0) return '/';
  return logical.slice(0, at);
}

function hasControlChars(value: string): boolean {
  for (let i = 0; i < value.length; i += 1) {
    if (value.charCodeAt(i) < 0x20) return true;
  }
  return false;
}

function parseModeValue(value: unknown, label: string): 'inline' | 'display' | undefined {
  if (value === undefined || value === null) return undefined;
  if (typeof value !== 'string' || !ALLOWED_MODES.has(value)) {
    throw fail('invalid-argument', `${label} 只能是 inline 或 display：${JSON.stringify(value)}`);
  }
  return value === 'display' ? 'display' : 'inline';
}

function parseAlignValue(value: unknown, label: string): string | undefined {
  if (value === undefined || value === null) return undefined;
  if (typeof value !== 'string' || !ALLOWED_ALIGNS.has(value)) {
    throw fail(
      'invalid-argument',
      `${label} 只能是 left/center/right/centerGroup：${JSON.stringify(value)}`,
    );
  }
  return value;
}

function parseMathFont(value: unknown, label: string): string | undefined {
  if (value === undefined || value === null) return undefined;
  if (typeof value !== 'string' || value.trim() === '' || value.length > 128) {
    throw fail('invalid-argument', `${label} 必须是非空字体名`);
  }
  if (hasControlChars(value)) throw fail('invalid-argument', `${label} 含控制字符`);
  return value;
}

function parseFontSize(value: unknown, label: string): number | undefined {
  if (value === undefined || value === null) return undefined;
  if (typeof value !== 'number' || !Number.isFinite(value) || value <= 0 || value > 1638) {
    throw fail('invalid-argument', `${label} 必须是正数（磅）`);
  }
  const halfPoints = Math.round(value * 2);
  if (halfPoints <= 0) throw fail('invalid-argument', `${label} 过小`);
  return halfPoints;
}

/* ------------------------------ OMML 严格解析与生成 ------------------------------ */

function parseOmmlStrict(xml: unknown, label: string): ParsedOmml {
  if (typeof xml !== 'string' || xml.trim() === '') {
    throw fail('invalid-omml', `${label} 必须是非空 OMML 字符串`);
  }
  if (xml.length > MAX_OMML_XML) throw fail('invalid-omml', `${label} 超过大小上限`);
  if (/<!DOCTYPE|<!ENTITY/i.test(xml)) {
    throw fail('invalid-omml', `${label} 禁止包含 DTD/实体声明`);
  }
  if (/\b(?:xlink:href|href)\s*=/i.test(xml)) {
    throw fail('invalid-omml', `${label} 禁止包含外部引用`);
  }
  let parseError: Error | undefined;
  let doc: DomNode;
  try {
    // DOMParser 在 fatalError 时可能直接抛出 ParseError；统一收敛为 invalid-omml。
    const parser = new DOMParser({
      onError: (level: string, msg: string) => {
        if (level === 'error' || level === 'fatalError') parseError = new Error(msg);
      },
    } as never);
    doc = parser.parseFromString(xml, 'application/xml') as unknown as DomNode;
  } catch (err) {
    throw fail(
      'invalid-omml',
      `${label} 不是合法 XML：${err instanceof Error ? err.message : String(err)}`,
    );
  }
  if (parseError) throw fail('invalid-omml', `${label} 不是合法 XML：${parseError.message}`);
  const root = doc.documentElement;
  if (!root || !isElement(root)) throw fail('invalid-omml', `${label} 缺少根元素`);
  const local = localOf(root);
  if (nsOf(root) !== M_NS || (local !== 'oMath' && local !== 'oMathPara')) {
    throw fail(
      'invalid-omml',
      `${label} 根元素必须是命名空间 ${M_NS} 下的 m:oMath 或 m:oMathPara（实际 ${localOf(root) || 'unknown'}）`,
    );
  }
  return { doc, root };
}

function serializeNode(node: DomNode): string {
  return serializeOmml(node as unknown as Parameters<typeof serializeOmml>[0]);
}

function extractInlineRoot(parsed: ParsedOmml): { doc: DomNode; root: DomNode } {
  if (nsOf(parsed.root) === M_NS && localOf(parsed.root) === 'oMath') {
    return { doc: parsed.doc, root: parsed.root };
  }
  const inner = descendants(parsed.root, M_NS, 'oMath')[0];
  if (!inner) throw fail('invalid-omml', 'm:oMathPara 中缺少 m:oMath 子节点');
  return { doc: parsed.doc, root: inner };
}

function ensureJc(paraPr: DomNode, doc: DomNode, align: string): void {
  const existing = childElements(paraPr).find((el) => nsOf(el) === M_NS && localOf(el) === 'jc');
  if (existing) {
    existing.setAttributeNS?.(M_NS, 'm:val', align);
    return;
  }
  const jc = doc.createElementNS?.(M_NS, 'm:jc');
  if (!jc) return;
  jc.setAttributeNS?.(M_NS, 'm:val', align);
  paraPr.appendChild?.(jc);
}

function displayAlign(root: DomNode): string | undefined {
  const props = directChild(root, M_NS, 'oMathParaPr');
  const jc = props && directChild(props, M_NS, 'jc');
  return jc && readFirstAttr(jc, 'val', M_NS);
}

function ensureDisplayRoot(
  parsed: ParsedOmml,
  align: string | undefined,
): { doc: DomNode; root: DomNode } {
  const doc = parsed.doc;
  let root = parsed.root;
  if (nsOf(root) === M_NS && localOf(root) === 'oMath') {
    const wrapper = doc.createElementNS?.(M_NS, 'm:oMathPara');
    if (!wrapper) throw fail('invalid-omml', '无法构造 m:oMathPara');
    wrapper.appendChild?.(root);
    root = wrapper;
  }
  if (nsOf(root) !== M_NS || localOf(root) !== 'oMathPara') {
    throw fail('invalid-omml', '块级公式根元素必须是 m:oMathPara');
  }
  if (align === undefined) return { doc, root };
  const existingPr = childElements(root).find(
    (el) => nsOf(el) === M_NS && localOf(el) === 'oMathParaPr',
  );
  let paraPr = existingPr;
  if (!paraPr) {
    paraPr = doc.createElementNS?.(M_NS, 'm:oMathParaPr');
    if (paraPr) root.insertBefore?.(paraPr, root.firstChild ?? null);
  }
  if (paraPr) ensureJc(paraPr, doc, align);
  return { doc, root };
}

function readFirstAttr(el: DomNode, local: string, ns = W_NS): string | undefined {
  const attrs = el.attributes;
  if (!attrs) return undefined;
  for (let i = 0; i < attrs.length; i += 1) {
    const a = attrs[i] as DomAttr;
    const aLocal =
      a.localName ??
      String(a.name ?? '')
        .split(':')
        .pop();
    if (aLocal === local && (a.namespaceURI === ns || !ns)) return a.value;
  }
  return undefined;
}

function setWordAttr(el: DomNode, local: string, value: string): void {
  if (el.setAttributeNS) el.setAttributeNS(W_NS, `w:${local}`, value);
  else el.setAttribute?.(`w:${local}`, value);
}

function directChild(el: DomNode, ns: string, local: string): DomNode | undefined {
  return childElements(el).find((c) => nsOf(c) === ns && localOf(c) === local);
}

function getOrCreateRPr(doc: DomNode, run: DomNode): DomNode {
  const existing = directChild(run, W_NS, 'rPr');
  if (existing) return existing;
  const rPr = doc.createElementNS?.(W_NS, 'w:rPr');
  if (!rPr) throw fail('invalid-omml', '无法构造 w:rPr');
  // CT_R：数学属性 m:rPr（如 \\text 的 m:nor）必须位于 Word 字体属性之前。
  const content = childElements(run).find((el) => nsOf(el) !== M_NS || localOf(el) !== 'rPr');
  run.insertBefore?.(rPr, content ?? null);
  return rPr;
}

function applyRunStyle(
  doc: DomNode,
  root: DomNode,
  style: RunStyle,
  options: { overwriteColor?: boolean } = {},
): void {
  const runs = descendants(root, M_NS, 'r');
  for (const run of runs) {
    const rPr = getOrCreateRPr(doc, run);
    if (style.font !== undefined) {
      let fonts = directChild(rPr, W_NS, 'rFonts');
      if (!fonts) {
        fonts = doc.createElementNS?.(W_NS, 'w:rFonts');
        if (fonts) rPr.insertBefore?.(fonts, rPr.firstChild ?? null);
      }
      if (fonts) {
        setWordAttr(fonts, 'ascii', style.font);
        setWordAttr(fonts, 'hAnsi', style.font);
      }
    }
    if (style.size !== undefined) {
      const val = String(style.size);
      let sz = directChild(rPr, W_NS, 'sz');
      if (!sz) {
        sz = doc.createElementNS?.(W_NS, 'w:sz');
        if (sz) rPr.appendChild?.(sz);
      }
      if (sz) setWordAttr(sz, 'val', val);
      let szCs = directChild(rPr, W_NS, 'szCs');
      if (!szCs) {
        szCs = doc.createElementNS?.(W_NS, 'w:szCs');
        if (szCs) rPr.appendChild?.(szCs);
      }
      if (szCs) setWordAttr(szCs, 'val', val);
    }
    if (style.color !== undefined) {
      let color = directChild(rPr, W_NS, 'color');
      if (!color || options.overwriteColor) {
        if (!color) {
          color = doc.createElementNS?.(W_NS, 'w:color');
          if (color) rPr.appendChild?.(color);
        }
        if (color) setWordAttr(color, 'val', style.color);
      }
    }
  }
}

function parseExistingStyle(root: DomNode): RunStyle {
  const out: RunStyle = {};
  const runs = descendants(root, M_NS, 'r');
  for (const run of runs) {
    const rPr = directChild(run, W_NS, 'rPr');
    if (!rPr) continue;
    if (!out.font) {
      const fonts = directChild(rPr, W_NS, 'rFonts');
      const font = fonts
        ? (readFirstAttr(fonts, 'ascii') ?? readFirstAttr(fonts, 'hAnsi'))
        : undefined;
      if (font) out.font = font;
    }
    if (!out.size) {
      const sz = directChild(rPr, W_NS, 'sz') ?? directChild(rPr, W_NS, 'szCs');
      const raw = sz ? readFirstAttr(sz, 'val') : undefined;
      const num = raw === undefined ? Number.NaN : Number(raw);
      if (Number.isFinite(num) && num > 0) out.size = num;
    }
    if (!out.color) {
      const color = directChild(rPr, W_NS, 'color');
      const val = color ? readFirstAttr(color, 'val') : undefined;
      if (val) out.color = val;
    }
    if (out.font && out.size && out.color) break;
  }
  return out;
}

/* ------------------------------ 锚点与路径解析 ------------------------------ */

function resolveAnchor(index: DocIndex, logical: unknown): ResolvedAnchor {
  if (typeof logical !== 'string' || logical.startsWith('/') === false || logical.length < 2) {
    throw fail('invalid-argument', `锚点路径非法：${JSON.stringify(logical)}`);
  }
  const block = findBlock(index, logical);
  if (block) {
    return { xpath: block.xpath, parentLogical: logicalParent(logical), kind: 'block' };
  }
  const eq = index.equations.find((item) => item.path === logical);
  if (eq) {
    return {
      xpath: eq.xpath,
      parentLogical: eq.parent ?? logicalParent(logical),
      kind: 'equation',
    };
  }
  const runMatch = /^(.*\/p\[\d+\])\/r\[(\d+)\]$/.exec(logical);
  if (runMatch) {
    const paragraph = findBlock(index, runMatch[1] as string);
    if (paragraph) {
      return {
        xpath: `${paragraph.xpath}/w:r[${runMatch[2]}]`,
        parentLogical: paragraph.path,
        kind: 'run',
      };
    }
  }
  throw fail('path-not-found', `锚点路径不存在：${logical}`);
}

function shiftOrdinal(orig: number, rules: ShiftRule[]): number {
  let current = orig;
  for (const rule of rules) {
    if (current >= rule.threshold) current += rule.delta;
  }
  return current;
}

function shiftBodyParagraphXpath(xpath: string, rules: ShiftRule[]): string {
  if (rules.length === 0) return xpath;
  const match = /^(\/w:document\/w:body)\/w:p\[(\d+)\](.*)$/.exec(xpath);
  if (!match) return xpath;
  const ord = Number(match[2]);
  const next = shiftOrdinal(ord, rules);
  if (next === ord) return xpath;
  return `${match[1]}/w:p[${next}]${match[3]}`;
}

function shiftLogicalPath(logical: string, rules: ShiftRule[]): string {
  if (rules.length === 0) return logical;
  const match = /^(\/body\/p\[)(\d+)(\].*)$/.exec(logical);
  if (!match) return logical;
  const ord = Number(match[2]);
  const next = shiftOrdinal(ord, rules);
  if (next === ord) return logical;
  return `${match[1]}${next}${match[3]}`;
}

function recordInsertParagraphShift(
  rules: ShiftRule[],
  anchorXpath: string,
  position: 'before' | 'after',
): void {
  const match = /^\/w:document\/w:body\/w:p\[(\d+)\]$/.exec(anchorXpath);
  if (!match) return;
  const currentOrd = shiftOrdinal(Number(match[1]), rules);
  const threshold = position === 'before' ? currentOrd : currentOrd + 1;
  rules.push({ threshold, delta: 1 });
}

function recordRemoveParagraphShift(rules: ShiftRule[], removedXpath: string): void {
  const match = /^\/w:document\/w:body\/w:p\[(\d+)\]$/.exec(removedXpath);
  if (!match) return;
  const currentOrd = shiftOrdinal(Number(match[1]), rules);
  rules.push({ threshold: currentOrd + 1, delta: -1 });
}

function formulaXpathCurrent(loc: Location, rules: ShiftRule[]): string {
  return shiftBodyParagraphXpath(loc.xpath, rules);
}

/* ------------------------------ 有损门禁与格式生成 ------------------------------ */

async function isLosslessFormula(
  t: Task,
  index: DocIndex,
  loc: Location,
  signal?: AbortSignal,
): Promise<{ lossless: boolean; reasons: string[] }> {
  let trips: Map<string, import('./converter.js').RoundTrip>;
  try {
    trips = await roundTrip(t, index, new OfficeCliFormulaConverter(t, signal));
  } catch (err) {
    if (isAbortError(err)) throw err;
    return {
      lossless: false,
      reasons: [`conversion-error:${err instanceof Error ? err.message : String(err)}`],
    };
  }
  const rt = trips.get(loc.id);
  if (!rt) return { lossless: false, reasons: ['missing-roundtrip'] };
  let verdict: Verdict;
  try {
    verdict = compareFormula(loc, rt);
  } catch (err) {
    return {
      lossless: false,
      reasons: [`compare-error:${err instanceof Error ? err.message : String(err)}`],
    };
  }
  if (!verdict.lossless) return { lossless: false, reasons: [...verdict.lossyReasons] };
  if (typeof rt.latex !== 'string' || rt.latex.trim() === '') {
    return { lossless: false, reasons: ['empty-latex'] };
  }
  return { lossless: true, reasons: [] };
}

async function assertMayOverwriteLossy(
  t: Task,
  index: DocIndex,
  loc: Location,
  signal?: AbortSignal,
): Promise<void> {
  const status = await isLosslessFormula(t, index, loc, signal);
  if (status.lossless) return;
  const reasons = status.reasons.length > 0 ? status.reasons.join('; ') : 'lossy-unknown';
  throw fail(
    'lossy-overwrite',
    `拒绝静默覆盖有损公式 ${loc.path}（原因：${reasons}）；如确需覆盖请显式传入 allowLossyOverwrite:true。原 OMML：${loc.omml ?? ''}`,
  );
}

async function convertLatexBatch(
  t: Task,
  requests: Array<{ id: string; mode: 'inline' | 'display'; value: string }>,
  signal?: AbortSignal,
): Promise<Map<string, string>> {
  const out = new Map<string, string>();
  if (requests.length === 0) return out;
  const converter = new OfficeCliFormulaConverter(t, signal);
  let raw: unknown;
  try {
    raw = await converter.latexToOmmlBatch(
      requests.map((item) => ({ id: item.id, mode: item.mode, value: item.value })),
    );
  } catch (err) {
    if (isAbortError(err)) throw err;
    throw fail(
      'invalid-latex',
      `LaTeX 转换失败：${err instanceof Error ? err.message : String(err)}`,
    );
  }
  if (!Array.isArray(raw)) throw fail('invalid-latex', 'LaTeX 转换器未返回结果数组');
  if (raw.length !== requests.length) {
    throw fail(
      'invalid-latex',
      `LaTeX 转换结果项数不符：期望 ${requests.length}，实际 ${raw.length}`,
    );
  }
  const expected = new Set(requests.map((item) => item.id));
  for (const entry of raw) {
    if (!isRecord(entry) || typeof entry.id !== 'string' || !expected.has(entry.id)) {
      throw fail('invalid-latex', 'LaTeX 转换结果包含未知或缺失 ID');
    }
    if (out.has(entry.id)) throw fail('invalid-latex', `LaTeX 转换结果重复 ID：${entry.id}`);
    const error = typeof entry.error === 'string' ? entry.error : '';
    const warnings = Array.isArray(entry.warnings)
      ? entry.warnings.filter((w): w is string => typeof w === 'string')
      : [];
    const value = typeof entry.value === 'string' ? entry.value : '';
    if (error || warnings.length > 0 || value.trim() === '') {
      const detail = warnings.length > 0 ? warnings.join('; ') : error || '空输出';
      throw fail('invalid-latex', `LaTeX 转换失败（${error || 'empty-output'}）：${detail}`);
    }
    out.set(entry.id, value);
  }
  return out;
}

function buildStyledGeneratedXml(
  generatedXml: string,
  targetMode: 'inline' | 'display',
  align: string | undefined,
  style: RunStyle,
): string {
  const parsed = parseOmmlStrict(generatedXml, '转换器生成的 OMML');
  let target: { doc: DomNode; root: DomNode };
  if (targetMode === 'inline') {
    target = extractInlineRoot(parsed);
  } else {
    if (align === undefined) {
      // 转换器默认对齐不是用户指定的对齐。
      const props = directChild(parsed.root, M_NS, 'oMathParaPr');
      const jc = props && directChild(props, M_NS, 'jc');
      if (props && jc) {
        props.removeChild?.(jc);
        if (!childElements(props).length) parsed.root.removeChild?.(props);
      }
    }
    target = ensureDisplayRoot(parsed, align);
  }
  applyRunStyle(target.doc, target.root, style);
  return serializeNode(target.root);
}

function buildAddOrSetXmlFromOmml(
  op: Record<string, unknown>,
  omml: string,
  targetMode: 'inline' | 'display',
  align: string | undefined,
  styleOverride: RunStyle,
  applyDefaultStyle: boolean,
  original?: Location,
): string {
  const parsed = parseOmmlStrict(omml, 'omml');
  if (
    original?.mode === 'display' &&
    targetMode === 'display' &&
    localOf(parsed.root) === 'oMath'
  ) {
    align ??= displayAlign(parseOmmlStrict(original.omml ?? '', '原公式 OMML').root);
  }
  const target =
    targetMode === 'inline' ? extractInlineRoot(parsed) : ensureDisplayRoot(parsed, align);
  if (applyDefaultStyle) {
    applyRunStyle(target.doc, target.root, styleOverride);
  } else {
    const style: RunStyle = {};
    if (styleOverride.font !== undefined) style.font = styleOverride.font;
    if (styleOverride.size !== undefined) style.size = styleOverride.size;
    if (style.font !== undefined || style.size !== undefined) {
      applyRunStyle(target.doc, target.root, style);
    }
  }
  return serializeNode(target.root);
}

function pureStyleXml(
  loc: Location,
  targetMode: 'inline' | 'display',
  align: string | undefined,
  explicitFont: string | undefined,
  explicitSize: number | undefined,
): string {
  const parsed = parseOmmlStrict(loc.omml ?? '', '原公式 OMML');
  const doc = parsed.doc;
  const style: RunStyle = {};
  if (explicitFont !== undefined) style.font = explicitFont;
  if (explicitSize !== undefined) style.size = explicitSize;
  // 行内/块级形态仅在显式修改 mode 时调整；纯字体/字号编辑保留原树与 m:box 等结构。
  if (targetMode === 'inline') {
    const target = extractInlineRoot(parsed);
    if (Object.keys(style).length > 0) applyRunStyle(doc, target.root, style);
    return serializeNode(target.root);
  }
  const target = ensureDisplayRoot(parsed, align);
  if (Object.keys(style).length > 0) applyRunStyle(doc, target.root, style);
  return serializeNode(target.root);
}

/* ------------------------------ 操作预处理与校验 ------------------------------ */

function normalizeOperationList(ops: Operation[], index: DocIndex): EffectiveOp[] {
  if (!Array.isArray(ops) || ops.length === 0) {
    throw fail('invalid-argument', 'operations 必须是非空数组');
  }
  const out: EffectiveOp[] = [];
  for (let i = 0; i < ops.length; i += 1) {
    const raw = ops[i] as unknown;
    if (!isRecord(raw)) throw fail('invalid-argument', `operations[${i}] 必须是对象`);
    const name = raw.op;
    if (typeof name !== 'string')
      throw fail('invalid-argument', `operations[${i}].op 必须是字符串`);
    if (FORMULA_OPS.has(name)) {
      out.push({ kind: 'formula', op: raw, originalIndex: i });
      continue;
    }
    if (!GENERIC_OPS.has(name)) {
      throw fail('invalid-argument', `未知编辑操作：${name}`);
    }
    const item: BatchItem = { command: name };
    for (const field of ['path', 'parent', 'before', 'after', 'to', 'path2']) {
      if (raw[field] !== undefined) {
        if (typeof raw[field] !== 'string') {
          throw fail('invalid-argument', `operations[${i}].${field} 必须是字符串`);
        }
        item[field] = raw[field];
      }
    }
    if (raw.type !== undefined) item.type = raw.type;
    if (raw.props !== undefined) item.props = raw.props;
    if (typeof raw.index === 'number') item.index = raw.index;

    // 通用 op:"set" 直接改公式节点的 props.formula：路由进 set_equation 门禁与基线补齐。
    if (name === 'set' && isRecord(item.props) && 'formula' in item.props) {
      const props = item.props as Record<string, unknown>;
      const path = typeof item.path === 'string' ? item.path : '';
      if (!path || !index.equations.some((eq) => eq.path === path)) {
        throw fail(
          'invalid-argument',
          `通用 set 仅可在公式节点上使用 props.formula（${JSON.stringify(path)}）`,
        );
      }
      const latex = props.formula;
      if (typeof latex !== 'string' || latex.trim() === '') {
        throw fail('invalid-argument', 'props.formula 必须是非空 LaTeX 字符串');
      }
      const routed: Record<string, unknown> = { op: 'set_equation', path, latex };
      if (typeof props.mathFont === 'string') routed.mathFont = props.mathFont;
      if (typeof props.fontSizePt === 'number') routed.fontSizePt = props.fontSizePt;
      if (typeof props.mode === 'string') routed.mode = props.mode;
      if (typeof props.align === 'string') routed.align = props.align;
      if (typeof props.allowLossyOverwrite === 'boolean') {
        routed.allowLossyOverwrite = props.allowLossyOverwrite;
      }
      out.push({ kind: 'formula', op: routed, originalIndex: i });
      continue;
    }
    // 通用 op:"remove" 精确指向公式节点：统一路由到 remove_equation，复用原保护与检查。
    if (
      name === 'remove' &&
      typeof item.path === 'string' &&
      index.equations.some((eq) => eq.path === item.path)
    ) {
      out.push({
        kind: 'formula',
        op: { op: 'remove_equation', path: item.path },
        originalIndex: i,
      });
      continue;
    }
    out.push({ kind: 'generic', item, originalIndex: i });
  }
  return out;
}

function validateAddOp(
  op: Record<string, unknown>,
  index: DocIndex,
  idxLabel: string,
): FormulaPlanState {
  const parent = op.parent;
  if (typeof parent !== 'string' || parent.trim() === '' || !parent.startsWith('/')) {
    throw fail('invalid-argument', `${idxLabel}.parent 必须是逻辑路径`);
  }
  const hasLatex = op.latex !== undefined;
  const hasOmml = op.omml !== undefined;
  if (hasLatex && hasOmml)
    throw fail('invalid-argument', `${idxLabel} 的 latex 与 omml 只能二选一`);
  if (!hasLatex && !hasOmml) throw fail('invalid-argument', `${idxLabel} 必须提供 latex 或 omml`);
  if (hasLatex && (typeof op.latex !== 'string' || op.latex.trim() === '')) {
    throw fail('invalid-argument', `${idxLabel}.latex 必须是非空字符串`);
  }
  if (hasOmml) parseOmmlStrict(op.omml, `${idxLabel}.omml`);

  const modeOpt = parseModeValue(op.mode, `${idxLabel}.mode`);
  parseAlignValue(op.align, `${idxLabel}.align`);
  parseMathFont(op.mathFont, `${idxLabel}.mathFont`);
  parseFontSize(op.fontSizePt, `${idxLabel}.fontSizePt`);

  if (parent !== '/body' && parent !== '/document') {
    const parentBlock = findBlock(index, parent);
    if (!parentBlock) throw fail('path-not-found', `${idxLabel}.parent 不存在：${parent}`);
  }
  const parentBlock =
    parent === '/body' || parent === '/document' ? undefined : findBlock(index, parent);
  const mode: 'inline' | 'display' =
    modeOpt ?? (parentBlock && parentBlock.type === 'paragraph' ? 'inline' : 'display');

  const before = op.before;
  const after = op.after;
  if (before !== undefined && after !== undefined) {
    throw fail('anchor-conflict', `${idxLabel} 的 before 与 after 互斥，不能同时给出`);
  }
  let anchor: ResolvedAnchor | undefined;
  const anchorLogical = before ?? after;
  if (anchorLogical !== undefined) {
    anchor = resolveAnchor(index, anchorLogical);
    if (anchor.parentLogical !== parent) {
      throw fail(
        'anchor-conflict',
        `${idxLabel} 的锚点 ${String(anchorLogical)} 不在父节点 ${parent} 下（锚点父节点：${anchor.parentLogical}）`,
      );
    }
  }
  return { op, mode, ...(anchor ? { anchor } : {}), expectedDelta: 1 };
}

function validateSetOp(
  op: Record<string, unknown>,
  index: DocIndex,
  idxLabel: string,
): FormulaPlanState {
  if (typeof op.path !== 'string' || op.path.trim() === '' || !op.path.startsWith('/')) {
    throw fail('invalid-argument', `${idxLabel}.path 必须是逻辑路径`);
  }
  const loc = locateFormula(index, op.path);
  const hasLatex = op.latex !== undefined;
  const hasOmml = op.omml !== undefined;
  if (hasLatex && hasOmml)
    throw fail('invalid-argument', `${idxLabel} 的 latex 与 omml 只能二选一`);
  if (hasLatex && (typeof op.latex !== 'string' || op.latex.trim() === '')) {
    throw fail('invalid-argument', `${idxLabel}.latex 必须是非空字符串`);
  }
  if (hasLatex && hasBookmarkMarker(loc.omml)) {
    throw fail(
      'lossy-overwrite',
      `公式 ${loc.path} 内含书签，LaTeX 回写无法保留书签，拒绝覆盖；请改用 omml 精确保留原结构`,
    );
  }
  if (hasOmml) parseOmmlStrict(op.omml, `${idxLabel}.omml`);
  if (op.allowLossyOverwrite !== undefined && typeof op.allowLossyOverwrite !== 'boolean') {
    throw fail('invalid-argument', `${idxLabel}.allowLossyOverwrite 必须是布尔值`);
  }
  const modeOpt = parseModeValue(op.mode, `${idxLabel}.mode`);
  parseAlignValue(op.align, `${idxLabel}.align`);
  parseMathFont(op.mathFont, `${idxLabel}.mathFont`);
  parseFontSize(op.fontSizePt, `${idxLabel}.fontSizePt`);

  if (!hasLatex && !hasOmml) {
    const hasStyleChange =
      op.mathFont !== undefined ||
      op.fontSizePt !== undefined ||
      op.mode !== undefined ||
      op.align !== undefined;
    if (!hasStyleChange) {
      throw fail(
        'invalid-argument',
        `${idxLabel} 是空操作：set_equation 至少需要内容、样式或 mode`,
      );
    }
  }
  const mode: 'inline' | 'display' = modeOpt ?? loc.mode ?? 'inline';
  return { op, loc, mode, expectedDelta: 0 };
}

function validateRemoveOp(
  op: Record<string, unknown>,
  index: DocIndex,
  idxLabel: string,
): FormulaPlanState {
  if (typeof op.path !== 'string' || op.path.trim() === '' || !op.path.startsWith('/')) {
    throw fail('invalid-argument', `${idxLabel}.path 必须是逻辑路径`);
  }
  const loc = locateFormula(index, op.path);
  return { op, loc, expectedDelta: -1 };
}

function locateFormula(index: DocIndex, logical: string): Location {
  const matches = index.equations.filter((eq) => eq.path === logical);
  if (matches.length === 0) {
    throw fail('path-not-found', `未找到逻辑路径对应的公式节点：${logical}`);
  }
  if (matches.length > 1) {
    throw fail('ambiguous-equation', `逻辑路径对应多个公式节点，拒绝猜测：${logical}`);
  }
  return matches[0] as Location;
}

/* ------------------------------ 通用操作保护 ------------------------------ */

function formulaRelations(
  index: DocIndex,
  logical: string | undefined,
): { exact?: Location; ancestors: Location[]; descendants: Location[] } {
  if (!logical) return { ancestors: [], descendants: [] };
  const exact = index.equations.find((eq) => eq.path === logical);
  const ancestors: Location[] = [];
  const descendants: Location[] = [];
  for (const eq of index.equations) {
    if (eq.path === logical) continue;
    if (logical.startsWith(`${eq.path}/`)) ancestors.push(eq);
    if (eq.path.startsWith(`${logical}/`)) descendants.push(eq);
  }
  return { ...(exact ? { exact } : {}), ancestors, descendants };
}

function protectedFailure(code: string, message: string, eq?: Location): never {
  const detail = eq && eq.omml ? `；涉及公式 ${eq.path}，原 OMML：${eq.omml}` : '';
  throw fail(code, `${message}${detail}`);
}

function hasBookmarkMarker(omml: string | undefined): boolean {
  return typeof omml === 'string' && /<(?:[A-Za-z_][\w.-]*:)?bookmark(?:Start|End)\b/.test(omml);
}

function guardGenericItem(index: DocIndex, item: BatchItem): void {
  const command = String(item.command ?? '');
  if (command === 'add') {
    const parent = typeof item.parent === 'string' ? item.parent : undefined;
    if (typeof parent === 'string') {
      for (const eq of index.equations) {
        if (parent === eq.path || parent.startsWith(`${eq.path}/`)) {
          protectedFailure('lossy-overwrite', `拒绝在公式节点内部执行通用 add：${parent}`, eq);
        }
      }
    }
    return;
  }
  const targetFields = ['path', 'path2', 'to', 'before', 'after'];
  for (const field of targetFields) {
    const value = item[field];
    if (typeof value !== 'string') continue;
    const rel = formulaRelations(index, value);
    const hits: Location[] = [
      ...(rel.exact ? [rel.exact] : []),
      ...rel.ancestors,
      ...rel.descendants,
    ];
    if (hits.length === 0) continue;
    const first = hits[0];
    if (command === 'set' && field === 'path' && rel.exact) {
      protectedFailure(
        'lossy-overwrite',
        `公式节点 ${value} 不能通过通用 set 改写，请使用 set_equation 或受控 OMML 路径`,
        first,
      );
    }
    protectedFailure(
      'lossy-overwrite',
      `通用 ${command} 操作涉及公式或其父节点（${value}），不允许隐式吞掉公式`,
      first,
    );
  }
}

/* ------------------------------ 受控 raw-set 保护 ------------------------------ */

function rawXpathRelations(
  index: DocIndex,
  part: string,
  xpath: string,
): { exact?: Location; containing: Location[]; inside: Location[] } {
  const canonical = normalizeLiteralXpath(xpath);
  if (canonical === null) {
    throw fail(
      'tool-denied',
      `raw-set 目标 XPath 不是可核验的标准字面 XPath，拒绝执行：${JSON.stringify(xpath)}`,
    );
  }
  const equations = index.equations.filter((eq) => eq.part === part);
  const normalized = equations.map((eq) => ({
    eq,
    xpath: normalizeLiteralXpath(eq.xpath) ?? eq.xpath,
  }));
  const exact = normalized.find((entry) => entry.xpath === canonical)?.eq;
  const containing: Location[] = [];
  const inside: Location[] = [];
  for (const entry of normalized) {
    if (entry.xpath === canonical) continue;
    if (entry.xpath.startsWith(`${canonical}/`)) containing.push(entry.eq);
    if (canonical.startsWith(`${entry.xpath}/`)) inside.push(entry.eq);
  }
  return { ...(exact ? { exact } : {}), containing, inside };
}

export function assertRawSetAllowed(input: {
  index: DocIndex;
  part: string;
  xpath: string;
  action: string;
}): void {
  const rel = rawXpathRelations(input.index, input.part, input.xpath);
  const hits: Location[] = [...(rel.exact ? [rel.exact] : []), ...rel.containing, ...rel.inside];
  if (hits.length === 0) return;
  if (input.action === 'insertbefore' || input.action === 'insertafter') {
    // 在公式节点自身之外插入兄弟节点不会吞掉公式；插入到公式子树内部则破坏结构。
    if (rel.inside.length > 0) {
      protectedFailure(
        'lossy-overwrite',
        `拒绝在公式子树内部执行 raw-set ${input.action}：${input.xpath}`,
        rel.inside[0],
      );
    }
    return;
  }
  if (input.action === 'replace' || input.action === 'remove' || input.action === 'setattr') {
    const first = hits[0];
    protectedFailure(
      'lossy-overwrite',
      `受控 raw-set ${input.action} 会覆盖或吞掉公式节点（目标 ${input.xpath}），请改用公式写入路径`,
      first,
    );
  }
}

/* ------------------------------ 主规划流程 ------------------------------ */

export async function planWrite(
  t: Task,
  index: DocIndex,
  ops: Operation[],
  signal?: AbortSignal,
): Promise<WritePlan> {
  const effective = normalizeOperationList(ops, index);
  const validated = new Map<number, FormulaPlanState>();

  // 第一遍：结构校验 + 目标/锚点解析；先于任何转换做事，失败不产生副作用。
  for (const item of effective) {
    if (item.kind !== 'formula') continue;
    const op = item.op;
    const name = String(op.op);
    const idxLabel = `operations[${item.originalIndex}]`;
    if (name === 'add_equation') {
      validated.set(item.originalIndex, validateAddOp(op, index, idxLabel));
    } else if (name === 'set_equation') {
      validated.set(item.originalIndex, validateSetOp(op, index, idxLabel));
    } else if (name === 'remove_equation') {
      validated.set(item.originalIndex, validateRemoveOp(op, index, idxLabel));
    } else {
      throw fail('invalid-argument', `未知公式操作：${name}`);
    }
  }

  // 有损门禁：LaTeX 覆盖已有公式时，除非显式 allowLossyOverwrite:true，否则必须无损。
  for (const item of effective) {
    if (item.kind !== 'formula') continue;
    const op = item.op;
    if (op.op !== 'set_equation') continue;
    if (op.latex === undefined) continue;
    if (op.allowLossyOverwrite === true) continue;
    const state = validated.get(item.originalIndex)!;
    await assertMayOverwriteLossy(t, index, state.loc!, signal);
  }

  // 收集所有 LaTeX 新内容，经当前转换器一次性批量生成 OMML。
  const convertRequests: Array<{
    id: string;
    mode: 'inline' | 'display';
    value: string;
    originalIndex: number;
  }> = [];
  for (const item of effective) {
    if (item.kind !== 'formula') continue;
    const op = item.op;
    if (typeof op.latex !== 'string') continue;
    const state = validated.get(item.originalIndex)!;
    convertRequests.push({
      id: `op-${item.originalIndex}`,
      mode: state.mode ?? 'inline',
      value: op.latex,
      originalIndex: item.originalIndex,
    });
  }
  let converted = new Map<string, string>();
  if (convertRequests.length > 0) {
    converted = await convertLatexBatch(
      t,
      convertRequests.map((r) => ({ id: r.id, mode: r.mode, value: r.value })),
      signal,
    );
    for (const req of convertRequests) {
      const xml = converted.get(req.id);
      if (xml !== undefined) validated.get(req.originalIndex)!.latexResult = xml;
    }
  }

  const items: BatchItem[] = [];
  const checks: WriteCheck[] = [];
  const shifts: ShiftRule[] = [];
  const targetedOriginalIds = new Set<string>();
  let expectedDelta = 0;
  let opaque = false;

  for (const item of effective) {
    if (item.kind === 'formula') {
      const state = validated.get(item.originalIndex)!;
      const op = item.op;
      const name = String(op.op);
      if (name === 'add_equation') {
        buildAddItem(op, state, shifts, items);
        expectedDelta += 1;
        continue;
      }
      if (name === 'set_equation') {
        const loc = state.loc!;
        const targetXpath = formulaXpathCurrent(loc, shifts);
        const xml = buildSetXml(loc, op, state);
        items.push({
          command: 'raw-set',
          part: loc.part,
          xpath: targetXpath,
          action: 'replace',
          xml,
        });
        checks.push({
          kind: 'present',
          part: loc.part,
          xpath: targetXpath,
          expectedOmml: xml,
          description: `公式修改 ${loc.path}`,
        });
        targetedOriginalIds.add(loc.id);
        continue;
      }
      if (name === 'remove_equation') {
        const loc = state.loc!;
        const targetXpath = formulaXpathCurrent(loc, shifts);
        items.push({
          command: 'raw-set',
          part: loc.part,
          xpath: targetXpath,
          action: 'remove',
        });
        checks.push({
          kind: 'absent',
          part: loc.part,
          xpath: targetXpath,
          removedOmml: loc.omml ?? '',
          description: `删除公式 ${loc.path}`,
        });
        targetedOriginalIds.add(loc.id);
        expectedDelta -= 1;
        continue;
      }
      throw fail('invalid-argument', `未知公式操作：${name}`);
    }

    // 通用操作：先做公式保护，再处理结构偏移并输出。
    guardGenericItem(index, item.item);
    const command = String(item.item.command ?? '');
    const itemToPush: BatchItem = { ...item.item };
    // 对后续操作可见的逻辑路径按已有段落偏移做有限重映射。
    for (const field of ['path', 'parent', 'before', 'after', 'to', 'path2']) {
      if (typeof itemToPush[field] === 'string') {
        itemToPush[field] = shiftLogicalPath(itemToPush[field] as string, shifts);
      }
    }
    if (command === 'add' && item.item.type === 'paragraph') {
      const parent = String(item.item.parent ?? '');
      const anchorLogical = (item.item.before ?? item.item.after) as string | undefined;
      if (anchorLogical) {
        const resolved = resolveAnchor(index, anchorLogical);
        recordInsertParagraphShift(
          shifts,
          resolved.xpath,
          item.item.before !== undefined ? 'before' : 'after',
        );
      } else if (parent === '/body' || parent === '/document') {
        // 追加到 body 末尾，不影响既有段落序号。
      } else {
        opaque = true;
      }
    } else if (command === 'add' && item.item.type === 'equation') {
      expectedDelta += 1;
    } else if (command === 'remove' && typeof item.item.path === 'string') {
      const block = findBlock(index, item.item.path);
      if (block && block.xpath) recordRemoveParagraphShift(shifts, block.xpath);
    } else if (command === 'move' || command === 'swap') {
      opaque = true;
    }
    items.push(itemToPush);
  }

  // 回读核对：未修改公式必须按平移后的原始身份仍在且内容不变。
  for (const eq of index.equations) {
    if (targetedOriginalIds.has(eq.id)) continue;
    const currentXpath = formulaXpathCurrent(eq, shifts);
    checks.push({
      kind: 'present',
      part: eq.part,
      xpath: currentXpath,
      expectedOmml: eq.omml ?? '',
      description: `未修改公式保留 ${eq.path}`,
    });
  }

  return { items, checks, expectedDelta, opaque };
}

export async function formulaItems(
  t: Task,
  index: DocIndex,
  ops: Operation[],
): Promise<BatchItem[]> {
  const plan = await planWrite(t, index, ops);
  return plan.items;
}

/* ------------------------------ 各公式操作条目的落盘构造 ------------------------------ */

function buildAddItem(
  op: Record<string, unknown>,
  state: FormulaPlanState,
  shifts: ShiftRule[],
  items: BatchItem[],
): void {
  const mode: 'inline' | 'display' = state.mode ?? 'display';
  const align = typeof op.align === 'string' ? op.align : 'center';
  const fontOpt = parseMathFont(op.mathFont, 'add_equation.mathFont');
  const sizeOpt = parseFontSize(op.fontSizePt, 'add_equation.fontSizePt');
  const latexInput = typeof op.latex === 'string' ? op.latex : undefined;
  const ommlInput = typeof op.omml === 'string' ? op.omml : undefined;

  let xml: string;
  if (latexInput !== undefined) {
    const generated = state.latexResult ?? '';
    const style: RunStyle = {
      font: fontOpt ?? DEFAULT_FONT,
      size: sizeOpt ?? DEFAULT_SIZE_HALF_POINTS,
    };
    xml = buildStyledGeneratedXml(generated, mode, align, style);
  } else {
    const styleOverride: RunStyle = {};
    if (fontOpt !== undefined) styleOverride.font = fontOpt;
    if (sizeOpt !== undefined) styleOverride.size = sizeOpt;
    const hasStyle = styleOverride.font !== undefined || styleOverride.size !== undefined;
    xml = buildAddOrSetXmlFromOmml(op, ommlInput ?? '', mode, align, styleOverride, hasStyle);
  }

  const anchor = state.anchor;
  if (anchor) {
    const anchorXpath = shiftBodyParagraphXpath(anchor.xpath, shifts);
    let fragment = xml;
    if (mode === 'display' && anchor.kind !== 'run') {
      // 块级公式插入到 body 兄弟位置时必须自带段落包装。
      fragment = `<w:p xmlns:w="${W_NS}" xmlns:m="${M_NS}">${xml}</w:p>`;
    } else if (mode === 'display' && anchor.kind === 'run') {
      // 行内位置插入块级公式会破坏 w:p 结构，拒绝隐式降级。
      throw fail('anchor-conflict', '块级公式不能锚定到段落内部 run 位置');
    }
    items.push({
      command: 'raw-set',
      part: '/document',
      xpath: anchorXpath,
      action: op.before !== undefined ? 'insertbefore' : 'insertafter',
      xml: fragment,
    });
    if (mode === 'display' && anchor.kind !== 'run') {
      recordInsertParagraphShift(
        shifts,
        anchor.xpath,
        op.before !== undefined ? 'before' : 'after',
      );
    }
    return;
  }

  const parent = typeof op.parent === 'string' ? op.parent : '';
  const placeholder = latexInput ?? 'placeholder';
  const props: Record<string, Json> = { mode, formula: placeholder, xml };
  // 追加项始终带必需 formula 占位与 xml；不写 set xml。
  items.push({ command: 'add', parent, type: 'equation', props });
}

function buildSetXml(loc: Location, op: Record<string, unknown>, state: FormulaPlanState): string {
  const targetMode: 'inline' | 'display' = state.mode ?? loc.mode ?? 'inline';
  // 已有显示公式未指定对齐时不要强加 m:jc；loc.align 是外层 Word 段落属性。
  let align = typeof op.align === 'string' ? op.align : undefined;
  if (targetMode === 'display' && loc.mode !== 'display') align ??= loc.align ?? 'center';
  const fontOpt = parseMathFont(op.mathFont, 'set_equation.mathFont');
  const sizeOpt = parseFontSize(op.fontSizePt, 'set_equation.fontSizePt');
  const latexInput = typeof op.latex === 'string' ? op.latex : undefined;
  const ommlInput = typeof op.omml === 'string' ? op.omml : undefined;

  if (latexInput !== undefined) {
    const originalParsed = parseOmmlStrict(loc.omml ?? '', '原公式 OMML');
    align ??= displayAlign(originalParsed.root);
    const originalStyle = parseExistingStyle(originalParsed.root);
    const style: RunStyle = {
      font: fontOpt ?? originalStyle.font ?? DEFAULT_FONT,
      size: sizeOpt ?? originalStyle.size ?? loc.baseline ?? DEFAULT_SIZE_HALF_POINTS,
      ...(originalStyle.color !== undefined ? { color: originalStyle.color } : {}),
    };
    const generated = state.latexResult ?? '';
    return buildStyledGeneratedXml(generated, targetMode, align, style);
  }

  if (ommlInput !== undefined) {
    const styleOverride: RunStyle = {};
    if (fontOpt !== undefined) styleOverride.font = fontOpt;
    if (sizeOpt !== undefined) styleOverride.size = sizeOpt;
    const hasStyle = styleOverride.font !== undefined || styleOverride.size !== undefined;
    return buildAddOrSetXmlFromOmml(op, ommlInput, targetMode, align, styleOverride, hasStyle, loc);
  }

  // 纯样式 / mode / align 编辑：直接改原树。
  return pureStyleXml(loc, targetMode, align, fontOpt, sizeOpt);
}
