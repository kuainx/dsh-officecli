/**
 * 面向 Agent 的五种阅读范围（设计稿 §8.1 / T13）。
 *
 * - DOCX 走「部件 XML 索引 + 往返双态公式判定」：outline 只做索引计数，不触发任何 CLI；
 *   content/node/equations/query 将 indexDocx 的块与 roundTrip/compareFormula 结果合并，
 *   保序输出 segments 与同源 annotatedPreview（无损给 latex，有损给 omml + latexPreview）。
 * - view:"compact" 仅支持 DOCX content/node：投影为 path/text/去重 styleHints/objectHints
 *   与表格结构，公式只保留占位符、路径、短预览与 lossless 状态，不输出完整 OMML。
 * - PPTX/XLSX 只提供 officecli 原生 outline/node/query；PPTX content 按幻灯片分页，
 *   XLSX content 明确拒绝并引导改用 node/query，不套用 DOCX 公式语义。
 */
import { fail, throwIfAborted } from './errors.js';
import type { Json } from './cli.js';
import type { FormatDetail, ParagraphDetail, ReadScope, ReadView, Req } from './requests.js';
import type { Task } from './tasks.js';
import {
  indexDocx,
  normalizeParaIdPath,
  readDocxStyles,
  readDocxParaIds,
  type Block,
  type DocIndex,
  type EquationMode,
  type Location,
  type Segment,
} from './docx/index.js';
import type { DirectFormat, FormatResolution } from './docx/format.js';
import type { StyleCatalogEntry } from './docx/styles.js';
import type { ParagraphFormat, ParagraphResolution } from './docx/paragraph.js';
import { OfficeCliFormulaConverter, roundTrip, type RoundTrip } from './docx/converter.js';
import { compareFormula, type Verdict } from './docx/compare.js';
import {
  compactBlocks,
  type CompactBlock,
  type CompactEquationInfo,
  type CompactFormulaLookup,
} from './docx/compact.js';
import { normalizeFormat } from './paths.js';

const DEFAULT_START = 1;
const DEFAULT_LIMIT = 30;
const MAX_LIMIT = 100;
const VALID_SCOPES: readonly ReadScope[] = [
  'outline',
  'content',
  'node',
  'equations',
  'query',
  'styles',
];
const LOSSY_PREVIEW_NOTE = '有损 LaTeX 预览，仅供参考；结构或样式以 omml 为准';

export interface OutlineHeading {
  level: number;
  text: string;
  path: string;
}

export interface DocxOutlineSummary {
  totalBlocks: number;
  equationCount: number;
  blockEquationCount: number;
  inlineEquationCount: number;
  headings: OutlineHeading[];
}

export interface EquationView {
  type: 'equation';
  path: string;
  mode: EquationMode;
  lossless: boolean;
  align?: string;
  latex?: string;
  omml?: string;
  latexPreview?: string;
  previewNote?: string;
  lossyReasons?: string[];
  part?: string;
}

export interface ReadSegment extends Segment {
  lossless?: boolean;
  mode?: EquationMode;
  latex?: string;
  omml?: string;
  latexPreview?: string;
  previewNote?: string;
  lossyReasons?: string[];
}

export interface ReadBlock {
  type: string;
  path: string;
  part?: string;
  xpath?: string;
  style?: string;
  headingLevel?: number;
  paragraphFormat?: ParagraphResolution;
  align?: string;
  segments?: ReadSegment[];
  annotatedPreview?: string;
  equationId?: string;
  rows?: number;
  cols?: number;
  children?: ReadBlock[];
  mode?: EquationMode;
  lossless?: boolean;
  latex?: string;
  omml?: string;
  latexPreview?: string;
  previewNote?: string;
  lossyReasons?: string[];
  equations?: EquationView[];
  text?: string;
  data?: Json;
}

export interface ReadResult {
  scope: ReadScope;
  format: string;
  /** 仅 view:"compact" 时存在；默认 structured 输出不新增字段以保持兼容。 */
  view?: ReadView;
  outline?: Json;
  start?: number;
  limit?: number;
  totalBlocks?: number;
  hasMore?: boolean;
  blocks?: ReadBlock[] | CompactBlock[];
  path?: string;
  node?: Json;
  totalEquations?: number;
  equations?: EquationView[];
  selector?: string;
  matches?: number;
  results?: Array<Record<string, unknown>>;
  total?: number;
  equationCount?: number;
  blockEquationCount?: number;
  inlineEquationCount?: number;
  headings?: OutlineHeading[];
  totalStyles?: number;
  styles?: StyleCatalogEntry[];
  docDefaults?: { paragraph?: ParagraphFormat; run?: DirectFormat };
  resolution?: FormatResolution;
  warnings?: string[];
}

export type Overview =
  | ({ format: string } & DocxOutlineSummary)
  | { format: string; outline: Json };

interface FormulaState {
  path: string;
  mode: EquationMode;
  lossless: boolean;
  latex?: string;
  /** 原始 OMML（来自 T10 Location.omml），始终保留用于有损回退。 */
  omml: string;
  latexPreview?: string;
  previewNote?: string;
  lossyReasons: string[];
  align?: string;
}

interface EnhanceOptions {
  includeFormatting: boolean;
  includeOmml: boolean;
  formatDetail: FormatDetail;
  paragraphDetail?: ParagraphDetail;
}

/* ------------------------------ 基础工具 ------------------------------ */

function isRecord(value: unknown): value is Record<string, unknown> {
  return Boolean(value) && typeof value === 'object' && !Array.isArray(value);
}

function asRecord(value: unknown): Record<string, unknown> {
  return isRecord(value) ? value : {};
}

function errorDetail(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

function parsePagination(req: Req<'read'>): { start: number; limit: number } {
  const start = req.start === undefined ? DEFAULT_START : req.start;
  if (typeof start !== 'number' || !Number.isInteger(start) || start < 1) {
    throw fail('invalid-argument', 'start 必须为不小于 1 的整数（1 基块序号）');
  }
  const limit = req.limit === undefined ? DEFAULT_LIMIT : req.limit;
  if (typeof limit !== 'number' || !Number.isInteger(limit) || limit < 1 || limit > MAX_LIMIT) {
    throw fail('invalid-argument', `limit 必须为 1–${MAX_LIMIT} 的整数`);
  }
  return { start, limit };
}

function requirePath(req: Req<'read'>): string {
  const value = req.path;
  if (typeof value !== 'string' || value.trim() === '') {
    throw fail('invalid-argument', 'scope:"node" 需要传入非空 path');
  }
  return value;
}

function requireSelector(req: Req<'read'>): string {
  const value = req.selector;
  if (typeof value !== 'string' || value.trim() === '') {
    throw fail('invalid-argument', 'scope:"query" 需要传入非空 selector');
  }
  return value;
}

function enhanceOptions(req: Req<'read'>): EnhanceOptions {
  const includeFormatting = req.includeFormatting !== false;
  const paragraphDetail =
    includeFormatting && isParagraphDetail(req.paragraphDetail) ? req.paragraphDetail : undefined;
  return {
    includeFormatting,
    includeOmml: req.includeOmml === true,
    // includeFormatting:false 绝对优先：即使显式 formatDetail 也不输出插件附加的普通文字
    // segment 格式字段（旧 basic 字段与 format）；不影响原生 query 命中字段或段落属性。
    formatDetail:
      includeFormatting && isDetailedFormat(req.formatDetail) ? req.formatDetail : 'basic',
    ...(paragraphDetail !== undefined ? { paragraphDetail } : {}),
  };
}

function isDetailedFormat(
  value: FormatDetail | undefined,
): value is 'direct' | 'effective' | 'full' {
  return value === 'direct' || value === 'effective' || value === 'full';
}

function isParagraphDetail(value: ParagraphDetail | undefined): value is ParagraphDetail {
  return value === 'direct' || value === 'effective' || value === 'full';
}

function compactFormulaLookup(states: Map<string, FormulaState>): CompactFormulaLookup {
  return (path: string): CompactEquationInfo | undefined => {
    const state = states.get(path);
    if (!state) return undefined;
    return {
      mode: state.mode,
      lossless: state.lossless,
      ...(state.latex !== undefined ? { latex: state.latex } : {}),
      ...(state.latexPreview !== undefined ? { latexPreview: state.latexPreview } : {}),
    };
  };
}

function segmentsPlainText(segments: Segment[]): string {
  let out = '';
  for (const seg of segments) {
    if (seg.type === 'text') out += seg.text ?? '';
    else if (seg.type === 'hyperlink') out += segmentsPlainText(seg.segments ?? []);
  }
  return out;
}

function collectHeadings(blocks: Block[], out: OutlineHeading[]): void {
  for (const block of blocks) {
    if (
      block.type === 'paragraph' &&
      typeof block.headingLevel === 'number' &&
      block.headingLevel > 0
    ) {
      out.push({
        level: block.headingLevel,
        text: segmentsPlainText(block.segments ?? []),
        path: block.path,
      });
    }
    if (block.children && block.children.length > 0) collectHeadings(block.children, out);
  }
}

function docxOutlineSummary(index: DocIndex): DocxOutlineSummary {
  const headings: OutlineHeading[] = [];
  collectHeadings(index.blocks, headings);
  const blockEquationCount = index.equations.filter(
    (eq) => (eq.mode ?? 'inline') === 'display',
  ).length;
  return {
    totalBlocks: index.blocks.length,
    equationCount: index.equations.length,
    blockEquationCount,
    inlineEquationCount: index.equations.length - blockEquationCount,
    headings,
  };
}

/* ------------------------------ 公式双态状态 ------------------------------ */

function stateFromRoundTrip(eq: Location, rt: RoundTrip | undefined): FormulaState {
  const mode: EquationMode = eq.mode ?? 'inline';
  const omml = eq.omml ?? '';
  if (!rt) {
    const reasons = ['missing-roundtrip'];
    return {
      path: eq.path,
      mode,
      lossless: false,
      omml,
      previewNote: `有损：缺少往返转换结果（${reasons[0]}），结构或样式以 omml 为准`,
      lossyReasons: reasons,
      ...(eq.align !== undefined ? { align: eq.align } : {}),
    };
  }
  let verdict: Verdict;
  try {
    verdict = compareFormula(eq, rt);
  } catch (err) {
    verdict = { lossless: false, lossyReasons: [`compare-error:${errorDetail(err)}`] };
  }
  let lossless = verdict.lossless;
  let reasons = [...verdict.lossyReasons];
  const hasPreview = typeof rt.latex === 'string' && rt.latex.trim() !== '';
  if (lossless && !hasPreview) {
    lossless = false;
    reasons = ['empty-latex'];
  }
  if (lossless) {
    return {
      path: eq.path,
      mode,
      lossless: true,
      latex: rt.latex ?? '',
      omml,
      lossyReasons: [],
      ...(eq.align !== undefined ? { align: eq.align } : {}),
    };
  }
  if (reasons.length === 0) reasons = [rt.error ?? 'lossy-unknown'];
  const preview = hasPreview ? rt.latex : undefined;
  const previewNote =
    preview !== undefined
      ? LOSSY_PREVIEW_NOTE
      : `有损：无法生成 LaTeX 预览（${reasons[0] ?? '未知原因'}），结构或样式以 omml 为准`;
  return {
    path: eq.path,
    mode,
    lossless: false,
    omml,
    ...(preview !== undefined ? { latexPreview: preview } : {}),
    previewNote,
    lossyReasons: reasons,
    ...(eq.align !== undefined ? { align: eq.align } : {}),
  };
}

async function loadFormulaStates(
  t: Task,
  index: DocIndex,
  signal?: AbortSignal,
): Promise<Map<string, FormulaState>> {
  const states = new Map<string, FormulaState>();
  if (index.equations.length === 0) return states;
  const converter = new OfficeCliFormulaConverter(t, signal);
  const trips = await roundTrip(t, index, converter);
  for (const eq of index.equations) {
    states.set(eq.path, stateFromRoundTrip(eq, trips.get(eq.id)));
  }
  return states;
}

function formulaFields(
  state: FormulaState | undefined,
  path: string,
  includeOmml: boolean,
): EquationView {
  if (!state) {
    return {
      type: 'equation',
      path,
      mode: 'inline',
      lossless: false,
      omml: '',
      previewNote: '有损：缺少公式状态，无法证明无损；结构或样式以 omml 为准',
      lossyReasons: ['missing-location'],
    };
  }
  const out: EquationView = {
    type: 'equation',
    path,
    mode: state.mode,
    lossless: state.lossless,
  };
  if (state.align !== undefined) out.align = state.align;
  if (state.lossless) {
    out.latex = state.latex ?? '';
    if (includeOmml) out.omml = state.omml;
  } else {
    out.omml = state.omml;
    if (state.latexPreview !== undefined) out.latexPreview = state.latexPreview;
    out.previewNote = state.previewNote ?? '';
    out.lossyReasons = [...state.lossyReasons];
  }
  return out;
}

/* ------------------------------ 保序 segments / annotatedPreview ------------------------------ */

function escapeMarkerValue(value: string): string {
  return value.replace(/"/g, "'");
}

function annotateSegments(segments: ReadSegment[]): string {
  let out = '';
  for (const seg of segments) {
    if (seg.type === 'text') {
      out += seg.text ?? '';
    } else if (seg.type === 'equation') {
      const path = seg.path ?? '';
      if (seg.lossless === true) {
        out += `<<eq:${path} latex="${escapeMarkerValue(seg.latex ?? '')}">>`;
      } else if (typeof seg.latexPreview === 'string' && seg.latexPreview.length > 0) {
        out += `<<eq:${path} LOSSY preview="${escapeMarkerValue(seg.latexPreview)}">>`;
      } else {
        out += `<<eq:${path} LOSSY>>`;
      }
    } else if (seg.type === 'image') {
      out += `<<image:${seg.path ?? ''}${seg.alt ? ` alt="${seg.alt}"` : ''}>>`;
    } else if (seg.type === 'commentRange') {
      out += `<<comment:${seg.action ?? ''}:${seg.id ?? ''}>>`;
    } else if (seg.type === 'hyperlink') {
      out += annotateSegments((seg.segments ?? []) as ReadSegment[]);
    }
  }
  return out;
}

function enhanceSegment(
  seg: Segment,
  states: Map<string, FormulaState>,
  opts: EnhanceOptions,
): ReadSegment {
  if (seg.type === 'equation') {
    const path = seg.path ?? '';
    const fields = formulaFields(states.get(path), path, opts.includeOmml);
    return { ...fields } as ReadSegment;
  }
  if (seg.type === 'hyperlink') {
    const inner = (seg.segments ?? []).map((child) => enhanceSegment(child, states, opts));
    return { ...seg, segments: inner } as ReadSegment;
  }
  if (seg.type === 'text' && !opts.includeFormatting) {
    // 仅移除插件附加在普通文字 segment 上的格式字段；不清除原生 query 字段或段落属性。
    const copy: ReadSegment = { ...seg };
    delete copy.bold;
    delete copy.italic;
    delete copy.color;
    delete copy.fill;
    delete copy.highlight;
    delete copy.format;
    return copy;
  }
  return { ...seg };
}

function enhanceBlock(
  block: Block,
  states: Map<string, FormulaState>,
  opts: EnhanceOptions,
): ReadBlock {
  if (block.type === 'paragraph') {
    const segments = (block.segments ?? []).map((seg) => enhanceSegment(seg, states, opts));
    return {
      ...block,
      segments,
      annotatedPreview: annotateSegments(segments),
    };
  }
  if (block.type === 'equation') {
    const fields = formulaFields(states.get(block.path), block.path, opts.includeOmml);
    return { ...fields, part: block.part };
  }
  return {
    ...block,
    children: enhanceBlocks(block.children ?? [], states, opts),
  };
}

function enhanceBlocks(
  blocks: Block[],
  states: Map<string, FormulaState>,
  opts: EnhanceOptions,
): ReadBlock[] {
  return blocks.map((block) => enhanceBlock(block, states, opts));
}

interface BlockLookup {
  blocks?: Block[];
  first?: Block;
  ambiguous: boolean;
}

function lookupBlocks(index: DocIndex, target: string): BlockLookup {
  if (target === '/body' || target === '/document')
    return { blocks: index.blocks, ambiguous: false };
  const directPart = index.parts[target];
  if (directPart) return { blocks: directPart, ambiguous: false };
  // 唯一路径索引：w:sdt 等容器内的段落可能复用同一 /body/p[N] 路径，不能取首项增强。
  const matches: Block[] = [];
  collectBlocksByPath(index.blocks, target, matches);
  for (const [key, blocks] of Object.entries(index.parts)) {
    if (key === '/document') continue;
    collectBlocksByPath(blocks, target, matches);
  }
  if (matches.length > 1) return { first: matches[0], ambiguous: true };
  if (matches.length === 1) return { blocks: matches, ambiguous: false };
  return { ambiguous: false };
}

function visitDocumentBlocks(index: DocIndex, accept: (block: Block) => void): void {
  const visit = (blocks: Block[]): void => {
    for (const block of blocks) {
      accept(block);
      if (block.children && block.children.length > 0) visit(block.children);
    }
  };
  visit(index.blocks);
  for (const [part, blocks] of Object.entries(index.parts)) {
    // /document 与 index.blocks 是同一批块对象，重复访问会误报所有正文路径歧义。
    if (part === '/document') continue;
    visit(blocks);
  }
}

/** 全索引逻辑路径计数：正文/parts 同对象不重计，公式只按 index.equations 计一次。 */
function collectCompactAmbiguousPaths(index: DocIndex): Set<string> {
  const counts = new Map<string, number>();
  const add = (path: string): void => {
    counts.set(path, (counts.get(path) ?? 0) + 1);
  };
  visitDocumentBlocks(index, (block) => {
    if (block.type !== 'equation') add(block.path);
  });
  for (const equation of index.equations) add(equation.path);
  return new Set([...counts].filter(([, count]) => count > 1).map(([path]) => path));
}

function collectBlocksByPath(blocks: Block[], target: string, out: Block[]): void {
  for (const block of blocks) {
    if (block.path === target) out.push(block);
    if (block.children && block.children.length > 0)
      collectBlocksByPath(block.children, target, out);
  }
}

/** compact node 定位：重复逻辑路径必须拒绝，不沿用找到即返回首项的旧行为。 */
function lookupCompactNode(index: DocIndex, target: string): Block[] | undefined {
  if (target === '/body' || target === '/document') return index.blocks;
  const directPart = index.parts[target];
  if (directPart) return directPart;
  const equations = index.equations.filter((eq) => eq.path === target);
  if (equations.length > 1) {
    throw fail('ambiguous-equation', `逻辑路径对应多个公式节点，拒绝猜测：${target}`);
  }
  const matches: Block[] = [];
  collectBlocksByPath(index.blocks, target, matches);
  for (const [part, blocks] of Object.entries(index.parts)) {
    if (part === '/document') continue;
    collectBlocksByPath(blocks, target, matches);
  }
  if (matches.length > 1) {
    throw fail(
      'ambiguous-path',
      `compact node 目标逻辑路径不唯一（${matches.length} 个节点），拒绝静默取首个：${target}`,
    );
  }
  if (matches.length === 1) return matches;
  const equation = equations[0];
  if (equation) {
    return [
      {
        type: 'equation',
        path: equation.path,
        part: equation.part,
        xpath: equation.xpath,
        equationId: equation.id,
      },
    ];
  }
  return undefined;
}

/* ------------------------------ DOCX 读取 ------------------------------ */

// direct 只在能唯一定位到索引段落时增强 query 命中；w:sdt 内外可能产生同名段落，
// 此时不应保证 query 的增强结果，建议按 content 顺序读取。
async function readDocxQuery(
  t: Task,
  selector: string,
  options: EnhanceOptions,
  signal?: AbortSignal,
): Promise<ReadResult> {
  const index = await indexDocx(t, undefined, {
    formatDetail: options.formatDetail,
    ...(options.paragraphDetail !== undefined ? { paragraphDetail: options.paragraphDetail } : {}),
  });
  const states = await loadFormulaStates(t, index, signal);
  throwIfAborted(signal);
  const res = await t.cli.runCommand(t.workFile, 'query', [selector], signal);
  const data = asRecord(res.data);
  const rawResults = Array.isArray(data.results) ? data.results : [];
  const hits = rawResults.filter(isRecord);
  const needsParaIds = hits.some(
    (hit) => typeof hit.path === 'string' && hit.path.includes('[@paraId='),
  );
  const paraIds = needsParaIds
    ? await readDocxParaIds(t.workFile).catch(() => ({}) as Record<string, string>)
    : {};
  const results: Array<Record<string, unknown>> = [];
  // 批量查询只扫描一次；重复段落路径以 null 标记，不猜测命中的是哪一段。
  const paragraphs = new Map<string, Block | null>();
  if (hits.some((hit) => hit.type === 'paragraph')) {
    visitDocumentBlocks(index, (block) => {
      if (block.type === 'paragraph') {
        paragraphs.set(block.path, paragraphs.has(block.path) ? null : block);
      }
    });
  }
  for (const hit of hits) {
    const rawPath = typeof hit.path === 'string' ? hit.path : '';
    const normalizedPath = normalizeParaIdPath(rawPath, paraIds);
    const type = typeof hit.type === 'string' ? hit.type : '';
    if (type === 'paragraph') {
      const rawBlock = paragraphs.get(normalizedPath);
      const out: Record<string, unknown> = { ...hit, path: normalizedPath };
      if (rawBlock) {
        const enhanced = enhanceBlock(rawBlock, states, options);
        out.segments = enhanced.segments;
        out.annotatedPreview = enhanced.annotatedPreview;
        out.equations = (enhanced.segments ?? []).filter((seg) => seg.type === 'equation');
        // 唯一定位的段落以索引结果覆盖/清除原生标题级别；段落格式仅在显式请求时附带。
        if (rawBlock.headingLevel !== undefined) out.headingLevel = rawBlock.headingLevel;
        else delete out.headingLevel;
        if (rawBlock.paragraphFormat !== undefined) {
          out.paragraphFormat = rawBlock.paragraphFormat;
        } else {
          delete out.paragraphFormat;
        }
      }
      results.push(out);
      continue;
    }
    if (type === 'equation') {
      const state = states.get(normalizedPath);
      const fields = formulaFields(state, normalizedPath, options.includeOmml);
      results.push({ ...hit, ...fields, path: normalizedPath });
      continue;
    }
    results.push(normalizedPath === rawPath ? { ...hit } : { ...hit, path: normalizedPath });
  }
  const matches =
    typeof data.matches === 'number' && Number.isFinite(data.matches)
      ? data.matches
      : results.length;
  return {
    scope: 'query',
    format: 'docx',
    selector,
    matches,
    results,
  };
}

async function readDocx(
  t: Task,
  req: Req<'read'>,
  scope: ReadScope,
  signal?: AbortSignal,
): Promise<ReadResult> {
  if (req.view === 'compact') return await readDocxCompact(t, req, scope, signal);
  if (scope === 'styles') {
    const { start, limit } = parsePagination(req);
    const catalog = await readDocxStyles(t, {
      ...(req.styleId !== undefined ? { styleId: req.styleId } : {}),
      ...(req.styleType !== undefined ? { styleType: req.styleType } : {}),
      ...(req.styleName !== undefined ? { styleName: req.styleName } : {}),
      includeFormatting: req.includeFormatting !== false,
      start,
      limit,
    });
    return {
      scope: 'styles',
      format: 'docx',
      start,
      limit,
      totalStyles: catalog.totalStyles,
      hasMore: start - 1 + catalog.styles.length < catalog.totalStyles,
      resolution: catalog.resolution,
      ...(catalog.warnings !== undefined ? { warnings: catalog.warnings } : {}),
      ...(catalog.docDefaults !== undefined ? { docDefaults: catalog.docDefaults } : {}),
      styles: catalog.styles,
    };
  }
  if (scope === 'outline') {
    const index = await indexDocx(t);
    return { scope: 'outline', format: 'docx', ...docxOutlineSummary(index) };
  }
  if (scope === 'content') {
    const { start, limit } = parsePagination(req);
    const options = enhanceOptions(req);
    const index = await indexDocx(t, undefined, {
      formatDetail: options.formatDetail,
      ...(options.paragraphDetail !== undefined
        ? { paragraphDetail: options.paragraphDetail }
        : {}),
    });
    const states = await loadFormulaStates(t, index, signal);
    const startIndex = start - 1;
    // 先按页切出原始块再增强，避免为整份文档的所有段落构造读取视图。
    const rawPage = index.blocks.slice(startIndex, startIndex + limit);
    const blocks = enhanceBlocks(rawPage, states, options);
    const totalBlocks = index.blocks.length;
    return {
      scope: 'content',
      format: 'docx',
      start,
      limit,
      totalBlocks,
      hasMore: startIndex + blocks.length < totalBlocks,
      blocks,
    };
  }
  if (scope === 'node') {
    const target = requirePath(req);
    const options = enhanceOptions(req);
    const index = await indexDocx(t, undefined, {
      formatDetail: options.formatDetail,
      ...(options.paragraphDetail !== undefined
        ? { paragraphDetail: options.paragraphDetail }
        : {}),
    });
    const lookup = lookupBlocks(index, target);
    if (lookup.ambiguous && options.paragraphDetail !== undefined) {
      throw fail(
        'ambiguous-path',
        `逻辑路径对应多个节点，无法唯一定位段落格式，拒绝猜测：${target}`,
      );
    }
    const rawBlocks = lookup.blocks ?? (lookup.first ? [lookup.first] : undefined);
    if (rawBlocks) {
      const states = await loadFormulaStates(t, index, signal);
      const blocks = enhanceBlocks(rawBlocks, states, options);
      return { scope: 'node', format: 'docx', path: target, blocks };
    }
    const equation = index.equations.find((eq) => eq.path === target);
    if (equation) {
      const states = await loadFormulaStates(t, index, signal);
      const block: ReadBlock = {
        ...formulaFields(states.get(equation.path), equation.path, options.includeOmml),
        part: equation.part,
      };
      return { scope: 'node', format: 'docx', path: target, blocks: [block] };
    }
    throw fail('path-not-found', `未找到逻辑路径：${target}`);
  }
  if (scope === 'equations') {
    const { start, limit } = parsePagination(req);
    const options = enhanceOptions(req);
    const index = await indexDocx(t);
    const states = await loadFormulaStates(t, index, signal);
    const startIndex = start - 1;
    const page = index.equations.slice(startIndex, startIndex + limit);
    const equations: EquationView[] = page.map((loc) => ({
      ...formulaFields(states.get(loc.path), loc.path, options.includeOmml),
      part: loc.part,
    }));
    const totalEquations = index.equations.length;
    return {
      scope: 'equations',
      format: 'docx',
      start,
      limit,
      totalEquations,
      hasMore: startIndex + equations.length < totalEquations,
      equations,
    };
  }
  const selector = requireSelector(req);
  return await readDocxQuery(t, selector, enhanceOptions(req), signal);
}

// compact 只读取 DOCX 的 content/node；需要 styleHints 时才解析继承与直接格式，否则用 basic。
// 不把 segments/annotatedPreview/完整 OMML 带出；重复路径按全索引标记或拒绝 node 定位。
async function readDocxCompact(
  t: Task,
  req: Req<'read'>,
  scope: ReadScope,
  signal?: AbortSignal,
): Promise<ReadResult> {
  const includeFormatting = req.includeFormatting !== false;
  // compact 内部用 full 保留 characterStyle 引用并取得 effective；投影为 styleHints 后丢弃载荷。
  const formatDetail: FormatDetail = includeFormatting ? 'full' : 'basic';
  if (scope === 'content') {
    const { start, limit } = parsePagination(req);
    const index = await indexDocx(t, undefined, { formatDetail });
    const ambiguousPaths = collectCompactAmbiguousPaths(index);
    const states = await loadFormulaStates(t, index, signal);
    throwIfAborted(signal);
    const startIndex = start - 1;
    const rawPage = index.blocks.slice(startIndex, startIndex + limit);
    const blocks = compactBlocks(rawPage, compactFormulaLookup(states), {
      includeFormatting,
      ambiguousPaths,
    });
    const totalBlocks = index.blocks.length;
    return {
      scope: 'content',
      format: 'docx',
      view: 'compact',
      start,
      limit,
      totalBlocks,
      hasMore: startIndex + blocks.length < totalBlocks,
      blocks,
    };
  }
  if (scope === 'node') {
    const target = requirePath(req);
    const index = await indexDocx(t, undefined, { formatDetail });
    const rawBlocks = lookupCompactNode(index, target);
    if (!rawBlocks) throw fail('path-not-found', `未找到逻辑路径：${target}`);
    const ambiguousPaths = collectCompactAmbiguousPaths(index);
    const states = await loadFormulaStates(t, index, signal);
    throwIfAborted(signal);
    const blocks = compactBlocks(rawBlocks, compactFormulaLookup(states), {
      includeFormatting,
      ambiguousPaths,
    });
    return { scope: 'node', format: 'docx', view: 'compact', path: target, blocks };
  }
  throw fail(
    'unsupported-scope',
    `view:"compact" 仅支持 DOCX 的 content 或 node；scope:"${scope}" 请省略 view 或使用 view:"structured"`,
  );
}

/* ------------------------------ PPTX / XLSX 原生读取 ------------------------------ */

async function nativeOutline(t: Task, signal?: AbortSignal): Promise<Json> {
  throwIfAborted(signal);
  const res = await t.cli.runCommand(t.workFile, 'view', ['outline'], signal);
  throwIfAborted(signal);
  return res.data ?? {};
}

function totalSlideCount(outline: Json): number {
  const obj = asRecord(outline);
  if (typeof obj.totalSlides === 'number' && Number.isFinite(obj.totalSlides)) {
    return Math.max(0, Math.floor(obj.totalSlides));
  }
  if (Array.isArray(obj.slides)) return obj.slides.length;
  return 0;
}

async function readNative(
  t: Task,
  req: Req<'read'>,
  scope: ReadScope,
  format: string,
  signal?: AbortSignal,
): Promise<ReadResult> {
  if (scope === 'styles') {
    throw fail(
      'unsupported-scope',
      `仅 DOCX 支持 scope:"styles"，${format.toUpperCase()} 请使用 outline、content、node 或 query`,
    );
  }
  if (scope === 'outline') {
    return { scope: 'outline', format, outline: await nativeOutline(t, signal) };
  }
  if (scope === 'content') {
    if (format === 'xlsx') {
      throw fail(
        'unsupported-scope',
        'XLSX 不支持 scope:"content"；请改用 scope:"node" 指定工作表或区域，或用 scope:"query" 查询单元格',
      );
    }
    const { start, limit } = parsePagination(req);
    const outline = await nativeOutline(t, signal);
    const totalBlocks = totalSlideCount(outline);
    const startIndex = start - 1;
    const blocks: ReadBlock[] = [];
    for (let slide = start; slide <= totalBlocks && blocks.length < limit; slide += 1) {
      const path = `/slide[${slide}]`;
      const res = await t.cli.runCommand(t.workFile, 'get', [path], signal);
      throwIfAborted(signal);
      blocks.push({ type: 'slide', path, data: res.data ?? {} });
    }
    return {
      scope: 'content',
      format,
      start,
      limit,
      totalBlocks,
      hasMore: startIndex + blocks.length < totalBlocks,
      blocks,
    };
  }
  if (scope === 'node') {
    const target = requirePath(req);
    const res = await t.cli.runCommand(t.workFile, 'get', [target], signal);
    return { scope: 'node', format, path: target, node: res.data ?? {} };
  }
  if (scope === 'equations') {
    throw fail(
      'unsupported-scope',
      `仅 DOCX 支持 scope:"equations"，${format.toUpperCase()} 请使用 outline、content、node 或 query`,
    );
  }
  const selector = requireSelector(req);
  const res = await t.cli.runCommand(t.workFile, 'query', [selector], signal);
  const data = asRecord(res.data);
  const rawResults = Array.isArray(data.results) ? data.results : [];
  const results = rawResults.filter(isRecord);
  const matches =
    typeof data.matches === 'number' && Number.isFinite(data.matches)
      ? data.matches
      : results.length;
  return { scope: 'query', format, selector, matches, results };
}

/* ------------------------------ 公开入口 ------------------------------ */

export async function read(t: Task, req: Req<'read'>, signal?: AbortSignal): Promise<ReadResult> {
  throwIfAborted(signal);
  const format = normalizeFormat(t.source?.format);
  const scope = req.scope ?? 'outline';
  const view = req.view ?? 'structured';
  if (!VALID_SCOPES.includes(scope)) {
    throw fail('invalid-argument', `未知的阅读范围 scope：${String(scope)}`);
  }
  if (view !== 'structured' && view !== 'compact') {
    throw fail('invalid-argument', `未知的阅读视图 view：${String(view)}`);
  }
  if (view === 'compact') {
    if (isDetailedFormat(req.formatDetail)) {
      throw fail(
        'invalid-argument',
        `view:"compact" 与 formatDetail:"${req.formatDetail}" 冲突：compact 会自动解析继承与直接格式生成 styleHints；请省略 formatDetail，或改用 view:"structured" 配合 formatDetail:"${req.formatDetail}"`,
      );
    }
    if (req.paragraphDetail !== undefined) {
      throw fail(
        'invalid-argument',
        `view:"compact" 与 paragraphDetail:"${req.paragraphDetail}" 冲突：compact 只输出样式提示，不返回段落格式对象；请省略 paragraphDetail，或改用 view:"structured"`,
      );
    }
    if (req.includeOmml === true) {
      throw fail(
        'invalid-argument',
        'view:"compact" 不输出完整 OMML，不能与 includeOmml:true 同时使用；请省略 includeOmml，或改用 view:"structured" 读取完整公式',
      );
    }
    if (format !== 'docx') {
      throw fail(
        'unsupported-format',
        `view:"compact" 仅支持 DOCX 的 content/node 读取；${format ? format.toUpperCase() : '未知格式'} 请省略 view 或使用 view:"structured"`,
      );
    }
    if (scope !== 'content' && scope !== 'node') {
      throw fail(
        'unsupported-scope',
        `view:"compact" 仅支持 DOCX 的 content 或 node；scope:"${scope}" 请省略 view 或使用 view:"structured"`,
      );
    }
  }
  // 仅显式请求 direct/effective/full 且未用 includeFormatting:false 关闭普通文字 segment 格式时
  // 才校验支持范围；includeFormatting:false 优先，保持与旧行为完全兼容。
  if (isDetailedFormat(req.formatDetail) && req.includeFormatting !== false) {
    const mode = req.formatDetail;
    if (format !== 'docx') {
      throw fail(
        'unsupported-format',
        `formatDetail:"${mode}" 仅支持 DOCX 文字读取；${format ? format.toUpperCase() : '未知格式'} 请省略 formatDetail、使用 "basic"，或设 includeFormatting:false`,
      );
    }
    if (scope !== 'content' && scope !== 'node' && scope !== 'query') {
      throw fail(
        'unsupported-scope',
        `formatDetail:"${mode}" 仅支持 DOCX 的 content、node 或 query 文本读取；scope:"${scope}" 不返回文字 segments`,
      );
    }
  }
  // 段落 w:pPr 继承独立于 run formatDetail；同样以 includeFormatting:false 为最高优先。
  if (isParagraphDetail(req.paragraphDetail) && req.includeFormatting !== false) {
    const mode = req.paragraphDetail;
    if (format !== 'docx') {
      throw fail(
        'unsupported-format',
        `paragraphDetail:"${mode}" 仅支持 DOCX 段落读取；${format ? format.toUpperCase() : '未知格式'} 请省略 paragraphDetail、改用基本读取，或设 includeFormatting:false`,
      );
    }
    if (scope !== 'content' && scope !== 'node' && scope !== 'query') {
      throw fail(
        'unsupported-scope',
        `paragraphDetail:"${mode}" 仅支持 DOCX 的 content、node 或 query 文本读取；scope:"${scope}" 不返回段落格式`,
      );
    }
  }
  let result: ReadResult;
  if (format === 'docx') result = await readDocx(t, req, scope, signal);
  else if (format === 'pptx' || format === 'xlsx')
    result = await readNative(t, req, scope, format, signal);
  else throw fail('unsupported-format', `不支持的文档格式：${format || '未知'}`);
  throwIfAborted(signal);
  return result;
}

export async function overview(t: Task, signal?: AbortSignal): Promise<Overview> {
  throwIfAborted(signal);
  const format = normalizeFormat(t.source?.format);
  if (format === 'docx') {
    const index = await indexDocx(t);
    throwIfAborted(signal);
    return { format, ...docxOutlineSummary(index) };
  }
  if (format === 'pptx' || format === 'xlsx') {
    return { format, outline: await nativeOutline(t, signal) };
  }
  throw fail('unsupported-format', `不支持的文档格式：${format || '未知'}`);
}
