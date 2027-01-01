/**
 * DOCX 紧凑读取视图（view:"compact"）：先广读定位，再按路径用 structured 精读。
 *
 * - 仅把索引与格式结果投影为 `path`/`text`/去重 `styleHints`/`objectHints`，
 *   不重复 `segments`、`annotatedPreview` 或 XML。
 * - 样式提示复用 `format.direct` 的显式直接声明，不做继承推断；`includeFormatting:false`
 *   只关闭 `styleHints`，对象提示保持不变。
 * - 公式只给紧凑占位符、路径、截断 preview、lossless 状态与写回禁示；从不输出 OMML。
 * - 全索引出现重复逻辑路径时，块标 `ambiguousPath:true`，重复公式路径只给 unknown 且不给 preview。
 * - 表格保留 table/rows/cols 结构，单元格仍通过完整逻辑路径定位。
 */
import type { SegmentFormat } from './format.js';
import type { Block, Segment } from './index.js';

export const COMPACT_FORMULA_PREVIEW_MAX = 80;

export type CompactEquationMode = 'inline' | 'display';

/** 由 read.ts 的公式双态状态投影而来；不包含原始 OMML。 */
export interface CompactEquationInfo {
  mode: CompactEquationMode;
  lossless: boolean;
  latex?: string;
  latexPreview?: string;
}

export interface CompactEquationHint {
  type: 'equation';
  path: string;
  mode: CompactEquationMode;
  lossless: boolean;
  /** 短预览：无损取 latex，有损取 latexPreview；可能被截断。 */
  preview?: string;
  previewTruncated?: true;
  /** 已确认有损（含缺少往返结果），预览不可写回。 */
  approximate?: true;
  /** 缺少公式状态，无法证明无损；不得当作无损。 */
  unknown?: true;
  /** 紧凑视图的预览从不作为写回载荷；写公式仍走 structured/edit 的安全门。 */
  writeBack: false;
}

export interface CompactHyperlinkHint {
  type: 'hyperlink';
  path: string;
  relId?: string;
}

export interface CompactImageHint {
  type: 'image';
  path: string;
  alt?: string;
  widthCm?: number;
  heightCm?: number;
}

export interface CompactCommentHint {
  type: 'comment';
  action: 'start' | 'end' | 'reference';
  id: string;
  path: string;
}

export type CompactObjectHint =
  | CompactEquationHint
  | CompactHyperlinkHint
  | CompactImageHint
  | CompactCommentHint;

export interface CompactParagraphBlock {
  path: string;
  /** 合并后的文字；公式/图片/批注锚点以占位符保留，占位符不是原文。 */
  text: string;
  /** 全索引中该路径出现多次（如 w:sdt 内外重名段落）；不能按此路径唯一定位。 */
  ambiguousPath?: true;
  styleHints?: string[];
  objectHints?: CompactObjectHint[];
}

export interface CompactTableBlock {
  type: 'table';
  path: string;
  rows: number;
  cols: number;
  /** 全索引中该表格路径出现多次；不能按此路径唯一定位。 */
  ambiguousPath?: true;
  /** 单元格/嵌套表格仍以完整逻辑路径定位（含 tr/tc 段）。 */
  children: CompactBlock[];
}

export type CompactBlock = CompactParagraphBlock | CompactTableBlock;

export type CompactFormulaLookup = (path: string) => CompactEquationInfo | undefined;

export interface CompactBlocksOptions {
  includeFormatting?: boolean;
  /** 全索引统计出的重复逻辑路径集合（正文与 parts 去重、公式只计一次）。 */
  ambiguousPaths?: ReadonlySet<string>;
}

type FontKey = 'ascii' | 'hAnsi' | 'eastAsia' | 'cs';
type SizeKey = 'fontSizePt' | 'fontSizeCsPt';

interface StyleAccumulator {
  hints: string[];
  seen: Set<string>;
  fonts: Record<FontKey, Set<string>>;
  sizes: Record<SizeKey, Set<number>>;
}

const FONT_KEYS: readonly FontKey[] = ['ascii', 'hAnsi', 'eastAsia', 'cs'];
const SIZE_KEYS: readonly SizeKey[] = ['fontSizePt', 'fontSizeCsPt'];

function newStyleAccumulator(): StyleAccumulator {
  return {
    hints: [],
    seen: new Set<string>(),
    fonts: { ascii: new Set(), hAnsi: new Set(), eastAsia: new Set(), cs: new Set() },
    sizes: { fontSizePt: new Set(), fontSizeCsPt: new Set() },
  };
}

function addStyleHint(acc: StyleAccumulator, hint: string): void {
  if (acc.seen.has(hint)) return;
  acc.seen.add(hint);
  acc.hints.push(hint);
}

function compactShadingMark(
  format: NonNullable<SegmentFormat['direct']['shading']>,
): string | undefined {
  const fill = format.fill;
  if (fill !== undefined && fill !== 'auto') return fill;
  if (format.pattern !== undefined) return format.pattern;
  const color = format.color;
  if (color !== undefined && color !== 'auto') return color;
  return undefined;
}

function collectStyleHints(acc: StyleAccumulator, format: SegmentFormat): void {
  const direct = format.direct;
  let explicitOff = false;

  if (direct.bold === true) addStyleHint(acc, 'bold');
  else if (direct.bold === false) {
    addStyleHint(acc, 'bold:off');
    explicitOff = true;
  }
  if (direct.boldCs === true) addStyleHint(acc, 'boldCs');
  else if (direct.boldCs === false) {
    addStyleHint(acc, 'boldCs:off');
    explicitOff = true;
  }
  if (direct.italic === true) addStyleHint(acc, 'italic');
  else if (direct.italic === false) {
    addStyleHint(acc, 'italic:off');
    explicitOff = true;
  }
  if (direct.italicCs === true) addStyleHint(acc, 'italicCs');
  else if (direct.italicCs === false) {
    addStyleHint(acc, 'italicCs:off');
    explicitOff = true;
  }
  if (direct.underline !== undefined) {
    const style = direct.underline.style;
    if (style === 'none') {
      addStyleHint(acc, 'underline:off');
      explicitOff = true;
    } else if (style !== undefined && style !== '') {
      addStyleHint(acc, `underline:${style}`);
    } else if (direct.underline.color !== undefined && direct.underline.color !== 'auto') {
      // 只有颜色不是开启声明；作为颜色提示保留，不宣称下划线已启用。
      addStyleHint(acc, `underlineColor:${direct.underline.color}`);
    }
  }
  if (direct.strike === true) addStyleHint(acc, 'strike');
  else if (direct.strike === false) {
    addStyleHint(acc, 'strike:off');
    explicitOff = true;
  }
  if (direct.doubleStrike === true) addStyleHint(acc, 'doubleStrike');
  else if (direct.doubleStrike === false) {
    addStyleHint(acc, 'doubleStrike:off');
    explicitOff = true;
  }
  if (direct.highlight !== undefined && direct.highlight !== '') {
    if (direct.highlight.trim().toLowerCase() === 'none') {
      addStyleHint(acc, 'highlight:off');
      explicitOff = true;
    } else {
      addStyleHint(acc, `highlight:${direct.highlight}`);
    }
  }
  if (direct.shading !== undefined) {
    if ((direct.shading.pattern ?? '').trim().toLowerCase() === 'nil') {
      addStyleHint(acc, 'shading:off');
      explicitOff = true;
    } else {
      const mark = compactShadingMark(direct.shading);
      if (mark !== undefined) addStyleHint(acc, `shading:${mark}`);
    }
  }
  if (direct.verticalAlign === 'superscript') addStyleHint(acc, 'superscript');
  else if (direct.verticalAlign === 'subscript') addStyleHint(acc, 'subscript');
  if (
    direct.color !== undefined &&
    direct.color !== 'auto' &&
    direct.color.toUpperCase() !== '#000000'
  ) {
    addStyleHint(acc, `color:${direct.color}`);
  }
  if (format.characterStyle !== undefined) {
    addStyleHint(acc, `characterStyle:${format.characterStyle}`);
  }
  if (direct.fonts !== undefined) {
    for (const key of FONT_KEYS) {
      const value = direct.fonts[key];
      if (value !== undefined && value !== '') acc.fonts[key].add(value);
    }
  }
  if (direct.fontSizePt !== undefined) acc.sizes.fontSizePt.add(direct.fontSizePt);
  if (direct.fontSizeCsPt !== undefined) acc.sizes.fontSizeCsPt.add(direct.fontSizeCsPt);
  // 明确关闭是显式声明，不能与“未声明”混同；同时保留具体属性（如 bold:off）。
  if (explicitOff) addStyleHint(acc, 'explicitOff');
}

function finishStyleHints(acc: StyleAccumulator): string[] {
  // 仅在同一字体槽位/字号槽位出现两个及以上显式值时提示差异；
  // 统一的字体字号、仅有单侧显式声明或不同槽位之间都不产生噪声。
  if (FONT_KEYS.some((key) => acc.fonts[key].size > 1)) addStyleHint(acc, 'mixedFont');
  if (SIZE_KEYS.some((key) => acc.sizes[key].size > 1)) addStyleHint(acc, 'mixedSize');
  return acc.hints;
}

function assignPreview(hint: CompactEquationHint, source: string): void {
  // 按 Unicode code point 截断，避免切开数学字母等代理对。
  const chars = Array.from(source);
  if (chars.length <= COMPACT_FORMULA_PREVIEW_MAX) {
    hint.preview = source;
    return;
  }
  hint.preview = `${chars.slice(0, COMPACT_FORMULA_PREVIEW_MAX - 1).join('')}…`;
  hint.previewTruncated = true;
}

export interface CompactEquationHintOptions {
  /** 全索引中同一路径对应多个公式对象时强制 unknown，不提供 preview。 */
  ambiguous?: boolean;
  /** 调用方已知的公式模式；用于缺少状态或路径歧义时，避免误导为 inline。 */
  mode?: CompactEquationMode;
}

export function compactEquationHint(
  path: string,
  info: CompactEquationInfo | undefined,
  options: CompactEquationHintOptions = {},
): CompactEquationHint {
  if (options.ambiguous) {
    return {
      type: 'equation',
      path,
      mode: options.mode ?? info?.mode ?? 'inline',
      lossless: false,
      unknown: true,
      writeBack: false,
    };
  }
  const hint: CompactEquationHint = {
    type: 'equation',
    path,
    mode: options.mode ?? info?.mode ?? 'inline',
    lossless: info?.lossless === true,
    writeBack: false,
  };
  if (!info) {
    hint.unknown = true;
    return hint;
  }
  if (info.lossless) {
    const source = info.latex ?? '';
    if (source !== '') assignPreview(hint, source);
    return hint;
  }
  hint.approximate = true;
  const source = info.latexPreview;
  if (typeof source === 'string' && source !== '') assignPreview(hint, source);
  return hint;
}

function imageHint(seg: Segment, path: string): CompactImageHint {
  const hint: CompactImageHint = { type: 'image', path };
  if (typeof seg.alt === 'string' && seg.alt !== '') hint.alt = seg.alt;
  if (typeof seg.widthCm === 'number') hint.widthCm = seg.widthCm;
  if (typeof seg.heightCm === 'number') hint.heightCm = seg.heightCm;
  return hint;
}

function compactParagraph(
  block: Block,
  lookup: CompactFormulaLookup,
  includeFormatting: boolean,
  ambiguousPaths?: ReadonlySet<string>,
): CompactParagraphBlock {
  const chunks: string[] = [];
  const styles = newStyleAccumulator();
  const objectHints: CompactObjectHint[] = [];
  const objectKeys = new Set<string>();

  const addObject = (hint: CompactObjectHint): void => {
    const key = JSON.stringify(hint);
    if (objectKeys.has(key)) return;
    objectKeys.add(key);
    objectHints.push(hint);
  };

  const visit = (segments: Segment[]): void => {
    for (const seg of segments) {
      if (seg.type === 'text') {
        chunks.push(seg.text ?? '');
        if (includeFormatting && seg.format !== undefined) collectStyleHints(styles, seg.format);
      } else if (seg.type === 'equation') {
        const path = seg.path ?? '';
        chunks.push(`[eq:${path}]`);
        const ambiguous = ambiguousPaths?.has(path) === true;
        addObject(compactEquationHint(path, ambiguous ? undefined : lookup(path), { ambiguous }));
      } else if (seg.type === 'image') {
        const path = seg.path ?? '';
        chunks.push(`[image:${path}]`);
        addObject(imageHint(seg, path));
      } else if (seg.type === 'commentRange') {
        const action = seg.action === 'end' ? 'end' : 'start';
        const id = seg.id ?? '';
        chunks.push(`[comment:${action}:${id}]`);
        addObject({ type: 'comment', action, id, path: seg.path ?? '' });
      } else if (seg.type === 'commentReference') {
        addObject({
          type: 'comment',
          action: 'reference',
          id: seg.id ?? '',
          path: seg.path ?? '',
        });
      } else if (seg.type === 'hyperlink') {
        const path = seg.path ?? '';
        const inner = seg.segments ?? [];
        const hint: CompactHyperlinkHint = { type: 'hyperlink', path };
        if (typeof seg.relId === 'string' && seg.relId !== '') hint.relId = seg.relId;
        addObject(hint);
        visit(inner);
      }
    }
  };

  visit(block.segments ?? []);
  const out: CompactParagraphBlock = { path: block.path, text: chunks.join('') };
  if (includeFormatting) {
    const hints = finishStyleHints(styles);
    if (hints.length > 0) out.styleHints = hints;
  }
  if (objectHints.length > 0) out.objectHints = objectHints;
  return out;
}

function compactBlock(
  block: Block,
  lookup: CompactFormulaLookup,
  includeFormatting: boolean,
  ambiguousPaths?: ReadonlySet<string>,
): CompactBlock {
  const ambiguous = ambiguousPaths?.has(block.path) === true;
  if (block.type === 'table') {
    const out: CompactTableBlock = {
      type: 'table',
      path: block.path,
      rows: block.rows ?? 0,
      cols: block.cols ?? 0,
      children: (block.children ?? []).map((child) =>
        compactBlock(child, lookup, includeFormatting, ambiguousPaths),
      ),
    };
    if (ambiguous) out.ambiguousPath = true;
    return out;
  }
  if (block.type === 'equation') {
    const out: CompactParagraphBlock = {
      path: block.path,
      text: `[eq:${block.path}]`,
      objectHints: [
        compactEquationHint(block.path, ambiguous ? undefined : lookup(block.path), {
          ambiguous,
          mode: 'display',
        }),
      ],
    };
    if (ambiguous) out.ambiguousPath = true;
    return out;
  }
  const out = compactParagraph(block, lookup, includeFormatting, ambiguousPaths);
  if (ambiguous) out.ambiguousPath = true;
  return out;
}

/** 将一批 DOCX 索引块转换为紧凑视图块；不修改输入块。 */
export function compactBlocks(
  blocks: Block[],
  lookup: CompactFormulaLookup,
  options: CompactBlocksOptions = {},
): CompactBlock[] {
  const includeFormatting = options.includeFormatting !== false;
  const ambiguousPaths = options.ambiguousPaths;
  return blocks.map((block) => compactBlock(block, lookup, includeFormatting, ambiguousPaths));
}
