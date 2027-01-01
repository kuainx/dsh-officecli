/**
 * DOCX 段落属性（w:pPr）直接读取与样式继承合并。
 *
 * - 只读取 W_NS 下的显式属性，不补 Word 隐式默认值；数值统一归一（twips→pt、字符/行单位
 *   原值/100、边框 sz/8→pt）。
 * - 继承顺序由调用方给出（docDefaults → 段落样式 basedOn 链 → 直接项）；缺失/异常由样式
 *   解析器有界降级，本模块不抛出读取错误。
 * - 制表位按位置合并，`clear` 删除低层同位置制表位；首行/悬挂、left/start、right/end
 *   跨层互斥。主题颜色复用 ThemeResolver，未解析时不泄漏 fallback。
 */
import { W_NS, attr, childEls, localOf, nsOf, type XmlNodeLike } from './xml.js';
import {
  normalizeColor,
  type DirectShading,
  type FormatResolution,
  type FormatSource,
} from './format.js';
import type { ThemeResolver, ThemeUse } from './theme.js';

export type ParagraphDetail = 'direct' | 'effective' | 'full';

export interface ParagraphIndent {
  leftPt?: number;
  rightPt?: number;
  firstLinePt?: number;
  hangingPt?: number;
  startPt?: number;
  endPt?: number;
  leftChars?: number;
  rightChars?: number;
  firstLineChars?: number;
  hangingChars?: number;
  startChars?: number;
  endChars?: number;
}

export interface ParagraphSpacing {
  beforePt?: number;
  afterPt?: number;
  beforeLines?: number;
  afterLines?: number;
  beforeAutospacing?: boolean;
  afterAutospacing?: boolean;
  /** 原始 w:spacing/@w:line（auto 为 1/240 行，exact/atLeast 为 twips）。 */
  line?: number;
  lineRule?: string;
  /** lineRule=auto 时的倍数（line/240）。 */
  lineMultiple?: number;
  /** lineRule=exact/atLeast 时的磅值（line/20）。 */
  linePt?: number;
}

export interface ParagraphNumbering {
  numId?: number;
  ilvl?: number;
}

export interface ParagraphBorder {
  val?: string;
  sizePt?: number;
  spacePt?: number;
  color?: string;
}

export type ParagraphBorderSide = 'top' | 'left' | 'bottom' | 'right' | 'between' | 'bar';

export type ParagraphBorders = Partial<Record<ParagraphBorderSide, ParagraphBorder>>;

export interface ParagraphTabStop {
  positionPt: number;
  alignment: string;
  leader?: string;
}

export interface ParagraphFormat {
  align?: string;
  indent?: ParagraphIndent;
  spacing?: ParagraphSpacing;
  keepNext?: boolean;
  keepLines?: boolean;
  pageBreakBefore?: boolean;
  widowControl?: boolean;
  /** 原始 w:outlineLvl（0–9）；9 表示正文而非标题。 */
  outlineLevel?: number;
  numbering?: ParagraphNumbering;
  borders?: ParagraphBorders;
  shading?: DirectShading;
  tabs?: ParagraphTabStop[];
}

export interface ParagraphSources {
  align?: FormatSource;
  indent?: Partial<Record<keyof ParagraphIndent, FormatSource>>;
  spacing?: Partial<Record<keyof ParagraphSpacing, FormatSource>>;
  keepNext?: FormatSource;
  keepLines?: FormatSource;
  pageBreakBefore?: FormatSource;
  widowControl?: FormatSource;
  outlineLevel?: FormatSource;
  numbering?: Partial<Record<keyof ParagraphNumbering, FormatSource>>;
  borders?: Partial<Record<ParagraphBorderSide, FormatSource>>;
  shading?: { pattern?: FormatSource; fill?: FormatSource; color?: FormatSource };
  /** 生效制表位按位置升序的来源；positionPt 与 effective.tabs 一一对应。 */
  tabs?: Array<{ positionPt: number; source: FormatSource }>;
}

export interface ParagraphResolution {
  /** direct/full 输出；仅在 paragraphDetail direct/full 或样式自身定义时出现。 */
  direct?: ParagraphFormat;
  /** effective/full 输出。 */
  effective?: ParagraphFormat;
  resolution?: FormatResolution;
  warnings?: string[];
  /** full 输出。 */
  sources?: ParagraphSources;
}

const BORDER_SIDES: readonly ParagraphBorderSide[] = [
  'top',
  'left',
  'bottom',
  'right',
  'between',
  'bar',
];
const INDENT_KEYS: readonly (keyof ParagraphIndent)[] = [
  'leftPt',
  'rightPt',
  'firstLinePt',
  'hangingPt',
  'startPt',
  'endPt',
  'leftChars',
  'rightChars',
  'firstLineChars',
  'hangingChars',
  'startChars',
  'endChars',
];
const SPACING_KEYS: readonly Exclude<keyof ParagraphSpacing, 'lineMultiple' | 'linePt'>[] = [
  'beforePt',
  'afterPt',
  'beforeLines',
  'afterLines',
  'beforeAutospacing',
  'afterAutospacing',
  'line',
  'lineRule',
];

function childByLocal(node: XmlNodeLike, local: string): XmlNodeLike | undefined {
  return childEls(node).find((e) => nsOf(e) === W_NS && localOf(e) === local);
}

function nonEmptyAttr(node: XmlNodeLike, name: string): string | undefined {
  const value = attr(node, name);
  return value !== undefined && value.trim() !== '' ? value : undefined;
}

function parseOnOffValue(value: string | undefined): boolean | undefined {
  if (value === undefined) return undefined;
  const normalized = value.trim().toLowerCase();
  if (normalized === '1' || normalized === 'true' || normalized === 'on') return true;
  if (normalized === '0' || normalized === 'false' || normalized === 'off') return false;
  return undefined;
}

function onOffElement(node: XmlNodeLike): boolean | undefined {
  const value = attr(node, 'val');
  if (value === undefined) return true;
  return parseOnOffValue(value);
}

function signedInt(value: string | undefined): number | undefined {
  if (value === undefined) return undefined;
  const raw = value.trim();
  if (!/^[+-]?[0-9]+$/.test(raw)) return undefined;
  const n = Number(raw);
  if (!Number.isSafeInteger(n)) return undefined;
  return n === 0 ? 0 : n;
}

function nonNegativeInt(value: string | undefined): number | undefined {
  if (value === undefined) return undefined;
  const raw = value.trim();
  if (!/^[0-9]+$/.test(raw)) return undefined;
  const n = Number(raw);
  if (!Number.isSafeInteger(n)) return undefined;
  return n;
}

function twipsPt(value: string | undefined): number | undefined {
  const n = signedInt(value);
  return n === undefined ? undefined : n / 20;
}

function hundredths(value: string | undefined): number | undefined {
  const n = signedInt(value);
  return n === undefined ? undefined : n / 100;
}

function nonNegativeDecimal(value: string | undefined): number | undefined {
  if (value === undefined) return undefined;
  const raw = value.trim();
  if (!/^[0-9]+(\.[0-9]+)?$/.test(raw)) return undefined;
  const n = Number(raw);
  return Number.isFinite(n) ? n : undefined;
}

interface ColorThemeRef {
  ref: string;
  tint?: string;
  shade?: string;
}

function colorThemeRef(
  node: XmlNodeLike,
  base: string,
  tintName: string,
  shadeName: string,
): ColorThemeRef | undefined {
  const baseValue = attr(node, base);
  const tint = attr(node, tintName);
  const shade = attr(node, shadeName);
  if (baseValue !== undefined) {
    if (baseValue.trim().toLowerCase() === 'none') return undefined;
    const result: ColorThemeRef = { ref: baseValue };
    if (tint !== undefined) result.tint = tint;
    if (shade !== undefined) result.shade = shade;
    return result;
  }
  if (tint !== undefined) {
    const result: ColorThemeRef = { ref: tintName, tint };
    if (shade !== undefined) result.shade = shade;
    return result;
  }
  if (shade !== undefined) return { ref: shadeName, shade };
  return undefined;
}

function withTheme(source: FormatSource, theme: ThemeUse): FormatSource {
  return { ...source, theme };
}

function parseIndent(node: XmlNodeLike): ParagraphIndent | undefined {
  const out: ParagraphIndent = {};
  const setPt = (attrName: string, key: keyof ParagraphIndent): void => {
    const value = twipsPt(attr(node, attrName));
    if (value !== undefined) out[key] = value;
  };
  const setChars = (attrName: string, key: keyof ParagraphIndent): void => {
    const value = hundredths(attr(node, attrName));
    if (value !== undefined) out[key] = value;
  };
  setPt('left', 'leftPt');
  setPt('right', 'rightPt');
  setPt('firstLine', 'firstLinePt');
  setPt('hanging', 'hangingPt');
  setPt('start', 'startPt');
  setPt('end', 'endPt');
  setChars('leftChars', 'leftChars');
  setChars('rightChars', 'rightChars');
  setChars('firstLineChars', 'firstLineChars');
  setChars('hangingChars', 'hangingChars');
  setChars('startChars', 'startChars');
  setChars('endChars', 'endChars');
  return Object.keys(out).length > 0 ? out : undefined;
}

function parseSpacing(node: XmlNodeLike): ParagraphSpacing | undefined {
  const out: ParagraphSpacing = {};
  const before = twipsPt(attr(node, 'before'));
  if (before !== undefined) out.beforePt = before;
  const after = twipsPt(attr(node, 'after'));
  if (after !== undefined) out.afterPt = after;
  const beforeLines = hundredths(attr(node, 'beforeLines'));
  if (beforeLines !== undefined) out.beforeLines = beforeLines;
  const afterLines = hundredths(attr(node, 'afterLines'));
  if (afterLines !== undefined) out.afterLines = afterLines;
  const beforeAuto = parseOnOffValue(attr(node, 'beforeAutospacing'));
  if (beforeAuto !== undefined) out.beforeAutospacing = beforeAuto;
  const afterAuto = parseOnOffValue(attr(node, 'afterAutospacing'));
  if (afterAuto !== undefined) out.afterAutospacing = afterAuto;
  const line = signedInt(attr(node, 'line'));
  if (line !== undefined) out.line = line;
  const lineRule = nonEmptyAttr(node, 'lineRule');
  if (lineRule !== undefined) out.lineRule = lineRule;
  return Object.keys(out).length > 0 ? out : undefined;
}

function parseBorder(node: XmlNodeLike): ParagraphBorder | undefined {
  const out: ParagraphBorder = {};
  const val = nonEmptyAttr(node, 'val');
  if (val !== undefined) out.val = val;
  const sz = nonNegativeInt(attr(node, 'sz'));
  if (sz !== undefined) out.sizePt = sz / 8;
  const space = nonNegativeDecimal(attr(node, 'space'));
  if (space !== undefined) out.spacePt = space;
  const color = normalizeColor(attr(node, 'color'));
  if (color !== undefined) out.color = color;
  return Object.keys(out).length > 0 ? out : undefined;
}

function parseBorders(node: XmlNodeLike): ParagraphBorders | undefined {
  const out: ParagraphBorders = {};
  for (const side of BORDER_SIDES) {
    const sideNode = childByLocal(node, side);
    if (!sideNode) continue;
    if (out[side] !== undefined) continue;
    const border = parseBorder(sideNode);
    if (border !== undefined) out[side] = border;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

function parseShading(node: XmlNodeLike): DirectShading | undefined {
  const out: DirectShading = {};
  const pattern = nonEmptyAttr(node, 'val');
  if (pattern !== undefined) out.pattern = pattern;
  const fill = normalizeColor(attr(node, 'fill'));
  if (fill !== undefined) out.fill = fill;
  const color = normalizeColor(attr(node, 'color'));
  if (color !== undefined) out.color = color;
  return Object.keys(out).length > 0 ? out : undefined;
}

function parseTabs(node: XmlNodeLike): ParagraphTabStop[] | undefined {
  const out: ParagraphTabStop[] = [];
  for (const tab of childEls(node)) {
    if (nsOf(tab) !== W_NS || localOf(tab) !== 'tab') continue;
    const alignment = nonEmptyAttr(tab, 'val');
    const pos = signedInt(attr(tab, 'pos'));
    if (alignment === undefined || pos === undefined) continue;
    const stop: ParagraphTabStop = { positionPt: pos / 20, alignment };
    const leader = nonEmptyAttr(tab, 'leader');
    if (leader !== undefined) stop.leader = leader;
    out.push(stop);
  }
  return out.length > 0 ? out : undefined;
}

function parseNumbering(node: XmlNodeLike): ParagraphNumbering | undefined {
  const out: ParagraphNumbering = {};
  const numIdNode = childByLocal(node, 'numId');
  if (numIdNode) {
    const numId = nonNegativeInt(attr(numIdNode, 'val'));
    if (numId !== undefined) out.numId = numId;
  }
  const ilvlNode = childByLocal(node, 'ilvl');
  if (ilvlNode) {
    const ilvl = nonNegativeInt(attr(ilvlNode, 'val'));
    if (ilvl !== undefined && ilvl <= 8) out.ilvl = ilvl;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

/** 只读取段落自身的显式 w:pPr 属性；未显式声明的字段缺省。 */
export function readParagraphFormat(pPr: XmlNodeLike | undefined): ParagraphFormat {
  const out: ParagraphFormat = {};
  if (!pPr || nsOf(pPr) !== W_NS || localOf(pPr) !== 'pPr') return out;
  const handled = new Set<string>();
  for (const e of childEls(pPr)) {
    if (nsOf(e) !== W_NS) continue;
    const local = localOf(e);
    if (handled.has(local)) continue;
    switch (local) {
      case 'jc': {
        handled.add(local);
        const value = nonEmptyAttr(e, 'val');
        if (value !== undefined) out.align = value;
        break;
      }
      case 'ind': {
        handled.add(local);
        const indent = parseIndent(e);
        if (indent !== undefined) out.indent = indent;
        break;
      }
      case 'spacing': {
        handled.add(local);
        const spacing = parseSpacing(e);
        if (spacing !== undefined) out.spacing = spacing;
        break;
      }
      case 'keepNext':
      case 'keepLines':
      case 'pageBreakBefore':
      case 'widowControl': {
        handled.add(local);
        const value = onOffElement(e);
        if (value !== undefined) out[local] = value;
        break;
      }
      case 'outlineLvl': {
        handled.add(local);
        const value = nonNegativeInt(attr(e, 'val'));
        if (value !== undefined && value <= 9) out.outlineLevel = value;
        break;
      }
      case 'numPr': {
        handled.add(local);
        const numbering = parseNumbering(e);
        if (numbering !== undefined) out.numbering = numbering;
        break;
      }
      case 'pBdr': {
        handled.add(local);
        const borders = parseBorders(e);
        if (borders !== undefined) out.borders = borders;
        break;
      }
      case 'shd': {
        handled.add(local);
        const shading = parseShading(e);
        if (shading !== undefined) out.shading = shading;
        break;
      }
      case 'tabs': {
        handled.add(local);
        const tabs = parseTabs(e);
        if (tabs !== undefined) out.tabs = tabs;
        break;
      }
      default:
        break;
    }
  }
  return out;
}

/** 直接 w:outlineLvl；9 为合法正文值。 */
export function readDirectOutlineLevel(pPr: XmlNodeLike | undefined): number | undefined {
  if (!pPr || nsOf(pPr) !== W_NS || localOf(pPr) !== 'pPr') return undefined;
  const node = childByLocal(pPr, 'outlineLvl');
  if (!node) return undefined;
  const value = nonNegativeInt(attr(node, 'val'));
  return value !== undefined && value <= 9 ? value : undefined;
}

function applySpacingDerived(
  spacing: ParagraphSpacing,
  sources: Partial<Record<keyof ParagraphSpacing, FormatSource>>,
): void {
  if (spacing.line === undefined || spacing.lineRule === undefined) return;
  const rule = spacing.lineRule.trim().toLowerCase();
  if (rule === 'auto') {
    spacing.lineMultiple = spacing.line / 240;
  } else if (rule === 'exact' || rule === 'atleast') {
    spacing.linePt = spacing.line / 20;
  }
  const lineSource = sources.line;
  if (lineSource !== undefined) {
    if (spacing.lineMultiple !== undefined) sources.lineMultiple = lineSource;
    if (spacing.linePt !== undefined) sources.linePt = lineSource;
  }
}

/** 合并单个段落属性层的读取器；与 FormatMerger 一致地记录逐字段来源与主题诊断。 */
export class ParagraphFormatMerger {
  private readonly effective: ParagraphFormat = {};
  private readonly sources: ParagraphSources = {};
  private readonly indent: ParagraphIndent = {};
  private readonly indentSources: Partial<Record<keyof ParagraphIndent, FormatSource>> = {};
  private readonly spacing: ParagraphSpacing = {};
  private readonly spacingSources: Partial<Record<keyof ParagraphSpacing, FormatSource>> = {};
  private readonly numbering: ParagraphNumbering = {};
  private readonly numberingSources: Partial<Record<keyof ParagraphNumbering, FormatSource>> = {};
  private readonly borders: ParagraphBorders = {};
  private readonly borderSources: Partial<Record<ParagraphBorderSide, FormatSource>> = {};
  private shadingPattern: string | undefined;
  private shadingFill: string | undefined;
  private shadingColor: string | undefined;
  private shadingPatternSource: FormatSource | undefined;
  private shadingFillSource: FormatSource | undefined;
  private shadingColorSource: FormatSource | undefined;
  private readonly tabs = new Map<number, { stop: ParagraphTabStop; source: FormatSource }>();
  private readonly themeUnknown = new Map<string, string>();

  constructor(
    private readonly warnings: Set<string>,
    private readonly theme: ThemeResolver,
  ) {}

  private clearThemeUnknown(field: string): void {
    this.themeUnknown.delete(field);
  }

  private markThemeUnknown(field: string, reason: string): void {
    this.themeUnknown.set(field, reason);
  }

  private applyIndent(indent: ParagraphIndent | undefined, source: FormatSource): void {
    if (indent === undefined) return;
    const hasFirst = indent.firstLinePt !== undefined || indent.firstLineChars !== undefined;
    const hasHang = indent.hangingPt !== undefined || indent.hangingChars !== undefined;
    if (hasHang) {
      // 同一层或跨层同时出现首行/悬挂时，悬挂覆盖首行；直接格式仍由 readDirectParagraphFormat 完整保留。
      delete this.indent.firstLinePt;
      delete this.indent.firstLineChars;
      delete this.indentSources.firstLinePt;
      delete this.indentSources.firstLineChars;
    } else if (hasFirst) {
      delete this.indent.hangingPt;
      delete this.indent.hangingChars;
      delete this.indentSources.hangingPt;
      delete this.indentSources.hangingChars;
    }
    // left/start 与 right/end twips 是同一逻辑属性的两种写法：高层声明一方时清除低层另一方。
    if (indent.startPt !== undefined && indent.leftPt === undefined) {
      delete this.indent.leftPt;
      delete this.indentSources.leftPt;
    } else if (indent.leftPt !== undefined && indent.startPt === undefined) {
      delete this.indent.startPt;
      delete this.indentSources.startPt;
    }
    if (indent.endPt !== undefined && indent.rightPt === undefined) {
      delete this.indent.rightPt;
      delete this.indentSources.rightPt;
    } else if (indent.rightPt !== undefined && indent.endPt === undefined) {
      delete this.indent.endPt;
      delete this.indentSources.endPt;
    }
    if (indent.startChars !== undefined && indent.leftChars === undefined) {
      delete this.indent.leftChars;
      delete this.indentSources.leftChars;
    } else if (indent.leftChars !== undefined && indent.startChars === undefined) {
      delete this.indent.startChars;
      delete this.indentSources.startChars;
    }
    if (indent.endChars !== undefined && indent.rightChars === undefined) {
      delete this.indent.rightChars;
      delete this.indentSources.rightChars;
    } else if (indent.rightChars !== undefined && indent.endChars === undefined) {
      delete this.indent.endChars;
      delete this.indentSources.endChars;
    }
    for (const key of INDENT_KEYS) {
      if (hasHang && (key === 'firstLinePt' || key === 'firstLineChars')) continue;
      if (!hasHang && hasFirst && (key === 'hangingPt' || key === 'hangingChars')) continue;
      const value = indent[key];
      if (value === undefined) continue;
      this.indent[key] = value;
      this.indentSources[key] = source;
    }
  }

  private applyBorders(
    pPr: XmlNodeLike,
    borders: ParagraphBorders | undefined,
    source: FormatSource,
  ): void {
    if (borders === undefined) return;
    const pBdr = childByLocal(pPr, 'pBdr');
    for (const side of BORDER_SIDES) {
      const parsed = borders[side];
      if (parsed === undefined) continue;
      const sideNode = pBdr ? childByLocal(pBdr, side) : undefined;
      let border: ParagraphBorder = { ...parsed };
      let sideSource = source;
      this.clearThemeUnknown(`borders.${side}.color`);
      if (sideNode) {
        const ref = colorThemeRef(sideNode, 'themeColor', 'themeTint', 'themeShade');
        if (ref !== undefined) {
          const resolved = this.theme.resolveColor(ref.ref, ref.tint, ref.shade);
          if (resolved.ok) {
            border.color = resolved.value;
            sideSource = withTheme(source, resolved.theme);
            this.clearThemeUnknown(`borders.${side}.color`);
          } else {
            delete border.color;
            this.markThemeUnknown(`borders.${side}.color`, resolved.reason);
          }
        }
      }
      this.borders[side] = border;
      this.borderSources[side] = sideSource;
    }
  }

  private applyShading(
    pPr: XmlNodeLike,
    parsed: DirectShading | undefined,
    source: FormatSource,
  ): void {
    const shd = childByLocal(pPr, 'shd');
    if (!shd) return;
    const pattern = parsed?.pattern;
    let disabled = false;
    if (pattern !== undefined) {
      this.shadingPattern = pattern;
      this.shadingPatternSource = source;
      if (pattern.trim().toLowerCase() === 'nil') {
        disabled = true;
        this.shadingFill = undefined;
        this.shadingColor = undefined;
        this.shadingFillSource = undefined;
        this.shadingColorSource = undefined;
        this.clearThemeUnknown('shading.fill');
        this.clearThemeUnknown('shading.color');
      }
    }
    if (disabled) return;
    if (parsed?.fill !== undefined) {
      this.shadingFill = parsed.fill;
      this.shadingFillSource = source;
      this.clearThemeUnknown('shading.fill');
    }
    if (parsed?.color !== undefined) {
      this.shadingColor = parsed.color;
      this.shadingColorSource = source;
      this.clearThemeUnknown('shading.color');
    }
    const fillRef = colorThemeRef(shd, 'themeFill', 'themeFillTint', 'themeFillShade');
    if (fillRef !== undefined) {
      const resolved = this.theme.resolveColor(fillRef.ref, fillRef.tint, fillRef.shade);
      if (resolved.ok) {
        this.shadingFill = resolved.value;
        this.shadingFillSource = withTheme(source, resolved.theme);
        this.clearThemeUnknown('shading.fill');
      } else {
        this.markThemeUnknown('shading.fill', resolved.reason);
        this.shadingFill = undefined;
        this.shadingFillSource = undefined;
      }
    }
    const colorRef = colorThemeRef(shd, 'themeColor', 'themeTint', 'themeShade');
    if (colorRef !== undefined) {
      const resolved = this.theme.resolveColor(colorRef.ref, colorRef.tint, colorRef.shade);
      if (resolved.ok) {
        this.shadingColor = resolved.value;
        this.shadingColorSource = withTheme(source, resolved.theme);
        this.clearThemeUnknown('shading.color');
      } else {
        this.markThemeUnknown('shading.color', resolved.reason);
        this.shadingColor = undefined;
        this.shadingColorSource = undefined;
      }
    }
  }

  apply(pPr: XmlNodeLike | undefined, source: FormatSource): void {
    if (!pPr) return;
    const format = readParagraphFormat(pPr);
    if (format.align !== undefined) {
      this.effective.align = format.align;
      this.sources.align = source;
    }
    this.applyIndent(format.indent, source);
    if (format.spacing !== undefined) {
      for (const key of SPACING_KEYS) {
        const value = format.spacing[key];
        if (value === undefined) continue;
        (this.spacing as Record<string, unknown>)[key] = value;
        this.spacingSources[key] = source;
      }
    }
    for (const key of ['keepNext', 'keepLines', 'pageBreakBefore', 'widowControl'] as const) {
      const value = format[key];
      if (value === undefined) continue;
      this.effective[key] = value;
      this.sources[key] = source;
    }
    if (format.outlineLevel !== undefined) {
      this.effective.outlineLevel = format.outlineLevel;
      this.sources.outlineLevel = source;
    }
    if (format.numbering !== undefined) {
      const { numId, ilvl } = format.numbering;
      // 样式可指定编号实例，但样式的级别应从抽象编号的 pStyle 映射取得。
      if (numId !== undefined) {
        this.numbering.numId = numId;
        this.numberingSources.numId = source;
      }
      if (source.kind === 'direct' && ilvl !== undefined) {
        this.numbering.ilvl = ilvl;
        this.numberingSources.ilvl = source;
      }
    }
    this.applyBorders(pPr, format.borders, source);
    this.applyShading(pPr, format.shading, source);
    if (format.tabs !== undefined) {
      for (const stop of format.tabs) {
        const key = stop.positionPt === 0 ? 0 : stop.positionPt;
        if (stop.alignment.trim().toLowerCase() === 'clear') {
          this.tabs.delete(key);
        } else {
          this.tabs.set(key, { stop, source });
        }
      }
    }
  }

  finish(): { effective: ParagraphFormat; sources: ParagraphSources } {
    const effective = this.effective;
    const sources = this.sources;
    if (Object.keys(this.indent).length > 0) {
      effective.indent = this.indent;
      if (Object.keys(this.indentSources).length > 0) sources.indent = this.indentSources;
    }
    if (Object.keys(this.spacing).length > 0) {
      applySpacingDerived(this.spacing, this.spacingSources);
      effective.spacing = this.spacing;
      if (Object.keys(this.spacingSources).length > 0) sources.spacing = this.spacingSources;
    }
    if (this.numbering.numId || this.numbering.ilvl !== undefined) {
      this.warnings.add('numbering-not-resolved');
    }
    if (!this.numbering.numId) {
      // 0 取消编号；没有实例的孤立层级也不能当成实际编号。
      delete this.numbering.ilvl;
      delete this.numberingSources.ilvl;
    }
    if (Object.keys(this.numbering).length > 0) {
      effective.numbering = this.numbering;
      if (Object.keys(this.numberingSources).length > 0) sources.numbering = this.numberingSources;
    }
    if (Object.keys(this.borders).length > 0) {
      effective.borders = this.borders;
      if (Object.keys(this.borderSources).length > 0) sources.borders = this.borderSources;
    }
    const shading: DirectShading = {};
    const shadingSources: { pattern?: FormatSource; fill?: FormatSource; color?: FormatSource } =
      {};
    if (this.shadingPattern !== undefined) {
      shading.pattern = this.shadingPattern;
      if (this.shadingPatternSource) shadingSources.pattern = this.shadingPatternSource;
    }
    if (this.shadingFill !== undefined && !this.themeUnknown.has('shading.fill')) {
      shading.fill = this.shadingFill;
      if (this.shadingFillSource) shadingSources.fill = this.shadingFillSource;
    }
    if (this.shadingColor !== undefined && !this.themeUnknown.has('shading.color')) {
      shading.color = this.shadingColor;
      if (this.shadingColorSource) shadingSources.color = this.shadingColorSource;
    }
    if (Object.keys(shading).length > 0) {
      effective.shading = shading;
      if (Object.keys(shadingSources).length > 0) sources.shading = shadingSources;
    }
    if (this.tabs.size > 0) {
      const stops = [...this.tabs.entries()].sort((a, b) => a[0] - b[0]);
      effective.tabs = stops.map(([, entry]) => ({ ...entry.stop }));
      sources.tabs = stops.map(([positionPt, entry]) => ({ positionPt, source: entry.source }));
    }
    if (this.themeUnknown.size > 0) {
      this.warnings.add('theme-not-resolved');
      for (const field of [...this.themeUnknown.keys()].sort()) {
        this.warnings.add(`theme-not-resolved:${field}:${this.themeUnknown.get(field)}`);
      }
    }
    return { effective, sources };
  }
}

/** 直接读取并完成行距派生字段；供严格 direct 模式使用。 */
export function readDirectParagraphFormat(pPr: XmlNodeLike | undefined): ParagraphFormat {
  const format = readParagraphFormat(pPr);
  if (format.spacing !== undefined) {
    const sources: Partial<Record<keyof ParagraphSpacing, FormatSource>> = {};
    applySpacingDerived(format.spacing, sources);
  }
  return format;
}
