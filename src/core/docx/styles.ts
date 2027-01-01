/**
 * DOCX 基础样式继承（w:styles / docDefaults / 段落样式 / 字符样式）。
 *
 * - 只继承显式声明的属性：docDefaults → 段落样式 basedOn 链（基→派生）→ 字符样式链
 *   （基→派生）→ run 直接格式；缺失值不猜测，不补 Word 隐式默认值。
 * - 开关属性（bold/italic/strike/boldCs/italicCs）在样式链中按 OOXML toggle 语义
 *   处理：显式 true 反转继承值，显式 false 不切换；文档默认值与直接格式为明确赋值。
 *   `doubleStrike`（dstrike）不是 toggle，所有来源的 true/false 都直接赋值。
 * - 字体按 ascii/hAnsi/eastAsia/cs 分槽继承；显式 auto/none/nil 作为有效值保留并覆盖
 *   低优先级声明。
 * - 主题字体/主题颜色按已解析的主题与 settings 解析（见 theme.ts）；仍无法解析的字段
 *   不输出且标 partial，绝不把同层 fallback 当作有效值；带 tblStyle 的表格条件格式不计算。
 *   缺失/异常/重复/循环/超深的样式链有界降级，不抛出读取错误。
 * - 不读取磁盘或解压 ZIP；样式部件由 indexDocx 在已读取的 ZIP 与安全关系中提供。
 */
import { W_NS, attr, childEls, localOf, nsOf, type XmlNodeLike } from './xml.js';
import {
  readRunFormat,
  type DirectFormat,
  type FormatResolution,
  type FormatSource,
  type FormatSources,
  type SegmentFormat,
} from './format.js';
import { createThemeResolver, type ThemeResolver, type ThemeUse } from './theme.js';

export const MAX_STYLE_DEPTH = 32;

export type StylesPartState = 'ok' | 'missing' | 'invalid';

export interface RunFormatContext {
  /** 段落显式 pStyle；未指定时使用默认段落样式。 */
  paragraphStyle?: string;
  /** 祖先表格带 w:tblStyle：条件格式无法计算。 */
  inStyledTable?: boolean;
  /** true 时输出 direct/characterStyle/sources（formatDetail:"full"）。 */
  full?: boolean;
}

export interface StyleResolver {
  resolveRun(rPr: XmlNodeLike | undefined, context?: RunFormatContext): SegmentFormat;
}

interface StyleDef {
  id: string;
  type: string;
  basedOn?: string;
  rPr?: XmlNodeLike;
}

interface ChainResult {
  chain: StyleDef[];
  warnings: string[];
}

type ToggleKey =
  | 'bold'
  | 'italic'
  | 'strike'
  | 'boldCs'
  | 'italicCs'
  | 'caps'
  | 'smallCaps'
  | 'hidden';
type FontKey = 'ascii' | 'hAnsi' | 'eastAsia' | 'cs';

const TOGGLE_KEYS: readonly ToggleKey[] = [
  'bold',
  'italic',
  'strike',
  'boldCs',
  'italicCs',
  'caps',
  'smallCaps',
  'hidden',
];
const FONT_KEYS: readonly FontKey[] = ['ascii', 'hAnsi', 'eastAsia', 'cs'];
const FONT_THEME_ATTRS: Record<FontKey, string> = {
  ascii: 'asciiTheme',
  hAnsi: 'hAnsiTheme',
  eastAsia: 'eastAsiaTheme',
  cs: 'cstheme',
};

function isTrueAttr(value: string | undefined): boolean {
  if (value === undefined) return false;
  const normalized = value.trim().toLowerCase();
  return normalized === '1' || normalized === 'true' || normalized === 'on';
}

function nonEmptyAttr(node: XmlNodeLike, name: string): string | undefined {
  const value = attr(node, name);
  return value !== undefined && value.trim() !== '' ? value : undefined;
}

interface ColorThemeRef {
  ref: string;
  tint?: string;
  shade?: string;
}

/**
 * 读取颜色主题引用。`themeColor`/`themeFill` 等取值为 `none` 时不是真实主题引用；
 * 基础属性缺失但 tint/shade 修饰存在时仍按主题引用处理（不泄漏 fallback）。
 */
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
    // 显式空白引用也是无效引用：返回空 token，由主题解析报 partial，不能退回 fallback。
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

/** 字体主题引用；`none` 不是真实主题引用。 */
function fontThemeRef(node: XmlNodeLike, name: string): string | undefined {
  const value = attr(node, name);
  if (value === undefined) return undefined;
  // 与颜色一致，显式空白字体主题引用按无效引用处理，不能退回同层/低优先级字体。
  return value.trim().toLowerCase() === 'none' ? undefined : value;
}

function withTheme(source: FormatSource, theme: ThemeUse): FormatSource {
  return { ...source, theme };
}

function childByLocal(node: XmlNodeLike, local: string): XmlNodeLike | undefined {
  return childEls(node).find((e) => nsOf(e) === W_NS && localOf(e) === local);
}

/** 单个 run 的样式合并器；只记录显式声明，并把逐字段来源写回 sources。 */
class FormatMerger {
  readonly effective: DirectFormat = {};
  readonly sources: FormatSources = {};
  private readonly toggles: Partial<Record<ToggleKey, boolean>> = {};
  private readonly toggleSources: Partial<Record<ToggleKey, FormatSource>> = {};
  private readonly fonts: Partial<Record<FontKey, string>> = {};
  private readonly fontSources: NonNullable<FormatSources['fonts']> = {};
  private underlineStyle: string | undefined;
  private underlineColor: string | undefined;
  private underlineStyleSource: FormatSource | undefined;
  private underlineColorSource: FormatSource | undefined;
  private shadingPattern: string | undefined;
  private shadingFill: string | undefined;
  private shadingColor: string | undefined;
  private shadingPatternSource: FormatSource | undefined;
  private shadingFillSource: FormatSource | undefined;
  private shadingColorSource: FormatSource | undefined;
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

  applyRPr(rPr: XmlNodeLike | undefined, source: FormatSource, precomputed?: DirectFormat): void {
    if (!rPr) return;
    const fields = precomputed ?? readRunFormat(rPr).direct ?? {};
    const styleSource = source.kind === 'paragraphStyle' || source.kind === 'characterStyle';
    for (const key of TOGGLE_KEYS) {
      const value = fields[key];
      if (value === undefined) continue;
      if (styleSource) {
        // 样式中的开关属性为 toggle：true 反转、false 不切换。
        if (value === true) {
          this.toggles[key] = !(this.toggles[key] ?? false);
          this.toggleSources[key] = source;
        }
      } else {
        // 文档默认值与直接格式为明确赋值。
        this.toggles[key] = value;
        this.toggleSources[key] = source;
      }
    }
    if (fields.color !== undefined) {
      this.effective.color = fields.color;
      this.sources.color = source;
      this.clearThemeUnknown('color');
    }
    if (fields.doubleStrike !== undefined) {
      this.effective.doubleStrike = fields.doubleStrike;
      this.sources.doubleStrike = source;
    }
    if (fields.highlight !== undefined) {
      this.effective.highlight = fields.highlight;
      this.sources.highlight = source;
    }
    if (fields.verticalAlign !== undefined) {
      this.effective.verticalAlign = fields.verticalAlign;
      this.sources.verticalAlign = source;
    }
    if (fields.fontSizePt !== undefined) {
      this.effective.fontSizePt = fields.fontSizePt;
      this.sources.fontSizePt = source;
    }
    if (fields.fontSizeCsPt !== undefined) {
      this.effective.fontSizeCsPt = fields.fontSizeCsPt;
      this.sources.fontSizeCsPt = source;
    }
    if (fields.spacingPt !== undefined) {
      this.effective.spacingPt = fields.spacingPt;
      this.sources.spacingPt = source;
    }
    if (fields.scalePercent !== undefined) {
      this.effective.scalePercent = fields.scalePercent;
      this.sources.scalePercent = source;
    }
    if (fields.fonts !== undefined) {
      for (const key of FONT_KEYS) {
        const value = fields.fonts[key];
        if (value === undefined) continue;
        this.fonts[key] = value;
        this.fontSources[key] = source;
        this.clearThemeUnknown(`fonts.${key}`);
      }
    }
    if (fields.underline !== undefined) {
      const underline = fields.underline;
      const disabled = underline.style?.trim().toLowerCase() === 'none';
      if (underline.style !== undefined) {
        this.underlineStyle = underline.style;
        this.underlineStyleSource = source;
        // 显式 none 表示关闭下划线，同时清除低优先级颜色。
        if (disabled) {
          this.underlineColor = undefined;
          this.underlineColorSource = undefined;
          this.clearThemeUnknown('underline.color');
        }
      }
      if (!disabled && underline.color !== undefined) {
        this.underlineColor = underline.color;
        this.underlineColorSource = source;
        this.clearThemeUnknown('underline.color');
      }
    }
    if (fields.shading !== undefined) {
      const shading = fields.shading;
      const disabled = shading.pattern?.trim().toLowerCase() === 'nil';
      if (shading.pattern !== undefined) {
        this.shadingPattern = shading.pattern;
        this.shadingPatternSource = source;
        // 显式 nil 表示无底纹，同时清除低优先级填充/前景色。
        if (disabled) {
          this.shadingFill = undefined;
          this.shadingColor = undefined;
          this.shadingFillSource = undefined;
          this.shadingColorSource = undefined;
          this.clearThemeUnknown('shading.fill');
          this.clearThemeUnknown('shading.color');
        }
      }
      if (!disabled && shading.fill !== undefined) {
        this.shadingFill = shading.fill;
        this.shadingFillSource = source;
        this.clearThemeUnknown('shading.fill');
      }
      if (!disabled && shading.color !== undefined) {
        this.shadingColor = shading.color;
        this.shadingColorSource = source;
        this.clearThemeUnknown('shading.color');
      }
    }
    this.applyThemeRefs(rPr, source);
  }

  /**
   * 按主题解析 rPr 中的真实主题引用：成功则覆盖同层/低优先级 fallback，
   * 失败则擦除具体值并记录可定位诊断原因（保留供 finish 输出）。
   */
  private applyThemeRefs(rPr: XmlNodeLike, source: FormatSource): void {
    for (const e of childEls(rPr)) {
      if (nsOf(e) !== W_NS) continue;
      const local = localOf(e);
      if (local === 'rFonts') {
        for (const key of FONT_KEYS) {
          const ref = fontThemeRef(e, FONT_THEME_ATTRS[key]);
          if (ref === undefined) continue;
          const resolved = this.theme.resolveFont(key, ref);
          if (resolved.ok) {
            this.fonts[key] = resolved.value;
            this.fontSources[key] = withTheme(source, resolved.theme);
            this.clearThemeUnknown(`fonts.${key}`);
          } else {
            this.markThemeUnknown(`fonts.${key}`, resolved.reason);
            delete this.fonts[key];
            delete this.fontSources[key];
          }
        }
      } else if (local === 'color') {
        const ref = colorThemeRef(e, 'themeColor', 'themeTint', 'themeShade');
        if (ref === undefined) continue;
        const resolved = this.theme.resolveColor(ref.ref, ref.tint, ref.shade);
        if (resolved.ok) {
          this.effective.color = resolved.value;
          this.sources.color = withTheme(source, resolved.theme);
          this.clearThemeUnknown('color');
        } else {
          this.markThemeUnknown('color', resolved.reason);
          delete this.effective.color;
          delete this.sources.color;
        }
      } else if (local === 'u') {
        if ((nonEmptyAttr(e, 'val')?.trim().toLowerCase() ?? '') === 'none') continue;
        const ref = colorThemeRef(e, 'themeColor', 'themeTint', 'themeShade');
        if (ref === undefined) continue;
        const resolved = this.theme.resolveColor(ref.ref, ref.tint, ref.shade);
        if (resolved.ok) {
          this.underlineColor = resolved.value;
          this.underlineColorSource = withTheme(source, resolved.theme);
          this.clearThemeUnknown('underline.color');
        } else {
          this.markThemeUnknown('underline.color', resolved.reason);
          this.underlineColor = undefined;
          this.underlineColorSource = undefined;
        }
      } else if (local === 'shd') {
        if ((nonEmptyAttr(e, 'val')?.trim().toLowerCase() ?? '') === 'nil') continue;
        const fillRef = colorThemeRef(e, 'themeFill', 'themeFillTint', 'themeFillShade');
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
        const colorRef = colorThemeRef(e, 'themeColor', 'themeTint', 'themeShade');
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
    }
  }

  finish(): { effective: DirectFormat; sources: FormatSources } {
    for (const key of TOGGLE_KEYS) {
      const value = this.toggles[key];
      if (value === undefined) continue;
      this.effective[key] = value;
      const source = this.toggleSources[key];
      if (source) this.sources[key] = source;
    }
    const fonts: Partial<Record<FontKey, string>> = {};
    const fontSources: NonNullable<FormatSources['fonts']> = {};
    for (const key of FONT_KEYS) {
      if (this.themeUnknown.has(`fonts.${key}`)) continue;
      const value = this.fonts[key];
      if (value === undefined) continue;
      fonts[key] = value;
      const source = this.fontSources?.[key];
      if (source) fontSources[key] = source;
    }
    if (Object.keys(fonts).length > 0) {
      this.effective.fonts = fonts;
      this.sources.fonts = fontSources;
    }
    const underline: { style?: string; color?: string } = {};
    const underlineSources: { style?: FormatSource; color?: FormatSource } = {};
    if (this.underlineStyle !== undefined) {
      underline.style = this.underlineStyle;
      if (this.underlineStyleSource) underlineSources.style = this.underlineStyleSource;
    }
    if (this.underlineColor !== undefined && !this.themeUnknown.has('underline.color')) {
      underline.color = this.underlineColor;
      if (this.underlineColorSource) underlineSources.color = this.underlineColorSource;
    }
    if (Object.keys(underline).length > 0) {
      this.effective.underline = underline;
      this.sources.underline = underlineSources;
    }
    const shading: { pattern?: string; fill?: string; color?: string } = {};
    const shadingSources: {
      pattern?: FormatSource;
      fill?: FormatSource;
      color?: FormatSource;
    } = {};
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
      this.effective.shading = shading;
      this.sources.shading = shadingSources;
    }
    if (this.themeUnknown.has('color')) {
      delete this.effective.color;
      delete this.sources.color;
    }
    if (this.themeUnknown.size > 0) {
      this.warnings.add('theme-not-resolved');
      for (const field of [...this.themeUnknown.keys()].sort()) {
        this.warnings.add(`theme-not-resolved:${field}:${this.themeUnknown.get(field)}`);
      }
    }
    if (this.effective.caps === true && this.effective.smallCaps === true) {
      // caps 与 smallCaps 互斥：保留 direct 原始值，有效值及来源一并省略并告警。
      delete this.effective.caps;
      delete this.effective.smallCaps;
      delete this.sources.caps;
      delete this.sources.smallCaps;
      this.warnings.add('caps-smallcaps-conflict');
    }
    return { effective: this.effective, sources: this.sources };
  }
}

class DocxStyleResolver implements StyleResolver {
  private readonly baseWarnings: string[] = [];
  private readonly styles = new Map<string, StyleDef>();
  private readonly defaults = new Map<string, string>();
  private readonly chainCache = new Map<string, ChainResult>();
  private readonly duplicateIds = new Set<string>();
  private docDefaultsRPr: XmlNodeLike | undefined;
  private readonly theme: ThemeResolver;

  constructor(
    root: XmlNodeLike | undefined,
    state: StylesPartState,
    theme: ThemeResolver = createThemeResolver(undefined, 'missing'),
  ) {
    this.theme = theme;
    if (state === 'missing') {
      this.baseWarnings.push('styles-part-missing');
      return;
    }
    if (state === 'invalid' || !root || nsOf(root) !== W_NS || localOf(root) !== 'styles') {
      this.baseWarnings.push('styles-part-invalid');
      return;
    }
    this.parse(root);
  }

  private parse(root: XmlNodeLike): void {
    for (const child of childEls(root)) {
      if (nsOf(child) !== W_NS) continue;
      const local = localOf(child);
      if (local === 'docDefaults') {
        if (this.docDefaultsRPr !== undefined) continue;
        const rPrDefault = childByLocal(child, 'rPrDefault');
        if (rPrDefault) this.docDefaultsRPr = childByLocal(rPrDefault, 'rPr');
        continue;
      }
      if (local !== 'style') continue;
      const id = nonEmptyAttr(child, 'styleId');
      if (id === undefined) continue;
      if (this.styles.has(id)) {
        this.duplicateIds.add(id);
        continue;
      }
      // OOXML 省略 w:type 时默认为段落样式。
      const type = nonEmptyAttr(child, 'type') ?? 'paragraph';
      const def: StyleDef = { id, type };
      const basedOn = childByLocal(child, 'basedOn');
      if (basedOn) {
        const basedOnId = nonEmptyAttr(basedOn, 'val');
        if (basedOnId !== undefined) def.basedOn = basedOnId;
      }
      const rPr = childByLocal(child, 'rPr');
      if (rPr) def.rPr = rPr;
      this.styles.set(id, def);
      // 同类型多个 default 时后出现的生效。
      if (isTrueAttr(attr(child, 'default'))) this.defaults.set(type, id);
    }
  }

  /** 按 basedOn 取同类型链并缓存；循环/缺失/错类型/超深均有界截断。 */
  private resolveChain(type: string, id: string): ChainResult {
    const key = `${type}:${id}`;
    const cached = this.chainCache.get(key);
    if (cached) return cached;
    const chain: StyleDef[] = [];
    const warnings = new Set<string>();
    const seen = new Set<string>();
    let current: string | undefined = id;
    while (current !== undefined) {
      if (seen.has(current)) {
        warnings.add(`style-cycle:${id}`);
        break;
      }
      if (chain.length >= MAX_STYLE_DEPTH) {
        warnings.add(`style-chain-too-deep:${id}`);
        break;
      }
      const def = this.styles.get(current);
      if (!def) {
        warnings.add(`style-not-found:${current}`);
        break;
      }
      if (def.type !== type) {
        warnings.add(`style-invalid:${current}`);
        break;
      }
      if (this.duplicateIds.has(current)) warnings.add(`style-duplicate:${current}`);
      seen.add(current);
      chain.push(def);
      current = def.basedOn;
    }
    const result: ChainResult = { chain: chain.reverse(), warnings: [...warnings] };
    this.chainCache.set(key, result);
    return result;
  }

  private resolveChainInto(
    type: string,
    id: string | undefined,
    warnings: Set<string>,
  ): StyleDef[] {
    const target = id ?? this.defaults.get(type);
    if (target === undefined) return [];
    const result = this.resolveChain(type, target);
    for (const warning of result.warnings) warnings.add(warning);
    return result.chain;
  }

  resolveRun(rPr: XmlNodeLike | undefined, context: RunFormatContext = {}): SegmentFormat {
    const warnings = new Set(this.baseWarnings);
    const directFormat = readRunFormat(rPr);
    const direct = directFormat.direct ?? {};
    const paragraphChain = this.resolveChainInto('paragraph', context.paragraphStyle, warnings);
    const characterChain = this.resolveChainInto(
      'character',
      directFormat.characterStyle,
      warnings,
    );
    if (context.inStyledTable === true) warnings.add('table-conditional-not-resolved');
    const merger = new FormatMerger(warnings, this.theme);
    merger.applyRPr(this.docDefaultsRPr, { kind: 'documentDefaults' });
    for (const def of paragraphChain) {
      if (def.rPr) merger.applyRPr(def.rPr, { kind: 'paragraphStyle', styleId: def.id });
    }
    for (const def of characterChain) {
      if (def.rPr) merger.applyRPr(def.rPr, { kind: 'characterStyle', styleId: def.id });
    }
    merger.applyRPr(rPr, { kind: 'direct' }, direct);
    const { effective, sources } = merger.finish();
    const resolution: FormatResolution = warnings.size > 0 ? 'partial' : 'complete';
    const format: SegmentFormat = { effective, resolution };
    if (warnings.size > 0) format.warnings = [...warnings];
    if (context.full === true) {
      format.direct = direct;
      if (directFormat.characterStyle !== undefined)
        format.characterStyle = directFormat.characterStyle;
      format.sources = sources;
    }
    return format;
  }
}

export function createStyleResolver(
  stylesRoot: XmlNodeLike | undefined,
  state: StylesPartState = 'ok',
  theme?: ThemeResolver,
): StyleResolver {
  return new DocxStyleResolver(stylesRoot, state, theme);
}
