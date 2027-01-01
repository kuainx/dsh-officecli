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
 * - 主题字体/主题颜色、带 tblStyle 的表格条件格式无法在本地计算：受影响的字段不输出并
 *   标 partial；缺失/异常/重复/循环/超深的样式链有界降级，不抛出读取错误。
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

type ToggleKey = 'bold' | 'italic' | 'strike' | 'boldCs' | 'italicCs';
type FontKey = 'ascii' | 'hAnsi' | 'eastAsia' | 'cs';

const TOGGLE_KEYS: readonly ToggleKey[] = ['bold', 'italic', 'strike', 'boldCs', 'italicCs'];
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

/** `themeColor`/`themeFill` 等取值为 `none` 时不是真实主题引用。 */
function themeRef(node: XmlNodeLike, base: string, modifiers: string[]): boolean {
  const baseValue = nonEmptyAttr(node, base);
  if (baseValue !== undefined) return baseValue.trim().toLowerCase() !== 'none';
  return modifiers.some((name) => {
    const value = nonEmptyAttr(node, name);
    return value !== undefined && value.trim().toLowerCase() !== 'none';
  });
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
  private readonly fontUnknown = new Set<FontKey>();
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
  private colorUnknown = false;
  private underlineColorUnknown = false;
  private shadingFillUnknown = false;
  private shadingColorUnknown = false;

  constructor(private readonly warnings: Set<string>) {}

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
      this.colorUnknown = false;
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
    if (fields.fonts !== undefined) {
      for (const key of FONT_KEYS) {
        const value = fields.fonts[key];
        if (value === undefined) continue;
        this.fonts[key] = value;
        this.fontSources[key] = source;
        this.fontUnknown.delete(key);
      }
    }
    if (fields.underline !== undefined) {
      const underline = fields.underline;
      if (underline.style !== undefined) {
        this.underlineStyle = underline.style;
        this.underlineStyleSource = source;
        // 显式 none 表示关闭下划线，同时清除低优先级颜色。
        if (underline.style.trim().toLowerCase() === 'none') {
          this.underlineColor = undefined;
          this.underlineColorSource = undefined;
          this.underlineColorUnknown = false;
        }
      }
      if (underline.color !== undefined) {
        this.underlineColor = underline.color;
        this.underlineColorSource = source;
        this.underlineColorUnknown = false;
      }
    }
    if (fields.shading !== undefined) {
      const shading = fields.shading;
      if (shading.pattern !== undefined) {
        this.shadingPattern = shading.pattern;
        this.shadingPatternSource = source;
        // 显式 nil 表示无底纹，同时清除低优先级填充/前景色。
        if (shading.pattern.trim().toLowerCase() === 'nil') {
          this.shadingFill = undefined;
          this.shadingColor = undefined;
          this.shadingFillSource = undefined;
          this.shadingColorSource = undefined;
          this.shadingFillUnknown = false;
          this.shadingColorUnknown = false;
        }
      }
      if (shading.fill !== undefined) {
        this.shadingFill = shading.fill;
        this.shadingFillSource = source;
        this.shadingFillUnknown = false;
      }
      if (shading.color !== undefined) {
        this.shadingColor = shading.color;
        this.shadingColorSource = source;
        this.shadingColorUnknown = false;
      }
    }
    this.applyThemeUnknowns(rPr);
  }

  /** 主题属性无法本地解析：覆盖低优先级具体值，并把该字段标为未知。 */
  private applyThemeUnknowns(rPr: XmlNodeLike): void {
    for (const e of childEls(rPr)) {
      if (nsOf(e) !== W_NS) continue;
      const local = localOf(e);
      if (local === 'rFonts') {
        for (const key of FONT_KEYS) {
          if (!themeRef(e, FONT_THEME_ATTRS[key], [])) continue;
          this.fontUnknown.add(key);
          delete this.fonts[key];
          delete this.fontSources[key];
        }
      } else if (local === 'color') {
        if (themeRef(e, 'themeColor', [])) {
          this.colorUnknown = true;
          delete this.effective.color;
          delete this.sources.color;
        }
      } else if (local === 'u') {
        if (
          themeRef(e, 'themeColor', ['themeTint', 'themeShade']) &&
          (nonEmptyAttr(e, 'val')?.trim().toLowerCase() ?? '') !== 'none'
        ) {
          this.underlineColorUnknown = true;
          this.underlineColor = undefined;
          this.underlineColorSource = undefined;
        }
      } else if (local === 'shd') {
        if (themeRef(e, 'themeFill', ['themeFillTint', 'themeFillShade'])) {
          this.shadingFillUnknown = true;
          this.shadingFill = undefined;
          this.shadingFillSource = undefined;
        }
        if (themeRef(e, 'themeColor', ['themeTint', 'themeShade'])) {
          this.shadingColorUnknown = true;
          this.shadingColor = undefined;
          this.shadingColorSource = undefined;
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
      if (this.fontUnknown.has(key)) continue;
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
    if (this.underlineColor !== undefined && !this.underlineColorUnknown) {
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
    if (this.shadingFill !== undefined && !this.shadingFillUnknown) {
      shading.fill = this.shadingFill;
      if (this.shadingFillSource) shadingSources.fill = this.shadingFillSource;
    }
    if (this.shadingColor !== undefined && !this.shadingColorUnknown) {
      shading.color = this.shadingColor;
      if (this.shadingColorSource) shadingSources.color = this.shadingColorSource;
    }
    if (Object.keys(shading).length > 0) {
      this.effective.shading = shading;
      this.sources.shading = shadingSources;
    }
    if (this.colorUnknown) {
      delete this.effective.color;
      delete this.sources.color;
    }
    if (
      this.colorUnknown ||
      this.underlineColorUnknown ||
      this.shadingFillUnknown ||
      this.shadingColorUnknown ||
      this.fontUnknown.size > 0
    ) {
      this.warnings.add('theme-not-resolved');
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

  constructor(root: XmlNodeLike | undefined, state: StylesPartState) {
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
    const merger = new FormatMerger(warnings);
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
): StyleResolver {
  return new DocxStyleResolver(stylesRoot, state);
}
