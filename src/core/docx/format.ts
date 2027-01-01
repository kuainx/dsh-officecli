/**
 * DOCX 普通文字 run 的直接字符格式（w:rPr）读取。
 *
 * - 只读取 run 上显式声明的直接属性，不解析段落/字符样式继承，也不推测最终渲染结果。
 * - 元素和属性均只认 W_NS；扩展命名空间（如 x:val/x:color）不参与读取。
 * - `highlight` 与真实底纹 `shading` 分离：缺失 `w:shd` 时绝不构造 shading，也不把
 *   `w:highlight` 伪造成底纹；`shading` 仅映射 `w:shd` 上实际存在的 `val`/`fill`/`color`。
 * - 依赖共享的 XML 工具模块，不引用索引模块，避免与 index.ts 形成循环依赖。
 */
import { W_NS, attr, childEls, localOf, nsOf, type XmlNodeLike } from './xml.js';
import type { ThemeUse } from './theme.js';

export interface DirectShading {
  /** `w:shd/@w:val`，如 clear、solid、pct10。 */
  pattern?: string;
  /** `w:shd/@w:fill`，归一为 `#RRGGBB` 或 `auto`。 */
  fill?: string;
  /** `w:shd/@w:color`，归一为 `#RRGGBB` 或 `auto`。 */
  color?: string;
}

export interface DirectUnderline {
  /** 仅当 `w:u/@w:val` 显式存在时给出；缺省不补 single。 */
  style?: string;
  /** `w:u/@w:color`，归一为 `#RRGGBB` 或 `auto`。 */
  color?: string;
}

export interface DirectFonts {
  ascii?: string;
  hAnsi?: string;
  eastAsia?: string;
  cs?: string;
}

/** 单个 run 显式直接字符格式；未显式声明的属性一律缺省。 */
export interface DirectFormat {
  bold?: boolean;
  italic?: boolean;
  strike?: boolean;
  doubleStrike?: boolean;
  /** `w:bCs`，与 `bold`（`w:b`）分离。 */
  boldCs?: boolean;
  /** `w:iCs`，与 `italic`（`w:i`）分离。 */
  italicCs?: boolean;
  color?: string;
  shading?: DirectShading;
  highlight?: string;
  underline?: DirectUnderline;
  fonts?: DirectFonts;
  fontSizePt?: number;
  fontSizeCsPt?: number;
  verticalAlign?: string;
  /** `w:spacing/@w:val`（twips，带符号）换算为磅。 */
  spacingPt?: number;
  /** `w:w/@w:val` 字符缩放百分比（1–600）。 */
  scalePercent?: number;
  /** `w:caps`、`w:smallCaps`、`w:vanish`；样式链中按 toggle 处理。 */
  caps?: boolean;
  smallCaps?: boolean;
  hidden?: boolean;
}

export type FormatResolution = 'complete' | 'partial';

export type FormatSourceKind =
  | 'documentDefaults'
  | 'paragraphStyle'
  | 'characterStyle'
  | 'tableStyle'
  | 'numberingStyle'
  | 'direct';

/** 单个字段/字体槽位最终取值的来源；styleId 仅在样式来源时给出。 */
export interface FormatSource {
  kind: FormatSourceKind;
  styleId?: string;
  /** 取值经主题解析得到时保留主题引用与解析元数据。 */
  theme?: ThemeUse;
}

/** full 模式下逐字段（含字体槽位、下划线与底纹子属性）标注来源。 */
export interface FormatSources {
  bold?: FormatSource;
  italic?: FormatSource;
  strike?: FormatSource;
  doubleStrike?: FormatSource;
  boldCs?: FormatSource;
  italicCs?: FormatSource;
  color?: FormatSource;
  highlight?: FormatSource;
  verticalAlign?: FormatSource;
  fontSizePt?: FormatSource;
  fontSizeCsPt?: FormatSource;
  spacingPt?: FormatSource;
  scalePercent?: FormatSource;
  caps?: FormatSource;
  smallCaps?: FormatSource;
  hidden?: FormatSource;
  fonts?: {
    ascii?: FormatSource;
    hAnsi?: FormatSource;
    eastAsia?: FormatSource;
    cs?: FormatSource;
  };
  underline?: { style?: FormatSource; color?: FormatSource };
  shading?: { pattern?: FormatSource; fill?: FormatSource; color?: FormatSource };
}

/**
 * 文字 segment 的 `format` 载荷：
 * - direct：`{ direct, characterStyle? }`；
 * - effective：`{ effective, resolution, warnings? }`；
 * - full：在 effective 基础上额外给出 `direct`、`characterStyle` 与逐字段 `sources`。
 */
export interface SegmentFormat {
  /** `w:rStyle/@w:val` 字符样式引用；direct/full 作为引用输出。 */
  characterStyle?: string;
  /** 仅该 run 的显式直接声明；direct/full 输出。 */
  direct?: DirectFormat;
  /** 继承后的有效字符格式；effective/full 输出。 */
  effective?: DirectFormat;
  /** effective 是否完整；无法计算的主题/表格条件/异常样式部件为 partial。 */
  resolution?: FormatResolution;
  /** partial 时的有界降级原因码；complete 时省略。 */
  warnings?: string[];
  /** full 模式逐字段来源；effective 模式省略。 */
  sources?: FormatSources;
}

/** 只读取 W_NS 下的属性；扩展命名空间（如 x:val/x:color）不得影响 direct 结果。 */
function valueAttr(node: XmlNodeLike, name: string): string | undefined {
  return attr(node, name);
}

/** 归一化 OOXML 颜色为 `#RRGGBB` 或 `auto`；无法识别时返回 undefined。 */
export function normalizeColor(value: string | undefined): string | undefined {
  if (value === undefined) return undefined;
  const raw = value.trim();
  if (raw === '') return undefined;
  if (raw.toLowerCase() === 'auto') return 'auto';
  const hex = raw.startsWith('#') ? raw.slice(1) : raw;
  if (!/^[0-9a-fA-F]{6}$/.test(hex)) return undefined;
  return `#${hex.toUpperCase()}`;
}

/** 开关值：属性缺省为 true；只接受 1/true/on 与 0/false/off，其余非法值不输出。 */
function onOff(node: XmlNodeLike): boolean | undefined {
  const value = valueAttr(node, 'val');
  if (value === undefined) return true;
  const normalized = value.trim().toLowerCase();
  if (normalized === '1' || normalized === 'true' || normalized === 'on') return true;
  if (normalized === '0' || normalized === 'false' || normalized === 'off') return false;
  return undefined;
}

/** 半磅（half-points）换算为磅；仅接受正十进制整数且为安全整数，其余（0x20、23.5 等）缺省。 */
function halfPointsToPt(value: string | undefined): number | undefined {
  if (value === undefined) return undefined;
  const raw = value.trim();
  if (!/^[0-9]+$/.test(raw)) return undefined;
  const halfPoints = Number(raw);
  if (!Number.isSafeInteger(halfPoints) || halfPoints <= 0) return undefined;
  return halfPoints / 2;
}

/** 带符号 twips 换算为磅；只接受安全整数，避免猜测小数写法。 */
function twipsToPt(value: string | undefined): number | undefined {
  if (value === undefined) return undefined;
  const raw = value.trim();
  if (!/^[+-]?[0-9]+$/.test(raw)) return undefined;
  const twips = Number(raw);
  if (!Number.isSafeInteger(twips)) return undefined;
  return twips === 0 ? 0 : twips / 20;
}

/** 字符缩放百分比：只接受 1–600 的十进制整数。 */
function scalePercent(value: string | undefined): number | undefined {
  if (value === undefined) return undefined;
  const raw = value.trim();
  if (!/^[0-9]+$/.test(raw)) return undefined;
  const percent = Number(raw);
  if (!Number.isSafeInteger(percent) || percent < 1 || percent > 600) return undefined;
  return percent;
}

type OnOffKey =
  | 'bold'
  | 'italic'
  | 'strike'
  | 'doubleStrike'
  | 'boldCs'
  | 'italicCs'
  | 'caps'
  | 'smallCaps'
  | 'hidden';

function setOnOff(target: DirectFormat, key: OnOffKey, node: XmlNodeLike): void {
  if (target[key] !== undefined) return;
  const value = onOff(node);
  if (value !== undefined) target[key] = value;
}

function findRPr(run: XmlNodeLike): XmlNodeLike | undefined {
  if (nsOf(run) === W_NS && localOf(run) === 'rPr') return run;
  return childEls(run).find((e) => nsOf(e) === W_NS && localOf(e) === 'rPr');
}

/**
 * 读取一个 run（或直接传入其 `w:rPr`）的显式直接格式。
 * 总是返回 `{ direct, characterStyle? }`，其中 `direct` 在无任何显式属性时为 `{}`。
 */
export function readRunFormat(run: XmlNodeLike | undefined): SegmentFormat {
  const direct: DirectFormat = {};
  const format: SegmentFormat = { direct };
  if (!run) return format;
  const rPr = findRPr(run);
  if (!rPr) return format;
  for (const e of childEls(rPr)) {
    if (nsOf(e) !== W_NS) continue;
    switch (localOf(e)) {
      case 'rStyle': {
        if (format.characterStyle !== undefined) break;
        const value = valueAttr(e, 'val');
        if (value && value !== '') format.characterStyle = value;
        break;
      }
      case 'b':
        setOnOff(direct, 'bold', e);
        break;
      case 'i':
        setOnOff(direct, 'italic', e);
        break;
      case 'strike':
        setOnOff(direct, 'strike', e);
        break;
      case 'dstrike':
        setOnOff(direct, 'doubleStrike', e);
        break;
      case 'bCs':
        setOnOff(direct, 'boldCs', e);
        break;
      case 'iCs':
        setOnOff(direct, 'italicCs', e);
        break;
      case 'caps':
        setOnOff(direct, 'caps', e);
        break;
      case 'smallCaps':
        setOnOff(direct, 'smallCaps', e);
        break;
      case 'vanish':
        setOnOff(direct, 'hidden', e);
        break;
      case 'color': {
        if (direct.color !== undefined) break;
        const color = normalizeColor(valueAttr(e, 'val'));
        if (color !== undefined) direct.color = color;
        break;
      }
      case 'shd': {
        if (direct.shading !== undefined) break;
        const shading: DirectShading = {};
        const pattern = valueAttr(e, 'val');
        if (pattern !== undefined && pattern.trim() !== '') shading.pattern = pattern;
        const fill = normalizeColor(valueAttr(e, 'fill'));
        if (fill !== undefined) shading.fill = fill;
        const color = normalizeColor(valueAttr(e, 'color'));
        if (color !== undefined) shading.color = color;
        if (Object.keys(shading).length > 0) direct.shading = shading;
        break;
      }
      case 'highlight': {
        if (direct.highlight !== undefined) break;
        const value = valueAttr(e, 'val');
        if (value && value.trim() !== '') direct.highlight = value;
        break;
      }
      case 'u': {
        if (direct.underline !== undefined) break;
        const underline: DirectUnderline = {};
        const style = valueAttr(e, 'val');
        if (style !== undefined && style.trim() !== '') underline.style = style;
        const color = normalizeColor(valueAttr(e, 'color'));
        if (color !== undefined) underline.color = color;
        if (Object.keys(underline).length > 0) direct.underline = underline;
        break;
      }
      case 'rFonts': {
        if (direct.fonts !== undefined) break;
        const fonts: DirectFonts = {};
        for (const key of ['ascii', 'hAnsi', 'eastAsia', 'cs'] as const) {
          const value = valueAttr(e, key);
          if (value !== undefined && value !== '') fonts[key] = value;
        }
        if (Object.keys(fonts).length > 0) direct.fonts = fonts;
        break;
      }
      case 'sz': {
        if (direct.fontSizePt !== undefined) break;
        const pt = halfPointsToPt(valueAttr(e, 'val'));
        if (pt !== undefined) direct.fontSizePt = pt;
        break;
      }
      case 'szCs': {
        if (direct.fontSizeCsPt !== undefined) break;
        const pt = halfPointsToPt(valueAttr(e, 'val'));
        if (pt !== undefined) direct.fontSizeCsPt = pt;
        break;
      }
      case 'vertAlign': {
        if (direct.verticalAlign !== undefined) break;
        const value = valueAttr(e, 'val');
        if (value && value.trim() !== '') direct.verticalAlign = value;
        break;
      }
      case 'spacing': {
        if (direct.spacingPt !== undefined) break;
        const pt = twipsToPt(valueAttr(e, 'val'));
        if (pt !== undefined) direct.spacingPt = pt;
        break;
      }
      case 'w': {
        if (direct.scalePercent !== undefined) break;
        const percent = scalePercent(valueAttr(e, 'val'));
        if (percent !== undefined) direct.scalePercent = percent;
        break;
      }
      default:
        break;
    }
  }
  return format;
}
