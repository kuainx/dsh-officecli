/**
 * DOCX 主题与文档设置的安全解析（只读，不二次解压 ZIP）。
 *
 * - theme/settings 部件由 indexDocx 按主文档标准关系从已读 ZIP 提供；解析异常有界降级，
 *   只影响主题引用解析，不抛出正文读取错误。
 * - 颜色支持 clrScheme 的 srgbClr@val 与 sysClr@lastClr；themeTint/themeShade 按 Word
 *   HSL 语义：tint 为 L'=1-(1-L)*byte/255（FF 原色、00 白），shade 为 L'=L*byte/255；
 *   两者同时存在时按规范只用 tint。role token 经 settings 的 clrSchemeMapping 映射到
 *   clrScheme 槽位（缺省用标准映射）。
 * - 字体解析 major/minor 的 latin/ea/cs；eastAsia 先按 themeFontLang 映射到主题
 *   a:font/@script（仅已知语言，未知不猜），无脚本项再用非空 a:ea。
 */
import { A_NS, W_NS, attr, childEls, localOf, nsOf, type XmlNodeLike } from './xml.js';

export type ThemePartState = 'ok' | 'missing' | 'invalid';
export type FontSlot = 'ascii' | 'hAnsi' | 'eastAsia' | 'cs';

/** full 模式 sources 条目上保留的主题解析元数据。 */
export interface ThemeUse {
  kind: 'color' | 'font';
  /** 声明的主题引用，如 accent1、minorHAnsi。 */
  ref: string;
  /** 颜色：映射后的 clrScheme 槽位（dk1/lt1/dk2/lt2/accent1..6/hlink/folHlink）。 */
  scheme?: string;
  /** 颜色：实际使用的 2 位十六进制 tint/shade。 */
  tint?: string;
  shade?: string;
  /** 字体：主题族 major/minor。 */
  family?: 'major' | 'minor';
  /** 字体：经 themeFontLang 映射命中的 a:font/@script。 */
  script?: string;
}

export type ThemeResolution =
  | { ok: true; value: string; theme: ThemeUse }
  | { ok: false; reason: string };

export interface ThemeResolver {
  resolveColor(ref: string, tint?: string, shade?: string): ThemeResolution;
  resolveFont(slot: FontSlot, ref: string): ThemeResolution;
}

interface FontFamily {
  latin?: string;
  ea?: string;
  cs?: string;
  scripts: Map<string, string>;
}

interface ParsedTheme {
  hasColorScheme: boolean;
  colors: Map<string, ParsedColor>;
  hasFontScheme: boolean;
  fonts: { major: FontFamily; minor: FontFamily };
}

interface ParsedSettings {
  mapping: Record<string, string>;
  fontLang?: { val?: string; eastAsia?: string };
}

const MAX_TOKEN = 64;
const MAX_SCRIPT_ENTRIES = 512;
const MAX_ADJUSTED_COLOR_BYTES = 255;
const COLOR_SLOTS = new Set([
  'dk1',
  'lt1',
  'dk2',
  'lt2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
]);

const MAPPING_KEYS = [
  'bg1',
  't1',
  'bg2',
  't2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hyperlink',
  'followedHyperlink',
] as const;

const DEFAULT_MAPPING: Record<string, string> = {
  bg1: 'light1',
  t1: 'dark1',
  bg2: 'light2',
  t2: 'dark2',
  accent1: 'accent1',
  accent2: 'accent2',
  accent3: 'accent3',
  accent4: 'accent4',
  accent5: 'accent5',
  accent6: 'accent6',
  hyperlink: 'hyperlink',
  followedHyperlink: 'followedHyperlink',
};

const DEFAULT_FONT: FontFamily = { scripts: new Map() };

function boundedToken(value: string | undefined, fallback: string): string {
  if (value === undefined) return fallback;
  const trimmed = value.trim();
  let cleaned = '';
  let separator = false;
  for (const char of trimmed) {
    const code = char.charCodeAt(0);
    if (code <= 0x1f || /\s/.test(char)) {
      if (!separator) {
        cleaned += '_';
        separator = true;
      }
      continue;
    }
    cleaned += char;
    separator = false;
    if (cleaned.length >= MAX_TOKEN) break;
  }
  if (cleaned === '') return fallback;
  return cleaned;
}

function unqualifiedAttr(node: XmlNodeLike, name: string): string | undefined {
  return attr(node, name, '');
}

function normalizeHexColor(value: string | undefined): string | undefined {
  if (value === undefined) return undefined;
  const raw = value.trim();
  const hex = raw.startsWith('#') ? raw.slice(1) : raw;
  if (!/^[0-9a-fA-F]{6}$/.test(hex)) return undefined;
  return `#${hex.toUpperCase()}`;
}

interface ParsedColor {
  value?: string;
  unsupported?: string;
}

function parseColorNode(node: XmlNodeLike | undefined): ParsedColor {
  if (!node) return {};
  const color = childEls(node).find((e) => nsOf(e) === A_NS);
  if (!color) return {};
  const transforms = childEls(color);
  if (transforms.length > 0) {
    const first = transforms[0];
    return { unsupported: boundedToken(first ? localOf(first) : '', 'unknown') };
  }
  const local = localOf(color);
  if (local === 'srgbClr') {
    const value = normalizeHexColor(unqualifiedAttr(color, 'val'));
    return value === undefined ? {} : { value };
  }
  if (local === 'sysClr') {
    const value = normalizeHexColor(unqualifiedAttr(color, 'lastClr'));
    return value === undefined ? {} : { value };
  }
  return {};
}

function parseThemeElement(root: XmlNodeLike | undefined): ParsedTheme | undefined {
  if (!root || nsOf(root) !== A_NS || localOf(root) !== 'theme') return undefined;
  const elements = childEls(root).find((e) => nsOf(e) === A_NS && localOf(e) === 'themeElements');
  const parsed: ParsedTheme = {
    hasColorScheme: false,
    colors: new Map(),
    hasFontScheme: false,
    fonts: { major: DEFAULT_FONT, minor: DEFAULT_FONT },
  };
  if (!elements) return parsed;
  const clrScheme = childEls(elements).find((e) => nsOf(e) === A_NS && localOf(e) === 'clrScheme');
  if (clrScheme) {
    parsed.hasColorScheme = true;
    for (const role of childEls(clrScheme)) {
      if (nsOf(role) !== A_NS) continue;
      const key = localOf(role);
      // 主题只使用这 12 个合法颜色槽；一次性解析并缓存，避免后续子变换反复遍历 DOM。
      if (COLOR_SLOTS.has(key) && !parsed.colors.has(key)) {
        parsed.colors.set(key, parseColorNode(role));
      }
    }
  }
  const fontScheme = childEls(elements).find(
    (e) => nsOf(e) === A_NS && localOf(e) === 'fontScheme',
  );
  if (fontScheme) {
    parsed.hasFontScheme = true;
    for (const familyName of ['major', 'minor'] as const) {
      const familyEl = childEls(fontScheme).find(
        (e) => nsOf(e) === A_NS && localOf(e) === `${familyName}Font`,
      );
      if (!familyEl) continue;
      const family: FontFamily = { scripts: new Map() };
      for (const child of childEls(familyEl)) {
        if (nsOf(child) !== A_NS) continue;
        const local = localOf(child);
        const typeface = unqualifiedAttr(child, 'typeface')?.trim() ?? '';
        if (local === 'latin' || local === 'ea' || local === 'cs') {
          if (typeface === '') continue;
          if (local === 'latin' && family.latin === undefined) family.latin = typeface;
          else if (local === 'ea' && family.ea === undefined) family.ea = typeface;
          else if (local === 'cs' && family.cs === undefined) family.cs = typeface;
        } else if (local === 'font') {
          if (typeface === '' || family.scripts.size >= MAX_SCRIPT_ENTRIES) continue;
          const script = unqualifiedAttr(child, 'script')?.trim().toLowerCase() ?? '';
          if (script !== '' && !family.scripts.has(script)) family.scripts.set(script, typeface);
        }
      }
      parsed.fonts[familyName] = family;
    }
  }
  return parsed;
}

function parseSettingsElement(root: XmlNodeLike | undefined): ParsedSettings | undefined {
  if (!root || nsOf(root) !== W_NS || localOf(root) !== 'settings') return undefined;
  const settings: ParsedSettings = { mapping: {} };
  let sawFontLang = false;
  for (const child of childEls(root)) {
    if (nsOf(child) !== W_NS) continue;
    const local = localOf(child);
    if (local === 'clrSchemeMapping') {
      for (const key of MAPPING_KEYS) {
        if (settings.mapping[key] !== undefined) continue;
        const value = attr(child, key);
        // 显式空映射也要记录：它表示配置无效，不能退化为未配置的缺省映射。
        if (value !== undefined) settings.mapping[key] = value.trim();
      }
    } else if (local === 'themeFontLang' && !sawFontLang) {
      sawFontLang = true;
      const value = attr(child, 'val');
      const eastAsia = attr(child, 'eastAsia');
      const fontLang: { val?: string; eastAsia?: string } = {};
      if (value !== undefined && value.trim() !== '') fontLang.val = value.trim();
      if (eastAsia !== undefined && eastAsia.trim() !== '') fontLang.eastAsia = eastAsia.trim();
      settings.fontLang = fontLang;
      // themeFontLang 在 settings 中一般唯一；首个声明生效，但继续读取映射。
    }
  }
  return settings;
}

function mappingKeyFor(token: string): string | undefined {
  switch (token) {
    case 'text1':
      return 't1';
    case 'text2':
      return 't2';
    case 'background1':
      return 'bg1';
    case 'background2':
      return 'bg2';
    case 'accent1':
    case 'accent2':
    case 'accent3':
    case 'accent4':
    case 'accent5':
    case 'accent6':
      return token;
    case 'hyperlink':
      return 'hyperlink';
    case 'followedhyperlink':
      return 'followedHyperlink';
    default:
      return undefined;
  }
}

function schemeSlotFor(value: string): string | undefined {
  switch (value.trim().toLowerCase()) {
    case 'dark1':
    case 'dk1':
      return 'dk1';
    case 'light1':
    case 'lt1':
      return 'lt1';
    case 'dark2':
    case 'dk2':
      return 'dk2';
    case 'light2':
    case 'lt2':
      return 'lt2';
    case 'accent1':
    case 'accent2':
    case 'accent3':
    case 'accent4':
    case 'accent5':
    case 'accent6':
      return value.trim().toLowerCase();
    case 'hyperlink':
    case 'hlink':
      return 'hlink';
    case 'followedhyperlink':
    case 'folhlink':
      return 'folHlink';
    default:
      return undefined;
  }
}

function parseHexByte(raw: string): { value: number; hex: string } | undefined {
  const trimmed = raw.trim();
  if (!/^[0-9a-fA-F]{2}$/.test(trimmed)) return undefined;
  return { value: Number.parseInt(trimmed, 16), hex: trimmed.toUpperCase() };
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const red = r / 255;
  const green = g / 255;
  const blue = b / 255;
  const max = Math.max(red, green, blue);
  const min = Math.min(red, green, blue);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h: number;
  if (max === red) h = (green - blue) / d + (green < blue ? 6 : 0);
  else if (max === green) h = (blue - red) / d + 2;
  else h = (red - green) / d + 4;
  return [h / 6, s, l];
}

function hueChannel(p: number, q: number, t: number): number {
  let value = t;
  if (value < 0) value += 1;
  if (value > 1) value -= 1;
  if (value < 1 / 6) return p + (q - p) * 6 * value;
  if (value < 1 / 2) return q;
  if (value < 2 / 3) return p + (q - p) * (2 / 3 - value) * 6;
  return p;
}

function hslToHex(h: number, s: number, l: number): string {
  if (s === 0) {
    const v = Math.round(l * 255);
    const hex = v.toString(16).toUpperCase().padStart(2, '0');
    return `#${hex}${hex}${hex}`;
  }
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const channels = [hueChannel(p, q, h + 1 / 3), hueChannel(p, q, h), hueChannel(p, q, h - 1 / 3)];
  return `#${channels
    .map((channel) =>
      Math.round(channel * 255)
        .toString(16)
        .toUpperCase()
        .padStart(2, '0'),
    )
    .join('')}`;
}

function applyTintShade(
  hex: string,
  tint: { value: number; hex: string } | undefined,
  shade: { value: number; hex: string } | undefined,
): string {
  if (tint === undefined && shade === undefined) return hex;
  const r = Number.parseInt(hex.slice(1, 3), 16);
  const g = Number.parseInt(hex.slice(3, 5), 16);
  const b = Number.parseInt(hex.slice(5, 7), 16);
  const [h, s, originalL] = rgbToHsl(r, g, b);
  let l: number;
  if (tint !== undefined) {
    // tint 优先于 shade；FF 为原色，00 为白。
    l = 1 - (1 - originalL) * (tint.value / MAX_ADJUSTED_COLOR_BYTES);
  } else {
    l = originalL * ((shade as { value: number }).value / MAX_ADJUSTED_COLOR_BYTES);
  }
  return hslToHex(h, s, Math.min(1, Math.max(0, l)));
}

function scriptForLanguage(language: string | undefined): string | undefined {
  if (language === undefined) return undefined;
  const lang = language.trim().toLowerCase();
  if (lang === '') return undefined;
  if (lang === 'zh' || lang === 'zh-cn' || lang === 'zh-sg' || lang === 'zh-my') return 'Hans';
  if (lang === 'zh-tw' || lang === 'zh-hk' || lang === 'zh-mo') return 'Hant';
  if (lang.startsWith('zh-hans')) return 'Hans';
  if (lang.startsWith('zh-hant')) return 'Hant';
  if (lang === 'ja' || lang.startsWith('ja-')) return 'Jpan';
  if (lang === 'ko' || lang.startsWith('ko-')) return 'Hang';
  return undefined;
}

function parseFontRef(
  ref: string,
): { family: 'major' | 'minor'; kind: 'latin' | 'eastAsia' | 'cs' } | undefined {
  const normalized = ref.trim().toLowerCase();
  const match = /^(major|minor)(hansi|eastasia|bidi|ascii)$/.exec(normalized);
  if (!match) return undefined;
  const family = match[1] as 'major' | 'minor';
  const suffix = match[2];
  if (suffix === 'hansi' || suffix === 'ascii') return { family, kind: 'latin' };
  if (suffix === 'eastasia') return { family, kind: 'eastAsia' };
  return { family, kind: 'cs' };
}

class DocxThemeResolver implements ThemeResolver {
  private readonly parsedTheme: ParsedTheme | undefined;
  private readonly themeState: ThemePartState;
  private readonly settings: ParsedSettings;
  private readonly settingsState: ThemePartState;

  constructor(
    themeRoot: XmlNodeLike | undefined,
    themeState: ThemePartState,
    settingsRoot: XmlNodeLike | undefined,
    settingsState: ThemePartState,
  ) {
    this.themeState = themeState;
    this.parsedTheme = themeState === 'ok' ? parseThemeElement(themeRoot) : undefined;
    if (themeState === 'ok' && this.parsedTheme === undefined) this.themeState = 'invalid';
    this.settingsState = settingsState;
    if (settingsState === 'ok') {
      const parsed = parseSettingsElement(settingsRoot);
      this.settings = parsed ?? { mapping: {} };
      if (parsed === undefined) this.settingsState = 'invalid';
    } else {
      this.settings = { mapping: {} };
    }
  }

  private partFailure(): string | undefined {
    if (this.themeState === 'missing') return 'theme-part-missing';
    if (this.themeState === 'invalid' || this.parsedTheme === undefined)
      return 'theme-part-invalid';
    return undefined;
  }

  resolveColor(ref: string, tintRaw?: string, shadeRaw?: string): ThemeResolution {
    const failure = this.partFailure();
    if (failure !== undefined) return { ok: false, reason: failure };
    const theme = this.parsedTheme as ParsedTheme;
    if (!theme.hasColorScheme) return { ok: false, reason: 'color-scheme-missing' };
    const refText = boundedToken(ref, 'themeColor');
    const token = refText.toLowerCase();
    let slot: string | undefined;
    const mappingKey = mappingKeyFor(token);
    if (mappingKey !== undefined) {
      const configured = this.settings.mapping[mappingKey];
      if (configured === undefined && this.settingsState === 'invalid') {
        return { ok: false, reason: 'settings-part-invalid' };
      }
      const mapped = configured ?? DEFAULT_MAPPING[mappingKey] ?? '';
      slot = schemeSlotFor(mapped);
      if (slot === undefined) {
        return { ok: false, reason: `mapping-invalid:${boundedToken(mapped, 'empty')}` };
      }
    } else {
      slot = schemeSlotFor(token);
      if (slot === undefined) return { ok: false, reason: `color-role-missing:${refText}` };
    }
    const parsedColor = theme.colors.get(slot);
    if (parsedColor === undefined) return { ok: false, reason: `color-role-missing:${slot}` };
    if (parsedColor.unsupported !== undefined) {
      return { ok: false, reason: `color-transform-unsupported:${parsedColor.unsupported}` };
    }
    if (parsedColor.value === undefined) return { ok: false, reason: `color-invalid:${slot}` };
    const baseHex = parsedColor.value;
    let tint: { value: number; hex: string } | undefined;
    let shade: { value: number; hex: string } | undefined;
    if (tintRaw !== undefined) {
      tint = parseHexByte(tintRaw);
      if (tint === undefined) {
        return { ok: false, reason: `tint-invalid:${boundedToken(tintRaw, 'empty')}` };
      }
      // 规范：tint 与 shade 同时存在时只用 tint。
    } else if (shadeRaw !== undefined) {
      shade = parseHexByte(shadeRaw);
      if (shade === undefined) {
        return { ok: false, reason: `shade-invalid:${boundedToken(shadeRaw, 'empty')}` };
      }
    }
    const value = applyTintShade(baseHex, tint, shade);
    const meta: ThemeUse = { kind: 'color', ref: refText, scheme: slot };
    if (tint !== undefined) meta.tint = tint.hex;
    if (shade !== undefined) meta.shade = shade.hex;
    return { ok: true, value, theme: meta };
  }

  resolveFont(_slot: FontSlot, ref: string): ThemeResolution {
    const failure = this.partFailure();
    if (failure !== undefined) return { ok: false, reason: failure };
    const theme = this.parsedTheme as ParsedTheme;
    if (!theme.hasFontScheme) return { ok: false, reason: 'font-scheme-missing' };
    const refText = boundedToken(ref, 'themeFont');
    const parsed = parseFontRef(refText);
    if (!parsed) return { ok: false, reason: `font-role-missing:${refText}` };
    // 四个字体槽都可引用任一合法 ST_Theme：先按 token 种类选字体，再放进目标槽位。
    const family = theme.fonts[parsed.family];
    const base: ThemeUse = { kind: 'font', ref: refText, family: parsed.family };
    if (parsed.kind === 'latin') {
      if (family.latin === undefined) return { ok: false, reason: `font-role-missing:${refText}` };
      return { ok: true, value: family.latin, theme: base };
    }
    if (parsed.kind === 'cs') {
      if (family.cs === undefined) return { ok: false, reason: `font-role-missing:${refText}` };
      return { ok: true, value: family.cs, theme: base };
    }
    // East Asian：先按 themeFontLang 映射脚本，再退回显式 a:ea。
    const language = this.settings.fontLang?.eastAsia ?? this.settings.fontLang?.val;
    const script = scriptForLanguage(language);
    if (script !== undefined) {
      const scriptFont = family.scripts.get(script.toLowerCase());
      if (scriptFont !== undefined) {
        return { ok: true, value: scriptFont, theme: { ...base, script } };
      }
      if (family.ea !== undefined) return { ok: true, value: family.ea, theme: base };
      return { ok: false, reason: `font-script-missing:${boundedToken(script, 'unknown')}` };
    }
    if (family.ea !== undefined) return { ok: true, value: family.ea, theme: base };
    if (this.settingsState === 'invalid') return { ok: false, reason: 'settings-part-invalid' };
    if (language === undefined) return { ok: false, reason: 'font-lang-missing' };
    return { ok: false, reason: `font-script-unknown:${boundedToken(language, 'empty')}` };
  }
}

export function createThemeResolver(
  themeRoot: XmlNodeLike | undefined,
  themeState: ThemePartState = 'missing',
  settingsRoot?: XmlNodeLike,
  settingsState: ThemePartState = 'missing',
): ThemeResolver {
  return new DocxThemeResolver(themeRoot, themeState, settingsRoot, settingsState);
}
