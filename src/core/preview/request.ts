/** 预览请求归一化与后端候选（设计稿 §7.1、§7.3）：页码保序、上限、DPI 与显式/自动后端区分。 */
import { fail } from '../errors.js';
import type { PreviewMode, PreviewReq } from '../requests.js';

export type Renderer = 'word-com' | 'libreoffice' | 'html';
export type Backend = Renderer | 'auto';

export const MAX_PREVIEW_PAGES_PER_CALL = 8;
export const MAX_GRID_PAGES_PER_CALL = 36;
export const DEFAULT_PREVIEW_DPI = 120;
export const MIN_PREVIEW_DPI = 72;
export const MAX_PREVIEW_DPI = 200;

/** 去重前的展开硬上限：先拒绝超大区间，避免按请求长度分配内存。 */
const MAX_PREVIEW_ITEMS_BEFORE_DEDUPE = 1024;
const MAX_RANGE_LENGTH = 512;

export interface PreviewRequest {
  mode: PreviewMode;
  pages: number[];
  pageSpec: string;
  range: string | null;
  dpi: number;
  backend: Backend;
}

const MODES: ReadonlySet<string> = new Set(['pages', 'grid', 'range']);
const BACKENDS: ReadonlySet<string> = new Set(['auto', 'word-com', 'libreoffice', 'html']);
const FORMATS: ReadonlySet<string> = new Set(['docx', 'xlsx', 'pptx']);

function hasControlChars(value: string): boolean {
  for (let i = 0; i < value.length; i += 1) {
    const code = value.charCodeAt(i);
    if (code < 0x20 || code === 0x7f) return true;
  }
  return false;
}

function parsePageNumber(token: string, label: string): number {
  if (!/^\d+$/.test(token))
    throw fail('invalid-argument', `${label} 不是正整数页码：${JSON.stringify(token)}`);
  const value = Number(token);
  if (!Number.isSafeInteger(value) || value < 1) {
    throw fail('invalid-argument', `${label} 页码超出安全正整数范围：${token.slice(0, 40)}`);
  }
  return value;
}

function itemsFromArray(raw: unknown[]): Array<[number, number]> {
  if (raw.length === 0) throw fail('invalid-argument', 'pages 数组不能为空');
  return raw.map((entry, idx) => {
    if (typeof entry !== 'number' || !Number.isSafeInteger(entry) || entry < 1) {
      throw fail('invalid-argument', `pages[${idx}] 必须是正整数：${JSON.stringify(entry)}`);
    }
    return [entry, entry];
  });
}

function itemsFromString(raw: string): Array<[number, number]> {
  const text = raw.trim();
  if (text === '') throw fail('invalid-argument', 'pages 不能为空字符串');
  const items: Array<[number, number]> = [];
  for (const part of text.split(',')) {
    const token = part.trim();
    if (token === '') throw fail('invalid-argument', `pages 含空页段：${JSON.stringify(raw)}`);
    const m = /^(\d+)(?:\s*-\s*(\d+))?$/.exec(token);
    if (!m) throw fail('invalid-argument', `无法解析页码表达：${JSON.stringify(token)}`);
    const start = parsePageNumber(m[1]!, `pages 页段 ${token}`);
    const end = m[2] === undefined ? start : parsePageNumber(m[2], `pages 页段 ${token}`);
    if (end < start) {
      throw fail('invalid-argument', `页码区间必须递增（禁止倒序）：${token}`);
    }
    items.push([start, end]);
  }
  return items;
}

function pageLimitFor(mode: PreviewMode): number {
  return mode === 'grid' ? MAX_GRID_PAGES_PER_CALL : MAX_PREVIEW_PAGES_PER_CALL;
}

function tooManyPages(mode: PreviewMode, count: number): Error {
  if (mode === 'grid') {
    return fail(
      'preview-page-limit',
      `单次 mode:"grid" 联系表最多 ${MAX_GRID_PAGES_PER_CALL} 页（当前请求 ${count} 个独立页）；请分批请求缩小页段。`,
      '先请求较小页段生成联系表，再对目标页使用 mode:"pages" 精读',
    );
  }
  return fail(
    'preview-page-limit',
    `单次 mode:"pages" 最多返回 ${MAX_PREVIEW_PAGES_PER_CALL} 页（当前请求 ${count} 个独立页）；请分批请求，或先用 mode:"grid" 浏览整份文档后再精读目标页。`,
    '请分批请求页码，或先用 mode:"grid" 生成整份文档的缩略联系表',
  );
}

function parsePages(raw: unknown, mode: PreviewMode): number[] {
  let items: Array<[number, number]>;
  if (raw === undefined) {
    items = [[1, 1]];
  } else if (Array.isArray(raw)) {
    items = itemsFromArray(raw);
  } else if (typeof raw === 'string') {
    items = itemsFromString(raw);
  } else {
    throw fail('invalid-argument', 'pages 必须是页码字符串或正整数数组');
  }

  // 展开前先做总量保护：既拒绝 1-999999999 这类超大区间，也不为重复页段分配大数组。
  let rawCount = 0;
  for (const [start, end] of items) {
    const count = end - start + 1;
    if (count > MAX_PREVIEW_ITEMS_BEFORE_DEDUPE - rawCount) {
      throw tooManyPages(mode, MAX_PREVIEW_ITEMS_BEFORE_DEDUPE + 1);
    }
    rawCount += count;
  }

  const seen = new Set<number>();
  const pages: number[] = [];
  for (const [start, end] of items) {
    for (let page = start; page <= end; page += 1) {
      if (seen.has(page)) continue;
      seen.add(page);
      pages.push(page);
    }
  }
  const limit = pageLimitFor(mode);
  if (pages.length > limit) throw tooManyPages(mode, pages.length);
  return pages;
}

function normalizeMode(raw: unknown): PreviewMode {
  if (raw === undefined) return 'pages';
  if (typeof raw !== 'string' || !MODES.has(raw)) {
    throw fail('invalid-argument', `mode 只能是 pages、grid 或 range：${JSON.stringify(raw)}`);
  }
  return raw as PreviewMode;
}

function normalizeBackend(raw: unknown): Backend {
  if (raw === undefined) return 'auto';
  if (typeof raw !== 'string' || !BACKENDS.has(raw)) {
    throw fail(
      'invalid-argument',
      `backend 只能是 auto、word-com、libreoffice 或 html：${JSON.stringify(raw)}`,
    );
  }
  return raw as Backend;
}

function normalizeDpi(raw: unknown): number {
  if (raw === undefined) return DEFAULT_PREVIEW_DPI;
  if (
    typeof raw !== 'number' ||
    !Number.isFinite(raw) ||
    raw < MIN_PREVIEW_DPI ||
    raw > MAX_PREVIEW_DPI
  ) {
    throw fail(
      'invalid-argument',
      `dpi 必须是 ${MIN_PREVIEW_DPI}–${MAX_PREVIEW_DPI} 之间的数字：${JSON.stringify(raw)}`,
    );
  }
  return raw;
}

function normalizeRange(raw: unknown, mode: PreviewMode): string | null {
  if (mode === 'range') {
    if (typeof raw !== 'string')
      throw fail('invalid-argument', 'mode:"range" 必须提供非空 range 路径');
    const trimmed = raw.trim();
    if (trimmed === '') throw fail('invalid-argument', 'mode:"range" 必须提供非空 range 路径');
    if (trimmed.length > MAX_RANGE_LENGTH || hasControlChars(trimmed)) {
      throw fail('invalid-argument', 'range 路径含控制字符或超过长度上限');
    }
    return trimmed;
  }
  if (raw !== undefined) throw fail('invalid-argument', 'range 仅在 mode:"range" 时有效');
  return null;
}

export function normalizePreview(req: PreviewReq): PreviewRequest {
  if (!req || typeof req !== 'object' || Array.isArray(req)) {
    throw fail('invalid-argument', '预览请求必须是对象');
  }
  const raw = req as unknown as Record<string, unknown>;
  const mode = normalizeMode(raw.mode);
  const backend = normalizeBackend(raw.backend);
  const dpi = normalizeDpi(raw.dpi);
  const range = normalizeRange(raw.range, mode);
  const pages = parsePages(raw.pages, mode);
  return { mode, pages, pageSpec: pages.join(','), range, dpi, backend };
}

/** 已知总页数时整批校验，越界时不部分渲染。 */
export function assertPagesWithin(pages: readonly number[], totalPages: number): void {
  if (typeof totalPages !== 'number' || !Number.isSafeInteger(totalPages) || totalPages < 1) {
    throw fail('invalid-argument', `totalPages 必须是正整数：${JSON.stringify(totalPages)}`);
  }
  for (const page of pages) {
    if (!Number.isSafeInteger(page) || page < 1) {
      throw fail('invalid-argument', `请求页码必须是正整数：${JSON.stringify(page)}`);
    }
  }
  const offenders: number[] = [];
  for (const page of pages) {
    if (page > totalPages && !offenders.includes(page)) offenders.push(page);
  }
  if (offenders.length > 0) {
    throw fail(
      'preview-page-out-of-range',
      `请求页码 [${offenders.join(', ')}] 超出文档总页数 ${totalPages}；未渲染任何页面。请使用 1–${totalPages} 内的页码、分批请求，或先用 mode:"grid" 浏览整份文档。`,
      `文档总页数为 ${totalPages}，请修正越界页后重试`,
    );
  }
}

function allowedBackends(format: string, mode: PreviewMode): Renderer[] {
  if (mode === 'range') return ['html'];
  if (format === 'docx') return ['word-com', 'libreoffice', 'html'];
  // pptx/xlsx 默认只走 HTML 截图；允许 LibreOffice，绝不使用 Word COM。
  return ['libreoffice', 'html'];
}

export function candidates(format: string, req: PreviewRequest, preference: Backend): Renderer[] {
  if (!FORMATS.has(format))
    throw fail('invalid-argument', `不支持的预览格式：${JSON.stringify(format)}`);
  if (typeof preference !== 'string' || !BACKENDS.has(preference)) {
    throw fail(
      'invalid-argument',
      `预览偏好必须是 auto、word-com、libreoffice 或 html：${JSON.stringify(preference)}`,
    );
  }
  const allowed = allowedBackends(format, req.mode);

  if (req.backend !== 'auto') {
    if (!allowed.includes(req.backend)) {
      throw fail(
        'preview-backend-unavailable',
        `预览后端 ${req.backend} 不支持 ${format}${req.mode === 'range' ? ' 的 range 模式' : ''}；当前可用后端：${allowed.join(', ')}`,
        `请改用 backend:"auto"，或选择可用后端：${allowed.join(', ')}`,
      );
    }
    return [req.backend];
  }

  if (req.mode === 'range') return ['html'];

  if (format === 'docx') {
    const base = allowed;
    if (preference === 'auto') return base;
    const at = base.indexOf(preference);
    return at < 0 ? base : base.slice(at);
  }

  // PPTX/XLSX：自动模式默认 HTML；仅当全局偏好显式选择 LibreOffice 时作为首选起点，失败再退 HTML。
  if (preference === 'libreoffice') return ['libreoffice', 'html'];
  return ['html'];
}
