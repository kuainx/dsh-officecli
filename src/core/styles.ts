/**
 * DOCX 样式管理工具（officecli_styles）：只读查询 + 编辑任务写入。
 *
 * - 读操作（list/get/usage/compare）在只读与编辑任务都可用；写操作在 tasks 层按
 *   stylesNeedsWrite 判定权限，并在 mutate 写事务内执行与校验回滚。
 * - 写入仅在自定义且非内置/非默认的段落/字符样式上生效；实际写入通过 /styles
 *   的 raw-set 批处理完成，保留未指定内容与主题，不重建整个样式。
 */
import type { Json } from './cli.js';
import { fail, throwIfAborted } from './errors.js';
import { mutate } from './mutation.js';
import { normalizeFormat } from './paths.js';
import type {
  StyleCreateOperation,
  StyleCopyOperation,
  StyleRemoveOperation,
  StyleUpdateOperation,
  StyleWriteOperation,
  StylesReq,
} from './requests.js';
import type { Task } from './tasks.js';
import { readDocxStyles } from './docx/index.js';
import { planCompatibility } from './docx/compat.js';
import type { StyleCatalogEntry } from './docx/styles.js';
import {
  applyStyleOperations,
  canonicalStylesRoot,
  collectStyleSlots,
  derivedStyleIds,
  loadStylesPackage,
  scanContentReferences,
  usageImpact,
  type StyleRefHit,
} from './docx/style-edit.js';

const DEFAULT_START = 1;
const DEFAULT_LIMIT = 30;
const ALL_STYLES_LIMIT = 1_000_000;

export function stylesNeedsWrite(req: StylesReq): boolean {
  const action = req.action ?? 'list';
  return (
    action === 'create' ||
    action === 'update' ||
    action === 'copy' ||
    action === 'remove' ||
    action === 'batch'
  );
}

function taskFormat(t: Task): string {
  const normalized = normalizeFormat(t.source?.format);
  if (normalized) return normalized;
  const name = `${t.workFile ?? ''}`.toLowerCase();
  if (name.endsWith('.pptx')) return 'pptx';
  if (name.endsWith('.xlsx')) return 'xlsx';
  return 'docx';
}

function detailStyle(
  entry: StyleCatalogEntry,
  detail: 'direct' | 'effective' | 'full',
): Record<string, unknown> {
  const base: Record<string, unknown> = {
    id: entry.id,
    type: entry.type,
    isDefault: entry.isDefault,
    customStyle: entry.customStyle,
    qFormat: entry.qFormat,
    inUse: entry.inUse,
    resolution: entry.resolution,
  };
  if (entry.name !== undefined) base.name = entry.name;
  if (entry.basedOn !== undefined) base.basedOn = entry.basedOn;
  if (entry.next !== undefined) base.next = entry.next;
  if (entry.link !== undefined) base.link = entry.link;
  if (entry.warnings !== undefined) base.warnings = entry.warnings;
  const paragraph = entry.paragraph;
  const run = entry.run;
  if (detail === 'direct') {
    if (paragraph?.direct !== undefined) base.paragraph = { direct: paragraph.direct };
    if (run?.direct !== undefined) base.run = { direct: run.direct };
  } else if (detail === 'effective') {
    if (paragraph !== undefined) {
      base.paragraph = { effective: paragraph.effective, sources: paragraph.sources };
    }
    if (run !== undefined) base.run = { effective: run.effective, sources: run.sources };
  } else {
    if (paragraph !== undefined) base.paragraph = paragraph;
    if (run !== undefined) base.run = run;
  }
  return base;
}

function flattenFormatValue(value: unknown, prefix: string, out: Map<string, unknown>): void {
  if (value === null || typeof value !== 'object' || Array.isArray(value)) {
    out.set(prefix, value);
    return;
  }
  const entries = Object.entries(value as Record<string, unknown>);
  if (entries.length === 0) {
    out.set(prefix, value);
    return;
  }
  for (const [key, nested] of entries) {
    flattenFormatValue(nested, prefix === '' ? key : `${prefix}.${key}`, out);
  }
}

function flattenFormat(value: unknown): Map<string, unknown> {
  const out = new Map<string, unknown>();
  if (value === undefined) return out;
  flattenFormatValue(value, '', out);
  return out;
}

function jsonValue(value: unknown): Json {
  if (value === undefined) return null;
  return JSON.parse(JSON.stringify(value)) as Json;
}

function reportableDiffValue(value: unknown): unknown {
  return value === undefined ? null : value;
}

function compareFormats(
  differences: Array<{ field: string; left: Json; right: Json }>,
  prefix: string,
  leftValue: unknown,
  rightValue: unknown,
): void {
  const left = flattenFormat(leftValue);
  const right = flattenFormat(rightValue);
  const keys = new Set<string>([...left.keys(), ...right.keys()]);
  for (const key of [...keys].sort()) {
    const l = left.get(key);
    const r = right.get(key);
    const same = JSON.stringify(reportableDiffValue(l)) === JSON.stringify(reportableDiffValue(r));
    if (!same) {
      differences.push({
        field: `${prefix}.${key}`,
        left: jsonValue(l),
        right: jsonValue(r),
      });
    }
  }
}

function operationFromReq(req: StylesReq): StyleWriteOperation {
  const action = req.action;
  if (action === 'create') {
    const op: StyleCreateOperation = {
      action: 'create',
      id: req.id as string,
      name: req.name as string,
      type: req.type as 'paragraph' | 'character',
    };
    if (req.basedOn !== undefined) op.basedOn = req.basedOn;
    if (req.next !== undefined) op.next = req.next;
    if (req.qFormat !== undefined) op.qFormat = req.qFormat;
    if (req.run !== undefined) op.run = req.run;
    if (req.paragraph !== undefined) op.paragraph = req.paragraph;
    return op;
  }
  if (action === 'update') {
    const op: StyleUpdateOperation = { action: 'update', id: req.id as string };
    if (req.name !== undefined) op.name = req.name;
    if (req.basedOn !== undefined) op.basedOn = req.basedOn;
    if (req.next !== undefined) op.next = req.next;
    if (req.qFormat !== undefined) op.qFormat = req.qFormat;
    if (req.run !== undefined) op.run = req.run;
    if (req.paragraph !== undefined) op.paragraph = req.paragraph;
    return op;
  }
  if (action === 'copy') {
    const op: StyleCopyOperation = {
      action: 'copy',
      id: req.id as string,
      newId: req.newId as string,
      name: req.name as string,
    };
    return op;
  }
  if (action === 'remove') {
    const op: StyleRemoveOperation = { action: 'remove', id: req.id as string };
    return op;
  }
  throw fail('invalid-argument', `不支持的样式写操作：${String(action)}`);
}

function locationEntry(hit: StyleRefHit, reference: 'direct' | 'indirect'): Json {
  const out: Record<string, Json> = {
    part: hit.part,
    kind: hit.kind,
    styleId: hit.styleId,
    preview: hit.preview,
    reference,
  };
  if (hit.path !== undefined) out.path = hit.path;
  return out as Json;
}

async function readStyles(t: Task, req: StylesReq): Promise<Json> {
  const action = req.action ?? 'list';
  if (action === 'list') {
    const start = req.start ?? DEFAULT_START;
    const limit = req.limit ?? DEFAULT_LIMIT;
    const catalog = await readDocxStyles(t, {
      ...(req.type !== undefined ? { styleType: req.type } : {}),
      ...(req.name !== undefined ? { styleName: req.name } : {}),
      includeFormatting: false,
      start: 1,
      limit: ALL_STYLES_LIMIT,
    });
    let styles = catalog.styles;
    if (req.customOnly === true) {
      styles = styles.filter((entry) => entry.customStyle);
    }
    const totalStyles = styles.length;
    const page = styles.slice(start - 1, start - 1 + limit);
    const out: Record<string, Json> = {
      styles: page as unknown as Json,
      totalStyles,
      start,
      limit,
      hasMore: start - 1 + page.length < totalStyles,
      resolution: catalog.resolution,
    };
    if (catalog.warnings !== undefined) out.warnings = catalog.warnings as unknown as Json;
    return out as Json;
  }
  if (action === 'get') {
    const detail = req.detail ?? 'full';
    const catalog = await readDocxStyles(t, {
      styleId: req.id as string,
      includeFormatting: true,
      start: 1,
      limit: 10,
    });
    const entry = catalog.styles[0];
    if (!entry) throw fail('style-not-found', `样式不存在：${req.id}`);
    const out: Record<string, Json> = {
      style: detailStyle(entry, detail) as unknown as Json,
    };
    if (detail !== 'direct' && catalog.docDefaults !== undefined) {
      out.docDefaults = catalog.docDefaults as unknown as Json;
    }
    return out as Json;
  }
  if (action === 'usage') {
    const start = req.start ?? DEFAULT_START;
    const limit = req.limit ?? DEFAULT_LIMIT;
    const id = req.id as string;
    const pkg = await loadStylesPackage(t.workFile);
    const slots = collectStyleSlots(pkg.stylesRoot);
    if (!slots.some((slot) => slot.id === id)) {
      throw fail('style-not-found', `样式不存在：${id}`);
    }
    const scan = scanContentReferences(pkg);
    const derived = derivedStyleIds(slots, id);
    const derivedSet = new Set(derived);
    const directHits = scan.hits.filter((hit) => hit.styleId === id);
    const indirectHits = scan.hits.filter(
      (hit) => hit.styleId !== id && derivedSet.has(hit.styleId),
    );
    const locations = [
      ...directHits.map((hit) => locationEntry(hit, 'direct')),
      ...indirectHits.map((hit) => locationEntry(hit, 'indirect')),
    ];
    const page = locations.slice(start - 1, start - 1 + limit);
    const seen = new Set<string>();
    const duplicates: string[] = [];
    for (const slot of slots) {
      if (seen.has(slot.id)) duplicates.push(slot.id);
      seen.add(slot.id);
    }
    const warnings = [
      ...new Set([
        ...scan.warnings,
        ...duplicates.map((duplicate) => `style-duplicate:${duplicate}`),
      ]),
    ];
    const complete = scan.complete && duplicates.length === 0;
    const out: Record<string, Json> = {
      id,
      directReferences: directHits.length,
      derivedStyles: derived as unknown as Json,
      indirectReferences: indirectHits.length,
      locations: page as unknown as Json,
      totalLocations: locations.length,
      start,
      limit,
      hasMore: start - 1 + page.length < locations.length,
      complete,
    };
    if (warnings.length > 0) out.warnings = warnings as unknown as Json;
    return out as Json;
  }
  // compare
  const pkg = await loadStylesPackage(t.workFile);
  const slots = collectStyleSlots(pkg.stylesRoot);
  const byId = new Map(slots.map((slot) => [slot.id, slot]));
  const left = byId.get(req.id as string);
  const right = byId.get(req.otherId as string);
  if (!left) throw fail('style-not-found', `样式不存在：${req.id}`);
  if (!right) throw fail('style-not-found', `样式不存在：${req.otherId}`);
  const differences: Array<{ field: string; left: Json; right: Json }> = [];
  const metaFields = ['name', 'type', 'basedOn', 'next', 'link', 'qFormat'] as const;
  for (const field of metaFields) {
    const l = left[field];
    const r = right[field];
    if (l !== r) {
      differences.push({ field, left: jsonValue(l), right: jsonValue(r) });
    }
  }
  const leftFormats = pkg.resolver.resolveStyleFormats(left.id);
  const rightFormats = pkg.resolver.resolveStyleFormats(right.id);
  compareFormats(differences, 'run', leftFormats?.run?.effective, rightFormats?.run?.effective);
  compareFormats(
    differences,
    'paragraph',
    leftFormats?.paragraph?.effective,
    rightFormats?.paragraph?.effective,
  );
  compareFormats(differences, 'run.direct', leftFormats?.run?.direct, rightFormats?.run?.direct);
  compareFormats(
    differences,
    'paragraph.direct',
    leftFormats?.paragraph?.direct,
    rightFormats?.paragraph?.direct,
  );
  return {
    id: req.id as string,
    otherId: req.otherId as string,
    differences: differences as unknown as Json,
  } as Json;
}

async function writeStyles(t: Task, req: StylesReq, signal?: AbortSignal): Promise<Json> {
  const action = req.action;
  const operations =
    action === 'batch' ? (req.operations as StyleWriteOperation[]) : [operationFromReq(req)];
  const result = await mutate<Json>(
    t,
    {
      prepare: async () => {
        throwIfAborted(signal, '样式写入已取消');
        const pkg = await loadStylesPackage(t.workFile);
        const originalSlots = collectStyleSlots(pkg.stylesRoot);
        const scan = scanContentReferences(pkg);
        const compat = planCompatibility(t, pkg.zip, true, signal);
        const plan = applyStyleOperations(pkg, operations, t.binary.version);
        const results = plan.results.map((entry) => {
          const impact = usageImpact(originalSlots, scan, entry.id);
          return {
            action: entry.action,
            id: entry.id,
            changedFields: entry.changedFields,
            impact: impact as unknown as Json,
          };
        });
        return async () => {
          throwIfAborted(signal, '样式写入已取消');
          if (plan.items.length === 0) {
            return {
              action: action === 'batch' ? 'batch' : action,
              results: results as unknown as Json,
            } as Json;
          }
          const res = await compat.batch(plan.items);
          if (res.exitCode !== 0) {
            const detail =
              res.warnings.map((warning) => `${warning.code}:${warning.message}`).join('; ') ||
              `退出码 ${res.exitCode}`;
            if (res.exitCode === 2) {
              throw fail('mutation-warning', `样式写入产生警告，已回滚草稿：${detail}`);
            }
            throw fail('mutation-failed', `样式写入失败（${detail}），已回滚草稿`);
          }
          const afterPkg = await loadStylesPackage(t.workFile);
          compat.verify(afterPkg.zip);
          if (canonicalStylesRoot(afterPkg.stylesRoot, t.binary.version) !== plan.expectedRoot) {
            throw fail(
              'write-unverified',
              '写入回读校验失败：样式部件内容与预期不一致，已回滚草稿',
            );
          }
          return {
            action: action === 'batch' ? 'batch' : action,
            results: results as unknown as Json,
          } as Json;
        };
      },
    },
    signal,
  );
  return result;
}

export async function styles(t: Task, req: StylesReq, signal?: AbortSignal): Promise<Json> {
  if (taskFormat(t) !== 'docx') {
    throw fail('unsupported-scope', '样式管理仅支持 DOCX 文档');
  }
  if (stylesNeedsWrite(req)) return await writeStyles(t, req, signal);
  return await readStyles(t, req);
}
