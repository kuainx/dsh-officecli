/**
 * 首版 OfficeCLI 批量公式转换器与往返（原始 OMML → LaTeX → 重建 OMML）编排（设计稿 §6.2 / T11）。
 *
 * 安全与保真边界：
 * - 反向提取只使用 `query equation` 与 `get` 子节点返回的反解析 LaTeX，按 T10 逻辑路径核对；
 *   不对不上号的项返回带原因的失败，不猜测配对。
 * - 正向重建只把非空 LaTeX 放入本任务私有目录里的空模板副本，用一次 `batch --input` 追加公式；
 *   不向重建器提供原 OMML，不原地写随包模板，结束后清理临时副本。
 * - 逐项告警只有能唯一归因时才隔离到对应公式；不能归因时整组标记未证无损且不缓存。
 */
import { constants as fsConstants } from 'node:fs';
import { copyFile, mkdir, rm } from 'node:fs/promises';
import { randomBytes } from 'node:crypto';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { isAbortError, throwIfAborted } from '../errors.js';
import type { Task } from '../tasks.js';
import { indexDocx, readDocxParaIds, type DocIndex, type EquationMode } from './index.js';

export const ROUNDTRIP_RULES_VERSION = '1';
export const EMPTY_TEMPLATE_PATH = fileURLToPath(
  new URL('../../../../assets/empty.docx', import.meta.url),
);

export interface FormulaInput {
  id: string;
  mode: EquationMode;
  value: string;
  /** T10 逻辑路径；仅 ommlToLatexBatch 借助它核对 officecli 输出，重建阶段绝不传给转换器。 */
  path?: string;
}

export interface Conversion {
  id: string;
  value: string;
  warnings: string[];
  error?: string;
}

export interface FormulaConverter {
  readonly id: string;
  ommlToLatexBatch(items: FormulaInput[]): Promise<Conversion[]>;
  latexToOmmlBatch(items: FormulaInput[]): Promise<Conversion[]>;
}

export interface RoundTrip {
  id: string;
  path: string;
  mode: EquationMode;
  /** 原始 OMML（来自 T10 Location.omml）。 */
  original: string;
  /** 反解析 LaTeX 预览；提取失败时缺省。 */
  latex?: string;
  /** 由 LaTeX 重建的 OMML；重建未验证时缺省。 */
  rebuilt?: string;
  warnings: string[];
  /** 失败或未证无损原因；缺省表示两阶段均成功。 */
  error?: string;
}

type OfficeNode = {
  path?: unknown;
  type?: unknown;
  text?: unknown;
  format?: { mode?: unknown };
  children?: unknown;
};
interface NodeHit {
  node: OfficeNode;
  duplicate: boolean;
}

function errorMessage(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

function collectEquationNodes(value: unknown, out: Map<string, NodeHit>): void {
  if (Array.isArray(value)) {
    for (const entry of value) collectEquationNodes(entry, out);
    return;
  }
  if (!value || typeof value !== 'object') return;
  const obj = value as Record<string, unknown>;
  if (obj.type === 'equation' && typeof obj.path === 'string' && obj.path.length > 0) {
    const existing = out.get(obj.path);
    if (existing) existing.duplicate = true;
    else out.set(obj.path, { node: obj as OfficeNode, duplicate: false });
  }
  if (Array.isArray(obj.children)) collectEquationNodes(obj.children, out);
}

function extractFormulaMap(data: unknown): Map<string, NodeHit> {
  const out = new Map<string, NodeHit>();
  if (data && typeof data === 'object' && Array.isArray((data as { results?: unknown }).results)) {
    collectEquationNodes((data as { results: unknown[] }).results, out);
  } else if (Array.isArray(data)) {
    collectEquationNodes(data, out);
  }
  return out;
}

/** 公式所在最近段落路径（如 `/body/p[1]/hyperlink[1]/oMath[1]` → `/body/p[1]`），用于 get 子节点反查。 */
function paragraphAncestor(logicalPath: string): string | null {
  const match = /^(.*\/p\[[^\]]+\])/.exec(logicalPath);
  if (match?.[1]) return match[1];
  return null;
}

function extractCommandToken(diagnostic: string): string | null {
  const match = /\\[A-Za-z@]+\*?|\\[^A-Za-z\s]/.exec(diagnostic);
  return match?.[0] ?? null;
}

/** 把 officecli 输出的 `p[@paraId=XXXX]` 段落路径归一为 T10 顺序逻辑路径。 */
function normalizeParaIdPath(logicalPath: string, paraIds: Record<string, string>): string {
  const match = /^(.*\/)p\[@paraId=([^\]]+)\](.*)$/.exec(logicalPath);
  if (!match) return logicalPath;
  const paraPath = paraIds[(match[2] ?? '').trim().toLowerCase()];
  if (!paraPath) return logicalPath;
  return `${paraPath}${match[3] ?? ''}`;
}

function conversionFailure(id: string, error: string, warning?: string): Conversion {
  return warning
    ? { id, value: '', warnings: [warning], error }
    : { id, value: '', warnings: [], error };
}

export class OfficeCliFormulaConverter implements FormulaConverter {
  readonly id: string;
  private readonly task: Task;
  private paraIdsPromise?: Promise<Record<string, string>>;

  constructor(
    task: Task,
    private readonly signal?: AbortSignal,
  ) {
    this.task = task;
    this.id = `officecli:${task.binary.version}`;
  }

  private async loadParaIds(): Promise<Record<string, string>> {
    if (!this.paraIdsPromise) {
      this.paraIdsPromise = readDocxParaIds(this.task.workFile).catch(() => ({}));
    }
    return await this.paraIdsPromise;
  }

  private async normalizeHitMap(map: Map<string, NodeHit>): Promise<void> {
    let needs = false;
    for (const key of map.keys()) {
      if (key.includes('[@paraId=')) {
        needs = true;
        break;
      }
    }
    if (!needs) return;
    const paraIds = await this.loadParaIds();
    const next = new Map<string, NodeHit>();
    for (const [key, hit] of map) {
      const normalized = normalizeParaIdPath(key, paraIds);
      const existing = next.get(normalized);
      if (existing) existing.duplicate = true;
      else next.set(normalized, hit);
    }
    map.clear();
    for (const [key, value] of next) map.set(key, value);
  }

  async ommlToLatexBatch(items: FormulaInput[]): Promise<Conversion[]> {
    if (!Array.isArray(items) || items.length === 0) return [];

    let queryMap: Map<string, NodeHit>;
    try {
      throwIfAborted(this.signal);
      const res = await this.task.cli.runCommand(
        this.task.workFile,
        'query',
        ['equation'],
        this.signal,
      );
      throwIfAborted(this.signal);
      queryMap = extractFormulaMap(res.data);
      await this.normalizeHitMap(queryMap);
    } catch (err) {
      if (isAbortError(err)) throw err;
      const detail = errorMessage(err);
      return items.map((item) =>
        conversionFailure(item.id, 'conversion-failed', `query equation 失败：${detail}`),
      );
    }

    const getCache = new Map<string, { map: Map<string, NodeHit>; error?: string }>();
    const results: Conversion[] = [];

    for (const item of items) {
      if (typeof item.path !== 'string' || item.path.length === 0) {
        results.push(
          conversionFailure(item.id, 'not-aligned', '缺少公式逻辑路径，无法与 officecli 输出对齐'),
        );
        continue;
      }
      const logicalPath = item.path;
      let hit = queryMap.get(logicalPath);
      let lookupError: string | undefined;
      if (!hit) {
        const parent = paragraphAncestor(logicalPath);
        if (parent) {
          let cached = getCache.get(parent);
          if (!cached) {
            try {
              throwIfAborted(this.signal);
              const res = await this.task.cli.runCommand(
                this.task.workFile,
                'get',
                [parent],
                this.signal,
              );
              throwIfAborted(this.signal);
              const fetched = extractFormulaMap(res.data);
              await this.normalizeHitMap(fetched);
              cached = { map: fetched };
            } catch (err) {
              if (isAbortError(err)) throw err;
              cached = { map: new Map(), error: errorMessage(err) };
            }
            getCache.set(parent, cached);
          }
          hit = cached.map.get(logicalPath);
          lookupError = cached.error;
        }
      }
      if (!hit) {
        const detail = lookupError ? `（${lookupError}）` : '';
        results.push(
          conversionFailure(
            item.id,
            'not-aligned',
            `未在 officecli 输出中定位公式路径 ${logicalPath}${detail}`,
          ),
        );
        continue;
      }
      if (hit.duplicate) {
        results.push(
          conversionFailure(
            item.id,
            'not-aligned',
            `officecli 输出中公式路径不唯一：${logicalPath}`,
          ),
        );
        continue;
      }
      const node = hit.node;
      const nodeMode =
        node.format && typeof node.format.mode === 'string' ? node.format.mode : undefined;
      if (nodeMode !== item.mode) {
        results.push(
          conversionFailure(
            item.id,
            'mode-mismatch',
            `公式模式不一致：期望 ${item.mode}，实际 ${String(nodeMode ?? 'unknown')}`,
          ),
        );
        continue;
      }
      const text = typeof node.text === 'string' ? node.text : '';
      if (text.trim() === '') {
        results.push(conversionFailure(item.id, 'empty-latex', '反解析 LaTeX 为空，不能证明无损'));
        continue;
      }
      results.push({ id: item.id, value: text, warnings: [] });
    }
    return results;
  }

  async latexToOmmlBatch(items: FormulaInput[]): Promise<Conversion[]> {
    if (!Array.isArray(items) || items.length === 0) return [];
    const results: Conversion[] = items.map((item) => ({ id: item.id, value: '', warnings: [] }));
    const toSend: Array<{ item: FormulaInput; index: number }> = [];

    items.forEach((item, index) => {
      if (item.mode !== 'inline' && item.mode !== 'display') {
        results[index] = conversionFailure(
          item.id,
          'invalid-mode',
          `公式模式非法：${String(item.mode)}`,
        );
        return;
      }
      if (typeof item.value !== 'string' || item.value.trim() === '') {
        results[index] = conversionFailure(item.id, 'empty-latex', 'LaTeX 为空，未送入重建批次');
        return;
      }
      toSend.push({ item, index });
    });
    if (toSend.length === 0) return results;

    let tmpFile: string | undefined;
    try {
      throwIfAborted(this.signal);
      await mkdir(this.task.internal, { recursive: true });
      tmpFile = path.join(
        this.task.internal,
        `rebuild-${process.pid}-${randomBytes(6).toString('hex')}.docx`,
      );
      await copyFile(EMPTY_TEMPLATE_PATH, tmpFile, fsConstants.COPYFILE_EXCL);

      // 只提交 LaTeX 与 mode；不向重建器提供原 OMML 或带公式的草稿。
      const batchItems = toSend.map(({ item }) => ({
        command: 'add',
        parent: '/body',
        type: 'equation',
        props: { mode: item.mode, formula: item.value },
      }));

      let batchRes;
      try {
        throwIfAborted(this.signal);
        batchRes = await this.task.cli.runBatch(tmpFile, batchItems, this.signal);
        throwIfAborted(this.signal);
      } catch (err) {
        if (isAbortError(err)) throw err;
        const detail = errorMessage(err);
        for (const { index } of toSend) {
          results[index] = conversionFailure(
            results[index]!.id,
            'conversion-failed',
            `公式重建失败：${detail}`,
          );
        }
        return results;
      }

      const data = batchRes.data as { results?: unknown } | null;
      const rawResults =
        data && typeof data === 'object' && Array.isArray(data.results) ? data.results : null;
      let misalignedReason = '';
      if (!rawResults) misalignedReason = '批处理输出缺少 results 结果列表';
      else if (rawResults.length !== toSend.length) {
        misalignedReason = `批处理结果项数不符：期望 ${toSend.length}，实际 ${rawResults.length}`;
      } else {
        for (let pos = 0; pos < toSend.length; pos += 1) {
          const r = rawResults[pos] as { index?: unknown; success?: unknown } | null | undefined;
          if (!r || typeof r !== 'object' || r.index !== pos || r.success !== true) {
            misalignedReason = `批处理第 ${pos + 1} 项结果乱序或失败`;
            break;
          }
        }
      }
      if (misalignedReason) {
        for (const { index } of toSend) {
          results[index] = conversionFailure(
            results[index]!.id,
            'rebuild-unverified',
            misalignedReason,
          );
        }
        return results;
      }

      // 逐项告警归因：显式索引优先；unrecognized_latex_command 仅在命令只出现在一个输入时归因。
      const attributed = new Map<number, Array<{ error: string; warning: string }>>();
      const unattributed: string[] = [];
      const attach = (pos: number, code: string, diagnostic: string): void => {
        const list = attributed.get(pos) ?? [];
        list.push({ error: code, warning: diagnostic });
        attributed.set(pos, list);
      };
      for (const warning of batchRes.warnings ?? []) {
        const diagnostic =
          warning.message && warning.message.trim() ? warning.message : warning.code;
        if (
          typeof warning.index === 'number' &&
          Number.isInteger(warning.index) &&
          warning.index >= 0 &&
          warning.index < toSend.length
        ) {
          attach(warning.index, warning.code, diagnostic);
          continue;
        }
        if (warning.code === 'unrecognized_latex_command') {
          const token = extractCommandToken(diagnostic);
          const matches: number[] = [];
          if (token) {
            toSend.forEach(({ item }, pos) => {
              if (item.value.includes(token)) matches.push(pos);
            });
          }
          if (matches.length === 1) {
            attach(matches[0]!, warning.code, diagnostic);
            continue;
          }
        }
        unattributed.push(diagnostic);
      }
      if (unattributed.length > 0) {
        for (const { index } of toSend) {
          results[index] = {
            id: results[index]!.id,
            value: '',
            warnings: [...unattributed],
            error: 'unattributed-warning',
          };
        }
        return results;
      }

      // 读回重建文档 XML 索引，核对数量、顺序与各公式模式；不按公式文本配对。
      let rebuilt: DocIndex;
      try {
        rebuilt = await indexDocx({ workFile: tmpFile } as Task);
      } catch (err) {
        const detail = errorMessage(err);
        for (const { index } of toSend) {
          results[index] = conversionFailure(
            results[index]!.id,
            'rebuild-unverified',
            `读回重建文档失败：${detail}`,
          );
        }
        return results;
      }
      if (rebuilt.equations.length !== toSend.length) {
        const reason = `重建公式数量不符：期望 ${toSend.length}，实际 ${rebuilt.equations.length}`;
        for (const { index } of toSend) {
          results[index] = conversionFailure(results[index]!.id, 'rebuild-unverified', reason);
        }
        return results;
      }
      for (let pos = 0; pos < toSend.length; pos += 1) {
        const eq = rebuilt.equations[pos]!;
        if (eq.part !== '/document' || eq.mode !== toSend[pos]!.item.mode) {
          const reason = `重建公式第 ${pos + 1} 项的模式或部件与输入不一致`;
          for (const { index } of toSend) {
            results[index] = conversionFailure(results[index]!.id, 'rebuild-unverified', reason);
          }
          return results;
        }
      }
      for (let pos = 0; pos < toSend.length; pos += 1) {
        const { index } = toSend[pos]!;
        const eq = rebuilt.equations[pos]!;
        const base: Conversion = { id: results[index]!.id, value: eq.omml ?? '', warnings: [] };
        for (const item of attributed.get(pos) ?? []) {
          base.warnings.push(item.warning);
          if (!base.error) base.error = item.error;
        }
        results[index] = base;
      }
      return results;
    } finally {
      if (tmpFile) await rm(tmpFile, { force: true }).catch(() => undefined);
    }
  }
}

/* ------------------------------ roundTrip 编排与缓存 ------------------------------ */

const roundTripCache = new WeakMap<Task, Map<string, Map<string, RoundTrip>>>();

// 可复现、与瞬时进程故障无关的转换结论才允许缓存；结构错位/未归因告警/进程失败不缓存。
const STABLE_ERRORS = new Set([
  'empty-latex',
  'not-aligned',
  'mode-mismatch',
  'unrecognized_latex_command',
  'invalid-mode',
]);

function cloneRoundTrips(source: Map<string, RoundTrip>): Map<string, RoundTrip> {
  return new Map([...source].map(([id, rt]) => [id, { ...rt, warnings: [...rt.warnings] }]));
}

type NormalizedConversions =
  | { ok: true; byId: Map<string, Conversion> }
  | { ok: false; reason: string };

function normalizeConversions(items: FormulaInput[], raw: unknown): NormalizedConversions {
  if (!Array.isArray(raw)) return { ok: false, reason: '转换器未返回结果数组' };
  if (raw.length !== items.length)
    return { ok: false, reason: `转换结果项数不符：输入 ${items.length}，返回 ${raw.length}` };
  const expected = new Set(items.map((item) => item.id));
  const byId = new Map<string, Conversion>();
  for (const entry of raw) {
    if (!entry || typeof entry !== 'object') return { ok: false, reason: '转换结果项不是对象' };
    const c = entry as Record<string, unknown>;
    if (typeof c.id !== 'string' || !expected.has(c.id))
      return { ok: false, reason: `转换结果包含未知 ID：${String(c.id)}` };
    if (byId.has(c.id)) return { ok: false, reason: `转换结果包含重复 ID：${c.id}` };
    const warnings = Array.isArray(c.warnings)
      ? c.warnings.filter((w): w is string => typeof w === 'string')
      : [];
    const conv: Conversion = {
      id: c.id,
      value: typeof c.value === 'string' ? c.value : '',
      warnings,
    };
    if (typeof c.error === 'string' && c.error.length > 0) conv.error = c.error;
    byId.set(c.id, conv);
  }
  for (const id of expected) {
    if (!byId.has(id)) return { ok: false, reason: `转换结果缺少 ID：${id}` };
  }
  return { ok: true, byId };
}

export async function roundTrip(
  t: Task,
  index: DocIndex,
  converter: FormulaConverter,
): Promise<Map<string, RoundTrip>> {
  const equations = index.equations ?? [];
  if (equations.length === 0) return new Map();

  const cacheKey = `${index.sha256}|${converter.id}|${ROUNDTRIP_RULES_VERSION}`;
  let taskCache = roundTripCache.get(t);
  const cached = taskCache?.get(cacheKey);
  if (cached) return cloneRoundTrips(cached);

  const phase1Items: FormulaInput[] = equations.map((eq) => ({
    id: eq.id,
    mode: eq.mode ?? 'inline',
    value: eq.omml ?? '',
    path: eq.path,
  }));
  const raw1 = await converter.ommlToLatexBatch(phase1Items);
  const norm1 = normalizeConversions(phase1Items, raw1);

  const entries = new Map<string, RoundTrip>();
  if (!norm1.ok) {
    for (const eq of equations) {
      entries.set(eq.id, {
        id: eq.id,
        path: eq.path,
        mode: eq.mode ?? 'inline',
        original: eq.omml ?? '',
        warnings: [norm1.reason],
        error: 'response-invalid',
      });
    }
  } else {
    for (const eq of equations) {
      const conv = norm1.byId.get(eq.id)!;
      const rt: RoundTrip = {
        id: eq.id,
        path: eq.path,
        mode: eq.mode ?? 'inline',
        original: eq.omml ?? '',
        warnings: [...conv.warnings],
      };
      if (conv.error) rt.error = conv.error;
      else if (conv.value.trim() === '') rt.error = 'empty-latex';
      else rt.latex = conv.value;
      entries.set(eq.id, rt);
    }
  }

  // 第二阶段仅传递 {id, mode, value(LaTeX)}：不把原始 OMML 或路径交给重建器。
  const phase2Targets = [...entries.values()].filter(
    (rt) => rt.error === undefined && rt.latex !== undefined,
  );
  if (phase2Targets.length > 0) {
    const phase2Items: FormulaInput[] = phase2Targets.map((rt) => ({
      id: rt.id,
      mode: rt.mode,
      value: rt.latex as string,
    }));
    const raw2 = await converter.latexToOmmlBatch(phase2Items);
    const norm2 = normalizeConversions(phase2Items, raw2);
    if (!norm2.ok) {
      for (const rt of phase2Targets) {
        rt.error = 'response-invalid';
        rt.warnings.push(norm2.reason);
      }
    } else {
      for (const rt of phase2Targets) {
        const conv = norm2.byId.get(rt.id)!;
        rt.warnings.push(...conv.warnings);
        if (conv.error) rt.error = conv.error;
        else if (conv.value.trim() === '') rt.error = 'empty-output';
        else rt.rebuilt = conv.value;
      }
    }
  }

  const cacheable = [...entries.values()].every((rt) => !rt.error || STABLE_ERRORS.has(rt.error));
  if (cacheable) {
    taskCache = taskCache ?? new Map();
    roundTripCache.set(t, taskCache);
    taskCache.set(cacheKey, cloneRoundTrips(entries));
  }
  return entries;
}
