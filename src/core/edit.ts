/**
 * 编辑/执行主链路（设计稿 §8.1 / T14）。
 *
 * - `edit` 走 `policy.planEdit` → DOCX 写入层 `planWrite`（公式保护 + 合批）→ 单个写事务
 *   `mutate`（写前校验/快照、写后校验与回滚）；非 DOCX 只走三格式通用 batch。
 * - `exec` 只读意图直接执行，不进入写事务；写意图与 `edit` 共用同一 `mutate` 流程，
 *   受控 `raw-set` 与批项同样受公式保护。
 * - 写入成功后回读草稿核对：目标公式存在/不存在、未修改公式保留且文本结构一致、
 *   公式总数变化符合预期；不以 `validate` 单独判定保真。
 */
import type { BatchItem, CliResult } from './cli.js';
import { fail } from './errors.js';
import { mutate } from './mutation.js';
import { planEdit, planExec, type Intent } from './policy.js';
import type { Operation, Req } from './requests.js';
import type { Context, Task } from './tasks.js';
import {
  formatLiteralXpath,
  indexDocx,
  parseLiteralXpath,
  type DocIndex,
  type LiteralXpathSegment,
  type Location,
} from './docx/index.js';
import { compareFormula } from './docx/compare.js';
import { assertRawSetAllowed, planWrite, type WriteCheck, type WritePlan } from './docx/write.js';

function taskFormat(t: Task): string {
  const raw = typeof t.source?.format === 'string' ? t.source.format : '';
  const normalized = raw.trim().toLowerCase().replace(/^\./, '');
  if (normalized) return normalized;
  const name = `${t.workFile ?? ''}`.toLowerCase();
  if (name.endsWith('.pptx')) return 'pptx';
  if (name.endsWith('.xlsx')) return 'xlsx';
  return 'docx';
}

function batchItemToOperation(item: BatchItem): Operation {
  const op: Record<string, unknown> = { op: String(item.command ?? '') };
  for (const field of [
    'path',
    'parent',
    'type',
    'props',
    'before',
    'after',
    'index',
    'to',
    'path2',
  ]) {
    if (item[field] !== undefined) op[field] = item[field];
  }
  return op as unknown as Operation;
}

function intentsToOperations(intents: Intent[]): Operation[] {
  const ops: Operation[] = [];
  for (const intent of intents) {
    if (intent.kind === 'formula') ops.push(intent.op);
    else if (intent.kind === 'batch') {
      for (const item of intent.items) ops.push(batchItemToOperation(item));
    } else if (intent.kind === 'raw') {
      throw fail('unsupported-scope', 'raw-set 仅支持通过 officecli_exec 执行');
    } else {
      throw fail('unsupported-scope', `不支持的编辑意图：${intent.kind}`);
    }
  }
  return ops;
}

function rawSetArgs(intent: Extract<Intent, { kind: 'raw' }>): string[] {
  const args = [intent.part, '--xpath', intent.xpath, '--action', intent.action];
  if (intent.xml !== undefined) args.push('--xml', intent.xml);
  if (intent.attr !== undefined) args.push('--attr', intent.attr);
  return args;
}

function sameOmmlTree(expected: string, actual: string): boolean {
  if (expected.trim() === actual.trim()) return true;
  if (actual.trim() === '') return false;
  try {
    const verdict = compareFormula(
      { omml: expected } as Location,
      {
        rebuilt: actual,
        latex: 'verify',
        warnings: [],
      } as unknown as import('./docx/converter.js').RoundTrip,
    );
    return verdict.lossless;
  } catch {
    return false;
  }
}

async function verifyDocxWrite(
  t: Task,
  before: DocIndex,
  plan: WritePlan,
): Promise<CliResult | null> {
  if (plan.items.length === 0) return null;
  const after = await indexDocx(t);
  if (!plan.opaque) {
    const expected = before.equations.length + plan.expectedDelta;
    if (after.equations.length !== expected) {
      throw fail(
        'write-unverified',
        `写入回读校验失败：公式总数期望 ${expected}，实际 ${after.equations.length}`,
      );
    }
  }
  for (const check of plan.checks) {
    verifyCheck(after, check);
  }
  return null;
}

function verifyCheck(after: DocIndex, check: WriteCheck): void {
  const matches = after.equations.filter(
    (eq) => eq.part === check.part && eq.xpath === check.xpath,
  );
  if (check.kind === 'present') {
    if (matches.length !== 1) {
      throw fail(
        'write-unverified',
        `写入回读校验失败：${check.description}（预期位置 ${check.xpath} 命中 ${matches.length} 个公式）`,
      );
    }
    const actual = matches[0]?.omml ?? '';
    if (!sameOmmlTree(check.expectedOmml, actual)) {
      throw fail(
        'write-unverified',
        `写入回读校验失败：${check.description}（位置 ${check.xpath} 的 OMML 与预期不一致）`,
      );
    }
    return;
  }
  for (const match of matches) {
    if (check.removedOmml.trim() !== '' && sameOmmlTree(check.removedOmml, match.omml ?? '')) {
      throw fail(
        'write-unverified',
        `写入回读校验失败：${check.description}（${check.xpath} 仍存在被删除公式）`,
      );
    }
  }
}

async function runDocxWrite(t: Task, ops: Operation[]): Promise<CliResult> {
  return await mutate(t, async () => {
    const before = await indexDocx(t);
    const plan = await planWrite(t, before, ops);
    if (plan.items.length === 0) {
      return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
    }
    const res = await t.cli.runBatch(t.workFile, plan.items);
    if (res.exitCode === 0) {
      await verifyDocxWrite(t, before, plan);
    }
    return res;
  });
}

function insertedRootQName(xml: string | undefined): string | undefined {
  const match = /^\s*<\s*([A-Za-z_][\w.-]*:[A-Za-z_][\w.-]*)/.exec(xml ?? '');
  return match ? (match[1] as string) : undefined;
}

/**
 * 预测一次 raw-set 对既有公式字面 XPath 的位移：
 * 只看公式路径在目标同父层上的那一段；父层不同直接原位不变。
 * 同父层只有在节点类型（qname）相同且序号受目标动作影响时才改末段序号；
 * 无法证明唯一结果时返回 null。
 */
function predictRawSetXpath(
  eqXpath: string,
  parentWithSlash: string,
  targetLast: LiteralXpathSegment,
  action: Extract<Intent, { kind: 'raw' }>['action'],
  insertedQName: string | undefined,
): string | null {
  if (action === 'setattr') return eqXpath;
  const parentSlash = parentWithSlash === '/' ? '/' : `${parentWithSlash}/`;
  if (!eqXpath.startsWith(parentSlash)) return eqXpath;
  const restStart = parentSlash.length;
  const rest = eqXpath.slice(restStart);
  const segEnd = rest.indexOf('/');
  const seg = segEnd < 0 ? rest : rest.slice(0, segEnd);
  const match = /^([A-Za-z_][\w.-]*:[A-Za-z_][\w.-]*)(?:\[(\d+)\])?$/.exec(seg);
  if (!match) return null;
  const eqQName = match[1] as string;
  const ord = match[2] === undefined ? 1 : Number(match[2]);
  if (!Number.isInteger(ord) || ord < 1) return null;
  if (eqQName !== targetLast.qname) {
    const insertsHere =
      action === 'insertbefore' || action === 'insertafter' || action === 'replace';
    return insertsHere && insertedQName === eqQName ? null : eqXpath;
  }
  const tord = targetLast.ordinal;
  let nextOrd: number;
  if (action === 'insertbefore' || action === 'insertafter') {
    if (!insertedQName) return null;
    if (insertedQName !== targetLast.qname) return eqXpath;
    const shifts = action === 'insertbefore' ? ord >= tord : ord > tord;
    nextOrd = shifts ? ord + 1 : ord;
  } else if (action === 'replace' && insertedQName === targetLast.qname) {
    return eqXpath;
  } else if (action === 'remove' || action === 'replace') {
    if (action === 'replace' && !insertedQName) return null;
    if (ord === tord) return null;
    nextOrd = ord > tord ? ord - 1 : ord;
  } else {
    return null;
  }
  if (nextOrd === ord) return eqXpath;
  const optionalOne = parentWithSlash === '/' || parentWithSlash === '/w:document';
  const newSeg = optionalOne ? eqQName : `${eqQName}[${nextOrd}]`;
  return `${eqXpath.slice(0, restStart)}${newSeg}${eqXpath.slice(restStart + seg.length)}`;
}

/**
 * raw-set 写后回读校验：按部件、顺序、预测位置与完整 OMML 核对原有公式，
 * 不允许乱序/交换/错位/改写，也不接受多余位移（如误把前插改到别段）。
 * 可证明新增的公式（插在旁侧的新公式）允许存在，但原公式必须按原顺序完整保留。
 */
async function verifyRawSetWrite(
  t: Task,
  before: DocIndex,
  intent: Extract<Intent, { kind: 'raw' }>,
): Promise<void> {
  const after = await indexDocx(t);
  const targetSegments = parseLiteralXpath(intent.xpath);
  if (!targetSegments || targetSegments.length === 0) {
    throw fail(
      'write-unverified',
      `写入回读校验失败：raw-set 目标 XPath 无法规范化（${intent.xpath}）`,
    );
  }
  const lastIndex = targetSegments.length - 1;
  const targetLast = targetSegments[lastIndex] as LiteralXpathSegment;
  const parentWithSlash =
    lastIndex === 0 ? '/' : `/${formatLiteralXpath(targetSegments.slice(0, lastIndex))}`;
  const insertedQName = insertedRootQName(intent.xml);
  const expected = before.equations.map((eq) => {
    if (eq.part !== intent.part) return { eq, xpath: eq.xpath };
    const next = predictRawSetXpath(
      eq.xpath,
      parentWithSlash,
      targetLast,
      intent.action,
      insertedQName,
    );
    if (next === null) {
      throw fail(
        'write-unverified',
        `写入回读校验失败：raw-set ${intent.action} 后无法核验原公式位置（${eq.path}）`,
      );
    }
    return { eq, xpath: next };
  });
  let cursor = 0;
  for (const exp of expected) {
    let found = -1;
    for (let j = cursor; j < after.equations.length; j += 1) {
      const actual = after.equations[j] as Location;
      if (
        actual.part === exp.eq.part &&
        actual.xpath === exp.xpath &&
        (actual.omml ?? '') === (exp.eq.omml ?? '')
      ) {
        found = j;
        break;
      }
    }
    if (found < 0) {
      throw fail(
        'write-unverified',
        `写入回读校验失败：raw-set ${intent.action} 后原公式部件、顺序、位置或完整 OMML 被改动（${exp.eq.path}，期望位置 ${exp.xpath}）`,
      );
    }
    cursor = found + 1;
  }
}

function guardDirectDocxWriteArgs(index: DocIndex, verb: string, args: string[]): void {
  if (!['add', 'set', 'remove', 'move', 'swap'].includes(verb)) return;
  for (const arg of args) {
    if (typeof arg !== 'string' || !arg.startsWith('/') || arg.startsWith('//')) continue;
    const exact = index.equations.find((eq) => eq.path === arg);
    const containing = index.equations.filter((eq) => eq.path.startsWith(`${arg}/`));
    const inside = index.equations.filter((eq) => arg.startsWith(`${eq.path}/`));
    const hit = exact ?? containing[0] ?? inside[0];
    if (!hit) continue;
    if (verb === 'remove' && exact) continue; // 显式删除公式节点可等价 remove_equation
    throw fail(
      'lossy-overwrite',
      `拒绝通过 exec ${verb} 直接改写公式或含公式父节点（${arg}，涉及 ${hit.path}）；请使用结构化公式操作。原 OMML：${hit.omml ?? ''}`,
    );
  }
}

export async function edit(ctx: Context, t: Task, ops: Operation[]): Promise<CliResult> {
  const intents = await planEdit(ctx, t, ops);
  const format = taskFormat(t);
  if (format !== 'docx') {
    const items: BatchItem[] = [];
    for (const intent of intents) {
      if (intent.kind === 'batch') items.push(...intent.items);
      else if (intent.kind === 'formula') {
        throw fail('unsupported-scope', `${format} 不支持结构化公式编辑操作`);
      } else {
        throw fail('unsupported-scope', `${format} 不支持该编辑意图`);
      }
    }
    if (items.length === 0) {
      throw fail('invalid-argument', 'operations 未产生可执行的写入项');
    }
    return await mutate(t, async () => await t.cli.runBatch(t.workFile, items));
  }
  const ordered = intentsToOperations(intents);
  return await runDocxWrite(t, ordered);
}

export async function exec(ctx: Context, t: Task, req: Req<'exec'>): Promise<CliResult> {
  const intents = await planExec(ctx, t, req);
  const intent = intents[0];
  if (!intent) throw fail('invalid-argument', 'exec 未产生可执行意图');
  if (intent.kind === 'cli-read') {
    // 只读执行绝不进入写事务，也不创建 last-good 快照或触发写后校验。
    return await t.cli.runCommand(t.workFile, intent.verb, intent.args);
  }
  const format = taskFormat(t);
  if (format !== 'docx') {
    return await mutate(t, async () => {
      if (intent.kind === 'batch') {
        return await t.cli.runBatch(t.workFile, intent.items);
      }
      if (intent.kind === 'raw') {
        return await t.cli.runCommand(t.workFile, 'raw-set', rawSetArgs(intent));
      }
      if (intent.kind === 'cli-write') {
        return await t.cli.runCommand(t.workFile, intent.verb, intent.args);
      }
      throw fail('unsupported-scope', `${format} 不支持该执行意图`);
    });
  }

  if (intent.kind === 'batch') {
    const ops = intent.items.map(batchItemToOperation);
    return await runDocxWrite(t, ops);
  }

  return await mutate(t, async () => {
    if (intent.kind === 'raw') {
      const before = await indexDocx(t);
      assertRawSetAllowed({
        index: before,
        part: intent.part,
        xpath: intent.xpath,
        action: intent.action,
      });
      const res = await t.cli.runCommand(t.workFile, 'raw-set', rawSetArgs(intent));
      if (res.exitCode === 0) await verifyRawSetWrite(t, before, intent);
      return res;
    }
    if (intent.kind === 'cli-write') {
      const index = await indexDocx(t);
      guardDirectDocxWriteArgs(index, intent.verb, intent.args);
      return await t.cli.runCommand(t.workFile, intent.verb, intent.args);
    }
    if (intent.kind === 'formula') {
      throw fail('unsupported-scope', '公式结构化操作请使用 officecli_edit');
    }
    throw fail('unsupported-scope', '不支持的执行意图');
  });
}
