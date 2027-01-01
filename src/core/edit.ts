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
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import type {
  Attr as XmlDomAttr,
  Document as XmlDomDocument,
  Element as XmlDomElement,
  Node as XmlDomNode,
} from '@xmldom/xmldom';
import { fail, throwIfAborted } from './errors.js';
import { mutate } from './mutation.js';
import { planEdit, planExec, type Intent } from './policy.js';
import type { Operation, Req } from './requests.js';
import type { Context, Task } from './tasks.js';
import { indexDocx, readZipXmlEntries, type DocIndex, type Location } from './docx/index.js';
import { planCompatibility } from './docx/compat.js';
import { compareFormula } from './docx/compare.js';
import { assertRawSetAllowed, planWrite, type WriteCheck, type WritePlan } from './docx/write.js';
import { enforceStyleGuard, snapshotStyleGuard } from './docx/style-edit.js';
import { normalizeFormat } from './paths.js';

function taskFormat(t: Task): string {
  const normalized = normalizeFormat(t.source?.format);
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

const MATH_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function isElement(node: XmlDomNode): node is XmlDomElement {
  return node.nodeType === 1;
}

function domNs(node: XmlDomNode): string {
  return node.namespaceURI ?? '';
}

function domLocal(node: XmlDomNode): string {
  return (
    node.localName ??
    String(node.nodeName ?? '')
      .split(':')
      .pop() ??
    ''
  );
}

function parseXmlDom(xml: string): XmlDomDocument | undefined {
  const text = xml.replace(/^\uFEFF/, '');
  if (/<!DOCTYPE|<!ENTITY/i.test(text)) return undefined;
  let parseError: Error | undefined;
  const parser = new DOMParser({
    onError: (level: string, msg: string) => {
      if (level === 'error' || level === 'fatalError') parseError = new Error(msg);
    },
  } as never);
  try {
    const doc = parser.parseFromString(text, 'text/xml');
    return parseError ? undefined : doc;
  } catch {
    return undefined;
  }
}

function hasBookmarkMarker(xml: string | undefined): boolean {
  if (typeof xml !== 'string') return false;
  if (!xml.includes('bookmarkStart') && !xml.includes('bookmarkEnd')) return false;
  const doc = parseXmlDom(xml);
  // 解析失败时按含书签处理，避免校验被畸形 XML 绕过。
  if (!doc) return true;
  const root = doc.documentElement;
  if (!root) return true;
  let found = false;
  const walk = (node: XmlDomNode): void => {
    if (found) return;
    if (isElement(node)) {
      const local = domLocal(node);
      if (local === 'bookmarkStart' || local === 'bookmarkEnd') {
        found = true;
        return;
      }
    }
    const kids = node.childNodes;
    for (let i = 0; i < kids.length; i += 1) {
      const child = kids[i];
      if (child) walk(child);
    }
  };
  walk(root);
  return found;
}

function serializeDomNode(node: XmlDomNode): string {
  return new XMLSerializer().serializeToString(node as never);
}

function bookmarkFormulaRoots(xml: string): string[] | null {
  if (!hasBookmarkMarker(xml)) return [];
  const doc = parseXmlDom(xml);
  const root = doc?.documentElement;
  if (!root) return null;
  const roots: XmlDomNode[] = [];
  const walk = (node: XmlDomNode, inside: boolean): void => {
    let nextInside = inside;
    if (isElement(node)) {
      const ns = domNs(node);
      const local = domLocal(node);
      const isMath = ns === MATH_NS && (local === 'oMath' || local === 'oMathPara');
      if (isMath && !inside) {
        roots.push(node);
        nextInside = true;
      }
    }
    const kids = node.childNodes;
    if (!kids) return;
    for (let i = 0; i < kids.length; i += 1) {
      const child = kids[i];
      if (child) walk(child, nextInside);
    }
  };
  walk(root, false);
  return roots.map(serializeDomNode).filter((formula) => hasBookmarkMarker(formula));
}

interface BookmarkPathEntry {
  ns: string;
  local: string;
  /** 同父元素中忽略 w:proofErr 后的元素序号。 */
  position: number;
}

function bookmarkSignature(xml: string): string | null {
  const doc = parseXmlDom(xml);
  const root = doc?.documentElement;
  if (!root) return null;
  const signatures: string[] = [];
  const walk = (node: XmlDomNode, ancestors: BookmarkPathEntry[], position: number): void => {
    if (isElement(node)) {
      const entry: BookmarkPathEntry = {
        ns: domNs(node),
        local: domLocal(node),
        position,
      };
      if (entry.local === 'bookmarkStart' || entry.local === 'bookmarkEnd') {
        const formulaIndex = ancestors.findIndex(
          (ancestor) =>
            ancestor.ns === MATH_NS &&
            (ancestor.local === 'oMath' || ancestor.local === 'oMathPara'),
        );
        const chain =
          formulaIndex >= 0
            ? ancestors
                .slice(formulaIndex)
                .map((ancestor) => `${ancestor.ns}|${ancestor.local}[${ancestor.position}]`)
            : [];
        const attrs: Array<[string, string]> = [];
        const list = node.attributes;
        if (list) {
          for (let i = 0; i < list.length; i += 1) {
            const attr = list[i] as XmlDomAttr | undefined;
            if (!attr) continue;
            const rawName = attr.name ?? attr.localName ?? '';
            if (rawName === 'xmlns' || rawName.startsWith('xmlns:')) continue;
            const local = attr.localName ?? rawName.split(':').pop() ?? rawName;
            attrs.push([`${attr.namespaceURI ?? ''}|${local}`, attr.value ?? '']);
          }
        }
        attrs.sort((a, b) =>
          a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : a[1] < b[1] ? -1 : a[1] > b[1] ? 1 : 0,
        );
        signatures.push(
          JSON.stringify({
            tag: `${entry.ns}|${entry.local}`,
            chain,
            siblingIndex: position,
            attrs,
          }),
        );
      }
      const path = ancestors.concat(entry);
      const children = node.childNodes;
      let ordinal = 0;
      for (let i = 0; i < children.length; i += 1) {
        const child = children[i];
        if (!child) continue;
        if (isElement(child)) {
          const ignored = domNs(child) === W_NS && domLocal(child) === 'proofErr';
          if (!ignored) ordinal += 1;
          walk(child, path, ordinal);
        } else {
          walk(child, path, ordinal + 1);
        }
      }
      return;
    }
    const children = node.childNodes;
    if (!children) return;
    for (let i = 0; i < children.length; i += 1) {
      const child = children[i];
      if (child) walk(child, ancestors, position);
    }
  };
  walk(root, [], 1);
  return JSON.stringify(signatures);
}

function sameOmmlMath(expected: string, actual: string): boolean {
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

function sameOmmlTree(expected: string, actual: string): boolean {
  if (expected.trim() === actual.trim()) return true;
  if (!sameOmmlMath(expected, actual)) return false;
  if (!hasBookmarkMarker(expected) && !hasBookmarkMarker(actual)) return true;
  const expectedSignature = bookmarkSignature(expected);
  const actualSignature = bookmarkSignature(actual);
  return (
    expectedSignature !== null && actualSignature !== null && expectedSignature === actualSignature
  );
}

interface BookmarkWrite {
  part: string;
  xml: string;
}

function bookmarkWrites(plan: WritePlan): BookmarkWrite[] {
  const out: BookmarkWrite[] = [];
  for (const item of plan.items) {
    const command = String(item.command ?? '');
    let xml: string | undefined;
    let part = '/document';
    if (command === 'raw-set') {
      xml = typeof item.xml === 'string' ? item.xml : undefined;
      part = typeof item.part === 'string' ? item.part : '/document';
    } else if (command === 'add') {
      const props = item.props as Record<string, unknown> | undefined;
      xml = typeof props?.xml === 'string' ? props.xml : undefined;
      part = partForLogical(item.parent);
    } else {
      continue;
    }
    if (!xml || !hasBookmarkMarker(xml)) continue;
    if (
      command === 'raw-set' &&
      plan.checks.some(
        (check) =>
          check.kind === 'present' &&
          check.part === part &&
          check.xpath === String(item.xpath ?? ''),
      )
    ) {
      continue;
    }
    out.push({ part, xml });
  }
  return out;
}

function partForLogical(logical: unknown): string {
  if (typeof logical !== 'string') return '/document';
  const match = /^\/(header|footer)\[(\d+)\](?:\/|$)/.exec(logical);
  if (match) return `/${match[1]}[${match[2]}]`;
  const note = /^\/(footnotes|endnotes)(?:\/|$)/.exec(logical);
  if (note) return `/${note[1]}`;
  return '/document';
}

function verifyBookmarkXml(after: DocIndex, write: BookmarkWrite, consumed: Set<number>): void {
  const expectedFormulas = bookmarkFormulaRoots(write.xml);
  if (expectedFormulas === null) {
    throw fail('write-unverified', `写入回读校验失败：含书签写入内容无法解析（${write.part}）`);
  }
  for (const expected of expectedFormulas) {
    let found = -1;
    for (let i = 0; i < after.equations.length; i += 1) {
      if (consumed.has(i)) continue;
      const eq = after.equations[i];
      if (!eq || eq.part !== write.part) continue;
      if (sameOmmlTree(expected, eq.omml ?? '')) {
        found = i;
        break;
      }
    }
    if (found < 0) {
      throw fail(
        'write-unverified',
        `写入回读校验失败：含书签写入的公式未按原书签结构完整保留（${write.part}）`,
      );
    }
    consumed.add(found);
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
  const writes = bookmarkWrites(plan);
  if (writes.length === 0) return null;
  const consumed = new Set<number>();
  for (const check of plan.checks) {
    if (check.kind !== 'present') continue;
    const matched = after.equations.findIndex(
      (eq, i) => !consumed.has(i) && eq.part === check.part && eq.xpath === check.xpath,
    );
    if (matched >= 0) consumed.add(matched);
  }
  for (const write of writes) {
    verifyBookmarkXml(after, write, consumed);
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
    if (check.removedOmml.trim() !== '' && sameOmmlMath(check.removedOmml, match.omml ?? '')) {
      throw fail(
        'write-unverified',
        `写入回读校验失败：${check.description}（${check.xpath} 仍存在被删除公式）`,
      );
    }
  }
}

async function writeGuard(t: Task, signal?: AbortSignal) {
  const zip = await readZipXmlEntries(t.workFile);
  const guard = await snapshotStyleGuard(t.workFile, t.binary.version, zip);
  const compat = planCompatibility(t, zip, false, signal);
  return {
    ...compat,
    async check(context: string, items: BatchItem[]) {
      const after = await readZipXmlEntries(t.workFile);
      enforceStyleGuard(
        guard,
        await snapshotStyleGuard(t.workFile, t.binary.version, after),
        context,
      );
      compat.verify(after, items);
    },
  };
}

async function runDocxWrite(t: Task, ops: Operation[], signal?: AbortSignal): Promise<CliResult> {
  return await mutate<CliResult>(
    t,
    {
      prepare: async () => {
        const guard = await writeGuard(t, signal);
        const before = await indexDocx(t);
        const plan = await planWrite(t, before, ops, signal);
        return async () => {
          if (plan.items.length === 0) {
            return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
          }
          const res = await guard.batch(plan.items);
          if (res.exitCode === 0) {
            await verifyDocxWrite(t, before, plan);
            await guard.check('编辑', plan.items);
          }
          return res;
        };
      },
    },
    signal,
  );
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
  targetQName: string,
  targetOrdinal: number,
  action: Extract<Intent, { kind: 'raw' }>['action'],
  insertedQName: string | undefined,
  insertedOrdinal: number | undefined,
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
  let ord = match[2] === undefined ? 1 : Number(match[2]);
  if (!Number.isInteger(ord) || ord < 1) return null;
  const originalOrd = ord;
  if (action === 'insertbefore' || action === 'insertafter') {
    if (!insertedQName || insertedOrdinal === undefined) return null;
    if (eqQName === insertedQName && ord >= insertedOrdinal) ord += 1;
  } else if (action === 'remove') {
    if (eqQName !== targetQName) return eqXpath;
    if (ord === targetOrdinal) return null;
    if (ord > targetOrdinal) ord -= 1;
  } else if (action === 'replace') {
    if (!insertedQName || insertedOrdinal === undefined) return null;
    if (eqQName === targetQName) {
      if (ord === targetOrdinal) return null;
      if (ord > targetOrdinal) ord -= 1;
    }
    if (eqQName === insertedQName && ord >= insertedOrdinal) ord += 1;
  } else {
    return null;
  }
  if (ord === originalOrd) return eqXpath;
  const optionalOne = parentWithSlash === '/' || parentWithSlash === '/w:document';
  const newSeg = optionalOne ? eqQName : `${eqQName}[${ord}]`;
  return `${eqXpath.slice(0, restStart)}${newSeg}${eqXpath.slice(restStart + seg.length)}`;
}

interface RawSetExpectation {
  eq: Location;
  xpath: string;
}

/**
 * raw-set 写前预测：用目标部件 DOM 定位父节点与唯一锚点，按真实同级顺序预测原有公式位移。
 */
function predictRawSetWrite(
  before: DocIndex,
  intent: Extract<Intent, { kind: 'raw' }>,
): RawSetExpectation[] {
  const anchor = before.rawSetAnchor;
  if (!anchor) {
    throw fail(
      'write-unverified',
      `写入回读校验失败：raw-set 目标锚点无法唯一解析（${intent.part} ${intent.xpath}）`,
    );
  }
  return before.equations.map((eq) => {
    if (eq.part !== intent.part) return { eq, xpath: eq.xpath };
    const next = predictRawSetXpath(
      eq.xpath,
      anchor.parentPath,
      anchor.targetQName,
      anchor.targetOrdinal,
      intent.action,
      anchor.insertedQName,
      anchor.insertedOrdinal,
    );
    if (next === null) {
      throw fail(
        'write-unverified',
        `写入回读校验失败：raw-set ${intent.action} 后无法核验原公式位置（${eq.path}）`,
      );
    }
    return { eq, xpath: next };
  });
}

/**
 * raw-set 写后回读校验：按部件、顺序、预测位置与完整 OMML 核对原有公式，
 * 不允许乱序/交换/错位/改写，也不接受多余位移（如误把前插改到别段）。
 * 可证明新增的公式（插在旁侧的新公式）允许存在，但原公式必须按原顺序完整保留。
 */
async function verifyRawSetWrite(
  t: Task,
  expected: RawSetExpectation[],
  bookmark?: { part: string; xml?: string },
): Promise<void> {
  const after = await indexDocx(t);
  let cursor = 0;
  const consumed = new Set<number>();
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
        `写入回读校验失败：raw-set 后原公式部件、顺序、位置或完整 OMML 被改动（${exp.eq.path}，期望位置 ${exp.xpath}）`,
      );
    }
    cursor = found + 1;
    consumed.add(found);
  }
  if (bookmark?.xml && hasBookmarkMarker(bookmark.xml)) {
    verifyBookmarkXml(after, { part: bookmark.part, xml: bookmark.xml }, consumed);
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
  throwIfAborted(ctx.signal, '编辑已取消');
  const intents = await planEdit(ctx, t, ops);
  throwIfAborted(ctx.signal, '编辑已取消');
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
    return await mutate(
      t,
      async () => {
        throwIfAborted(ctx.signal, '写操作已取消');
        return await t.cli.runBatch(t.workFile, items, ctx.signal);
      },
      ctx.signal,
    );
  }
  const ordered = intentsToOperations(intents);
  return await runDocxWrite(t, ordered, ctx.signal);
}

export async function exec(ctx: Context, t: Task, req: Req<'exec'>): Promise<CliResult> {
  throwIfAborted(ctx.signal, '执行已取消');
  const intents = await planExec(ctx, t, req);
  throwIfAborted(ctx.signal, '执行已取消');
  const intent = intents[0];
  if (!intent) throw fail('invalid-argument', 'exec 未产生可执行意图');
  if (intent.kind === 'cli-read') {
    // 只读执行绝不进入写事务，也不创建 last-good 快照或触发写后校验。
    return await t.cli.runCommand(t.workFile, intent.verb, intent.args, ctx.signal);
  }
  const format = taskFormat(t);
  if (format !== 'docx') {
    return await mutate(
      t,
      async () => {
        throwIfAborted(ctx.signal, '写操作已取消');
        if (intent.kind === 'batch') {
          return await t.cli.runBatch(t.workFile, intent.items, ctx.signal);
        }
        if (intent.kind === 'raw') {
          return await t.cli.runCommand(t.workFile, 'raw-set', rawSetArgs(intent), ctx.signal);
        }
        if (intent.kind === 'cli-write') {
          return await t.cli.runCommand(t.workFile, intent.verb, intent.args, ctx.signal);
        }
        throw fail('unsupported-scope', `${format} 不支持该执行意图`);
      },
      ctx.signal,
    );
  }

  if (intent.kind === 'batch') {
    const ops = intent.items.map(batchItemToOperation);
    return await runDocxWrite(t, ops, ctx.signal);
  }

  return await mutate<CliResult>(
    t,
    {
      prepare: async () => {
        const guard = await writeGuard(t, ctx.signal);
        if (intent.kind === 'raw') {
          const before = await indexDocx(t, {
            part: intent.part,
            xpath: intent.xpath,
            action: intent.action,
            xml: intent.xml,
          });
          assertRawSetAllowed({
            index: before,
            part: intent.part,
            xpath: intent.xpath,
            action: intent.action,
          });
          const expected = predictRawSetWrite(before, intent);
          return async () => {
            await guard.beforeCommand();
            const res = await t.cli.runCommand(
              t.workFile,
              'raw-set',
              rawSetArgs(intent),
              ctx.signal,
            );
            if (res.exitCode === 0) {
              await verifyRawSetWrite(t, expected, { part: intent.part, xml: intent.xml });
              await guard.check('执行', [{ command: 'raw-set', action: intent.action }]);
            }
            return res;
          };
        }
        if (intent.kind === 'cli-write') {
          const index = await indexDocx(t);
          guardDirectDocxWriteArgs(index, intent.verb, intent.args);
          return async () => {
            await guard.beforeCommand();
            const res = await t.cli.runCommand(t.workFile, intent.verb, intent.args, ctx.signal);
            if (res.exitCode === 0) {
              await guard.check('执行', [
                {
                  command: intent.verb,
                  path: intent.args[0],
                  props: Object.fromEntries(
                    intent.args
                      .filter((v, i) => intent.args[i - 1] === '--prop')
                      .map((v) => v.split('=')),
                  ),
                },
              ]);
            }
            return res;
          };
        }
        if (intent.kind === 'formula') {
          throw fail('unsupported-scope', '公式结构化操作请使用 officecli_edit');
        }
        throw fail('unsupported-scope', '不支持的执行意图');
      },
    },
    ctx.signal,
  );
}
