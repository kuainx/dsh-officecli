import { XMLSerializer, type Element } from '@xmldom/xmldom';
import type { BatchItem, CliResult } from '../cli.js';
import { fail, throwIfAborted } from '../errors.js';
import type { Task } from '../tasks.js';
import { compatProfile, legacyDirections } from './compat-profile.js';
import { parseRels, parseXmlStrict, readZipXmlEntries, relsPathFor } from './index.js';
import { canonicalStylesRoot } from './style-edit.js';
import { R_NS, W_NS, type XmlNodeLike } from './xml.js';

type Source = Awaited<ReturnType<typeof readZipXmlEntries>>;
interface Scan {
  prefix: BatchItem[];
  protectedNodes: Map<string, Snapshot>;
}
interface Snapshot {
  fingerprint: string;
  alignment?: string;
  anchor?: string;
  path?: string;
}

// Only direct body targets have a one-to-one mapping to CLI paragraph/table paths.
function snapshot(
  el: Element,
  xpath: string,
  part: string,
  document: boolean,
  version: string,
): Snapshot {
  const fingerprint = canonicalStylesRoot(el as unknown as XmlNodeLike, version);
  const m = document && /^\/w:document\/w:body\[1\]\/w:(p|tbl)\[(\d+)\](\/.*)$/.exec(xpath);
  if (!m) return { fingerprint };
  const path = `/body/${m[1]}[${m[2]}]`;
  const paragraph = el.parentNode?.localName === 'pPr' ? el.parentNode.parentNode : undefined;
  if (m[1] !== 'p' || paragraph?.localName !== 'p') return { fingerprint, path };
  const id = (paragraph as Element).getAttributeNS(
    'http://schemas.microsoft.com/office/word/2010/wordml',
    'paraId',
  );
  const text = Array.from(
    (paragraph as Element).getElementsByTagNameNS(W_NS, 't'),
    (t) => t.textContent,
  ).join('');
  return {
    fingerprint,
    path,
    alignment: /^\/w:pPr\[1\]\/w:jc\[1\]$/.test(m[3]!)
      ? (el.getAttributeNS(W_NS, 'val') ?? undefined)
      : undefined,
    anchor: id || text ? JSON.stringify([part, m[3], id, text]) : undefined,
  };
}

function checkSnapshots(
  before: Map<string, Snapshot>,
  after: Map<string, Snapshot>,
  items: BatchItem[],
) {
  const single = items.length === 1 ? items[0] : undefined;
  const removed =
    single?.command === 'remove' &&
    typeof single.path === 'string' &&
    /^\/body\/(p|tbl)\[(\d+)\]$/.exec(single.path);
  const relocating = items.some(
    (i) =>
      ['add', 'move', 'swap', 'remove'].includes(String(i.command)) ||
      (i.command === 'raw-set' &&
        ['insertbefore', 'insertafter', 'remove'].includes(String(i.action))),
  );
  const anchors = new Map<string, Snapshot | null>();
  if (relocating)
    for (const entry of after.values()) {
      if (entry.anchor) anchors.set(entry.anchor, anchors.has(entry.anchor) ? null : entry);
    }
  const used = new Set<Snapshot>();
  for (const [key, entry] of before) {
    const targeted = entry.path && single?.path === entry.path;
    if (targeted && single?.command === 'remove') continue;
    const props = targeted && single?.command === 'set' ? single.props : undefined;
    if (entry.alignment && props && typeof props === 'object') {
      const requested =
        'alignment' in props ? props.alignment : 'align' in props ? props.align : undefined;
      const value = after.get(key)?.alignment;
      if (value && (requested === value || (requested === 'justify' && value === 'both'))) continue;
    }
    const expectedKey =
      removed && entry.path
        ? key.replace(
            /^(.*?:\/w:document\/w:body\[1\]\/w:)(p|tbl)\[(\d+)\]/,
            (raw, prefix, tag, n) =>
              tag === removed[1] && Number(n) > Number(removed[2])
                ? `${prefix}${tag}[${Number(n) - 1}]`
                : raw,
          )
        : key;
    const atPath = after.get(expectedKey);
    const actual =
      !removed && relocating && entry.anchor && entry.anchor !== atPath?.anchor
        ? anchors.get(entry.anchor)
        : atPath;
    if (!actual || used.has(actual) || actual.fingerprint !== entry.fingerprint)
      unsafe(`${key} 的方向、表格或相邻属性发生非预期变化`);
    used.add(actual);
  }
}
function unsafe(reason: string): never {
  throw fail('write-unverified', `无法确认 DOCX 属性完整性：${reason}`);
}

function relatedPart(zip: Source, owner: string, kind: string) {
  const rels = owner ? relsPathFor(owner) : '_rels/.rels';
  const bytes = zip.entries.get(rels);
  if (!bytes) return;
  const links = parseRels(parseXmlStrict(bytes, rels), owner, rels).filter(
    (r) => r.type === `${R_NS}/${kind}`,
  );
  if (links.length === 1) return links[0]?.target.toLowerCase();
}

// XPath is constructed exclusively from counted element names; never interpolate document values.
function scan(
  zip: Source,
  version: string,
  planning: boolean,
  styleWrite: boolean,
  signal?: AbortSignal,
): Scan {
  const profile = compatProfile(version);
  const prefix: BatchItem[] = [];
  const protectedNodes = new Map<string, Snapshot>();
  let mainPart: string | undefined;
  let stylesPart: string | undefined;
  let payload = 0;
  for (const [part, bytes] of zip.entries) {
    throwIfAborted(signal);
    if (
      !part.endsWith('.xml') ||
      (!bytes.includes('textDirection') &&
        !bytes.includes('pPr') &&
        !bytes.includes('tblBorders') &&
        !bytes.includes('tcBorders') &&
        !bytes.includes('tcMar') &&
        !bytes.includes('tblCellMar'))
    )
      continue;
    const root: Element = parseXmlStrict(bytes, part).documentElement;
    if (root.namespaceURI !== W_NS) continue;
    mainPart ??= relatedPart(zip, '', 'officeDocument');
    if (mainPart) stylesPart ??= relatedPart(zip, mainPart, 'styles');
    const styles = part === stylesPart && root.localName === 'styles';
    const document = part === mainPart && root.localName === 'document';
    const cliPart = styles ? '/styles' : document ? '/document' : undefined;
    function visit(
      el: Element,
      xpath: string,
      safe: boolean,
      depth: number,
      protectChildren = false,
    ) {
      if (depth > 128) unsafe('属性层次过深');
      const children = Array.from(el.childNodes).filter((x): x is Element => x.nodeType === 1);
      const word = children.filter((x) => x.namespaceURI === W_NS);
      const directionParent =
        el.namespaceURI === W_NS &&
        el.localName === 'pPr' &&
        word.some((x) => x.localName === 'textDirection');
      if (protectChildren && !(styles && styleWrite))
        protectedNodes.set(`${part}:${xpath}`, snapshot(el, xpath, part, document, version));
      if (el.namespaceURI === W_NS) {
        if (
          el.localName === 'ind' &&
          planning &&
          el.parentNode?.namespaceURI === W_NS &&
          el.parentNode.localName === 'pPr'
        ) {
          for (const [a, b] of [
            ['left', 'start'],
            ['right', 'end'],
            ['leftChars', 'startChars'],
            ['rightChars', 'endChars'],
          ] as const) {
            if (el.hasAttributeNS(W_NS, a) && el.hasAttributeNS(W_NS, b))
              unsafe(`${part} ${xpath} 同时存在 ${a} 和 ${b}`);
          }
        }
        const dirs = word.filter((x) => x.localName === 'textDirection');
        const table = ['tblBorders', 'tcBorders', 'tcMar', 'tblCellMar'].includes(
          el.localName ?? '',
        );
        const paragraphField =
          el.parentNode?.namespaceURI === W_NS &&
          el.parentNode.localName === 'pPr' &&
          ['ind', 'tabs', 'jc', 'textDirection', 'bidi'].includes(el.localName ?? '');
        if (dirs.length || table || paragraphField) {
          if (dirs.length > 1) unsafe(`${part} 重复文字方向`);
          const dir = dirs[0];
          const value = dir?.getAttributeNS(W_NS, 'val') ?? '';
          // Dedicated style writes compare the complete planned styles root, including copies/removals.
          if (
            !protectChildren &&
            !(styles && styleWrite) &&
            (table || paragraphField || el.localName !== 'pPr')
          )
            protectedNodes.set(`${part}:${xpath}`, snapshot(el, xpath, part, document, version));
          if (
            planning &&
            dir &&
            (profile ? profile.lostDirections.has(value) : legacyDirections.has(value))
          ) {
            const compat = legacyDirections.get(value);
            if (!profile || !compat || !safe || !cliPart || el.localName !== 'pPr')
              unsafe(`${part} ${xpath} 的方向 ${value} 没有已验证的转换路径`);
            dir.setAttributeNS(W_NS, dir.getAttributeNodeNS(W_NS, 'val')!.name, compat);
            const xml = new XMLSerializer().serializeToString(el);
            payload += Buffer.byteLength(xml);
            if (prefix.length >= 1000 || payload > 4 * 1024 * 1024) unsafe('兼容操作超过上限');
            prefix.push({ command: 'raw-set', part: cliPart, xpath, action: 'replace', xml });
          }
        }
      }
      const counts = new Map<string, number>();
      for (const child of children) {
        const key = `${child.namespaceURI}|${child.localName}`;
        const ordinal = (counts.get(key) ?? 0) + 1;
        counts.set(key, ordinal);
        const isWord = child.namespaceURI === W_NS;
        visit(
          child,
          `${xpath}/${isWord ? 'w:' + child.localName : key}[${ordinal}]`,
          safe && isWord,
          depth + 1,
          directionParent,
        );
      }
    }
    visit(root, `/w:${root.localName}`, true, 0);
  }
  return { prefix, protectedNodes };
}

export function planCompatibility(t: Task, zip: Source, styleWrite: boolean, signal?: AbortSignal) {
  const version = t.binary.version;
  const { prefix, protectedNodes } = scan(zip, version, true, styleWrite, signal);
  return {
    verify(after: Source, items: BatchItem[] = []) {
      if (!protectedNodes.size) return;
      const actual = scan(after, version, false, styleWrite, signal).protectedNodes;
      checkSnapshots(protectedNodes, actual, items);
    },
    async batch(items: BatchItem[]): Promise<CliResult> {
      if (!prefix.length) return t.cli.runBatch(t.workFile, items, signal);
      const res = await t.cli.runBatch(t.workFile, [...prefix, ...items], signal);
      if (res.exitCode !== 0) return res;
      // The public batch response must not expose internal commands or shift user indices.
      const data = res.data;
      if (data && typeof data === 'object' && !Array.isArray(data) && Array.isArray(data.results)) {
        data.results = data.results
          .slice(prefix.length)
          .map((item, index) =>
            item && typeof item === 'object' && !Array.isArray(item) ? { ...item, index } : item,
          );
        const summary = data.summary;
        if (summary && typeof summary === 'object' && !Array.isArray(summary))
          for (const k of ['total', 'executed', 'succeeded'])
            if (typeof summary[k] === 'number') summary[k] -= prefix.length;
      }
      res.items = res.items.slice(prefix.length).map((item, index) => ({ ...item, index }));
      return res;
    },
    // Standalone verbs do not share batch argument/result semantics. Bound both calls by mutate.
    async beforeCommand() {
      if (!prefix.length) return;
      const res = await t.cli.runBatch(t.workFile, prefix, signal);
      if (res.exitCode !== 0) unsafe('方向预处理失败');
      throwIfAborted(signal);
      const after = await readZipXmlEntries(t.workFile);
      this.verify(after);
      throwIfAborted(signal);
    },
  };
}
