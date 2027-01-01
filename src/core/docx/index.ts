/**
 * DOCX 部件安全读取与保序逻辑索引（设计稿 §6.1 / T10）。
 *
 * - 使用 yauzl 按需读取包内部件，不把整个 ZIP 解到磁盘；拒绝重复/越界条目、加密条目、DTD/实体与过深 XML。
 * - 逻辑路径与 officecli 一致：纯 `m:oMathPara` 包装段落不占用 `/body/p[N]` 序号，而字面 XPath
 *   始终按真实 `word/document.xml` 的 `w:p` 顺序计数（包装段也计入 `w:p[K]`）。
 * - 公式 id 由部件 + 字面 XPath 派生，绝不使用公式文本作为键。
 */
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import yauzl from 'yauzl';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { fail } from '../errors.js';
import { sha256File } from '../paths.js';
import type { Task } from '../tasks.js';
import { readRunFormat, type SegmentFormat } from './format.js';
import { createStyleResolver, type StyleCatalogResult, type StyleResolver } from './styles.js';
import { createThemeResolver, type ThemePartState, type ThemeResolver } from './theme.js';
import type { FormatDetail } from '../requests.js';
import {
  readDirectOutlineLevel,
  type ParagraphDetail,
  type ParagraphResolution,
} from './paragraph.js';
import {
  A_NS,
  M_NS,
  R_NS,
  W_NS,
  WP_NS,
  anyAttr,
  attr,
  childEls,
  childNodesList,
  elName,
  isEl,
  isText,
  localOf,
  nsOf,
  type XmlAttrLike,
  type XmlNodeLike,
} from './xml.js';

export { A_NS, M_NS, PKG_REL_NS, R_NS, W_NS, WP_NS } from './xml.js';

export type EquationMode = 'inline' | 'display';

export interface Location {
  id: string;
  part: string;
  xpath: string;
  path: string;
  parent: string;
  mode?: EquationMode;
  align?: string;
  omml?: string;
  baseline?: number;
  container?: string;
}

export interface Segment {
  type: string;
  text?: string;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  fill?: string;
  highlight?: string;
  /**
   * formatDetail 非 basic 时由 runFormat 解析：direct 给显式直接格式与字符样式引用，
   * effective 给继承后的有效格式，full 额外给出直接格式、字符样式与逐字段来源。
   */
  format?: SegmentFormat;
  path?: string;
  equationId?: string;
  relId?: string;
  alt?: string;
  widthCm?: number;
  heightCm?: number;
  href?: string;
  id?: string;
  action?: string;
  segments?: Segment[];
  [key: string]: unknown;
}

export interface Block {
  type: 'paragraph' | 'equation' | 'table';
  path: string;
  part: string;
  xpath: string;
  style?: string;
  headingLevel?: number;
  align?: string;
  /** 仅 paragraphDetail 显式请求时附加；basic/direct 旧快照不出现。 */
  paragraphFormat?: ParagraphResolution;
  segments?: Segment[];
  annotatedPreview?: string;
  equationId?: string;
  rows?: number;
  cols?: number;
  children?: Block[];
}

export interface DocIndex {
  sha256: string;
  blocks: Block[];
  equations: Location[];
  parts: Record<string, Block[]>;
  /** 仅 raw-set 写前请求时返回的小型锚点定位结果。 */
  rawSetAnchor?: RawSetAnchorInfo | null;
}

/* ------------------------------ ZIP 安全读取 ------------------------------ */

const MAX_ENTRIES = 5000;
const MAX_TOTAL_UNCOMPRESSED = 128 * 1024 * 1024;
const MAX_XML_ENTRY = 24 * 1024 * 1024;
const MAX_XML_DEPTH = 256;

function validateZipName(name: string): void {
  if (typeof name !== 'string' || name.length === 0 || name.length > 512)
    throw fail('invalid-zip', 'ZIP 条目名非法');
  if (
    name.includes('\0') ||
    name.includes('\\') ||
    name.startsWith('/') ||
    /^[A-Za-z]:/.test(name)
  ) {
    throw fail('invalid-zip', `ZIP 条目包含越界路径：${JSON.stringify(name)}`);
  }
  if (name.endsWith('/')) return;
  for (const seg of name.split('/')) {
    if (seg === '' || seg === '.' || seg === '..')
      throw fail('invalid-zip', `ZIP 条目包含非法路径段：${JSON.stringify(name)}`);
  }
}

export async function readZipXmlEntries(
  file: string,
): Promise<{ entries: Map<string, Buffer>; allNames: Set<string> }> {
  const buf = await readFile(file).catch(() => {
    throw fail('not-found', `无法读取文档文件：${file}`);
  });
  if (buf.length < 4 || buf[0] !== 0x50 || buf[1] !== 0x4b)
    throw fail('invalid-zip', '文档不是合法 ZIP/OOXML 包');
  const entries = new Map<string, Buffer>();
  const allNames = new Set<string>();
  let count = 0;
  let totalUncompressed = 0;

  return await new Promise((resolve, reject) => {
    yauzl.fromBuffer(
      buf,
      { lazyEntries: true, autoClose: true, strictFileNames: true },
      (openErr, zipfile) => {
        if (openErr || !zipfile) {
          reject(fail('invalid-zip', `无法打开 ZIP 包：${openErr?.message ?? '未知错误'}`));
          return;
        }
        let settled = false;
        const finish = (err?: Error) => {
          if (settled) return;
          settled = true;
          try {
            zipfile.close();
          } catch {
            // ignore
          }
          if (err) reject(err);
          else resolve({ entries, allNames });
        };
        const readNext = () => {
          try {
            zipfile.readEntry();
          } catch (err) {
            finish(
              fail(
                'invalid-zip',
                `读取 ZIP 目录失败：${err instanceof Error ? err.message : String(err)}`,
              ),
            );
          }
        };
        zipfile.on('error', (err) => finish(fail('invalid-zip', `ZIP 解析失败：${err.message}`)));
        zipfile.on('end', () => finish());
        zipfile.on('entry', (entry: yauzl.Entry) => {
          try {
            count += 1;
            if (count > MAX_ENTRIES)
              return finish(fail('invalid-zip', `ZIP 条目数量超过上限 ${MAX_ENTRIES}`));
            if (entry.isEncrypted()) return finish(fail('invalid-zip', '拒绝加密 ZIP 条目'));
            validateZipName(entry.fileName);
            const lower = entry.fileName.toLowerCase();
            if (allNames.has(lower))
              return finish(fail('invalid-zip', `ZIP 包含重复条目：${entry.fileName}`));
            allNames.add(lower);
            if (entry.fileName.endsWith('/')) {
              readNext();
              return;
            }
            if (!/\.(xml|rels)$/i.test(entry.fileName)) {
              readNext();
              return;
            }
            if (entry.uncompressedSize > MAX_XML_ENTRY) {
              return finish(fail('invalid-zip', `XML 部件体积超限：${entry.fileName}`));
            }
            totalUncompressed += entry.uncompressedSize;
            if (totalUncompressed > MAX_TOTAL_UNCOMPRESSED) {
              return finish(fail('invalid-zip', 'ZIP 解压总量超过安全上限'));
            }
            zipfile.openReadStream(entry, (streamErr, stream) => {
              if (streamErr || !stream) {
                finish(
                  fail(
                    'invalid-zip',
                    `无法读取条目 ${entry.fileName}：${streamErr?.message ?? ''}`,
                  ),
                );
                return;
              }
              const chunks: Buffer[] = [];
              let size = 0;
              let done = false;
              stream.on('data', (chunk: Buffer) => {
                if (done) return;
                size += chunk.length;
                if (size > MAX_XML_ENTRY) {
                  done = true;
                  stream.destroy();
                  finish(fail('invalid-zip', `XML 部件解压后超限：${entry.fileName}`));
                  return;
                }
                chunks.push(chunk);
              });
              stream.on('error', (err) => {
                if (done) return;
                done = true;
                finish(fail('invalid-zip', `解压条目失败：${err.message}`));
              });
              stream.on('end', () => {
                if (done) return;
                done = true;
                const bytes = Buffer.concat(chunks);
                if (bytes.length !== entry.uncompressedSize) {
                  finish(fail('invalid-zip', `ZIP 条目体积与目录记录不符：${entry.fileName}`));
                  return;
                }
                const entryLower = entry.fileName.toLowerCase();
                if (!entries.has(entryLower)) entries.set(entryLower, bytes);
                readNext();
              });
            });
          } catch (err) {
            finish(err instanceof Error ? err : fail('invalid-zip', String(err)));
          }
        });
        readNext();
      },
    );
  });
}

/* ------------------------------ XML 安全解析 ------------------------------ */

function assertSafeXmlText(text: string, label: string): void {
  if (/<!DOCTYPE|<!ENTITY/i.test(text))
    throw fail('xml-dtd', `拒绝含 DTD 或实体声明的 XML：${label}`);
  // 粗略扫描标签嵌套深度，防止深层嵌套导致栈/CPU 失控。
  let depth = 0;
  let i = 0;
  while (i < text.length) {
    const lt = text.indexOf('<', i);
    if (lt < 0) break;
    if (text.startsWith('<!--', lt)) {
      const end = text.indexOf('-->', lt + 4);
      if (end < 0) break;
      i = end + 3;
      continue;
    }
    if (text.startsWith('<![CDATA[', lt)) {
      const end = text.indexOf(']]>', lt + 9);
      if (end < 0) break;
      i = end + 3;
      continue;
    }
    if (text.startsWith('<?', lt)) {
      const end = text.indexOf('?>', lt + 2);
      if (end < 0) break;
      i = end + 2;
      continue;
    }
    const gt = text.indexOf('>', lt + 1);
    if (gt < 0) break;
    const tag = text.slice(lt + 1, gt).trim();
    if (tag.startsWith('/')) depth -= 1;
    else if (!tag.endsWith('/')) depth += 1;
    if (depth > MAX_XML_DEPTH)
      throw fail('xml-depth', `XML 嵌套深度超过上限 ${MAX_XML_DEPTH}：${label}`);
    if (depth < -100) throw fail('xml-invalid', `XML 标签结构异常：${label}`);
    i = gt + 1;
  }
}

export function parseXmlStrict(bytes: Buffer, label: string): any {
  // 部分 OOXML 部件带 UTF-8 BOM；xmldom 要求 XML 声明位于文档绝对起点。
  const text = bytes.toString('utf8').replace(/^\uFEFF/, '');
  assertSafeXmlText(text, label);
  let parseError: Error | undefined;
  let doc: any;
  try {
    const parser = new DOMParser({
      onError: (level: string, msg: string) => {
        if (level === 'error' || level === 'fatalError') parseError = new Error(`${level}: ${msg}`);
      },
    } as never);
    doc = parser.parseFromString(text, 'application/xml');
  } catch (err) {
    throw fail(
      'xml-invalid',
      `XML 解析失败（${label}）：${err instanceof Error ? err.message : String(err)}`,
    );
  }
  if (parseError) throw fail('xml-invalid', `XML 解析失败（${label}）：${parseError.message}`);
  if (!doc || !doc.documentElement) throw fail('xml-invalid', `XML 缺少根元素：${label}`);
  return doc;
}

/* ------------------------------ 节点与路径工具 ------------------------------ */

/** raw-set 锚点定位结果：目标在父节点下的同名序号，以及插入节点在父节点下的同名序号。 */
interface RawSetAnchorInfo {
  parentPath: string;
  targetQName: string;
  targetOrdinal: number;
  insertedQName?: string;
  insertedOrdinal?: number;
}

function qnameOf(node: XmlNodeLike): string {
  return elName(nsOf(node), node.prefix, localOf(node));
}

function resolveLiteralXpathInDoc(
  doc: XmlNodeLike,
  segments: LiteralXpathSegment[],
): XmlNodeLike | null {
  const root = doc.documentElement;
  const first = segments[0];
  if (!root || !first || first.ordinal !== 1 || qnameOf(root) !== first.qname) return null;
  let current = root;
  for (let i = 1; i < segments.length; i += 1) {
    const seg = segments[i] as LiteralXpathSegment;
    const matches = childEls(current).filter((child) => qnameOf(child) === seg.qname);
    // 文档根下未编号的 w:body 只在唯一时才有明确目标；重复 body 必须拒绝。
    if (i === 1 && segments[0]?.qname === 'w:document' && seg.qname === 'w:body') {
      if (matches.length !== 1) return null;
      current = matches[0] as XmlNodeLike;
      continue;
    }
    const next = matches[seg.ordinal - 1];
    if (!next) return null;
    current = next;
  }
  return current;
}

/**
 * 在已解析的目标部件 DOM 中定位 raw-set 的父节点与唯一锚点，并一次遍历父节点子元素，
 * 同时计算插入节点在父节点下的同名序号（插入点前同名元素数加一；替换先排除锚点自身）。
 */
function rawSetAnchorInfo(
  docs: XmlNodeLike[],
  xpath: string,
  action: string,
  xml: string | undefined,
): RawSetAnchorInfo | null {
  let insertedRoot: XmlNodeLike | undefined;
  let insertedQName: string | undefined;
  if (
    xml !== undefined &&
    (action === 'insertbefore' || action === 'insertafter' || action === 'replace')
  ) {
    const inserted = parseXmlStrict(Buffer.from(xml, 'utf8'), 'raw-set xml');
    insertedRoot = inserted.documentElement as XmlNodeLike;
    insertedQName = qnameOf(insertedRoot);
  }
  const segments = parseLiteralXpath(xpath);
  if (!segments || segments.length === 0) return null;
  const targetSeg = segments[segments.length - 1] as LiteralXpathSegment;
  if (segments.length === 1) {
    if (action !== 'replace' || insertedQName !== targetSeg.qname) return null;
    let rootHits = 0;
    for (const doc of docs) {
      const root = doc.documentElement;
      if (root && targetSeg.ordinal === 1 && qnameOf(root) === targetSeg.qname) rootHits += 1;
    }
    if (rootHits !== 1) return null;
    if (
      insertedRoot &&
      nsOf(insertedRoot) === W_NS &&
      localOf(insertedRoot) === 'document' &&
      childEls(insertedRoot).filter((child) => nsOf(child) === W_NS && localOf(child) === 'body')
        .length > 1
    ) {
      return null;
    }
    return {
      parentPath: '/',
      targetQName: targetSeg.qname,
      targetOrdinal: 1,
      ...(insertedQName !== undefined ? { insertedQName } : {}),
      ...(insertedQName !== undefined ? { insertedOrdinal: 1 } : {}),
    };
  }
  const parentSegments = segments.slice(0, -1);
  let chosen: { parent: XmlNodeLike; anchor: XmlNodeLike; before: number } | undefined;
  for (const doc of docs) {
    if (!resolveLiteralXpathInDoc(doc, segments)) continue;
    const parent = resolveLiteralXpathInDoc(doc, parentSegments);
    if (!parent) continue;
    let count = 0;
    let before = 0;
    let anchor: XmlNodeLike | undefined;
    for (const child of childEls(parent)) {
      const qname = qnameOf(child);
      if (qname === targetSeg.qname) {
        count += 1;
        if (count === targetSeg.ordinal) {
          anchor = child;
          if (action === 'insertafter' && insertedQName !== undefined && qname === insertedQName)
            before += 1;
          break;
        }
      }
      if (insertedQName !== undefined && qname === insertedQName) before += 1;
    }
    if (!anchor) continue;
    if (
      insertedRoot &&
      nsOf(parent) === W_NS &&
      localOf(parent) === 'document' &&
      nsOf(insertedRoot) === W_NS &&
      localOf(insertedRoot) === 'body'
    ) {
      const existing = childEls(parent).filter(
        (child) => nsOf(child) === W_NS && localOf(child) === 'body',
      ).length;
      const replaced =
        action === 'replace' && nsOf(anchor) === W_NS && localOf(anchor) === 'body' ? 1 : 0;
      if (existing - replaced + 1 > 1) return null;
    }
    if (chosen) return null;
    chosen = { parent, anchor, before };
  }
  if (!chosen) return null;
  const { before } = chosen;
  let insertedOrdinal: number | undefined;
  if (
    insertedQName !== undefined &&
    (action === 'insertbefore' || action === 'insertafter' || action === 'replace')
  ) {
    insertedOrdinal = before + 1;
  }
  return {
    parentPath: `/${formatLiteralXpath(parentSegments)}`,
    targetQName: targetSeg.qname,
    targetOrdinal: targetSeg.ordinal,
    ...(insertedQName !== undefined ? { insertedQName } : {}),
    ...(insertedOrdinal !== undefined ? { insertedOrdinal } : {}),
  };
}

function literalPath(node: XmlNodeLike, root?: XmlNodeLike): string {
  const top = root ?? node;
  if (node === top) {
    return `/${elName(nsOf(node), node.prefix, localOf(node))}`;
  }
  const parent = node.parentNode;
  if (!parent || !isEl(parent)) return `/${elName(nsOf(node), node.prefix, localOf(node))}`;
  const parentPath = literalPath(parent, top);
  const ns = nsOf(node);
  const local = localOf(node);
  // 标准字面 XPath 对 w:document 下唯一的 w:body 不写 [1]。
  if (ns === W_NS && local === 'body' && nsOf(parent) === W_NS && localOf(parent) === 'document') {
    return `${parentPath}/w:body`;
  }
  let index = 1;
  const siblings = parent.childNodes;
  if (siblings) {
    for (let i = 0; i < siblings.length; i += 1) {
      const sib = siblings[i];
      if (sib === node) break;
      if (isEl(sib) && nsOf(sib as XmlNodeLike) === ns && localOf(sib as XmlNodeLike) === local)
        index += 1;
    }
  }
  return `${parentPath}/${elName(ns, node.prefix, local)}[${index}]`;
}

/* ------------------------------ 字面 XPath 语法 ------------------------------ */

/** 字面 XPath 段：`prefix:local[N]`；根与 document 下唯一 body 的 `[1]` 可省略。 */
export interface LiteralXpathSegment {
  qname: string;
  ordinal: number;
}

/**
 * 解析并校验标准字面 XPath（与 `literalPath` 产出格式一致）：
 * - 根与 document 下唯一的 `w:body` 可省 `[1]`（显式 `[1]` 等价）；
 * - 其余层必须写显式 `[N]`（N>=1），省略下标无法证明唯一性，直接拒绝；
 * - 不接受谓词、通配符、拼接或空段。
 */
export function parseLiteralXpath(xpath: string): LiteralXpathSegment[] | null {
  if (typeof xpath !== 'string' || !xpath.startsWith('/') || xpath.startsWith('//')) return null;
  if (
    xpath.includes('//') ||
    xpath.includes('|') ||
    xpath.includes('*') ||
    /\s/.test(xpath) ||
    xpath.includes('..')
  ) {
    return null;
  }
  const rawSegments = xpath.slice(1).split('/');
  if (rawSegments.length === 0 || rawSegments.some((segment) => segment === '')) return null;
  const out: LiteralXpathSegment[] = [];
  for (let i = 0; i < rawSegments.length; i += 1) {
    const match = /^([A-Za-z_][\w.-]*):([A-Za-z_][\w.-]*)(?:\[(\d+)\])?$/.exec(
      rawSegments[i] as string,
    );
    if (!match) return null;
    const qname = `${match[1]}:${match[2]}`;
    const optionalOne =
      i === 0 || (i === 1 && out[0]?.qname === 'w:document' && qname === 'w:body');
    const ordinal = match[3] === undefined ? undefined : Number(match[3]);
    if (ordinal !== undefined && (!Number.isInteger(ordinal) || ordinal < 1)) return null;
    if (optionalOne) {
      if (ordinal !== undefined && ordinal !== 1) return null;
    } else if (ordinal === undefined) {
      return null;
    }
    out.push({ qname, ordinal: ordinal ?? 1 });
  }
  return out;
}

/** 规范化为 literalPath 产出格式（根与 document 下 body 不带 [1]，其余带 [N]）。 */
export function normalizeLiteralXpath(xpath: string): string | null {
  const segments = parseLiteralXpath(xpath);
  if (!segments) return null;
  return `/${formatLiteralXpath(segments)}`;
}

/** 按 literalPath 格式输出段列表。 */
export function formatLiteralXpath(segments: LiteralXpathSegment[]): string {
  return segments
    .map((segment, i) => {
      const optionalOne =
        i === 0 || (i === 1 && segments[0]?.qname === 'w:document' && segment.qname === 'w:body');
      return optionalOne ? segment.qname : `${segment.qname}[${segment.ordinal}]`;
    })
    .join('/');
}

const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';

/** 提取 OMML 子树并补齐独立序列化所需命名空间声明；不修改原始 DOM。 */
export function serializeOmml(node: XmlNodeLike): string {
  const used = new Map<string, string>();
  const visit = (n: XmlNodeLike): void => {
    if (isEl(n)) {
      const ns = nsOf(n);
      const prefix = n.prefix || '';
      if (ns) {
        if (prefix) used.set(prefix, ns);
        else if (ns !== W_NS) used.set('', ns);
      }
      const attrs = n.attributes;
      if (attrs) {
        for (let i = 0; i < attrs.length; i += 1) {
          const a = attrs[i] as XmlAttrLike;
          const aPrefix = a.prefix || String(a.name ?? '').split(':')[0];
          if (a.namespaceURI && aPrefix && !String(a.name ?? '').startsWith('xmlns'))
            used.set(aPrefix, a.namespaceURI);
        }
      }
    }
    const kids = n.childNodes;
    if (kids) for (let i = 0; i < kids.length; i += 1) visit(kids[i] as XmlNodeLike);
  };
  visit(node);
  let xml = new XMLSerializer().serializeToString(node as never) as string;
  const end = xml.indexOf('>');
  if (end > 0) {
    const head = xml.slice(0, end);
    const declared = new Set<string>();
    let inject = '';
    const addDecl = (prefix: string, uri: string): void => {
      if (declared.has(prefix)) return;
      const decl = prefix ? `xmlns:${prefix}=` : 'xmlns=';
      if (head.includes(decl)) {
        declared.add(prefix);
        return;
      }
      declared.add(prefix);
      inject += ` ${decl}"${uri}"`;
    };
    for (const [prefix, uri] of used) addDecl(prefix, uri);
    // 标准前缀兜底：若文档使用 w0/m0 等异前缀，序列化仍保留节点本前缀并声明之。
    addDecl('m', M_NS);
    addDecl('w', W_NS);
    if (inject) xml = head + inject + xml.slice(end);
  }
  return xml;
}

/* ------------------------------ 关系与部件发现 ------------------------------ */

function resolveTarget(basePart: string, target: string): string {
  if (
    typeof target !== 'string' ||
    target.length === 0 ||
    target.includes('\0') ||
    target.includes('\\')
  ) {
    throw fail('invalid-relationship', `非法关系目标：${JSON.stringify(target)}`);
  }
  if (/^[a-z][a-z0-9+.-]*:/i.test(target))
    throw fail('external-relationship', `拒绝解析带协议的关系目标：${target}`);
  let t = target;
  if (t.startsWith('/')) t = t.slice(1);
  else t = path.posix.join(path.posix.dirname(basePart), t);
  t = path.posix.normalize(t);
  if (t.startsWith('..') || t.startsWith('/') || t.includes('/../')) {
    throw fail('external-relationship', `关系目标越出包根目录：${target}`);
  }
  return t;
}

export function parseRels(
  doc: any,
  sourcePart: string,
  label: string,
): Array<{ id: string; type: string; target: string }> {
  const criticalTypes = new Set([
    `${R_NS}/officeDocument`,
    `${R_NS}/header`,
    `${R_NS}/footer`,
    `${R_NS}/footnotes`,
    `${R_NS}/endnotes`,
  ]);
  const out: Array<{ id: string; type: string; target: string }> = [];
  for (const el of childEls(doc.documentElement)) {
    if (localOf(el) !== 'Relationship') continue;
    const id = anyAttr(el, 'Id') ?? '';
    const type = anyAttr(el, 'Type') ?? '';
    const mode = anyAttr(el, 'TargetMode');
    const rawTarget = anyAttr(el, 'Target') ?? '';
    if (mode && mode.toLowerCase() === 'external') {
      // 只拒绝关键结构关系外部化；普通外部超链接等不解析也不阻断读取。
      if (criticalTypes.has(type)) {
        throw fail('external-relationship', `关键关系 ${type} 不得指向外部目标：${label}`);
      }
      continue;
    }
    if (!id) continue;
    out.push({ id, type, target: resolveTarget(sourcePart, rawTarget) });
  }
  return out;
}

export function relsPathFor(part: string): string {
  return path.posix.join(path.posix.dirname(part), '_rels', `${path.posix.basename(part)}.rels`);
}

/* ------------------------------ 内容索引 ------------------------------ */

function textOf(node: XmlNodeLike): string {
  let out = '';
  const walk = (n: XmlNodeLike): void => {
    if (isText(n)) out += n.nodeValue ?? '';
    else if (isEl(n)) {
      const kids = n.childNodes;
      if (kids) for (let i = 0; i < kids.length; i += 1) walk(kids[i] as XmlNodeLike);
    }
  };
  walk(node);
  return out;
}

function paragraphProps(p: XmlNodeLike): {
  style?: string;
  paragraphStyle?: string;
  align?: string;
  headingLevel?: number;
  baseline?: number;
} {
  const pPr = childEls(p).find((e) => nsOf(e) === W_NS && localOf(e) === 'pPr');
  const out: {
    style?: string;
    paragraphStyle?: string;
    align?: string;
    headingLevel?: number;
    baseline?: number;
  } = {};
  if (pPr) {
    const jc = childEls(pPr).find((e) => nsOf(e) === W_NS && localOf(e) === 'jc');
    if (jc) out.align = attr(jc, 'val') ?? anyAttr(jc, 'val');
    const pStyle = childEls(pPr).find((e) => nsOf(e) === W_NS && localOf(e) === 'pStyle');
    if (pStyle) {
      // 旧顶层 style/headingLevel 保持历史 anyAttr 兼容；新样式继承只认 W_NS 的 val。
      const wVal = attr(pStyle, 'val');
      const val = wVal ?? anyAttr(pStyle, 'val');
      if (val) {
        out.style = val;
        if (wVal) out.paragraphStyle = wVal;
        const m = /^heading\s*([1-9])$|^标题\s*([1-9])$/i.exec(val);
        if (m) out.headingLevel = Number(m[1] ?? m[2]);
      }
    }
    const outlineLvl = childEls(pPr).find((e) => nsOf(e) === W_NS && localOf(e) === 'outlineLvl');
    if (outlineLvl) {
      const val = Number(attr(outlineLvl, 'val') ?? anyAttr(outlineLvl, 'val'));
      if (Number.isInteger(val) && val >= 0 && val <= 8)
        out.headingLevel = out.headingLevel ?? val + 1;
    }
    const rPr = childEls(pPr).find((e) => nsOf(e) === W_NS && localOf(e) === 'rPr');
    const sz = rPr ? childEls(rPr).find((e) => nsOf(e) === W_NS && localOf(e) === 'sz') : undefined;
    if (sz) {
      const val = Number(attr(sz, 'val') ?? anyAttr(sz, 'val'));
      if (Number.isFinite(val) && val > 0) out.baseline = val;
    }
  }
  if (out.baseline === undefined) {
    // 取段落首个带字号 run 作为公式基线字号；缺省 22 half-points（11pt）。
    for (const r of childEls(p)) {
      if (nsOf(r) !== W_NS || localOf(r) !== 'r') continue;
      const rPr = childEls(r).find((e) => nsOf(e) === W_NS && localOf(e) === 'rPr');
      const sz = rPr
        ? childEls(rPr).find((e) => nsOf(e) === W_NS && localOf(e) === 'sz')
        : undefined;
      if (sz) {
        const val = Number(attr(sz, 'val') ?? anyAttr(sz, 'val'));
        if (Number.isFinite(val) && val > 0) {
          out.baseline = val;
          break;
        }
      }
    }
  }
  if (out.baseline === undefined) out.baseline = 22;
  return out;
}

function tableHasStyle(tbl: XmlNodeLike): boolean {
  const tblPr = childEls(tbl).find((e) => nsOf(e) === W_NS && localOf(e) === 'tblPr');
  if (!tblPr) return false;
  const tblStyle = childEls(tblPr).find((e) => nsOf(e) === W_NS && localOf(e) === 'tblStyle');
  if (!tblStyle) return false;
  const value = attr(tblStyle, 'val');
  return value !== undefined && value.trim() !== '';
}

function wChild(parent: XmlNodeLike, local: string): XmlNodeLike | undefined {
  return childEls(parent).find((e) => nsOf(e) === W_NS && localOf(e) === local);
}

/**
 * paragraphFormat 惰性属性：indexDocx 不解析全篇段落，只有读取视图真正展开该块时才计算。
 * getter 只闭包当前段落、其 pPr 与解析器，不捕获 IndexBuilder / walker。
 */
function defineLazyParagraphFormat(
  block: Block,
  pPr: XmlNodeLike | undefined,
  context: { paragraphStyle?: string; detail: ParagraphDetail },
  resolver: StyleResolver,
): void {
  let resolved = false;
  let cached: ParagraphResolution | undefined;
  Object.defineProperty(block, 'paragraphFormat', {
    enumerable: true,
    configurable: true,
    get(): ParagraphResolution {
      if (!resolved) {
        cached = resolver.resolveParagraph(pPr, context);
        resolved = true;
      }
      return cached as ParagraphResolution;
    },
  });
}

/**
 * 标题识别顺序：直接 outlineLvl（9 关闭）→ 继承 outlineLvl（9 关闭）→ 样式名/ID 链。
 * 无解析器（如仅取 paraId 的内部索引）保留旧结果。
 */
function resolveHeadingLevel(
  pPr: XmlNodeLike | undefined,
  paragraphStyle: string | undefined,
  resolver: StyleResolver | undefined,
  legacy: number | undefined,
): number | undefined {
  if (!resolver) return legacy;
  const direct = readDirectOutlineLevel(pPr);
  if (direct !== undefined) {
    // 显式 9 是正文：即使样式名/继承带标题级别也必须关闭。
    return direct >= 0 && direct <= 8 ? direct + 1 : undefined;
  }
  return resolver.headingLevel(paragraphStyle);
}

interface RunFormatContext {
  paragraphStyle?: string;
  inStyledTable?: boolean;
}

function runFormat(
  r: XmlNodeLike,
  detail: FormatDetail,
  resolver: StyleResolver | undefined,
  context: RunFormatContext,
): Pick<Segment, 'bold' | 'italic' | 'color' | 'fill' | 'highlight' | 'format'> {
  const rPr = childEls(r).find((e) => nsOf(e) === W_NS && localOf(e) === 'rPr');
  const fmt: Pick<Segment, 'bold' | 'italic' | 'color' | 'fill' | 'highlight' | 'format'> = {};
  const inherited = detail === 'effective' || detail === 'full';
  if (!rPr) {
    if (detail === 'direct') fmt.format = readRunFormat(undefined);
    else if (inherited && resolver)
      fmt.format = resolver.resolveRun(undefined, { ...context, full: detail === 'full' });
    return fmt;
  }
  for (const e of childEls(rPr)) {
    if (nsOf(e) !== W_NS) continue;
    const local = localOf(e);
    if (local === 'b' || local === 'bCs') {
      const v = attr(e, 'val') ?? anyAttr(e, 'val');
      if (v === undefined || !/^(0|false|off)$/i.test(v)) fmt.bold = true;
    } else if (local === 'i' || local === 'iCs') {
      const v = attr(e, 'val') ?? anyAttr(e, 'val');
      if (v === undefined || !/^(0|false|off)$/i.test(v)) fmt.italic = true;
    } else if (local === 'color' && !fmt.color) {
      const v = attr(e, 'val') ?? anyAttr(e, 'val');
      if (v && v !== 'auto') fmt.color = v.startsWith('#') ? v : `#${v}`;
    } else if (local === 'shd' && !fmt.fill) {
      const fill = attr(e, 'fill') ?? anyAttr(e, 'fill');
      if (fill && fill !== 'auto') fmt.fill = fill.startsWith('#') ? fill : `#${fill}`;
    } else if (local === 'highlight' && !fmt.highlight) {
      const v = attr(e, 'val') ?? anyAttr(e, 'val');
      if (v) fmt.highlight = v;
    }
  }
  // 默认 basic 模式完全不解析格式，避免扩大常规读取负担；仅显式详细模式时附加。
  if (detail === 'direct') fmt.format = readRunFormat(rPr);
  else if (inherited && resolver)
    fmt.format = resolver.resolveRun(rPr, { ...context, full: detail === 'full' });
  return fmt;
}

const HIGHLIGHT_COLORS: Record<string, string> = {
  yellow: '#FFFF00',
  green: '#00FF00',
  cyan: '#00FFFF',
  magenta: '#FF00FF',
  blue: '#0000FF',
  red: '#FF0000',
  darkBlue: '#000080',
  darkCyan: '#008080',
  darkGreen: '#008000',
  darkMagenta: '#800080',
  darkRed: '#800000',
  darkYellow: '#808000',
  darkGray: '#808080',
  lightGray: '#C0C0C0',
  black: '#000000',
  white: '#FFFFFF',
};

function findDescendants(
  node: XmlNodeLike,
  ns: string,
  local: string,
  out: XmlNodeLike[] = [],
): XmlNodeLike[] {
  for (const c of childEls(node)) {
    if (nsOf(c) === ns && localOf(c) === local) out.push(c);
    findDescendants(c, ns, local, out);
  }
  return out;
}

function imageSegment(
  drawing: XmlNodeLike,
  logicalBase: string,
  litBase: string,
  drawingIndex: number,
): Segment {
  const seg: Segment = { type: 'image', path: `${logicalBase}/drawing[${drawingIndex}]` };
  const docPrs = findDescendants(drawing, WP_NS, 'docPr');
  const docPr = docPrs[0];
  if (docPr) {
    const alt = anyAttr(docPr, 'descr') || anyAttr(docPr, 'title') || anyAttr(docPr, 'name');
    if (alt) seg.alt = alt;
  }
  const blips = findDescendants(drawing, A_NS, 'blip');
  if (blips[0]) {
    const rel =
      attr(blips[0] as XmlNodeLike, 'embed', R_NS) ?? anyAttr(blips[0] as XmlNodeLike, 'embed');
    if (rel) seg.relId = rel;
  }
  const extents = findDescendants(drawing, WP_NS, 'extent');
  const ext = extents[0];
  if (ext) {
    const cx = Number(anyAttr(ext, 'cx'));
    const cy = Number(anyAttr(ext, 'cy'));
    if (Number.isFinite(cx) && cx > 0) seg.widthCm = Math.round((cx / 360000) * 100) / 100;
    if (Number.isFinite(cy) && cy > 0) seg.heightCm = Math.round((cy / 360000) * 100) / 100;
  }
  return seg;
}

class IndexBuilder {
  readonly equations: Location[] = [];
  readonly partsOut: Record<string, Block[]> = {};
  /** w14:paraId（小写）→ 该段落的 T10 逻辑路径；重复或冲突的 paraId 记为空串，拒绝猜测。 */
  readonly paraIds: Record<string, string> = {};
  private readonly idSet = new Set<string>();
  readonly docRoot: XmlNodeLike;
  readonly part: string;
  readonly partLabel: string;
  private readonly detail: FormatDetail;
  private readonly resolver: StyleResolver | undefined;
  private readonly paragraphDetail: ParagraphDetail | undefined;

  constructor(
    docRoot: XmlNodeLike,
    part: string,
    partLabel: string,
    detail: FormatDetail = 'basic',
    resolver?: StyleResolver,
    paragraphDetail?: ParagraphDetail,
  ) {
    this.docRoot = docRoot;
    this.part = part;
    this.partLabel = partLabel;
    this.detail = detail;
    this.resolver = resolver;
    this.paragraphDetail = paragraphDetail;
  }

  private addEquation(
    node: XmlNodeLike,
    logicalPath: string,
    parentLogical: string,
    mode: EquationMode,
    align?: string,
    baseline?: number,
  ): Location {
    // 行内公式传入裸 m:oMath；块级公式传入整个 m:oMathPara（含对齐包装与全部 oMath 子节点）。
    const xpath = literalPath(node, this.docRoot);
    const id = `${this.part}#${xpath}`;
    if (this.idSet.has(id)) throw fail('ambiguous-equation', `公式路径不唯一：${id}`);
    this.idSet.add(id);
    const loc: Location = {
      id,
      part: this.part,
      xpath,
      path: logicalPath,
      parent: parentLogical,
      mode,
      omml: serializeOmml(node),
      container: this.partLabel,
    };
    if (align) loc.align = align;
    if (baseline !== undefined) loc.baseline = baseline;
    this.equations.push(loc);
    return loc;
  }

  private isWrapperParagraph(p: XmlNodeLike): { wrapper: XmlNodeLike; inner: XmlNodeLike } | null {
    const meaningful = childEls(p).filter((c) => !(nsOf(c) === W_NS && localOf(c) === 'pPr'));
    if (meaningful.length !== 1) return null;
    const only = meaningful[0] as XmlNodeLike;
    if (!(nsOf(only) === M_NS && localOf(only) === 'oMathPara')) return null;
    const inner = childEls(only).find((e) => nsOf(e) === M_NS && localOf(e) === 'oMath');
    if (!inner) return null;
    return { wrapper: only, inner };
  }

  processBodyContainer(body: XmlNodeLike): Block[] {
    const blocks: Block[] = [];
    const logicalBase = '/body';
    const litBase = literalPath(body, this.docRoot);
    this.processBlockContainer(body, logicalBase, litBase, blocks, true);
    this.partsOut['/document'] = blocks;
    return blocks;
  }

  processPartRoot(root: XmlNodeLike, logicalBase: string, blocks: Block[]): void {
    this.processBlockContainer(root, logicalBase, literalPath(root, this.docRoot), blocks, false);
  }

  /** 处理 hdr/ftr/footnote/endnote 等非 body 容器。 */
  processFootnoteRoot(root: XmlNodeLike, kind: 'footnotes' | 'endnotes'): Block[] {
    const blocks: Block[] = [];
    let count = 0;
    for (const child of childEls(root)) {
      if (nsOf(child) !== W_NS) continue;
      if (kind === 'footnotes' && localOf(child) === 'footnote') {
        if (anyAttr(child, 'type')) continue;
      } else if (kind === 'endnotes' && localOf(child) === 'endnote') {
        if (anyAttr(child, 'type')) continue;
      } else continue;
      count += 1;
      const seg = kind === 'footnotes' ? 'footnote' : 'endnote';
      this.processBlockContainer(
        child,
        `/${kind}/${seg}[${count}]`,
        literalPath(child, this.docRoot),
        blocks,
        false,
      );
    }
    this.partsOut[`/${kind}`] = blocks;
    return blocks;
  }

  private processBlockContainer(
    container: XmlNodeLike,
    logicalBase: string,
    _litBase: string,
    out: Block[],
    topBody: boolean,
    inStyledTable = false,
  ): void {
    let pCount = 0;
    let tblCount = 0;
    let displayCount = 0;
    for (const child of childEls(container)) {
      const ns = nsOf(child);
      const local = localOf(child);
      if (ns === W_NS && local === 'p') {
        const wrap = this.isWrapperParagraph(child);
        const litP = literalPath(child, this.docRoot);
        if (wrap) {
          displayCount += 1;
          const logical = `${logicalBase}/oMathPara[${displayCount}]`;
          const props = paragraphProps(child);
          // officecli 将一个纯 oMathPara 包装段视为单个块级公式；整棵 oMathPara 保留全部
          // oMath 子节点与 oMathParaPr，避免多 oMath 时丢失内容。
          const loc = this.addEquation(
            wrap.wrapper,
            logical,
            logicalBase,
            'display',
            props.align,
            props.baseline,
          );
          const block: Block = {
            type: 'equation',
            path: logical,
            part: this.part,
            xpath: loc.xpath,
            equationId: loc.id,
          };
          if (props.align) block.align = props.align;
          out.push(block);
          continue;
        }
        pCount += 1;
        const logical = `${logicalBase}/p[${pCount}]`;
        out.push(this.processParagraph(child, logical, litP, inStyledTable));
      } else if (ns === W_NS && local === 'tbl') {
        tblCount += 1;
        const logical = `${logicalBase}/tbl[${tblCount}]`;
        out.push(this.processTable(child, logical, inStyledTable));
      } else if (ns === M_NS && local === 'oMathPara') {
        // 容忍非标准文档：body/cell 直接出现 oMathPara。
        displayCount += 1;
        const logical = `${logicalBase}/oMathPara[${displayCount}]`;
        const inner = childEls(child).find((e) => nsOf(e) === M_NS && localOf(e) === 'oMath');
        if (inner) {
          const loc = this.addEquation(child, logical, logicalBase, 'display', undefined, 22);
          out.push({
            type: 'equation',
            path: logical,
            part: this.part,
            xpath: loc.xpath,
            equationId: loc.id,
          });
        }
      } else if (
        ns === W_NS &&
        (local === 'sdt' || local === 'customXml' || local === 'ins' || local === 'del')
      ) {
        const content =
          childEls(child).find((e) => nsOf(e) === W_NS && localOf(e) === 'sdtContent') ?? child;
        this.processBlockContainer(
          content,
          logicalBase,
          literalPath(content, this.docRoot),
          out,
          topBody,
          inStyledTable,
        );
      }
    }
  }

  private processTable(tbl: XmlNodeLike, logicalPath: string, inStyledTable = false): Block {
    const children: Block[] = [];
    const rows = childEls(tbl).filter((c) => nsOf(c) === W_NS && localOf(c) === 'tr');
    const styled = inStyledTable || tableHasStyle(tbl);
    let maxCols = 0;
    rows.forEach((tr, rIdx) => {
      const cells = childEls(tr).filter((c) => nsOf(c) === W_NS && localOf(c) === 'tc');
      maxCols = Math.max(maxCols, cells.length);
      cells.forEach((tc, cIdx) => {
        const cellLogical = `${logicalPath}/tr[${rIdx + 1}]/tc[${cIdx + 1}]`;
        const out: Block[] = [];
        this.processBlockContainer(
          tc,
          cellLogical,
          literalPath(tc, this.docRoot),
          out,
          false,
          styled,
        );
        children.push(...out);
      });
    });
    return {
      type: 'table',
      path: logicalPath,
      part: this.part,
      xpath: literalPath(tbl, this.docRoot),
      rows: rows.length,
      cols: maxCols,
      children,
    };
  }

  private processParagraph(
    p: XmlNodeLike,
    logicalPath: string,
    litP: string,
    inStyledTable = false,
  ): Block {
    const paraId = (attr(p, 'paraId', W14_NS) ?? anyAttr(p, 'paraId') ?? '').trim().toLowerCase();
    if (paraId) {
      const existing = this.paraIds[paraId];
      if (existing !== undefined && existing !== logicalPath) this.paraIds[paraId] = '';
      else this.paraIds[paraId] = logicalPath;
    }
    const props = paragraphProps(p);
    const pPr = wChild(p, 'pPr');
    const segments: Segment[] = [];
    const counters = {
      oMath: new Map<string, number>(),
      hyperlink: new Map<string, number>(),
      comment: new Map<string, number>(),
      drawing: new Map<string, number>(),
    };
    this.processInlineChildren(
      p,
      logicalPath,
      litP,
      segments,
      { ...props, inStyledTable },
      counters,
      true,
    );
    // 批注标记在段落锚点出现；确保 run 内 commentReference 也体现。
    const annotated = this.annotate(segments);
    const block: Block = {
      type: 'paragraph',
      path: logicalPath,
      part: this.part,
      xpath: litP,
      segments,
      annotatedPreview: annotated,
    };
    if (props.style) block.style = props.style;
    if (props.align) block.align = props.align;
    const headingLevel = resolveHeadingLevel(
      pPr,
      props.paragraphStyle,
      this.resolver,
      props.headingLevel,
    );
    if (headingLevel) block.headingLevel = headingLevel;
    if (this.paragraphDetail !== undefined && this.resolver) {
      const context: { paragraphStyle?: string; detail: ParagraphDetail } = {
        detail: this.paragraphDetail,
      };
      if (props.paragraphStyle !== undefined) context.paragraphStyle = props.paragraphStyle;
      defineLazyParagraphFormat(block, pPr, context, this.resolver);
    }
    return block;
  }

  private annotate(segments: Segment[]): string {
    let out = '';
    for (const seg of segments) {
      if (seg.type === 'text') out += seg.text ?? '';
      else if (seg.type === 'equation') out += `<<eq:${seg.path ?? ''}>>`;
      else if (seg.type === 'image')
        out += `<<image:${seg.path ?? ''}${seg.alt ? ` alt="${seg.alt}"` : ''}>>`;
      else if (seg.type === 'commentRange')
        out += `<<comment:${seg.action ?? ''}:${seg.id ?? ''}>>`;
      else if (seg.type === 'hyperlink') out += this.annotate(seg.segments ?? []);
    }
    return out;
  }

  private nextCount(map: Map<string, number>, key: string): number {
    const n = (map.get(key) ?? 0) + 1;
    map.set(key, n);
    return n;
  }

  private processInlineChildren(
    container: XmlNodeLike,
    logicalBase: string,
    litBase: string,
    segments: Segment[],
    props: {
      align?: string;
      baseline?: number;
      style?: string;
      paragraphStyle?: string;
      inStyledTable?: boolean;
    },
    counters: {
      oMath: Map<string, number>;
      hyperlink: Map<string, number>;
      comment: Map<string, number>;
      drawing: Map<string, number>;
    },
    directParagraph: boolean,
  ): void {
    for (const child of childNodesList(container)) {
      if (!isEl(child)) continue;
      const ns = nsOf(child);
      const local = localOf(child);
      if (ns === W_NS && local === 'pPr') continue;
      if (ns === M_NS && local === 'oMath') {
        const idx = this.nextCount(counters.oMath, logicalBase);
        const logical = `${logicalBase}/oMath[${idx}]`;
        const loc = this.addEquation(
          child,
          logical,
          logicalBase,
          'inline',
          props.align,
          props.baseline,
        );
        segments.push({ type: 'equation', path: logical, equationId: loc.id });
        continue;
      }
      if (ns === M_NS && local === 'oMathPara' && !directParagraph) {
        // 单元格/特殊容器直接出现时按 display 处理。
        const idx = this.nextCount(counters.oMath, logicalBase);
        const logical = `${logicalBase}/oMath[${idx}]`;
        const inner = childEls(child).find((e) => nsOf(e) === M_NS && localOf(e) === 'oMath');
        if (inner) {
          const loc = this.addEquation(
            child,
            logical,
            logicalBase,
            'display',
            props.align,
            props.baseline,
          );
          segments.push({ type: 'equation', path: logical, equationId: loc.id });
        }
        continue;
      }
      if (ns === W_NS && local === 'r') {
        this.processRun(child, logicalBase, segments, props, counters);
        continue;
      }
      if (ns === W_NS && local === 'hyperlink') {
        const idx = this.nextCount(counters.hyperlink, logicalBase);
        const logical = `${logicalBase}/hyperlink[${idx}]`;
        const inner: Segment[] = [];
        const innerCounters = {
          oMath: new Map<string, number>(),
          hyperlink: new Map<string, number>(),
          comment: new Map<string, number>(),
          drawing: new Map<string, number>(),
        };
        this.processInlineChildren(
          child,
          logical,
          literalPath(child, this.docRoot),
          inner,
          props,
          innerCounters,
          false,
        );
        const seg: Segment = { type: 'hyperlink', path: logical, segments: inner };
        const rel = attr(child, 'id', R_NS) ?? anyAttr(child, 'id');
        if (rel) seg.relId = rel;
        segments.push(seg);
        continue;
      }
      if (ns === W_NS && local === 'commentRangeStart') {
        const idx = this.nextCount(counters.comment, `${logicalBase}:start`);
        const id = attr(child, 'id') ?? anyAttr(child, 'id');
        segments.push({
          type: 'commentRange',
          action: 'start',
          id: id ?? String(idx),
          path: `${logicalBase}/commentRangeStart[${idx}]`,
        });
        continue;
      }
      if (ns === W_NS && local === 'commentRangeEnd') {
        const idx = this.nextCount(counters.comment, `${logicalBase}:end`);
        const id = attr(child, 'id') ?? anyAttr(child, 'id');
        segments.push({
          type: 'commentRange',
          action: 'end',
          id: id ?? String(idx),
          path: `${logicalBase}/commentRangeEnd[${idx}]`,
        });
        continue;
      }
      if (
        ns === W_NS &&
        (local === 'ins' ||
          local === 'del' ||
          local === 'smartTag' ||
          local === 'sdt' ||
          local === 'sdtContent' ||
          local === 'fldSimple')
      ) {
        const innerContainer =
          local === 'sdt'
            ? (childEls(child).find((e) => nsOf(e) === W_NS && localOf(e) === 'sdtContent') ??
              child)
            : child;
        this.processInlineChildren(
          innerContainer,
          logicalBase,
          literalPath(innerContainer, this.docRoot),
          segments,
          props,
          counters,
          false,
        );
        continue;
      }
      if (ns === W_NS && (local === 'drawing' || local === 'pict')) {
        const idx = this.nextCount(counters.drawing, logicalBase);
        segments.push(imageSegment(child, logicalBase, litBase, idx));
        continue;
      }
      // bookmarks / proofErr / other markers: keep out of structural segments.
    }
  }

  private processRun(
    r: XmlNodeLike,
    logicalBase: string,
    segments: Segment[],
    props: {
      align?: string;
      baseline?: number;
      style?: string;
      paragraphStyle?: string;
      inStyledTable?: boolean;
    },
    counters: {
      oMath: Map<string, number>;
      hyperlink: Map<string, number>;
      comment: Map<string, number>;
      drawing: Map<string, number>;
    },
  ): void {
    const fmt = runFormat(r, this.detail, this.resolver, {
      ...(props.paragraphStyle !== undefined ? { paragraphStyle: props.paragraphStyle } : {}),
      ...(props.inStyledTable === true ? { inStyledTable: true } : {}),
    });
    let buf = '';
    const flush = () => {
      if (buf.length > 0) {
        const seg: Segment = { type: 'text', text: buf, ...fmt };
        if (!seg.fill && fmt.highlight && HIGHLIGHT_COLORS[fmt.highlight])
          seg.fill = HIGHLIGHT_COLORS[fmt.highlight];
        segments.push(seg);
        buf = '';
      }
    };
    const visit = (n: XmlNodeLike): void => {
      if (isText(n)) {
        buf += n.nodeValue ?? '';
        return;
      }
      if (!isEl(n)) return;
      const ns = nsOf(n);
      const local = localOf(n);
      if (ns === W_NS && local === 'rPr') return;
      if (ns === W_NS && (local === 't' || local === 'delText')) {
        buf += textOf(n);
        return;
      }
      if (ns === W_NS && local === 'tab') {
        buf += '\t';
        return;
      }
      if (ns === W_NS && (local === 'br' || local === 'cr')) {
        buf += '\n';
        return;
      }
      if (ns === W_NS && local === 'commentReference') {
        flush();
        const id = attr(n, 'id') ?? anyAttr(n, 'id') ?? '';
        segments.push({
          type: 'commentReference',
          id,
          path: `${logicalBase}/commentReference[${id}]`,
        });
        return;
      }
      if (ns === W_NS && (local === 'drawing' || local === 'pict')) {
        flush();
        const idx = this.nextCount(counters.drawing, logicalBase);
        segments.push(imageSegment(n, logicalBase, literalPath(n, this.docRoot), idx));
        return;
      }
      if (ns === M_NS && local === 'oMath') {
        flush();
        const idx = this.nextCount(counters.oMath, logicalBase);
        const logical = `${logicalBase}/oMath[${idx}]`;
        const loc = this.addEquation(
          n,
          logical,
          logicalBase,
          'inline',
          props.align,
          props.baseline,
        );
        segments.push({ type: 'equation', path: logical, equationId: loc.id });
        return;
      }
      if (ns === W_NS && (local === 'object' || local === 'pict' || local === 'drawing')) return;
      // 其他容器（如 AlternateContent、smartTag）递归查看，但跳过已知图形内容。
      for (const c of childNodesList(n)) visit(c);
    };
    for (const c of childNodesList(r)) visit(c);
    flush();
  }
}

/* ------------------------------ 主入口 ------------------------------ */

function naturalCompare(a: string, b: string): number {
  return a.localeCompare(b, 'en', { numeric: true, sensitivity: 'base' });
}

export interface IndexDocxOptions {
  /** 默认 basic：只解析旧字段；direct/effective/full 附加对应粒度的文字格式。 */
  formatDetail?: FormatDetail;
  /** 独立 opt-in：段落 w:pPr 继承；不影响 run formatDetail 与旧索引字段。 */
  paragraphDetail?: ParagraphDetail;
}

/** 按主文档 /styles 关系在已读 ZIP 中取样式部件；缺失或异常时有界降级，绝不二次解压。 */
function loadStyleResolver(
  rels: Array<{ id: string; type: string; target: string }>,
  optionalEntry: (name: string) => Buffer | undefined,
  theme?: ThemeResolver,
  extraWarnings: string[] = [],
): StyleResolver {
  const rel = rels.find((r) => r.type === `${R_NS}/styles`);
  if (!rel) return createStyleResolver(undefined, 'missing', theme, extraWarnings);
  const bytes = optionalEntry(rel.target);
  if (!bytes) return createStyleResolver(undefined, 'missing', theme, extraWarnings);
  try {
    const doc = parseXmlStrict(bytes, rel.target);
    return createStyleResolver(doc.documentElement as XmlNodeLike, 'ok', theme, extraWarnings);
  } catch {
    // 异常样式部件不阻断正文读取：有界降级为 partial。
    return createStyleResolver(undefined, 'invalid', theme, extraWarnings);
  }
}

/** 按主文档 /theme、/settings 关系在已读 ZIP 中解析主题与设置；异常有界降级。 */
export function loadThemeResolver(
  rels: Array<{ id: string; type: string; target: string }>,
  optionalEntry: (name: string) => Buffer | undefined,
): ThemeResolver {
  const load = (kind: 'theme' | 'settings'): { root?: XmlNodeLike; state: ThemePartState } => {
    const rel = rels.find((r) => r.type === `${R_NS}/${kind}`);
    if (!rel) return { state: 'missing' };
    const bytes = optionalEntry(rel.target);
    // settings 关系存在却缺目标部件时不能套用缺省映射/脚本，按异常部件降级。
    if (!bytes) return { state: kind === 'settings' ? 'invalid' : 'missing' };
    try {
      const doc = parseXmlStrict(bytes, rel.target);
      return { root: doc.documentElement as XmlNodeLike, state: 'ok' };
    } catch {
      return { state: 'invalid' };
    }
  };
  const theme = load('theme');
  const settings = load('settings');
  return createThemeResolver(theme.root, theme.state, settings.root, settings.state);
}

export async function indexDocx(
  t: Task,
  rawSet?: { part: string; xpath: string; action: string; xml?: string },
  options?: IndexDocxOptions,
): Promise<DocIndex> {
  const zip = await readZipXmlEntries(t.workFile);
  const getEntry = (name: string): Buffer => {
    const b = zip.entries.get(name.toLowerCase());
    if (!b) throw fail('missing-part', `DOCX 缺少部件：${name}`);
    return b;
  };
  const optionalEntry = (name: string): Buffer | undefined => zip.entries.get(name.toLowerCase());

  const rootRelsBytes = optionalEntry('_rels/.rels');
  if (!rootRelsBytes) throw fail('invalid-docx', 'DOCX 缺少 _rels/.rels');
  const rootRelsDoc = parseXmlStrict(rootRelsBytes, '_rels/.rels');
  const rootRels = parseRels(rootRelsDoc, '', '_rels/.rels');
  const officeRel = rootRels.find((r) => r.type === `${R_NS}/officeDocument`);
  if (!officeRel) throw fail('invalid-docx', 'DOCX 缺少 officeDocument 关系');
  const mainPart = officeRel.target;

  const mainDoc = parseXmlStrict(getEntry(mainPart), mainPart);
  let rawSetDocs: XmlNodeLike[] | undefined;
  if (rawSet?.part === '/document') rawSetDocs = [mainDoc];
  const mainRoot = mainDoc.documentElement as XmlNodeLike;
  if (!(nsOf(mainRoot) === W_NS && localOf(mainRoot) === 'document'))
    throw fail('invalid-docx', '主文档根元素不是 w:document');
  const body = childEls(mainRoot).find((e) => nsOf(e) === W_NS && localOf(e) === 'body');
  if (!body) throw fail('invalid-docx', '主文档缺少 w:body');

  const detail: FormatDetail = options?.formatDetail ?? 'basic';
  const paragraphDetail = options?.paragraphDetail;
  // 发现页眉页脚/脚注尾注与样式部件；外部关系或越界目标直接拒绝。
  const mainRelsBytes = optionalEntry(relsPathFor(mainPart));
  const rels = mainRelsBytes
    ? parseRels(
        parseXmlStrict(mainRelsBytes, relsPathFor(mainPart)),
        mainPart,
        relsPathFor(mainPart),
      )
    : [];
  const themed = detail === 'effective' || detail === 'full';
  // 标题识别在 basic 下也需要样式（不读取主题）；主题只为 effective/full 载荷按需加载。
  const paragraphThemed = paragraphDetail === 'effective' || paragraphDetail === 'full';
  const resolver = loadStyleResolver(
    rels,
    optionalEntry,
    themed || paragraphThemed ? loadThemeResolver(rels, optionalEntry) : undefined,
  );
  const builder = new IndexBuilder(
    mainDoc,
    '/document',
    '/document',
    detail,
    resolver,
    paragraphDetail,
  );
  const blocks = builder.processBodyContainer(body);

  const byKind = {
    header: [] as string[],
    footer: [] as string[],
    footnotes: [] as string[],
    endnotes: [] as string[],
  };
  for (const rel of rels) {
    if (rel.type === `${R_NS}/header`) byKind.header.push(rel.target);
    else if (rel.type === `${R_NS}/footer`) byKind.footer.push(rel.target);
    else if (rel.type === `${R_NS}/footnotes`) byKind.footnotes.push(rel.target);
    else if (rel.type === `${R_NS}/endnotes`) byKind.endnotes.push(rel.target);
  }
  const dedupe = (arr: string[]): string[] => [...new Set(arr)].sort(naturalCompare);
  for (const [idx, target] of dedupe(byKind.header).entries()) {
    const label = `/header[${idx + 1}]`;
    const doc = parseXmlStrict(getEntry(target), target);
    const partBuilder = new IndexBuilder(doc, label, label, detail, resolver, paragraphDetail);
    const partBlocks: Block[] = [];
    partBuilder.processPartRoot(doc.documentElement as XmlNodeLike, label, partBlocks);
    builder.partsOut[label] = partBlocks;
    builder.equations.push(...partBuilder.equations);
    if (rawSet?.part === label) rawSetDocs = [doc];
  }
  for (const [idx, target] of dedupe(byKind.footer).entries()) {
    const label = `/footer[${idx + 1}]`;
    const doc = parseXmlStrict(getEntry(target), target);
    const partBuilder = new IndexBuilder(doc, label, label, detail, resolver, paragraphDetail);
    const partBlocks: Block[] = [];
    partBuilder.processPartRoot(doc.documentElement as XmlNodeLike, label, partBlocks);
    builder.partsOut[label] = partBlocks;
    builder.equations.push(...partBuilder.equations);
    if (rawSet?.part === label) rawSetDocs = [doc];
  }
  for (const kind of ['footnotes', 'endnotes'] as const) {
    const targets = dedupe(byKind[kind]);
    // 同一脚注部件可能被多个关系引用：只索引一次。
    if (targets.length === 0) continue;
    const captureDocs = rawSet?.part === `/${kind}`;
    let mergedBlocks: Block[] = [];
    let mergedEqs: Location[] = [];
    const mergedDocs: XmlNodeLike[] = [];
    for (const target of targets) {
      const doc = parseXmlStrict(getEntry(target), target);
      const partBuilder = new IndexBuilder(
        doc,
        `/${kind}`,
        `/${kind}`,
        detail,
        resolver,
        paragraphDetail,
      );
      const partBlocks = partBuilder.processFootnoteRoot(doc.documentElement as XmlNodeLike, kind);
      mergedBlocks = mergedBlocks.concat(partBlocks);
      mergedEqs = mergedEqs.concat(partBuilder.equations);
      if (captureDocs) mergedDocs.push(doc);
    }
    builder.partsOut[`/${kind}`] = mergedBlocks;
    builder.equations.push(...mergedEqs);
    if (captureDocs) rawSetDocs = mergedDocs;
  }

  // 检查公式 id 全局唯一（部件不同自动不同）。
  const idSeen = new Set<string>();
  for (const eq of builder.equations) {
    if (idSeen.has(eq.id)) throw fail('ambiguous-equation', `公式路径不唯一：${eq.id}`);
    idSeen.add(eq.id);
  }
  const sha256 = await sha256File(t.workFile);
  const rawSetAnchor = rawSet
    ? rawSetAnchorInfo(rawSetDocs ?? [], rawSet.xpath, rawSet.action, rawSet.xml)
    : undefined;
  return {
    sha256,
    blocks,
    equations: builder.equations,
    parts: builder.partsOut,
    ...(rawSet ? { rawSetAnchor: rawSetAnchor ?? null } : {}),
  };
}

export interface DocxStyleCatalogOptions {
  styleId?: string;
  styleType?: string;
  styleName?: string;
  includeFormatting: boolean;
  start: number;
  limit: number;
}

/** 收集内容部件中 W_NS 的段落/字符/表格样式引用；只认 val，不猜测样式是否存在。 */
export function collectStyleReferenceIds(root: XmlNodeLike): Set<string> {
  const out = new Set<string>();
  const stack: XmlNodeLike[] = [root];
  while (stack.length > 0) {
    const node = stack.pop() as XmlNodeLike;
    if (nsOf(node) === W_NS) {
      const local = localOf(node);
      if (local === 'pStyle' || local === 'rStyle' || local === 'tblStyle') {
        const value = attr(node, 'val');
        if (value !== undefined && value.trim() !== '') out.add(value);
      }
    }
    for (const child of childEls(node)) stack.push(child);
  }
  return out;
}

/**
 * 读取样式目录：样式定义来自主文档 styles 关系，inUse.direct 扫描正文、页眉页脚、
 * 脚注尾注与批注；缺失/异常样式部件沿用 StyleResolver 的有界降级。内容部件损坏时
 * 跳过该部件的引用扫描，不阻断样式目录读取。
 */
export async function readDocxStyles(
  t: Task,
  options: DocxStyleCatalogOptions,
): Promise<StyleCatalogResult> {
  const zip = await readZipXmlEntries(t.workFile);
  const optionalEntry = (name: string): Buffer | undefined => zip.entries.get(name.toLowerCase());
  const getEntry = (name: string): Buffer => {
    const b = optionalEntry(name);
    if (!b) throw fail('missing-part', `DOCX 缺少部件：${name}`);
    return b;
  };
  const rootRelsBytes = optionalEntry('_rels/.rels');
  if (!rootRelsBytes) throw fail('invalid-docx', 'DOCX 缺少 _rels/.rels');
  const rootRels = parseRels(parseXmlStrict(rootRelsBytes, '_rels/.rels'), '', '_rels/.rels');
  const officeRel = rootRels.find((r) => r.type === `${R_NS}/officeDocument`);
  if (!officeRel) throw fail('invalid-docx', 'DOCX 缺少 officeDocument 关系');
  const mainPart = officeRel.target;
  const mainDoc = parseXmlStrict(getEntry(mainPart), mainPart);
  const mainRoot = mainDoc.documentElement as XmlNodeLike;
  if (!(nsOf(mainRoot) === W_NS && localOf(mainRoot) === 'document')) {
    throw fail('invalid-docx', '主文档根元素不是 w:document');
  }
  const referenced = collectStyleReferenceIds(mainRoot);
  const contentWarnings: string[] = [];
  const mainRelsBytes = optionalEntry(relsPathFor(mainPart));
  const rels = mainRelsBytes
    ? parseRels(
        parseXmlStrict(mainRelsBytes, relsPathFor(mainPart)),
        mainPart,
        relsPathFor(mainPart),
      )
    : [];
  const contentRelTypes = new Set([
    `${R_NS}/header`,
    `${R_NS}/footer`,
    `${R_NS}/footnotes`,
    `${R_NS}/endnotes`,
    `${R_NS}/comments`,
  ]);
  const seenContentTargets = new Set<string>();
  for (const rel of rels) {
    if (!contentRelTypes.has(rel.type)) continue;
    const targetKey = rel.target.toLowerCase();
    // 同一部件被多个关系重复引用时只解析一次；失败也计入去重，避免重复告警/重复解析。
    if (seenContentTargets.has(targetKey)) continue;
    seenContentTargets.add(targetKey);
    const bytes = optionalEntry(rel.target);
    if (!bytes) {
      contentWarnings.push(`content-part-missing:${targetKey}`);
      continue;
    }
    try {
      const doc = parseXmlStrict(bytes, rel.target);
      for (const id of collectStyleReferenceIds(doc.documentElement as XmlNodeLike)) {
        referenced.add(id);
      }
    } catch {
      // 内容部件异常不影响样式定义与目录；该部件的引用无法计入，但目录须标记 partial。
      contentWarnings.push(`content-part-invalid:${targetKey}`);
    }
  }
  const theme = options.includeFormatting ? loadThemeResolver(rels, optionalEntry) : undefined;
  const resolver = loadStyleResolver(rels, optionalEntry, theme, contentWarnings);
  return resolver.listStyles({
    referenced,
    ...(options.styleId !== undefined ? { styleId: options.styleId } : {}),
    ...(options.styleType !== undefined ? { styleType: options.styleType } : {}),
    ...(options.styleName !== undefined ? { styleName: options.styleName } : {}),
    includeFormatting: options.includeFormatting,
    start: options.start,
    limit: options.limit,
  });
}

/**
 * 读取主文档段落的 w14:paraId → T10 逻辑路径映射。
 *
 * officecli 在文档含 paraId 时会把输出路径写成 `/body/p[@paraId=XXXX]/oMath[1]`；
 * 转换器用本映射把这些路径归一为 T10 顺序路径，绝不按返回数组下标猜测。
 */
export async function readDocxParaIds(file: string): Promise<Record<string, string>> {
  const zip = await readZipXmlEntries(file);
  const rootRelsBytes = zip.entries.get('_rels/.rels');
  if (!rootRelsBytes) throw fail('invalid-docx', 'DOCX 缺少 _rels/.rels');
  const rootRels = parseRels(parseXmlStrict(rootRelsBytes, '_rels/.rels'), '', '_rels/.rels');
  const officeRel = rootRels.find((r) => r.type === `${R_NS}/officeDocument`);
  if (!officeRel) throw fail('invalid-docx', 'DOCX 缺少 officeDocument 关系');
  const mainPart = officeRel.target;
  const mainBytes = zip.entries.get(mainPart.toLowerCase());
  if (!mainBytes) throw fail('missing-part', `DOCX 缺少部件：${mainPart}`);
  const mainDoc = parseXmlStrict(mainBytes, mainPart);
  const mainRoot = mainDoc.documentElement as XmlNodeLike;
  if (!(nsOf(mainRoot) === W_NS && localOf(mainRoot) === 'document'))
    throw fail('invalid-docx', '主文档根元素不是 w:document');
  const body = childEls(mainRoot).find((e) => nsOf(e) === W_NS && localOf(e) === 'body');
  if (!body) throw fail('invalid-docx', '主文档缺少 w:body');
  const builder = new IndexBuilder(mainDoc, '/document', '/document');
  builder.processBodyContainer(body);
  return { ...builder.paraIds };
}

/** 把 officecli 输出的 `p[@paraId=XXXX]` 段落路径归一为 T10 顺序逻辑路径。 */
export function normalizeParaIdPath(logicalPath: string, paraIds: Record<string, string>): string {
  const match = /^(.*\/)p\[@paraId=([^\]]+)\](.*)$/.exec(logicalPath);
  if (!match) return logicalPath;
  const key = (match[2] ?? '').trim().toLowerCase();
  const mapped = paraIds[key];
  if (!mapped) return logicalPath;
  return `${mapped}${match[3] ?? ''}`;
}

export function locate(index: DocIndex, logicalPath: string): Location {
  const matches = index.equations.filter((e) => e.path === logicalPath);
  if (matches.length === 0)
    throw fail('path-not-found', `未找到逻辑路径对应的公式节点：${logicalPath}`);
  if (matches.length > 1)
    throw fail('ambiguous-equation', `逻辑路径对应多个公式节点，拒绝猜测：${logicalPath}`);
  return matches[0] as Location;
}

export function assertDocxIndexIndexUniqueness(index: DocIndex): void {
  const seen = new Set<string>();
  for (const eq of index.equations) {
    if (seen.has(eq.id)) throw fail('ambiguous-equation', `公式 id 重复：${eq.id}`);
    seen.add(eq.id);
  }
}
