/**
 * DOCX XML 节点与属性读取的共享底层工具。
 *
 * 单独成模块供索引与直接格式解析共同复用，避免 index.ts 与 format.ts 相互引用形成循环依赖。
 */
export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
export const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
export const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

export interface XmlNodeLike {
  nodeType: number;
  localName?: string;
  namespaceURI?: string;
  prefix?: string;
  nodeName?: string;
  nodeValue?: string;
  childNodes?: { length: number; [index: number]: XmlNodeLike };
  attributes?: { length: number; [index: number]: XmlAttrLike };
  parentNode?: XmlNodeLike | null;
  documentElement?: XmlNodeLike;
}

export interface XmlAttrLike {
  localName?: string;
  name?: string;
  namespaceURI?: string;
  prefix?: string;
  value?: string;
}

const PREFIX_BY_NS: Record<string, string> = {
  [W_NS]: 'w',
  [M_NS]: 'm',
  [R_NS]: 'r',
  [WP_NS]: 'wp',
  [A_NS]: 'a',
  'http://schemas.openxmlformats.org/drawingml/2006/picture': 'pic',
  'http://schemas.openxmlformats.org/package/2006/relationships': 'pr',
  'http://schemas.openxmlformats.org/markup-compatibility/2006': 'mc',
  'http://schemas.microsoft.com/office/word/2010/wordml': 'w14',
  'http://schemas.openxmlformats.org/wordprocessingml/2006/officeDocument': 'wo',
};

export function nsOf(node: XmlNodeLike): string {
  return node.namespaceURI ?? '';
}

export function localOf(node: XmlNodeLike): string {
  return (
    node.localName ??
    String(node.nodeName ?? '')
      .split(':')
      .pop() ??
    ''
  );
}

export function isEl(node: XmlNodeLike | null | undefined): boolean {
  return Boolean(node) && node?.nodeType === 1;
}

export function isText(node: XmlNodeLike | null | undefined): boolean {
  return Boolean(node) && (node?.nodeType === 3 || node?.nodeType === 4);
}

export function childEls(node: XmlNodeLike): XmlNodeLike[] {
  const out: XmlNodeLike[] = [];
  const list = node.childNodes;
  if (list)
    for (let i = 0; i < list.length; i += 1) if (isEl(list[i])) out.push(list[i] as XmlNodeLike);
  return out;
}

export function childNodesList(node: XmlNodeLike): XmlNodeLike[] {
  const out: XmlNodeLike[] = [];
  const list = node.childNodes;
  if (list) for (let i = 0; i < list.length; i += 1) out.push(list[i] as XmlNodeLike);
  return out;
}

export function attr(node: XmlNodeLike, local: string, ns = W_NS): string | undefined {
  const attrs = node.attributes;
  if (!attrs) return undefined;
  for (let i = 0; i < attrs.length; i += 1) {
    const a = attrs[i] as XmlAttrLike;
    const aLocal =
      a.localName ??
      String(a.name ?? '')
        .split(':')
        .pop();
    if (aLocal === local && (a.namespaceURI === ns || (ns === '' && !a.namespaceURI)))
      return a.value ?? '';
  }
  return undefined;
}

export function anyAttr(node: XmlNodeLike, local: string): string | undefined {
  const attrs = node.attributes;
  if (!attrs) return undefined;
  for (let i = 0; i < attrs.length; i += 1) {
    const a = attrs[i] as XmlAttrLike;
    const aLocal =
      a.localName ??
      String(a.name ?? '')
        .split(':')
        .pop();
    if (aLocal === local) return a.value ?? '';
  }
  return undefined;
}

export function elName(ns: string, fallbackPrefix: string | undefined, local: string): string {
  const prefix = PREFIX_BY_NS[ns] ?? (fallbackPrefix || '');
  return prefix ? `${prefix}:${local}` : local;
}
