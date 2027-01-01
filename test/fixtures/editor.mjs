// T14 共用夹具：用真实 ZIP + xmldom 模拟 OfficeCLI 写入与转换后端（仅单测模拟，真机验收另做）。
import { readFile, rename, writeFile, mkdir, rm, mkdtemp } from 'node:fs/promises';
import { randomBytes } from 'node:crypto';
import path from 'node:path';
import os from 'node:os';
import yauzl from 'yauzl';
import yazl from 'yazl';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { fail } from '../../lib/src/core/errors.js';
import { indexDocx } from '../../lib/src/core/docx/index.js';
import { defaultBatchResult, writeRebuiltDocx } from './conversion.mjs';
import { buildDocx, W_NS, M_NS, R_NS } from './docx.mjs';
import { sha256Text } from './task.mjs';

const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';

export const EDITOR_W_NS = W_NS;
export const EDITOR_M_NS = M_NS;
export const EDITOR_W14_NS = W14_NS;
export const EDITOR_R_NS = R_NS;

/* ------------------------------ ZIP 读写 ------------------------------ */

function readZipEntries(file) {
  return readFile(file).then(
    (buf) =>
      new Promise((resolve, reject) => {
        yauzl.fromBuffer(buf, { lazyEntries: true }, (err, zip) => {
          if (err || !zip) {
            reject(err ?? new Error('无法打开 ZIP'));
            return;
          }
          const entries = [];
          zip.on('error', reject);
          zip.on('entry', (entry) => {
            if (entry.fileName.endsWith('/')) {
              zip.readEntry();
              return;
            }
            zip.openReadStream(entry, (streamErr, stream) => {
              if (streamErr || !stream) {
                reject(streamErr ?? new Error('无法读取 ZIP 条目'));
                return;
              }
              const chunks = [];
              stream.on('data', (c) => chunks.push(c));
              stream.on('error', reject);
              stream.on('end', () => {
                entries.push([entry.fileName, Buffer.concat(chunks)]);
                zip.readEntry();
              });
            });
          });
          zip.on('end', () => resolve(entries));
          zip.readEntry();
        });
      }),
  );
}

async function writeZipEntries(file, entries) {
  const zip = new yazl.ZipFile();
  const chunks = [];
  zip.outputStream.on('data', (c) => chunks.push(c));
  const done = new Promise((resolve, reject) => {
    zip.outputStream.on('error', reject);
    zip.outputStream.on('end', resolve);
  });
  for (const [name, data] of entries) zip.addBuffer(data, name);
  zip.end();
  await done;
  const tmp = `${file}.tmp.${process.pid}.${randomBytes(4).toString('hex')}`;
  await writeFile(tmp, Buffer.concat(chunks));
  await rename(tmp, file);
}

function partZipPath(part) {
  if (part === '/document') return 'word/document.xml';
  let m = /^\/header\[(\d+)\]$/.exec(part);
  if (m) return `word/header${m[1]}.xml`;
  m = /^\/footer\[(\d+)\]$/.exec(part);
  if (m) return `word/footer${m[1]}.xml`;
  if (part === '/footnotes') return 'word/footnotes.xml';
  if (part === '/endnotes') return 'word/endnotes.xml';
  if (part === '/styles') return 'word/styles.xml';
  throw fail('invalid-argument', `假写入器不支持的部件：${part}`);
}

const serializer = new XMLSerializer();

async function updatePart(file, part, mutate) {
  const name = partZipPath(part);
  const entries = await readZipEntries(file);
  const hit = entries.find(([entryName]) => entryName === name);
  if (!hit) throw fail('missing-part', `假写入器找不到部件：${name}`);
  const xml = hit[1].toString('utf8');
  let parseError;
  const doc = new DOMParser({
    onError: (level, msg) => {
      if (level === 'error' || level === 'fatalError') parseError = new Error(msg);
    },
  }).parseFromString(xml, 'application/xml');
  if (parseError) throw fail('xml-invalid', `假写入器解析部件失败：${parseError.message}`);
  mutate(doc);
  const serialized = serializer.serializeToString(doc);
  const xmlBody = serialized.replace(/^\s*<\?xml[^>]*\?>\s*/i, '');
  hit[1] = Buffer.from(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${xmlBody}`, 'utf8');
  await writeZipEntries(file, entries);
}

function parseFragment(xml) {
  const wrapped = `<root xmlns:w="${W_NS}" xmlns:m="${M_NS}" xmlns:r="${R_NS}" xmlns:w14="${W14_NS}">${xml}</root>`;
  let parseError;
  const doc = new DOMParser({
    onError: (level, msg) => {
      if (level === 'error' || level === 'fatalError') parseError = new Error(msg);
    },
  }).parseFromString(wrapped, 'application/xml');
  if (parseError) throw fail('xml-invalid', `假写入器片段解析失败：${parseError.message}`);
  const root = doc.documentElement;
  const els = [];
  for (let i = 0; i < root.childNodes.length; i += 1) {
    const n = root.childNodes[i];
    if (n.nodeType === 1) els.push(n);
  }
  if (els.length !== 1) throw fail('xml-invalid', '假写入器片段必须只有一个根元素');
  return els[0];
}

function cloneInto(targetDoc, node) {
  if (node.nodeType === 3) return targetDoc.createTextNode(node.nodeValue ?? '');
  if (node.nodeType === 4) return targetDoc.createCDATASection(node.nodeValue ?? '');
  if (node.nodeType === 8) return targetDoc.createComment(node.nodeValue ?? '');
  if (node.nodeType === 7) {
    return targetDoc.createProcessingInstruction(
      node.target ?? node.nodeName,
      node.nodeValue ?? '',
    );
  }
  if (node.nodeType !== 1) return null;
  const el = targetDoc.createElementNS(node.namespaceURI ?? null, node.nodeName);
  const attrs = node.attributes;
  if (attrs) {
    for (let i = 0; i < attrs.length; i += 1) {
      const a = attrs[i];
      if (a.name === 'xmlns' || a.name.startsWith('xmlns:')) {
        el.setAttribute(a.name, a.value);
      } else {
        el.setAttribute(a.name, a.value);
      }
    }
  }
  for (let i = 0; i < node.childNodes.length; i += 1) {
    const cloned = cloneInto(targetDoc, node.childNodes[i]);
    if (cloned) el.appendChild(cloned);
  }
  return el;
}

function parseLiteralXpath(xpath) {
  if (typeof xpath !== 'string' || !xpath.startsWith('/'))
    throw fail('invalid-argument', `非法字面 XPath：${xpath}`);
  return xpath
    .slice(1)
    .split('/')
    .map((seg) => {
      const m = /^([A-Za-z_][\w.-]*):([A-Za-z_][\w.-]*)(?:\[(\d+)\])?$/.exec(seg);
      if (!m) throw fail('invalid-argument', `假写入器不支持的字面 XPath 段：${seg}`);
      return { prefix: m[1], local: m[2], index: Number(m[3] ?? '1') };
    });
}

function resolveLiteralXpath(doc, xpath) {
  const segs = parseLiteralXpath(xpath);
  let current = doc.documentElement;
  const first = segs[0];
  if (!first) throw fail('invalid-argument', '空 XPath');
  if (first.index !== 1 || current.localName !== first.local || current.prefix !== first.prefix) {
    throw fail('path-not-found', `字面 XPath 根不匹配：${xpath}`);
  }
  for (let i = 1; i < segs.length; i += 1) {
    const seg = segs[i];
    const matches = [];
    for (let c = 0; c < current.childNodes.length; c += 1) {
      const n = current.childNodes[c];
      if (n.nodeType !== 1) continue;
      if (n.prefix === seg.prefix && n.localName === seg.local) matches.push(n);
    }
    const next = matches[seg.index - 1];
    if (!next) throw fail('path-not-found', `字面 XPath 定位失败：${xpath}`);
    current = next;
  }
  return current;
}

/** 支持样式写入使用的 `/w:styles/w:style[@w:styleId='ID']` 谓词定位。 */
function resolveStylePredicate(doc, xpath) {
  const match = /^\/w:styles\/w:style\[@w:styleId='([^']+)'\]$/.exec(String(xpath ?? ''));
  if (!match) return null;
  const root = doc.documentElement;
  if (!root || root.localName !== 'styles') return null;
  for (let i = 0; i < root.childNodes.length; i += 1) {
    const node = root.childNodes[i];
    if (node.nodeType !== 1 || node.localName !== 'style') continue;
    const id = node.getAttribute('w:styleId') ?? node.getAttributeNS(W_NS, 'styleId');
    if (id === match[1]) return node;
  }
  return null;
}

/* ------------------------------ 逻辑路径解析（基于当前索引） ------------------------------ */

function findBlockInTree(blocks, target) {
  for (const block of blocks) {
    if (block.path === target) return block;
    if (block.children) {
      const hit = findBlockInTree(block.children, target);
      if (hit) return hit;
    }
  }
  return undefined;
}

function findBlockInIndex(index, target) {
  const bodyHit = findBlockInTree(index.blocks, target);
  if (bodyHit) return bodyHit;
  for (const blocks of Object.values(index.parts ?? {})) {
    if (!Array.isArray(blocks)) continue;
    const hit = findBlockInTree(blocks, target);
    if (hit) return hit;
  }
  return undefined;
}

function resolveLogical(index, logical) {
  if (logical === '/body') return '/w:document/w:body';
  if (logical === '/document') return '/w:document';
  const block = findBlockInIndex(index, logical);
  if (block) return block.xpath;
  const eq = index.equations.find((e) => e.path === logical);
  if (eq) return eq.xpath;
  const runMatch = /^(.*\/p\[\d+\])\/r\[(\d+)\]$/.exec(logical);
  if (runMatch) {
    const parentBlock = findBlockInIndex(index, runMatch[1]);
    if (parentBlock) return `${parentBlock.xpath}/w:r[${runMatch[2]}]`;
  }
  const eqMatch = /^(.*\/p\[\d+\]\/oMath\[\d+\])$/.exec(logical);
  if (eqMatch) {
    const e = index.equations.find((x) => x.path === eqMatch[1]);
    if (e) return e.xpath;
  }
  throw fail('path-not-found', `假写入器无法解析逻辑路径：${logical}`);
}

function findBlockByPath(index, logical) {
  return findBlockInIndex(index, logical);
}

function partForLogical(logical) {
  if (logical.startsWith('/styles')) return '/styles';
  const match = /^\/(header|footer)\[(\d+)\](?:\/|$)/.exec(logical);
  if (match) return `/${match[1]}[${match[2]}]`;
  const note = /^\/(footnotes|endnotes)(?:\/|$)/.exec(logical);
  if (note) return `/${note[1]}`;
  return '/document';
}

/* ------------------------------ 批量写入动作 ------------------------------ */

function makeParagraph(doc, text) {
  const p = doc.createElement('w:p');
  const r = doc.createElement('w:r');
  const t = doc.createElement('w:t');
  t.setAttribute('xml:space', 'preserve');
  t.appendChild(doc.createTextNode(text));
  r.appendChild(t);
  p.appendChild(r);
  return p;
}

function applyRawSetToDoc(doc, index, item) {
  const target = resolveStylePredicate(doc, item.xpath) ?? resolveLiteralXpath(doc, item.xpath);
  if (item.action === 'remove') {
    if (!target.parentNode) throw fail('invalid-argument', '不能删除根节点');
    target.parentNode.removeChild(target);
    return;
  }
  if (!item.xml) throw fail('invalid-argument', 'raw-set 缺少 xml');
  const fragment = cloneInto(doc, parseFragment(item.xml));
  if (item.action === 'replace') {
    const parent = target.parentNode;
    if (!parent) throw fail('invalid-argument', '不能替换根节点');
    parent.replaceChild(fragment, target);
  } else if (item.action === 'insertbefore') {
    target.parentNode.insertBefore(fragment, target);
  } else if (item.action === 'insertafter') {
    target.parentNode.insertBefore(fragment, target.nextSibling);
  } else if (item.action === 'setattr') {
    const attr = String(item.attr ?? '');
    const eq = attr.indexOf('=');
    const name = eq >= 0 ? attr.slice(0, eq) : attr;
    const value = eq >= 0 ? attr.slice(eq + 1) : '';
    target.setAttribute(name, value);
  } else if (item.action === 'append') {
    target.appendChild(fragment);
  } else {
    throw fail('invalid-argument', `假写入器不支持的 raw-set 动作：${item.action}`);
  }
  void index;
}

function applyAddItem(doc, index, item) {
  const parentXpath = resolveLogical(index, item.parent);
  const parent = resolveLiteralXpath(doc, parentXpath);
  if (item.type === 'equation') {
    const mode = item.props?.mode ?? 'display';
    const xml = item.props?.xml;
    if (typeof xml !== 'string') throw fail('invalid-argument', 'add equation 缺少 xml');
    let formula = cloneInto(doc, parseFragment(xml));
    if (formula.localName === 'oMath' && mode === 'display') {
      const para = doc.createElement('m:oMathPara');
      para.appendChild(formula);
      formula = para;
    }
    const parentBlock = findBlockByPath(index, item.parent);
    const insideParagraph = parentBlock?.type === 'paragraph';
    if (insideParagraph) {
      if (formula.localName === 'oMathPara') {
        for (const child of [...Array(formula.childNodes.length).keys()].map(
          (i) => formula.childNodes[i],
        )) {
          if (child.nodeType === 1 && child.localName === 'oMath') parent.appendChild(child);
        }
      } else {
        parent.appendChild(formula);
      }
      return;
    }
    const p = doc.createElement('w:p');
    p.appendChild(formula);
    const anchor = item.before ?? item.after;
    if (anchor) {
      const anchorXpath = resolveLogical(index, anchor);
      const target = resolveLiteralXpath(doc, anchorXpath);
      if (item.before) target.parentNode.insertBefore(p, target);
      else target.parentNode.insertBefore(p, target.nextSibling);
    } else {
      parent.appendChild(p);
    }
    return;
  }
  if (item.type === 'paragraph') {
    const text = typeof item.props?.text === 'string' ? item.props.text : '';
    const p = makeParagraph(doc, text);
    const anchor = item.before ?? item.after;
    if (anchor) {
      const anchorXpath = resolveLogical(index, anchor);
      const target = resolveLiteralXpath(doc, anchorXpath);
      if (item.before) target.parentNode.insertBefore(p, target);
      else target.parentNode.insertBefore(p, target.nextSibling);
    } else {
      parent.appendChild(p);
    }
    return;
  }
  throw fail('invalid-argument', `假写入器不支持的 add 类型：${item.type}`);
}

function applySetItem(doc, index, item) {
  const styleMatch = /^\/styles\/([^/]+)$/.exec(String(item.path ?? ''));
  if (styleMatch) {
    const styleId = styleMatch[1];
    const root = doc.documentElement;
    let style = null;
    for (let i = 0; i < root.childNodes.length; i += 1) {
      const node = root.childNodes[i];
      if (node.nodeType !== 1 || node.localName !== 'style') continue;
      const id = node.getAttribute('w:styleId') ?? node.getAttributeNS(W_NS, 'styleId');
      if (id === styleId) {
        style = node;
        break;
      }
    }
    if (!style) throw fail('path-not-found', `样式不存在：${styleId}`);
    const props = item.props ?? {};
    const findChild = (parent, local) => {
      for (let i = 0; i < parent.childNodes.length; i += 1) {
        const node = parent.childNodes[i];
        if (node.nodeType === 1 && node.localName === local) return node;
      }
      return null;
    };
    let rPr = findChild(style, 'rPr');
    if (!rPr) {
      rPr = doc.createElementNS(W_NS, 'w:rPr');
      style.appendChild(rPr);
    }
    if (typeof props.color === 'string') {
      let color = findChild(rPr, 'color');
      if (!color) {
        color = doc.createElementNS(W_NS, 'w:color');
        rPr.appendChild(color);
      }
      color.setAttributeNS(W_NS, 'w:val', props.color.replace(/^#/, '').toUpperCase());
    }
    if (typeof props.bold === 'string') {
      let bold = findChild(rPr, 'b');
      if (!bold) {
        bold = doc.createElementNS(W_NS, 'w:b');
        rPr.appendChild(bold);
      }
      bold.setAttributeNS(W_NS, 'w:val', props.bold === 'false' ? '0' : '1');
    }
    return;
  }
  const targetXpath = resolveLogical(index, item.path);
  const target = resolveLiteralXpath(doc, targetXpath);
  const props = item.props ?? {};
  if (typeof props.text === 'string') {
    while (target.firstChild) target.removeChild(target.firstChild);
    const r = doc.createElement('w:r');
    const t = doc.createElement('w:t');
    t.setAttribute('xml:space', 'preserve');
    t.appendChild(doc.createTextNode(props.text));
    r.appendChild(t);
    target.appendChild(r);
  }
}

function applyRemoveItem(doc, index, item) {
  const styleMatch = /^\/styles\/([^/]+)$/.exec(String(item.path ?? ''));
  if (styleMatch) {
    const styleId = styleMatch[1];
    const root = doc.documentElement;
    for (let i = 0; i < root.childNodes.length; i += 1) {
      const node = root.childNodes[i];
      if (node.nodeType !== 1 || node.localName !== 'style') continue;
      const id = node.getAttribute('w:styleId') ?? node.getAttributeNS(W_NS, 'styleId');
      if (id === styleId) {
        root.removeChild(node);
        return;
      }
    }
    throw fail('path-not-found', `样式不存在：${styleId}`);
  }
  const targetXpath = resolveLogical(index, item.path);
  const target = resolveLiteralXpath(doc, targetXpath);
  if (!target.parentNode) throw fail('invalid-argument', '不能删除根节点');
  target.parentNode.removeChild(target);
}

function applyItemToDoc(doc, index, item) {
  if (item.command === 'raw-set') {
    applyRawSetToDoc(doc, index, item);
    return;
  }
  if (item.command === 'add') {
    applyAddItem(doc, index, item);
    return;
  }
  if (item.command === 'set') {
    applySetItem(doc, index, item);
    return;
  }
  if (item.command === 'remove') {
    applyRemoveItem(doc, index, item);
    return;
  }
  throw fail('invalid-argument', `假写入器不支持的命令：${item.command}`);
}

async function applySingleItem(file, item) {
  if (item.command === 'raw-set') {
    await updatePart(file, item.part, (doc) => applyRawSetToDoc(doc, null, item));
    return;
  }
  const index = await indexDocx({ workFile: file });
  const logical = item.command === 'add' ? item.parent : item.path;
  const part = partForLogical(String(logical ?? ''));
  await updatePart(file, part, (doc) => applyItemToDoc(doc, index, item));
}

/* ------------------------------ 假执行器 ------------------------------ */

function parseRawSetArgs(args) {
  const part = args[0];
  const item = { command: 'raw-set', part };
  for (let i = 1; i < args.length; i += 1) {
    const token = args[i];
    const value = args[i + 1];
    if (token === '--xpath') {
      item.xpath = value;
      i += 1;
    } else if (token === '--action') {
      item.action = value;
      i += 1;
    } else if (token === '--xml') {
      item.xml = value;
      i += 1;
    } else if (token === '--attr') {
      item.attr = value;
      i += 1;
    }
  }
  return item;
}

function parseSetArgs(args) {
  const item = { command: 'set', path: args[0], props: {} };
  for (let i = 1; i < args.length; i += 1) {
    const token = args[i];
    let pair;
    if (token === '--prop') {
      pair = args[i + 1];
      i += 1;
    } else if (token.startsWith('--prop=')) {
      pair = token.slice('--prop='.length);
    }
    if (typeof pair === 'string' && pair.includes('=')) {
      item.props[pair.slice(0, pair.indexOf('='))] = pair.slice(pair.indexOf('=') + 1);
    }
  }
  return item;
}

export function createFakeEditorCli(options = {}) {
  const targetFile = options.workFile;
  const queryNodes = options.queryNodes ?? [];
  const queryChildren = options.queryChildren ?? {};
  const validateSeries = options.validateWarnings ?? [];
  const state = {
    commandCalls: [],
    batchCalls: [],
    targetBatches: [],
    rebuildCalls: [],
    validateCalls: 0,
  };
  const cli = {
    async runCommand(file, verb, args = [], signal) {
      state.commandCalls.push({ file, verb, args });
      if (signal?.aborted) throw fail('aborted', '已取消');
      if (options.onCommand) {
        const custom = await options.onCommand({ file, verb, args, state });
        if (custom !== undefined) return custom;
      }
      if (
        file === targetFile &&
        !options.noopWrites &&
        ['raw-set', 'set', 'remove'].includes(verb)
      ) {
        if (verb === 'raw-set') {
          const item = parseRawSetArgs(args);
          const redirect = options.rawSetRedirect;
          if (redirect && item.xpath === redirect.from) item.xpath = redirect.to;
          await applySingleItem(file, item);
        } else if (verb === 'set') await applySingleItem(file, parseSetArgs(args));
        else await applySingleItem(file, { command: 'remove', path: args[0] });
        return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
      }
      if (verb === 'validate') {
        const idx = state.validateCalls;
        state.validateCalls += 1;
        const raw =
          validateSeries.length > 0 ? validateSeries[Math.min(idx, validateSeries.length - 1)] : [];
        const warnings = (raw ?? []).map((w) =>
          typeof w === 'string' ? { code: 'validation', message: w } : w,
        );
        return { exitCode: 0, data: { valid: true }, warnings, items: [] };
      }
      if (verb === 'query' && args[0] === 'equation') {
        return {
          exitCode: 0,
          data: {
            matches: queryNodes.length,
            results: queryNodes.map((n) => ({
              path: n.path,
              type: 'equation',
              text: n.text,
              childCount: 0,
              format: { mode: n.mode },
              children: [],
            })),
          },
          warnings: [],
          items: [],
        };
      }
      if (verb === 'query') {
        return {
          exitCode: 0,
          data: { matches: 0, results: [] },
          warnings: [],
          items: [],
        };
      }
      if (verb === 'get') {
        const parent = args[0];
        const kids = queryChildren[parent];
        if (!kids) throw fail('cli-exit', `Path not found: ${parent}`);
        return {
          exitCode: 0,
          data: {
            matches: 1,
            results: [
              {
                path: parent,
                type: 'paragraph',
                text: '',
                childCount: kids.length,
                format: {},
                children: kids.map((n) => ({
                  path: n.path,
                  type: n.type ?? 'equation',
                  text: n.text ?? '',
                  childCount: 0,
                  format: n.mode ? { mode: n.mode } : {},
                  children: [],
                })),
              },
            ],
          },
          warnings: [],
          items: [],
        };
      }
      return { exitCode: 0, data: { ok: true }, warnings: [], items: [] };
    },
    async runBatch(file, items, signal) {
      state.batchCalls.push({ file, items });
      if (signal?.aborted) throw fail('aborted', '已取消');
      if (file !== targetFile) {
        state.rebuildCalls.push({ file, items });
        await writeRebuiltDocx(file, items);
        return defaultBatchResult(items, options.rebuildWarnings ?? []);
      }
      state.targetBatches.push({ file, items });
      for (let i = 0; i < items.length; i += 1) {
        if (options.failBatchAt === i) {
          throw fail('cli-exit', `模拟写入失败（第 ${i + 1} 项）`);
        }
        if (options.noopWrites) continue;
        const applied = options.mutateItem ? options.mutateItem(items[i], i) : items[i];
        await applySingleItem(file, applied);
      }
      return defaultBatchResult(items, []);
    },
    async flushBeforeExternalRead() {},
    async disposeTask() {},
  };
  return { cli, state };
}

/* ------------------------------ 任务搭建 ------------------------------ */

export function makeEditTask({ cli, workFile, workDir, format = 'docx', mode = 'edit' }) {
  return {
    taskId: `${format}-1`,
    sessionId: 'sess-1',
    mode,
    source: {
      path: workFile,
      dir: workDir,
      name: path.basename(workFile),
      format,
      size: 1,
      sha256: sha256Text('fixture'),
    },
    binary: { path: 'C:/fake/officecli.exe', version: '1.0.166', asset: 'officecli-win-x64.exe' },
    cli,
    workFile,
    workspaceDir: null,
    internal: path.join(workDir, '.internal'),
    ledger: {},
    draftHash: sha256Text('fixture'),
    closed: false,
    closing: false,
  };
}

export async function setupEditorEnv({
  documentXml,
  body,
  parts = {},
  rels = [],
  queryNodes = [],
  queryChildren = {},
  options = {},
  format = 'docx',
  rawBytes,
} = {}) {
  const root = await mkdtemp(path.join(os.tmpdir(), 'dsh-edit-'));
  const workDir = path.join(root, 'work');
  await mkdir(workDir);
  const workFile = path.join(workDir, format === 'docx' ? 'draft.docx' : `doc.${format}`);
  if (rawBytes !== undefined) {
    await writeFile(workFile, rawBytes);
  } else if (format === 'docx') {
    const bytes = await buildDocx({
      ...(documentXml !== undefined ? { documentXml } : { body: body ?? '' }),
      parts,
      rels,
    });
    await writeFile(workFile, bytes);
  } else {
    await writeFile(workFile, Buffer.from('PK fake office file', 'utf8'));
  }
  const { cli, state } = createFakeEditorCli({ workFile, queryNodes, queryChildren, ...options });
  const task = makeEditTask({ cli, workFile, workDir, format });
  return {
    root,
    workDir,
    workFile,
    task,
    cli,
    state,
    cleanup: () => rm(root, { recursive: true, force: true }),
  };
}

export function editorFixtureDocument() {
  const lossyOmml =
    '<m:oMath><m:box><m:boxPr/><m:e><m:r><w:rPr><w:color w:val="C00000"/></w:rPr><m:t>x+y&gt;0</m:t></m:r></m:e></m:box></m:oMath>';
  const simpleOmml = '<m:oMath><m:r><m:t>x&gt;0</m:t></m:r></m:oMath>';
  const documentXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document xmlns:w="${W_NS}" xmlns:m="${M_NS}" xmlns:r="${R_NS}" xmlns:w14="${W14_NS}">` +
    `<w:body>` +
    `<w:p><w:r><w:t>前置段落</w:t></w:r></w:p>` +
    `<w:p w14:paraId="AAAA1111"><w:r><w:t xml:space="preserve">含损：</w:t></w:r>${lossyOmml}` +
    `<w:r><w:t xml:space="preserve"> 尾</w:t></w:r></w:p>` +
    `<w:p w14:paraId="BBBB2222"><w:r><w:t xml:space="preserve">双同文：</w:t></w:r>${simpleOmml}${simpleOmml}</w:p>` +
    `<w:p><w:r><w:t>结束段落</w:t></w:r></w:p>` +
    `</w:body></w:document>`;
  const queryNodes = [
    { path: '/body/p[2]/oMath[1]', mode: 'inline', text: 'x+y>0' },
    { path: '/body/p[3]/oMath[1]', mode: 'inline', text: 'x>0' },
    { path: '/body/p[3]/oMath[2]', mode: 'inline', text: 'x>0' },
  ];
  return { documentXml, queryNodes, lossyOmml, simpleOmml };
}
