// view:"compact"：28 组样式、混排公式/超链接/表格、提示边界、冲突拒绝、兼容与体积对比。
import assert from 'node:assert/strict';
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import {
  COMPACT_FORMULA_PREVIEW_MAX,
  compactBlocks,
  compactEquationHint,
} from '../lib/src/core/docx/compact.js';
import { read } from '../lib/src/core/read.js';
import { parseRequest, REQUEST_SCHEMAS } from '../lib/src/core/requests.js';
import { createFakeConversionCli } from './fixtures/conversion.mjs';
import { buildDocx, REL_TYPE, W_NS, M_NS, R_NS } from './fixtures/docx.mjs';
import { DOCUMENTS_DIR, DOCUMENT_FIXTURES } from './fixtures/documents.mjs';
import { sha256Text } from './fixtures/task.mjs';

const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const LOSSY_ORIGINAL = '<m:box><m:boxPr/><m:e><m:r><m:t>x+y&gt;0</m:t></m:r></m:e></m:box>';

function makeTask(root, workFile, cli, format = 'docx') {
  return {
    taskId: 'compact-1',
    sessionId: 'sess-1',
    mode: 'read',
    source: {
      path: workFile,
      dir: path.dirname(workFile),
      name: path.basename(workFile),
      format,
      size: 1,
      sha256: sha256Text('compact'),
    },
    binary: { path: 'C:/fake/officecli.exe', version: '1.0.166', asset: 'officecli-win-x64.exe' },
    cli,
    workFile,
    workspaceDir: null,
    internal: path.join(root, 'internal'),
    ledger: {},
    draftHash: sha256Text('compact'),
    closed: false,
    closing: false,
  };
}

async function setupDocx({ bytes, body, documentXml, rels, queryNodes = [], onCommand } = {}) {
  const root = await mkdtemp(path.join(os.tmpdir(), 'dsh-compact-'));
  const workDir = path.join(root, 'work');
  await mkdir(workDir);
  await mkdir(path.join(root, 'internal'));
  const workFile = path.join(workDir, 'draft.docx');
  const data = bytes ?? (await buildDocx({ body, documentXml, rels }));
  await writeFile(workFile, data);
  const { cli, state } = createFakeConversionCli({
    queryNodes,
    ...(onCommand ? { onCommand } : {}),
  });
  const task = makeTask(root, workFile, cli);
  return { root, task, cli, state, cleanup: () => rm(root, { recursive: true, force: true }) };
}

function makeNativeTask(format, handlers) {
  const cli = {
    async runCommand(file, verb, args = []) {
      const fn = handlers[`${verb}:${args[0] ?? ''}`] ?? handlers[verb];
      if (!fn) return { exitCode: 0, data: {}, warnings: [], items: [] };
      return await fn({ file, verb, args });
    },
    async runBatch() {
      throw new Error('原生格式不应调用 batch');
    },
    async flushBeforeExternalRead() {},
    async disposeTask() {},
  };
  return makeTask(`C:/fake/${format}`, `C:/fake/work/doc.${format}`, cli, format);
}

function assertCompactShape(blocks) {
  for (const block of blocks) {
    if (block.type === 'table') {
      const keys = ['children', 'cols', 'path', 'rows', 'type'];
      if (block.ambiguousPath !== undefined) {
        assert.equal(block.ambiguousPath, true);
        keys.push('ambiguousPath');
      }
      assert.deepEqual(Object.keys(block).sort(), keys.sort());
      assert.equal(typeof block.rows, 'number');
      assert.equal(typeof block.cols, 'number');
      assertCompactShape(block.children);
      continue;
    }
    const allowed = new Set(['path', 'text', 'styleHints', 'objectHints', 'ambiguousPath']);
    for (const key of Object.keys(block)) {
      assert.equal(allowed.has(key), true, `段落 compact 块不应输出 ${key}`);
    }
    if (block.ambiguousPath !== undefined) assert.equal(block.ambiguousPath, true);
    assert.equal(typeof block.path, 'string');
    assert.equal(typeof block.text, 'string');
    if (block.styleHints !== undefined) {
      assert.ok(block.styleHints.length > 0);
      assert.equal(new Set(block.styleHints).size, block.styleHints.length, 'styleHints 必须去重');
    }
    if (block.objectHints !== undefined) {
      assert.ok(block.objectHints.length > 0);
      const keys = block.objectHints.map((hint) => JSON.stringify(hint));
      assert.equal(new Set(keys).size, keys.length, 'objectHints 必须去重');
    }
  }
}

function collectParagraphs(blocks, out = []) {
  for (const block of blocks) {
    if (block.type === 'table') collectParagraphs(block.children, out);
    else out.push(block);
  }
  return out;
}

test('compact：28 组直接样式投影为去重 styleHints，公式仅占位与短预览', async () => {
  const file = path.join(DOCUMENTS_DIR, DOCUMENT_FIXTURES.styles);
  const env = await setupDocx({
    bytes: await readFile(file),
    queryNodes: [{ path: '/body/p[22]/oMath[1]', mode: 'inline', text: 'x+1' }],
  });
  try {
    const res = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'compact',
      limit: 100,
    });
    assert.equal(res.scope, 'content');
    assert.equal(res.format, 'docx');
    assert.equal(res.view, 'compact');
    assert.equal(res.start, 1);
    assert.equal(res.limit, 100);
    assert.equal(res.totalBlocks, 28);
    assert.equal(res.hasMore, false);
    assert.equal(res.blocks.length, 28);
    assertCompactShape(res.blocks);
    const hints = (n) => res.blocks[n - 1].styleHints;
    assert.equal(hints(1), undefined, '无显式直接格式不提示');
    assert.deepEqual(hints(2), ['color:#FF0000']);
    assert.deepEqual(hints(3), ['color:#0000FF']);
    assert.deepEqual(hints(4), ['shading:#FFFF00']);
    assert.deepEqual(hints(5), ['highlight:green']);
    assert.deepEqual(hints(6), ['bold']);
    assert.deepEqual(hints(7), ['italic']);
    assert.deepEqual(hints(8), ['underline:single']);
    assert.deepEqual(hints(9), ['underline:double']);
    assert.deepEqual(hints(10), ['strike', 'doubleStrike']);
    assert.equal(hints(11), undefined, '仅单个 run 声明字体不算混合差异');
    assert.deepEqual(hints(12), ['mixedSize']);
    assert.deepEqual(hints(13), ['subscript']);
    assert.deepEqual(hints(14), ['superscript']);
    assert.deepEqual(hints(15), ['bold', 'italic']);
    assert.deepEqual(hints(16), ['bold', 'underline:single']);
    assert.deepEqual(hints(17), ['shading:#FFFF00', 'color:#FF0000']);
    assert.deepEqual(hints(18), ['bold', 'italic', 'underline:single', 'color:#0000FF']);
    assert.deepEqual(hints(19), ['color:#FF0000'], '单 run 字体字号不产生 mixed 噪声');
    assert.deepEqual(hints(20), ['highlight:green', 'shading:#FFFF00']);
    assert.deepEqual(hints(21), [
      'color:#FF0000',
      'bold',
      'italic',
      'underline:single',
      'shading:#FFFF00',
      'color:#0000FF',
    ]);
    assert.deepEqual(hints(23), ['color:#0000FF'], '段落样式 BlueText 继承为有效颜色');
    assert.deepEqual(hints(24), ['characterStyle:StrongText', 'bold'], '字符样式继承加粗');
    assert.deepEqual(hints(25), ['color:#FF0000']);
    assert.deepEqual(hints(26), ['bold:off', 'characterStyle:StrongText', 'explicitOff']);
    assert.deepEqual(hints(27), ['italic:off', 'characterStyle:ItalicText', 'explicitOff']);
    assert.deepEqual(hints(28), ['color:#0000FF', 'color:#FF0000'], '继承蓝与直接红分别提示');

    const mixed = res.blocks[21];
    assert.equal(mixed.path, '/body/p[22]');
    assert.equal(mixed.text, 'STYLE-22 中文 ABC123 公式：[eq:/body/p[22]/oMath[1]]。公式后文字');
    assert.equal('segments' in mixed, false);
    assert.equal('annotatedPreview' in mixed, false);
    const eq = mixed.objectHints.find((hint) => hint.type === 'equation');
    assert.equal(eq.path, '/body/p[22]/oMath[1]');
    assert.equal(eq.mode, 'inline');
    assert.equal(eq.lossless, false, '样式差异的有损公式不得冒充无损');
    assert.equal(eq.approximate, true);
    assert.equal(eq.writeBack, false);
    assert.equal(eq.preview, 'x+1');
    assert.equal('lossyReasons' in eq, false, 'compact 不透传 lossyReasons 诊断');
    assert.equal('previewNote' in eq, false, 'compact 不透传 previewNote 诊断');
    assert.equal('ambiguousPath' in mixed, false);
    assert.equal(JSON.stringify(res).includes('omml'), false, 'compact 绝不输出完整 OMML 字段');
    assert.equal(JSON.stringify(res).includes('<m:oMath'), false);
  } finally {
    await env.cleanup();
  }
});

const MIXED_BODY =
  `<w:p>` +
  `<w:r><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr><w:t xml:space="preserve">若 </w:t></w:r>` +
  `<w:hyperlink r:id="rIdLink"><w:r><w:rPr><w:i/><w:color w:val="00FF00"/></w:rPr><w:t>链接文字</w:t></w:r></w:hyperlink>` +
  `<w:r><w:t xml:space="preserve"> 且 </w:t></w:r>` +
  `<m:oMath><m:r><m:t>x&gt;0</m:t></m:r></m:oMath>` +
  `<w:r><w:t xml:space="preserve"> 则 </w:t></w:r>` +
  `<m:oMath>${LOSSY_ORIGINAL}</m:oMath>` +
  `<w:r><w:t xml:space="preserve"> 保序</w:t></w:r>` +
  `</w:p>` +
  `<w:tbl><w:tr>` +
  `<w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>单元格甲</w:t></w:r></w:p></w:tc>` +
  `<w:tc><w:p><w:r><w:rPr><w:i/></w:rPr><w:t>单元格乙</w:t></w:r></w:p>` +
  `<w:tbl><w:tr><w:tc><w:p><w:r><w:t>嵌套单元格</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
  `</w:tc>` +
  `</w:tr></w:tbl>` +
  `<w:p>` +
  `<w:r><w:t xml:space="preserve">图注：</w:t></w:r>` +
  `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>` +
  `<wp:docPr id="1" name="Pic" descr="示意图"/></wp:inline></w:drawing></w:r>` +
  `<w:commentRangeStart w:id="5"/>` +
  `<w:r><w:t>批注文字</w:t></w:r>` +
  `<w:commentRangeEnd w:id="5"/>` +
  `<w:r><w:commentReference w:id="5"/></w:r>` +
  `</w:p>` +
  `<w:p><m:oMathPara><m:oMath><m:r><m:t>E=mc^2</m:t></m:r></m:oMath></m:oMathPara></w:p>` +
  `<w:p><w:r><w:t>尾段</w:t></w:r></w:p>`;

const MIXED_XML =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
  `<w:document xmlns:w="${W_NS}" xmlns:m="${M_NS}" xmlns:r="${R_NS}" ` +
  `xmlns:wp="${WP_NS}" xmlns:a="${A_NS}"><w:body>${MIXED_BODY}</w:body></w:document>`;

const MIXED_QUERY = [
  { path: '/body/p[1]/oMath[1]', mode: 'inline', text: 'x>0' },
  { path: '/body/p[1]/oMath[2]', mode: 'inline', text: 'x+y>0' },
  { path: '/body/oMathPara[1]', mode: 'display', text: 'E=mc^2' },
];

async function setupMixed() {
  return await setupDocx({
    documentXml: MIXED_XML,
    rels: [
      {
        id: 'rIdLink',
        type: REL_TYPE.hyperlink,
        target: 'https://example.com/doc',
        mode: 'External',
      },
    ],
    queryNodes: MIXED_QUERY,
  });
}

test('compact：混合公式、超链接显示文本、图片批注与表格单元格定位', async () => {
  const env = await setupMixed();
  try {
    const res = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'compact',
      limit: 100,
    });
    assert.equal(res.totalBlocks, 5);
    assert.equal(res.hasMore, false);
    assert.equal(res.blocks.length, 5);
    assertCompactShape(res.blocks);

    const p1 = res.blocks[0];
    assert.equal(p1.path, '/body/p[1]');
    assert.equal(
      p1.text,
      '若 链接文字 且 [eq:/body/p[1]/oMath[1]] 则 [eq:/body/p[1]/oMath[2]] 保序',
    );
    assert.deepEqual(p1.styleHints.slice(0, 4), [
      'bold',
      'color:#C00000',
      'italic',
      'color:#00FF00',
    ]);
    const link = p1.objectHints[0];
    assert.deepEqual(link, {
      type: 'hyperlink',
      path: '/body/p[1]/hyperlink[1]',
      relId: 'rIdLink',
    });
    const equations = p1.objectHints.filter((hint) => hint.type === 'equation');
    assert.equal(equations.length, 2);
    assert.deepEqual(equations[0], {
      type: 'equation',
      path: '/body/p[1]/oMath[1]',
      mode: 'inline',
      lossless: true,
      writeBack: false,
      preview: 'x>0',
    });
    assert.equal(equations[1].path, '/body/p[1]/oMath[2]');
    assert.equal(equations[1].lossless, false);
    assert.equal(equations[1].approximate, true);
    assert.equal(equations[1].writeBack, false);
    assert.equal(equations[1].preview, 'x+y>0');
    assert.equal('lossyReasons' in equations[1], false);
    assert.equal('previewNote' in equations[1], false);
    assert.equal('latex' in equations[1], false);

    const table = res.blocks[1];
    assert.deepEqual(
      { type: table.type, path: table.path, rows: table.rows, cols: table.cols },
      { type: 'table', path: '/body/tbl[1]', rows: 1, cols: 2 },
    );
    assert.deepEqual(
      table.children.map((child) => child.path),
      [
        '/body/tbl[1]/tr[1]/tc[1]/p[1]',
        '/body/tbl[1]/tr[1]/tc[2]/p[1]',
        '/body/tbl[1]/tr[1]/tc[2]/tbl[1]',
      ],
    );
    assert.equal(table.children[0].text, '单元格甲');
    assert.deepEqual(table.children[0].styleHints, ['bold']);
    assert.equal(table.children[1].text, '单元格乙');
    assert.deepEqual(table.children[1].styleHints, ['italic']);
    const nested = table.children[2];
    assert.equal(nested.type, 'table');
    assert.equal(nested.rows, 1);
    assert.equal(nested.cols, 1);
    assert.equal(nested.children[0].path, '/body/tbl[1]/tr[1]/tc[2]/tbl[1]/tr[1]/tc[1]/p[1]');
    assert.equal(nested.children[0].text, '嵌套单元格');

    const anchored = res.blocks[2];
    assert.equal(anchored.path, '/body/p[2]');
    assert.equal(
      anchored.text,
      '图注：[image:/body/p[2]/drawing[1]][comment:start:5]批注文字[comment:end:5]',
    );
    assert.deepEqual(anchored.objectHints, [
      {
        type: 'image',
        path: '/body/p[2]/drawing[1]',
        alt: '示意图',
        widthCm: 2.54,
        heightCm: 1.27,
      },
      { type: 'comment', action: 'start', id: '5', path: '/body/p[2]/commentRangeStart[1]' },
      { type: 'comment', action: 'end', id: '5', path: '/body/p[2]/commentRangeEnd[1]' },
      {
        type: 'comment',
        action: 'reference',
        id: '5',
        path: '/body/p[2]/commentReference[5]',
      },
    ]);

    const display = res.blocks[3];
    assert.equal(display.path, '/body/oMathPara[1]');
    assert.equal(display.text, '[eq:/body/oMathPara[1]]');
    const displayHint = display.objectHints[0];
    assert.equal(displayHint.type, 'equation');
    assert.equal(displayHint.mode, 'display');
    assert.equal(displayHint.lossless, true);
    assert.equal(displayHint.writeBack, false);
    assert.equal(displayHint.preview, 'E=mc^2');
    assert.equal('omml' in displayHint, false);

    assert.deepEqual(res.blocks[4], { path: '/body/p[3]', text: '尾段' });
    assert.equal(JSON.stringify(res).includes('omml'), false);
    assert.equal(JSON.stringify(res).includes('<m:oMath'), false);
    assert.equal(JSON.stringify(res).includes('<w:'), false);

    // includeFormatting:false 只关闭 styleHints，占位 text 与 objectHints 保持不变。
    const plain = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'compact',
      limit: 100,
      includeFormatting: false,
    });
    for (const block of collectParagraphs(plain.blocks)) {
      assert.equal('styleHints' in block, false);
    }
    assert.equal(plain.blocks[0].text, p1.text);
    assert.deepEqual(plain.blocks[0].objectHints, p1.objectHints);
    assert.deepEqual(
      plain.blocks[1].children.map((child) => child.path),
      table.children.map((child) => child.path),
    );

    // node 定位与 content 完全一致；公式节点返回紧凑占位块而非 OMML。
    const tableNode = await read(env.task, {
      task: 'compact-1',
      scope: 'node',
      view: 'compact',
      path: '/body/tbl[1]',
    });
    assert.equal(tableNode.view, 'compact');
    assert.equal(tableNode.path, '/body/tbl[1]');
    assert.deepEqual(tableNode.blocks[0], table);
    const paragraphNode = await read(env.task, {
      task: 'compact-1',
      scope: 'node',
      view: 'compact',
      path: '/body/p[1]',
    });
    assert.deepEqual(paragraphNode.blocks[0], p1);
    const equationNode = await read(env.task, {
      task: 'compact-1',
      scope: 'node',
      view: 'compact',
      path: '/body/p[1]/oMath[1]',
    });
    assert.equal(equationNode.blocks[0].path, '/body/p[1]/oMath[1]');
    assert.equal(equationNode.blocks[0].text, '[eq:/body/p[1]/oMath[1]]');
    assert.equal(equationNode.blocks[0].objectHints[0].lossless, true);
    assert.equal(equationNode.blocks[0].objectHints[0].preview, 'x>0');

    // 分页元数据与 structured 相同位置对齐。
    const page = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'compact',
      start: 2,
      limit: 1,
    });
    assert.deepEqual(page, {
      scope: 'content',
      format: 'docx',
      view: 'compact',
      start: 2,
      limit: 1,
      totalBlocks: 5,
      hasMore: true,
      blocks: [table],
    });
    const beyond = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'compact',
      start: 99,
      limit: 5,
    });
    assert.deepEqual(beyond.blocks, []);
    assert.equal(beyond.totalBlocks, 5);
    assert.equal(beyond.hasMore, false);
  } finally {
    await env.cleanup();
  }
});

test('compact：w:sdt 重名路径跨页标 ambiguousPath，重复公式 unknown 且 node 拒绝歧义', async () => {
  const run = (text) => `<w:r><w:t>${text}</w:t></w:r>`;
  const math = (text) => `<m:oMath><m:r><m:t>${text}</m:t></m:r></m:oMath>`;
  const body =
    `<w:sdt><w:sdtPr/><w:sdtContent><w:p>${run('S')}${math('x+1')}</w:p></w:sdtContent></w:sdt>` +
    `<w:p>${run('B')}${math('x+1')}</w:p>` +
    `<w:p>${run('C')}${math('z+3')}</w:p>`;
  const env = await setupDocx({
    body,
    queryNodes: [
      { path: '/body/p[1]/oMath[1]', mode: 'inline', text: 'x+1' },
      { path: '/body/p[2]/oMath[1]', mode: 'inline', text: 'z+3' },
    ],
  });
  try {
    const readPage = (start) =>
      read(env.task, {
        task: 'compact-1',
        scope: 'content',
        view: 'compact',
        start,
        limit: 1,
      });
    const first = await readPage(1);
    const second = await readPage(2);
    const third = await readPage(3);
    assert.equal(first.totalBlocks, 3);
    assert.equal(first.hasMore, true);
    assert.equal(second.hasMore, true);
    assert.equal(third.hasMore, false);

    const sdtBlock = first.blocks[0];
    const outerBlock = second.blocks[0];
    const uniqueBlock = third.blocks[0];
    assert.deepEqual(
      [sdtBlock.path, outerBlock.path, uniqueBlock.path],
      ['/body/p[1]', '/body/p[1]', '/body/p[2]'],
    );
    assert.equal(sdtBlock.ambiguousPath, true);
    assert.equal(outerBlock.ambiguousPath, true);
    assert.equal(uniqueBlock.ambiguousPath, undefined);
    assert.equal(sdtBlock.text, 'S[eq:/body/p[1]/oMath[1]]');
    assert.equal(outerBlock.text, 'B[eq:/body/p[1]/oMath[1]]');
    assert.equal(uniqueBlock.text, 'C[eq:/body/p[2]/oMath[1]]');

    for (const block of [sdtBlock, outerBlock]) {
      const hint = block.objectHints[0];
      assert.equal(hint.path, '/body/p[1]/oMath[1]');
      assert.equal(hint.lossless, false);
      assert.equal(hint.unknown, true);
      assert.equal('ambiguousPath' in hint, false);
      assert.equal(hint.approximate, undefined);
      assert.equal(hint.writeBack, false);
      assert.equal('preview' in hint, false, '重复公式路径不得给出可能串用的 preview');
      assert.equal('lossyReasons' in hint, false);
      assert.equal('previewNote' in hint, false);
    }
    const uniqueHint = uniqueBlock.objectHints[0];
    assert.equal(uniqueHint.lossless, true);
    assert.equal(uniqueHint.preview, 'z+3');
    assert.equal('ambiguousPath' in uniqueHint, false);

    // 分页前后同一路径的歧义标记保持一致。
    const all = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'compact',
      limit: 100,
    });
    assert.deepEqual(all.blocks, [sdtBlock, outerBlock, uniqueBlock]);

    await assert.rejects(
      read(env.task, { task: 'compact-1', scope: 'node', view: 'compact', path: '/body/p[1]' }),
      (e) =>
        e.code === 'ambiguous-path' &&
        /compact/.test(e.message) &&
        /不唯一/.test(e.message) &&
        /\/body\/p\[1\]/.test(e.message),
    );
    await assert.rejects(
      read(env.task, {
        task: 'compact-1',
        scope: 'node',
        view: 'compact',
        path: '/body/p[1]/oMath[1]',
      }),
      (e) =>
        e.code === 'ambiguous-equation' &&
        /多个公式节点/.test(e.message) &&
        /\/body\/p\[1\]\/oMath\[1\]/.test(e.message),
    );
    const uniqueNode = await read(env.task, {
      task: 'compact-1',
      scope: 'node',
      view: 'compact',
      path: '/body/p[2]',
    });
    assert.deepEqual(uniqueNode.blocks, [uniqueBlock]);
    const uniqueFormulaNode = await read(env.task, {
      task: 'compact-1',
      scope: 'node',
      view: 'compact',
      path: '/body/p[2]/oMath[1]',
    });
    assert.equal(uniqueFormulaNode.blocks[0].objectHints[0].lossless, true);
    assert.equal(uniqueFormulaNode.blocks[0].objectHints[0].preview, 'z+3');
  } finally {
    await env.cleanup();
  }
});

test('compact：styleHints 词表、explicitOff 与 mixedFont/mixedSize 仅提示明确同类差异', async () => {
  const run = (text, props = '') =>
    `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ''}<w:t>${text}</w:t></w:r>`;
  const body = [
    `<w:p>${run('甲', '<w:rFonts w:ascii="Calibri" w:eastAsia="宋体"/>')}${run('乙', '<w:rFonts w:ascii="Arial" w:eastAsia="宋体"/>')}</w:p>`,
    `<w:p>${run('甲', '<w:sz w:val="21"/>')}${run('乙', '<w:sz w:val="24"/>')}</w:p>`,
    `<w:p>${run('甲', '<w:rFonts w:ascii="Calibri"/><w:sz w:val="21"/>')}${run('乙', '<w:rFonts w:ascii="Calibri"/><w:sz w:val="21"/>')}</w:p>`,
    `<w:p>${run('甲', '<w:rFonts w:ascii="Calibri"/>')}${run('乙', '<w:rFonts w:eastAsia="宋体"/>')}</w:p>`,
    `<w:p>${run('全', '<w:b/><w:bCs/><w:i/><w:iCs/><w:u w:val="double"/><w:strike/><w:dstrike/><w:highlight w:val="yellow"/><w:shd w:val="clear" w:fill="00FF00"/><w:vertAlign w:val="superscript"/><w:color w:val="123456"/><w:rStyle w:val="CharX"/>')}</w:p>`,
    `<w:p>${run('关', '<w:b w:val="0"/><w:bCs w:val="false"/><w:i w:val="false"/><w:iCs w:val="0"/><w:u w:val="none"/><w:strike w:val="off"/><w:dstrike w:val="0"/><w:highlight w:val="none"/><w:shd w:val="nil" w:fill="FFFF00"/>')}</w:p>`,
    `<w:p>${run('下划线', '<w:u w:color="FF0000"/>')}</w:p>`,
    `<w:p>${run('自动色', '<w:color w:val="auto"/>')}</w:p>`,
    `<w:p>${run('基线', '<w:vertAlign w:val="baseline"/>')}</w:p>`,
    `<w:p>${run('甲', '<w:szCs w:val="21"/>')}${run('乙', '<w:szCs w:val="24"/>')}</w:p>`,
    `<w:p>${run('甲', '<w:sz w:val="21"/>')}${run('乙', '<w:sz w:val="21"/>')}</w:p>`,
    `<w:p>${run('黑', '<w:color w:val="000000"/>')}</w:p>`,
  ].join('');
  const env = await setupDocx({ body });
  try {
    const res = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'compact',
      limit: 100,
    });
    assert.equal(res.blocks.length, 12);
    assertCompactShape(res.blocks);
    const hints = (n) => res.blocks[n - 1].styleHints;
    assert.deepEqual(hints(1), ['mixedFont']);
    assert.deepEqual(hints(2), ['mixedSize']);
    assert.equal(hints(3), undefined, '统一字体字号不产生噪声');
    assert.equal(hints(4), undefined, '不同字体槽位不算同类差异');
    assert.deepEqual(hints(5), [
      'bold',
      'boldCs',
      'italic',
      'italicCs',
      'underline:double',
      'strike',
      'doubleStrike',
      'highlight:yellow',
      'shading:#00FF00',
      'superscript',
      'color:#123456',
      'characterStyle:CharX',
    ]);
    assert.deepEqual(hints(6), [
      'bold:off',
      'boldCs:off',
      'italic:off',
      'italicCs:off',
      'underline:off',
      'strike:off',
      'doubleStrike:off',
      'highlight:off',
      'shading:off',
      'explicitOff',
    ]);
    assert.deepEqual(hints(7), ['underlineColor:#FF0000']);
    assert.equal(hints(8), undefined, 'auto 颜色不提示');
    assert.equal(hints(9), undefined, 'baseline 不算上下标');
    assert.deepEqual(hints(10), ['mixedSize']);
    assert.equal(hints(11), undefined);
    assert.equal(hints(12), undefined, '显式黑色文字不提示');
  } finally {
    await env.cleanup();
  }
});

test('compact：默认启用继承提示，继承关闭不误报开启，显式关闭保留 explicitOff', async () => {
  const STYLES_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';
  const styles =
    `<w:styles xmlns:w="${W_NS}">` +
    `<w:docDefaults><w:rPrDefault><w:rPr><w:highlight w:val="green"/><w:strike/>` +
    `</w:rPr></w:rPrDefault></w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Under"><w:basedOn w:val="Normal"/>` +
    `<w:rPr><w:u w:val="single"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="NoUnder"><w:basedOn w:val="Under"/>` +
    `<w:rPr><w:u w:val="none"/></w:rPr></w:style>` +
    `<w:style w:type="character" w:styleId="Bold"><w:rPr><w:b/></w:rPr></w:style>` +
    `</w:styles>`;
  const run = (text, props = '', rStyle) =>
    `<w:r><w:rPr>${rStyle ? `<w:rStyle w:val="${rStyle}"/>` : ''}${props}</w:rPr><w:t>${text}</w:t></w:r>`;
  const para = (inner, pStyle) =>
    `<w:p>${pStyle ? `<w:pPr><w:pStyle w:val="${pStyle}"/></w:pPr>` : ''}${inner}</w:p>`;
  const body =
    para(run('甲', '', 'Bold'), 'NoUnder') +
    para(run('乙'), 'NoUnder') +
    para(run('丙', '<w:b w:val="0"/>'), 'Under') +
    para(run('丁', '<w:b w:val="0"/><w:u w:val="none"/>'), 'Under') +
    para(run('戊', '<w:b w:val="0"/>', 'Bold')) +
    para(run('己'));
  const bytes = await buildDocx({
    body,
    rels: [{ id: 'rIdStyles', type: STYLES_TYPE, target: 'styles.xml' }],
    parts: { 'word/styles.xml': styles },
  });
  const env = await setupDocx({ bytes });
  try {
    const res = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'compact',
      limit: 100,
    });
    assertCompactShape(res.blocks);
    const hints = (n) => res.blocks[n - 1].styleHints;
    assert.deepEqual(hints(1), [
      'characterStyle:Bold',
      'bold',
      'underline:off',
      'strike',
      'highlight:green',
    ]);
    assert.equal(hints(1).includes('underline:single'), false, '继承的 none 不得报为开启');
    assert.equal(hints(1).includes('explicitOff'), false, '继承关闭不是直接显式关闭');
    assert.deepEqual(hints(2), ['underline:off', 'strike', 'highlight:green']);
    assert.equal(hints(2).includes('bold'), false, '未声明粗体不猜测');
    assert.deepEqual(hints(3), [
      'bold:off',
      'explicitOff',
      'underline:single',
      'strike',
      'highlight:green',
    ]);
    assert.deepEqual(hints(4), [
      'bold:off',
      'underline:off',
      'explicitOff',
      'strike',
      'highlight:green',
    ]);
    assert.equal(hints(4).includes('bold'), false, '直接关闭不得被继承提示误报为开启');
    assert.equal(hints(4).includes('underline:single'), false);
    assert.deepEqual(hints(5), [
      'bold:off',
      'characterStyle:Bold',
      'explicitOff',
      'strike',
      'highlight:green',
    ]);
    assert.equal(hints(5).includes('bold'), false, '字符样式 toggle 后直接关闭不报开启');
    assert.deepEqual(hints(6), ['strike', 'highlight:green']);

    const plain = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'compact',
      includeFormatting: false,
    });
    for (const block of plain.blocks) {
      assert.equal('styleHints' in block, false, 'includeFormatting:false 跳过继承提示');
    }
  } finally {
    await env.cleanup();
  }
});

test('compact：主题色直接 fallback 不泄露，只展示 effective 可确定值', async () => {
  const STYLES_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';
  const styles =
    `<w:styles xmlns:w="${W_NS}">` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>` +
    `<w:style w:type="character" w:styleId="Strong"><w:rPr><w:b/>` +
    `<w:color w:val="FF0000" w:themeColor="accent1"/></w:rPr></w:style>` +
    `</w:styles>`;
  const run = (text, props = '') => `<w:r><w:rPr>${props}</w:rPr><w:t>${text}</w:t></w:r>`;
  const body =
    `<w:p>${run('甲', '<w:color w:val="FF0000" w:themeColor="accent1"/><w:rFonts w:ascii="Arial" w:asciiTheme="minorHAnsi"/><w:u w:val="single" w:color="FF0000" w:themeColor="accent1"/><w:shd w:val="clear" w:fill="FFFF00" w:themeFill="accent2"/>')}${run('乙', '<w:color w:val="00FF00" w:themeColor="accent1"/><w:rFonts w:ascii="Times New Roman" w:asciiTheme="minorHAnsi"/><w:u w:val="single" w:color="00FF00" w:themeColor="accent1"/><w:shd w:val="clear" w:fill="00FFFF" w:themeFill="accent2"/>')}</w:p>` +
    `<w:p>${run('丙', '<w:b w:val="0"/><w:u w:val="none" w:color="FF0000" w:themeColor="accent1"/><w:color w:val="auto" w:themeColor="none"/>')}</w:p>` +
    `<w:p>${run('丁', '<w:rStyle w:val="Strong"/>')}</w:p>`;
  const bytes = await buildDocx({
    body,
    rels: [{ id: 'rIdStyles', type: STYLES_TYPE, target: 'styles.xml' }],
    parts: { 'word/styles.xml': styles },
  });
  const env = await setupDocx({ bytes });
  try {
    const res = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'compact',
      limit: 100,
    });
    assertCompactShape(res.blocks);
    const hints = (n) => res.blocks[n - 1].styleHints;
    // 主题颜色/字体/底纹填充未知：不输出直接 fallback，也不报 mixedFont 或混合色。
    assert.deepEqual(hints(1), ['underline:single', 'shading:clear']);
    assert.equal(
      hints(1).some(
        (hint) =>
          hint.startsWith('color:') ||
          hint.startsWith('underlineColor:') ||
          hint === 'mixedFont' ||
          hint.includes('FFFF00') ||
          hint.includes('00FFFF'),
      ),
      false,
    );
    // 显式关闭仍提示 explicitOff；auto 颜色不提示。
    assert.deepEqual(hints(2), ['bold:off', 'underline:off', 'explicitOff']);
    // 字符样式始终保留，主题色不泄露。
    assert.deepEqual(hints(3), ['characterStyle:Strong', 'bold']);
  } finally {
    await env.cleanup();
  }
});

test('compact：公式状态边界不冒充无损，preview 截断且永不输出完整 OMML', () => {
  const unknown = compactEquationHint('/body/p[1]/oMath[1]', undefined);
  assert.equal(unknown.lossless, false);
  assert.equal(unknown.unknown, true);
  assert.equal(unknown.approximate, undefined);
  assert.equal(unknown.writeBack, false);
  assert.equal('preview' in unknown, false);
  assert.equal('previewNote' in unknown, false);
  assert.equal('lossyReasons' in unknown, false);

  const mathLetters = '𝒙'.repeat(COMPACT_FORMULA_PREVIEW_MAX + 20);
  const lossless = compactEquationHint('/body/p[1]/oMath[1]', {
    mode: 'inline',
    lossless: true,
    latex: mathLetters,
  });
  assert.equal(lossless.lossless, true);
  assert.equal(lossless.approximate, undefined);
  assert.equal(lossless.unknown, undefined);
  assert.equal(lossless.writeBack, false);
  assert.equal(lossless.previewTruncated, true);
  assert.equal(Array.from(lossless.preview).length, COMPACT_FORMULA_PREVIEW_MAX);
  assert.equal(lossless.preview, `${'𝒙'.repeat(COMPACT_FORMULA_PREVIEW_MAX - 1)}…`);

  const lossy = compactEquationHint('/body/p[1]/oMath[2]', {
    mode: 'inline',
    lossless: false,
    latexPreview: 'y'.repeat(COMPACT_FORMULA_PREVIEW_MAX + 5),
    lossyReasons: ['m:box'],
  });
  assert.equal(lossy.lossless, false);
  assert.equal(lossy.approximate, true);
  assert.equal(lossy.unknown, undefined);
  assert.equal(lossy.writeBack, false);
  assert.equal(lossy.previewTruncated, true);
  assert.equal(Array.from(lossy.preview).length, COMPACT_FORMULA_PREVIEW_MAX);
  assert.equal('lossyReasons' in lossy, false);
  assert.equal('previewNote' in lossy, false);

  // 查找缺失时 inline 公式也不得冒充无损或输出 OMML。
  const blocks = compactBlocks(
    [
      {
        type: 'paragraph',
        path: '/body/p[1]',
        part: '/document',
        xpath: '/w:document/w:body/w:p',
        segments: [{ type: 'equation', path: '/body/p[1]/oMath[1]' }],
      },
    ],
    () => undefined,
  );
  assert.deepEqual(blocks[0], {
    path: '/body/p[1]',
    text: '[eq:/body/p[1]/oMath[1]]',
    objectHints: [compactEquationHint('/body/p[1]/oMath[1]', undefined)],
  });
});

test('compact 冲突：仅 DOCX content/node，拒绝 direct/effective/full/includeOmml，schema 支持 view', async () => {
  const properties = REQUEST_SCHEMAS.read.properties;
  assert.deepEqual(properties.view.enum, ['structured', 'compact']);
  assert.equal(parseRequest('read', { task: 't' }).view, undefined);
  assert.equal(parseRequest('read', { task: 't', view: 'structured' }).view, 'structured');
  assert.equal(parseRequest('read', { task: 't', view: 'compact' }).view, 'compact');
  assert.throws(
    () => parseRequest('read', { task: 't', view: 'brief' }),
    (e) => e.code === 'invalid-argument' && /view/.test(e.message),
  );
  assert.throws(
    () => parseRequest('read', { task: 't', view: 1 }),
    (e) => e.code === 'invalid-argument' && /view/.test(e.message),
  );

  const env = await setupDocx({ body: '<w:p><w:r><w:t>正文</w:t></w:r></w:p>' });
  try {
    for (const scope of ['outline', 'equations', 'query']) {
      await assert.rejects(
        read(env.task, { task: 'compact-1', scope, view: 'compact' }),
        (e) =>
          e.code === 'unsupported-scope' && /compact/.test(e.message) && /content/.test(e.message),
      );
    }
    for (const mode of ['direct', 'effective', 'full']) {
      await assert.rejects(
        read(env.task, {
          task: 'compact-1',
          scope: 'content',
          view: 'compact',
          formatDetail: mode,
        }),
        (e) =>
          e.code === 'invalid-argument' &&
          /compact/.test(e.message) &&
          /formatDetail/.test(e.message) &&
          new RegExp(mode).test(e.message),
      );
      await assert.rejects(
        read(env.task, {
          task: 'compact-1',
          scope: 'content',
          view: 'compact',
          formatDetail: mode,
          includeFormatting: false,
        }),
        (e) => e.code === 'invalid-argument' && /formatDetail/.test(e.message),
        `冲突不因 includeFormatting:false 被绕过（${mode}）`,
      );
    }
    await assert.rejects(
      read(env.task, {
        task: 'compact-1',
        scope: 'content',
        view: 'compact',
        includeOmml: true,
      }),
      (e) =>
        e.code === 'invalid-argument' && /compact/.test(e.message) && /includeOmml/.test(e.message),
    );
    const allowed = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'compact',
      formatDetail: 'basic',
      includeOmml: false,
      includeFormatting: false,
    });
    assert.equal(allowed.view, 'compact');
    assert.equal(allowed.blocks[0].text, '正文');
    assert.equal('styleHints' in allowed.blocks[0], false);
  } finally {
    await env.cleanup();
  }

  for (const format of ['pptx', 'xlsx']) {
    const task = makeNativeTask(format, {
      'view:outline': () => ({
        exitCode: 0,
        data: { totalSlides: 0, slides: [] },
        warnings: [],
        items: [],
      }),
    });
    await assert.rejects(
      read(task, { task: 'compact-1', scope: 'content', view: 'compact' }),
      (e) =>
        e.code === 'unsupported-format' &&
        /compact/.test(e.message) &&
        /DOCX/.test(e.message) &&
        new RegExp(format.toUpperCase()).test(e.message),
    );
  }
});

test('compact 兼容：structured 输出与默认完全一致，无新增字段', async () => {
  const env = await setupMixed();
  try {
    const omitted = await read(env.task, { task: 'compact-1', scope: 'content', limit: 100 });
    const explicit = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'structured',
      limit: 100,
    });
    assert.deepEqual(explicit, omitted);
    assert.equal('view' in omitted, false);
    assert.equal(omitted.blocks[0].segments.length, 7);
    assert.equal(typeof omitted.blocks[0].annotatedPreview, 'string');
    const nodeOmitted = await read(env.task, {
      task: 'compact-1',
      scope: 'node',
      path: '/body/p[2]',
    });
    const nodeExplicit = await read(env.task, {
      task: 'compact-1',
      scope: 'node',
      view: 'structured',
      path: '/body/p[2]',
    });
    assert.deepEqual(nodeExplicit, nodeOmitted);
    assert.equal('view' in nodeOmitted, false);
    // structured + direct 仍保留完整 segments/format，compact 不改变旧能力。
    const direct = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'structured',
      formatDetail: 'direct',
      limit: 100,
    });
    assert.equal(direct.blocks[0].segments[0].format.direct.bold, true);
    assert.ok(direct.blocks[0].annotatedPreview.includes('链接文字'));
    // compact 显式 formatDetail:"basic" 与省略等价，且不携带 structured 字段。
    const compactOmitted = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'compact',
      limit: 100,
    });
    const compactBasic = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'compact',
      formatDetail: 'basic',
      limit: 100,
    });
    assert.deepEqual(compactBasic, compactOmitted);
    assert.equal('segments' in compactOmitted.blocks[0], false);
    assert.equal('annotatedPreview' in compactOmitted.blocks[0], false);
  } finally {
    await env.cleanup();
  }
});

test('compact 体积：28 组样式文档显著小于 structured basic/direct', async () => {
  const file = path.join(DOCUMENTS_DIR, DOCUMENT_FIXTURES.styles);
  const env = await setupDocx({
    bytes: await readFile(file),
    queryNodes: [{ path: '/body/p[22]/oMath[1]', mode: 'inline', text: 'x+1' }],
  });
  try {
    const bytes = (value) => Buffer.byteLength(JSON.stringify(value), 'utf8');
    const compact = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      view: 'compact',
      limit: 100,
    });
    const basic = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      limit: 100,
    });
    const direct = await read(env.task, {
      task: 'compact-1',
      scope: 'content',
      formatDetail: 'direct',
      limit: 100,
    });
    const compactBytes = bytes(compact);
    const basicBytes = bytes(basic);
    const directBytes = bytes(direct);
    assert.equal(compact.blocks.length, 28);
    assert.ok(
      compactBytes < basicBytes * 0.5,
      `compact ${compactBytes}B 应小于 basic ${basicBytes}B 的一半`,
    );
    assert.ok(
      compactBytes < directBytes * 0.5,
      `compact ${compactBytes}B 应小于 direct ${directBytes}B 的一半`,
    );
    assert.ok(compactBytes < basicBytes && compactBytes < directBytes);
  } finally {
    await env.cleanup();
  }
});
