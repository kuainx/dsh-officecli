// T13：DOCX 保序混排/分页/双态公式读取，以及 PPTX/XLSX 原生范围降级。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { indexDocx } from '../lib/src/core/docx/index.js';
import { read, overview } from '../lib/src/core/read.js';
import { createFakeConversionCli } from './fixtures/conversion.mjs';
import { buildDocx, partXml, REL_TYPE, W_NS, M_NS, R_NS } from './fixtures/docx.mjs';
import { sha256Text } from './fixtures/task.mjs';

const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';

const BODY_EQS = [
  { path: '/body/p[2]/oMath[1]', mode: 'inline', text: 'x>0' },
  { path: '/body/p[2]/oMath[2]', mode: 'inline', text: 'y>0' },
  { path: '/body/p[2]/oMath[3]', mode: 'inline', text: 'x+y>0' },
  { path: '/header[1]/oMathPara[1]', mode: 'display', text: 'h' },
];

const LOSSY_ORIGINAL =
  '<m:oMath xmlns:m="' +
  M_NS +
  '" xmlns:w="' +
  W_NS +
  '"><m:box><m:boxPr/><m:e><m:r><m:t>x+y&gt;0</m:t></m:r></m:e></m:box></m:oMath>';

const MIXED_PARAGRAPH =
  `<w:p w14:paraId="ABCD1234">` +
  `<w:r><w:rPr><w:color w:val="C00000"/></w:rPr><w:t xml:space="preserve">若 </w:t></w:r>` +
  `<m:oMath><m:r><m:t>x&gt;0</m:t></m:r></m:oMath>` +
  `<w:r><w:rPr><w:shd w:val="clear" w:fill="FFFF00"/></w:rPr><w:t xml:space="preserve"> 且 </w:t></w:r>` +
  `<m:oMath><m:r><m:t>y&gt;0</m:t></m:r></m:oMath>` +
  `<w:r><w:t xml:space="preserve"> 则 </w:t></w:r>` +
  `<m:oMath><m:box><m:boxPr/><m:e><m:r><m:t>x+y&gt;0</m:t></m:r></m:e></m:box></m:oMath>` +
  `<w:r><w:t xml:space="preserve"> 保序</w:t></w:r>` +
  `</w:p>`;

const IMAGE_AND_COMMENT_PARAGRAPH =
  `<w:p>` +
  `<w:r><w:t xml:space="preserve">图注：</w:t></w:r>` +
  `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>` +
  `<wp:docPr id="1" name="Pic" descr="示意图"/></wp:inline></w:drawing></w:r>` +
  `<w:commentRangeStart w:id="5"/>` +
  `<w:r><w:t xml:space="preserve">批注文字</w:t></w:r>` +
  `<w:commentRangeEnd w:id="5"/>` +
  `<w:r><w:commentReference w:id="5"/></w:r>` +
  `</w:p>`;

async function buildFixtureDocx() {
  const documentXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document xmlns:w="${W_NS}" xmlns:m="${M_NS}" xmlns:r="${R_NS}" ` +
    `xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:w14="${W14_NS}">` +
    `<w:body>` +
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>标题</w:t></w:r></w:p>` +
    MIXED_PARAGRAPH +
    IMAGE_AND_COMMENT_PARAGRAPH +
    `<w:p><w:r><w:t>尾段</w:t></w:r></w:p>` +
    `</w:body></w:document>`;
  const header = partXml(
    `<w:p><m:oMathPara><m:oMath><m:r><m:t>h</m:t></m:r></m:oMath></m:oMathPara></w:p>`,
    'hdr',
  );
  return await buildDocx({
    documentXml,
    rels: [{ id: 'rIdH1', type: REL_TYPE.header, target: 'header1.xml' }],
    parts: { 'word/header1.xml': header },
  });
}

async function setupDocx(cliOptions = {}) {
  const root = await mkdtemp(path.join(os.tmpdir(), 'dsh-read-'));
  const workDir = path.join(root, 'work');
  const internal = path.join(root, 'internal');
  await mkdir(workDir);
  await mkdir(internal);
  const workFile = path.join(workDir, 'draft.docx');
  const bytes = await buildFixtureDocx();
  await writeFile(workFile, bytes);
  const { cli, state } = createFakeConversionCli({
    queryNodes: BODY_EQS,
    onCommand: ({ verb, args }) => {
      if (verb !== 'query') return undefined;
      if (args[0] === 'equation') return undefined; // 交给假转换后端
      if (args[0] === 'p:contains("若")') {
        return {
          exitCode: 0,
          data: {
            matches: 1,
            results: [
              {
                path: '/body/p[2]',
                type: 'paragraph',
                text: '若 x>0 且 y>0 则 x+y>0 保序',
                children: [],
              },
            ],
          },
          warnings: [],
          items: [],
        };
      }
      if (args[0] === 'equation-hit') {
        return {
          exitCode: 0,
          data: {
            matches: 1,
            results: [
              {
                path: '/body/p[@paraId=abcd1234]/oMath[1]',
                type: 'equation',
                text: 'x>0',
                format: { mode: 'inline' },
                children: [],
              },
            ],
          },
          warnings: [],
          items: [],
        };
      }
      return undefined;
    },
    ...cliOptions,
  });
  const task = {
    taskId: 'read-1',
    sessionId: 'sess-1',
    mode: 'read',
    source: {
      path: workFile,
      dir: workDir,
      name: 'draft.docx',
      format: 'docx',
      size: bytes.length,
      sha256: sha256Text('fixture'),
    },
    binary: { path: 'C:/fake/officecli.exe', version: '1.0.166', asset: 'officecli-win-x64.exe' },
    cli,
    workFile,
    workspaceDir: null,
    internal,
    ledger: {},
    draftHash: sha256Text('fixture'),
    closed: false,
    closing: false,
  };
  return { root, task, cli, state, cleanup: () => rm(root, { recursive: true, force: true }) };
}

test('DOCX 读取在公式提取期间取消，不继续重建或读取下一项', async () => {
  const env = await setupDocx();
  const controller = new AbortController();
  const calls = [];
  try {
    env.cli.runCommand = async (_file, verb, args, signal) => {
      calls.push([verb, args, signal]);
      controller.abort();
      return { exitCode: 0, data: {}, warnings: [], items: [] };
    };
    await assert.rejects(read(env.task, { scope: 'content' }, controller.signal), {
      code: 'aborted',
    });
    assert.deepEqual(calls, [['query', ['equation'], controller.signal]]);
  } finally {
    await env.cleanup();
  }
});

function makeNativeTask(format, handlers) {
  const calls = [];
  const cli = {
    async runCommand(file, verb, args = []) {
      calls.push({ file, verb, args });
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
  const task = {
    taskId: `${format}-1`,
    sessionId: 'sess-1',
    mode: 'read',
    source: {
      path: `C:/fake/doc.${format}`,
      dir: 'C:/fake',
      name: `doc.${format}`,
      format,
      size: 1,
      sha256: '0'.repeat(64),
    },
    binary: { path: 'C:/fake/officecli.exe', version: '1.0.166', asset: 'officecli-win-x64.exe' },
    cli,
    workFile: `C:/fake/work/doc.${format}`,
    workspaceDir: null,
    internal: 'C:/fake/internal',
    ledger: {},
    draftHash: '0'.repeat(64),
    closed: false,
    closing: false,
  };
  return { task, calls };
}

test('若 x>0 且 y>0 则 x+y>0 保序：混排段落、颜色底纹与双态公式', async () => {
  const env = await setupDocx();
  try {
    const idx = await indexDocx(env.task);
    assert.equal(idx.equations.length, 4);
    const res = await read(env.task, { task: 'read-1', scope: 'content' });
    assert.equal(res.scope, 'content');
    assert.equal(res.format, 'docx');
    assert.equal(res.start, 1);
    assert.equal(res.limit, 30);
    assert.equal(res.totalBlocks, 4);
    assert.equal(res.hasMore, false);
    assert.equal(res.blocks.length, 4);
    assert.equal(res.blocks[0].headingLevel, 1);

    const mixed = res.blocks[1];
    assert.equal(mixed.path, '/body/p[2]');
    const segs = mixed.segments;
    assert.deepEqual(
      segs.map((s) => s.type),
      ['text', 'equation', 'text', 'equation', 'text', 'equation', 'text'],
    );
    const red = segs[0];
    const yellow = segs[2];
    assert.equal(red.color, '#C00000');
    assert.equal(yellow.fill, '#FFFF00');
    assert.equal(red.text, '若 ');

    const simple = segs[1];
    assert.equal(simple.lossless, true);
    assert.equal(simple.latex, 'x>0');
    assert.equal(simple.mode, 'inline');
    assert.equal('omml' in simple, false);
    assert.equal('latexPreview' in simple, false);
    assert.equal('equationId' in simple, false);

    const lossy = segs[5];
    assert.equal(lossy.lossless, false);
    assert.equal(lossy.omml, LOSSY_ORIGINAL);
    assert.equal(lossy.latexPreview, 'x+y>0');
    assert.ok(lossy.previewNote.includes('有损'));
    assert.ok(lossy.lossyReasons.length > 0);
    assert.match(lossy.lossyReasons[0], /m:box/);
    assert.equal('latex' in lossy, false);
    assert.equal('omml' in simple, false, '默认不输出无损公式的 omml');

    assert.ok(mixed.annotatedPreview.includes('若 '));
    assert.ok(mixed.annotatedPreview.includes('<<eq:/body/p[2]/oMath[1] latex="x>0">>'));
    assert.ok(mixed.annotatedPreview.includes('<<eq:/body/p[2]/oMath[2] latex="y>0">>'));
    assert.ok(mixed.annotatedPreview.includes('LOSSY preview="x+y>0"'));
    assert.ok(mixed.annotatedPreview.endsWith(' 保序'));

    // 图片与批注锚点保留在 segments 与 annotatedPreview 中。
    const anchored = res.blocks[2];
    const types = anchored.segments.map((s) => s.type);
    assert.ok(types.includes('image'));
    assert.ok(types.includes('commentRange'));
    assert.ok(types.includes('commentReference'));
    const image = anchored.segments.find((s) => s.type === 'image');
    assert.equal(image.alt, '示意图');
    assert.equal(image.widthCm, 2.54);
    assert.ok(anchored.annotatedPreview.includes('<<image:/body/p[3]/drawing[1] alt="示意图">>'));
    assert.ok(anchored.annotatedPreview.includes('<<comment:start:5>>'));
    assert.ok(anchored.annotatedPreview.includes('<<comment:end:5>>'));
    assert.equal(
      idx.equations.some((e) => e.path === '/header[1]/oMathPara[1]'),
      true,
    );
  } finally {
    await env.cleanup();
  }
});

test('分页边界、includeFormatting 与 includeOmml', async () => {
  const env = await setupDocx();
  try {
    const page1 = await read(env.task, { task: 'read-1', scope: 'content', start: 2, limit: 1 });
    assert.equal(page1.blocks.length, 1);
    assert.equal(page1.blocks[0].path, '/body/p[2]');
    assert.equal(page1.totalBlocks, 4);
    assert.equal(page1.hasMore, true);

    const last = await read(env.task, { task: 'read-1', scope: 'content', start: 4, limit: 1 });
    assert.equal(last.blocks[0].path, '/body/p[4]');
    assert.equal(last.hasMore, false);

    const beyond = await read(env.task, { task: 'read-1', scope: 'content', start: 99, limit: 5 });
    assert.deepEqual(beyond.blocks, []);
    assert.equal(beyond.hasMore, false);

    await assert.rejects(
      read(env.task, { task: 'read-1', scope: 'content', limit: 101 }),
      (e) => e.code === 'invalid-argument' && /limit/.test(e.message),
    );
    await assert.rejects(
      read(env.task, { task: 'read-1', scope: 'content', start: 0 }),
      (e) => e.code === 'invalid-argument' && /start/.test(e.message),
    );

    const plain = await read(env.task, {
      task: 'read-1',
      scope: 'content',
      includeFormatting: false,
      includeOmml: true,
    });
    const segs = plain.blocks[1].segments;
    assert.equal('color' in segs[0], false);
    assert.equal('fill' in segs[2], false);
    assert.equal('omml' in segs[1], true);
    assert.ok(segs[1].omml.includes('<m:t>x&gt;0</m:t>'));
    assert.equal('lossless' in segs[1] && segs[1].lossless, true);

    const eqs = await read(env.task, { task: 'read-1', scope: 'equations' });
    assert.equal(eqs.totalEquations, 4);
    assert.equal(eqs.equations.length, 4);
    assert.equal(eqs.hasMore, false);
    const headerEq = eqs.equations.find((e) => e.part === '/header[1]');
    assert.ok(headerEq, 'equations 汇总须覆盖页眉宿主');
    assert.equal(headerEq.mode, 'display');
    assert.equal(headerEq.lossless, true);
    assert.equal(headerEq.latex, 'h');
    const boxEq = eqs.equations.find((e) => e.path === '/body/p[2]/oMath[3]');
    assert.equal(boxEq.lossless, false);
    assert.equal(boxEq.omml, LOSSY_ORIGINAL);
    assert.ok(boxEq.previewNote.includes('有损'));

    const limited = await read(env.task, {
      task: 'read-1',
      scope: 'equations',
      start: 2,
      limit: 2,
    });
    assert.equal(limited.equations.length, 2);
    assert.equal(limited.equations[0].path, '/body/p[2]/oMath[2]');
    assert.equal(limited.hasMore, true);
  } finally {
    await env.cleanup();
  }
});

test('大纲只做索引计数，不触发公式重建；node/query 精确定位并增强公式', async () => {
  const env = await setupDocx();
  try {
    const outline = await read(env.task, { task: 'read-1' });
    assert.equal(outline.scope, 'outline');
    assert.equal(outline.format, 'docx');
    assert.equal(outline.totalBlocks, 4);
    assert.equal(outline.equationCount, 4);
    assert.equal(outline.blockEquationCount, 1);
    assert.equal(outline.inlineEquationCount, 3);
    assert.deepEqual(outline.headings, [{ level: 1, text: '标题', path: '/body/p[1]' }]);
    assert.equal(env.state.commandCalls.length, 0, '大纲不得触发转换或 CLI 读取');
    assert.equal(env.state.batchCalls.length, 0);

    const ov = await overview(env.task);
    assert.equal(ov.format, 'docx');
    assert.equal(ov.equationCount, 4);
    assert.deepEqual(ov.headings, outline.headings);

    const nodeP = await read(env.task, { task: 'read-1', scope: 'node', path: '/body/p[2]' });
    assert.equal(nodeP.scope, 'node');
    assert.equal(nodeP.path, '/body/p[2]');
    assert.equal(nodeP.blocks.length, 1);
    assert.equal(nodeP.blocks[0].segments.length, 7);
    assert.ok(nodeP.blocks[0].annotatedPreview.includes('LOSSY'));

    const nodeEq = await read(env.task, {
      task: 'read-1',
      scope: 'node',
      path: '/body/p[2]/oMath[1]',
    });
    assert.equal(nodeEq.blocks[0].type, 'equation');
    assert.equal(nodeEq.blocks[0].lossless, true);
    assert.equal(nodeEq.blocks[0].latex, 'x>0');

    const nodeHeader = await read(env.task, { task: 'read-1', scope: 'node', path: '/header[1]' });
    assert.equal(nodeHeader.blocks.length, 1);
    assert.equal(nodeHeader.blocks[0].path, '/header[1]/oMathPara[1]');
    assert.equal(nodeHeader.blocks[0].lossless, true);

    await assert.rejects(
      read(env.task, { task: 'read-1', scope: 'node' }),
      (e) => e.code === 'invalid-argument' && /path/.test(e.message),
    );
    await assert.rejects(
      read(env.task, { task: 'read-1', scope: 'node', path: '/body/p[99]' }),
      (e) => e.code === 'path-not-found',
    );

    const paraQuery = await read(env.task, {
      task: 'read-1',
      scope: 'query',
      selector: 'p:contains("若")',
    });
    assert.equal(paraQuery.scope, 'query');
    assert.equal(paraQuery.matches, 1);
    assert.equal(paraQuery.results.length, 1);
    const hit = paraQuery.results[0];
    assert.equal(hit.type, 'paragraph');
    assert.equal(hit.segments.length, 7);
    assert.ok(hit.annotatedPreview.includes('LOSSY'));
    assert.equal(hit.equations.length, 3);
    assert.equal(hit.equations[0].lossless, true);

    const eqQuery = await read(env.task, {
      task: 'read-1',
      scope: 'query',
      selector: 'equation-hit',
    });
    const eqHit = eqQuery.results[0];
    assert.equal(eqHit.type, 'equation');
    assert.equal(eqHit.lossless, true);
    assert.equal(eqHit.latex, 'x>0');
    assert.equal(eqHit.text, 'x>0', '保留原生 text 字段');

    await assert.rejects(
      read(env.task, { task: 'read-1', scope: 'query' }),
      (e) => e.code === 'invalid-argument' && /selector/.test(e.message),
    );
  } finally {
    await env.cleanup();
  }
});

test('PPTX 按幻灯片分页且仅提供原生大纲/节点/查询', async () => {
  const outlineData = {
    fileName: 'deck.pptx',
    totalSlides: 3,
    slides: [
      { index: 1, title: '一', textBoxes: 1, pictures: 0, oleObjects: 0 },
      { index: 2, title: '二', textBoxes: 1, pictures: 1, oleObjects: 0 },
      { index: 3, title: '三', textBoxes: 0, pictures: 0, oleObjects: 0 },
    ],
  };
  const { task, calls } = makeNativeTask('pptx', {
    'view:outline': () => ({ exitCode: 0, data: outlineData, warnings: [], items: [] }),
    get: ({ args }) => ({
      exitCode: 0,
      data: {
        matches: 1,
        results: [{ path: args[0], type: 'slide', preview: `幻灯片${args[0]}`, children: [] }],
      },
      warnings: [],
      items: [],
    }),
    query: () => ({
      exitCode: 0,
      data: { matches: 1, results: [{ path: '/slide[1]/shape[1]', type: 'shape', text: '标题' }] },
      warnings: [],
      items: [],
    }),
  });

  const outline = await read(task, { task: 'pptx-1', scope: 'outline' });
  assert.equal(outline.format, 'pptx');
  assert.equal(outline.outline.totalSlides, 3);
  assert.deepEqual(
    outline.outline.slides.map((s) => s.index),
    [1, 2, 3],
  );

  const ov = await overview(task);
  assert.equal(ov.format, 'pptx');
  assert.equal(ov.outline.totalSlides, 3);

  const page = await read(task, { task: 'pptx-1', scope: 'content', start: 2, limit: 1 });
  assert.equal(page.format, 'pptx');
  assert.equal(page.start, 2);
  assert.equal(page.limit, 1);
  assert.equal(page.totalBlocks, 3);
  assert.equal(page.hasMore, true);
  assert.equal(page.blocks.length, 1);
  assert.equal(page.blocks[0].path, '/slide[2]');
  assert.equal(page.blocks[0].type, 'slide');
  assert.equal(page.blocks[0].data.results[0].path, '/slide[2]');
  assert.equal('lossless' in page.blocks[0], false);

  const tail = await read(task, { task: 'pptx-1', scope: 'content', start: 3, limit: 5 });
  assert.equal(tail.blocks.length, 1);
  assert.equal(tail.blocks[0].path, '/slide[3]');
  assert.equal(tail.hasMore, false);
  assert.equal(
    calls.some((c) => c.verb === 'get' && c.args[0] === '/slide[2]'),
    true,
  );
  assert.equal(
    calls.some((c) => c.args.includes('text')),
    false,
    '不得用 view text 冒充原生分页',
  );

  const node = await read(task, { task: 'pptx-1', scope: 'node', path: '/slide[1]' });
  assert.equal(node.node.results[0].type, 'slide');
  assert.equal('lossless' in node.node.results[0], false);

  const query = await read(task, { task: 'pptx-1', scope: 'query', selector: 'shape' });
  assert.equal(query.results.length, 1);
  assert.equal(query.results[0].type, 'shape');
  assert.equal('lossless' in query.results[0], false);

  await assert.rejects(
    read(task, { task: 'pptx-1', scope: 'equations' }),
    (e) => e.code === 'unsupported-scope',
  );
});

test('XLSX 的 content 引导 node/query，原生读取不套 DOCX 公式语义', async () => {
  const outlineData = {
    fileName: 'book.xlsx',
    sheets: [
      {
        name: 'Sheet1',
        rows: 2,
        cols: 2,
        formulas: 1,
        errorCells: 0,
        tables: 0,
        charts: 0,
        oleObjects: 0,
      },
    ],
  };
  const { task, calls } = makeNativeTask('xlsx', {
    'view:outline': () => ({ exitCode: 0, data: outlineData, warnings: [], items: [] }),
    get: ({ args }) => ({
      exitCode: 0,
      data: {
        matches: 1,
        results: [{ path: args[0], type: 'range', preview: 'A1:B2', children: [] }],
      },
      warnings: [],
      items: [],
    }),
    query: () => ({
      exitCode: 0,
      data: { matches: 2, results: [{ path: '/Sheet1/A1', type: 'cell', text: '1' }] },
      warnings: [],
      items: [],
    }),
  });

  const outline = await read(task, { task: 'xlsx-1', scope: 'outline' });
  assert.equal(outline.format, 'xlsx');
  assert.equal(outline.outline.sheets[0].name, 'Sheet1');

  await assert.rejects(
    read(task, { task: 'xlsx-1', scope: 'content' }),
    (e) => e.code === 'unsupported-scope' && /node/.test(e.message) && /query/.test(e.message),
  );

  const node = await read(task, { task: 'xlsx-1', scope: 'node', path: '/Sheet1/A1:B2' });
  assert.equal(node.format, 'xlsx');
  assert.equal(node.node.results[0].path, '/Sheet1/A1:B2');
  assert.equal('lossless' in node.node.results[0], false);
  assert.equal('latex' in node.node.results[0], false);

  const query = await read(task, { task: 'xlsx-1', scope: 'query', selector: 'cell' });
  assert.equal(query.matches, 2);
  assert.equal(query.results[0].type, 'cell');
  assert.equal('lossless' in query.results[0], false);
  assert.equal(
    calls.some((c) => c.verb === 'view' && c.args[0] === 'outline'),
    true,
  );
  assert.equal(
    calls.some((c) => c.verb === 'query' && c.args[0] === 'cell'),
    true,
  );

  await assert.rejects(
    read(task, { task: 'xlsx-1', scope: 'equations' }),
    (e) => e.code === 'unsupported-scope',
  );
});
