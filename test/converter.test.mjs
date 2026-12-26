// T11：OfficeCLI 批量双向转换、往返缓存与逐项诊断测试（不调用真实二进制）。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdir, mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import yauzl from 'yauzl';
import { abortError, fail } from '../lib/src/core/errors.js';
import { sha256File } from '../lib/src/core/paths.js';
import { indexDocx, readDocxParaIds } from '../lib/src/core/docx/index.js';
import { OfficeCliFormulaConverter, roundTrip } from '../lib/src/core/docx/converter.js';
import { createFakeConversionCli } from './fixtures/conversion.mjs';
import { buildDocx, W_NS } from './fixtures/docx.mjs';
import { sha256Text } from './fixtures/task.mjs';

const TEMPLATE = fileURLToPath(new URL('../assets/empty.docx', import.meta.url));
const ASSET_DIR = path.dirname(TEMPLATE);
const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

function makeEq(i, mode, overrides = {}) {
  const display = mode === 'display';
  return {
    id: `eq-${i}`,
    part: '/document',
    xpath: `/w:document/w:body/w:p[${i + 2}]/${display ? 'm:oMathPara[1]' : 'm:oMath[1]'}`,
    path: display ? `/body/oMathPara[${i + 1}]` : `/body/p[${i + 1}]/oMath[1]`,
    parent: '/body',
    mode,
    omml: `<m:oMath xmlns:m="${M_NS}"><m:r><m:t>x${i}</m:t></m:r></m:oMath>`,
    ...overrides,
  };
}

function makeEquations(count, modeFor) {
  return Array.from({ length: count }, (_, i) => makeEq(i, modeFor(i)));
}

function makeIndex(equations, sha = 'a'.repeat(64)) {
  return { sha256: sha, blocks: [], equations, parts: {} };
}

async function makeEnv(cliOptions = {}) {
  const root = await mkdtemp(path.join(os.tmpdir(), 'dsh-converter-'));
  const workDir = path.join(root, 'work');
  const internal = path.join(root, 'internal');
  await mkdir(workDir);
  await mkdir(internal);
  const workFile = path.join(workDir, 'draft.docx');
  await writeFile(workFile, 'work-draft-bytes', 'utf8');
  const { cli, state } = createFakeConversionCli(cliOptions);
  const task = {
    taskId: 'task-1',
    sessionId: 'sess-1',
    mode: 'read',
    source: {
      path: workFile,
      dir: workDir,
      name: 'draft.docx',
      format: 'docx',
      size: 16,
      sha256: sha256Text('work-draft-bytes'),
    },
    binary: { path: 'C:/fake/officecli.exe', version: '1.0.166', asset: 'officecli-win-x64.exe' },
    cli,
    workFile,
    workspaceDir: null,
    internal,
    ledger: {},
    draftHash: sha256Text('work-draft-bytes'),
    closed: false,
    closing: false,
  };
  return {
    root,
    workDir,
    internal,
    workFile,
    task,
    cli,
    state,
    cleanup: () => rm(root, { recursive: true, force: true }),
  };
}

const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';

function paraXml(paraId, inner) {
  return `<w:p${paraId ? ` w14:paraId="${paraId}"` : ''}>${inner}</w:p>`;
}

function omathXml(text) {
  return `<m:oMath><m:r><m:t>${text}</m:t></m:r></m:oMath>`;
}

/** 构造带 w14:paraId 的真实可解析 DOCX，用于核对 officecli 的 paraId 路径归一。 */
async function writeParaIdDocx(file, paragraphs) {
  const documentXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document xmlns:w="${W_NS}" xmlns:m="${M_NS}" xmlns:w14="${W14_NS}"><w:body>${paragraphs.join('')}</w:body></w:document>`;
  await writeFile(file, await buildDocx({ documentXml }));
}

function recordingConverter({ id = 'fake:1', phase1, phase2 }) {
  const calls = { p1: 0, p2: 0, p1Items: [], p2Items: [] };
  return {
    id,
    calls,
    async ommlToLatexBatch(items) {
      calls.p1 += 1;
      calls.p1Items.push(items);
      return phase1(items, calls.p1);
    },
    async latexToOmmlBatch(items) {
      calls.p2 += 1;
      calls.p2Items.push(items);
      if (phase2) return phase2(items, calls.p2);
      return items.map((it) => ({ id: it.id, value: `R:${it.value}`, warnings: [] }));
    },
  };
}

async function listZipNames(file) {
  const buf = await readFile(file);
  return await new Promise((resolve, reject) => {
    yauzl.fromBuffer(buf, { lazyEntries: true }, (err, zip) => {
      if (err || !zip) return reject(err ?? new Error('无法打开 ZIP'));
      const names = [];
      zip.on('entry', (entry) => {
        names.push(entry.fileName);
        zip.readEntry();
      });
      zip.on('end', () => resolve(names));
      zip.on('error', reject);
      zip.readEntry();
    });
  });
}

test('30 个公式一次重建，不按文本配对；空结果与单项告警隔离', async () => {
  const eqs = makeEquations(30, (i) => (i === 2 || i % 3 === 0 ? 'display' : 'inline'));
  const queryNodes = eqs.map((eq, i) => ({
    path: eq.path,
    mode: eq.mode,
    text: i === 1 ? '' : i === 2 ? '\\foo{x}' : i < 6 ? 'x=1' : `L${i}`,
  }));
  const env = await makeEnv({
    queryNodes,
    batchWarnings: [
      { code: 'unrecognized_latex_command', message: 'unrecognized_latex_command: \\foo' },
    ],
  });
  try {
    const templateBefore = await sha256File(TEMPLATE);
    const workBefore = await sha256File(env.workFile);
    const converter = new OfficeCliFormulaConverter(env.task);
    assert.ok(converter.id.includes('1.0.166'), '转换器标识须含后端版本');
    const rows = await roundTrip(env.task, makeIndex(eqs), converter);

    assert.equal(rows.size, 30);
    // 一次 query 读取反解析文本，一次 batch 批量重建；空结果项不进入重建批次。
    assert.equal(
      env.state.commandCalls.filter((c) => c.verb === 'query' && c.args[0] === 'equation').length,
      1,
    );
    assert.equal(env.state.batchCalls.length, 1);
    assert.equal(env.state.batchCalls[0].items.length, 29);
    assert.equal(
      env.state.commandCalls.some((c) => c.verb === 'get'),
      false,
    );
    const sent = env.state.batchCalls[0].items;
    assert.equal(
      sent.some(
        (it) =>
          it.command === 'add' &&
          it.parent === '/body' &&
          it.type === 'equation' &&
          it.props.formula === '\\foo{x}' &&
          it.props.mode === 'display',
      ),
      true,
    );
    assert.equal(
      sent.every((it) => !('xml' in (it.props ?? {})) && typeof it.props.formula === 'string'),
      true,
      '重建器只收到 LaTeX，绝不接收原 OMML',
    );

    assert.equal(rows.get('eq-1').error, 'empty-latex');
    assert.equal(rows.get('eq-1').latex, undefined);
    assert.equal(rows.get('eq-2').error, 'unrecognized_latex_command');
    assert.ok(rows.get('eq-2').warnings.some((w) => w.includes('\\foo')));
    for (const i of [0, 3, 4, 5, 10, 29]) {
      const r = rows.get(`eq-${i}`);
      assert.equal(r.error, undefined, `eq-${i} 不应失败`);
      assert.equal(r.latex, i < 6 ? 'x=1' : `L${i}`);
      assert.equal(r.original, eqs[i].omml);
      assert.equal(r.path, eqs[i].path);
      assert.equal(r.mode, eqs[i].mode);
      assert.ok(r.rebuilt?.includes('<m:oMath'));
    }
    // 重复文本的公式各自按路径/ID 重建，未因文本相同而串位；块级与行内保留各自容器。
    assert.equal(new Set([0, 3].map((i) => rows.get(`eq-${i}`).rebuilt)).size, 1);
    assert.equal(new Set([4, 5].map((i) => rows.get(`eq-${i}`).rebuilt)).size, 1);
    assert.equal(rows.get('eq-0').rebuilt.startsWith('<m:oMathPara'), true);
    assert.equal(rows.get('eq-4').rebuilt.startsWith('<m:oMath '), true);
    assert.equal(rows.get('eq-0').id, 'eq-0');

    assert.equal(await sha256File(TEMPLATE), templateBefore, '禁止原地写空模板');
    assert.equal(await sha256File(env.workFile), workBefore, '转换不得触碰当前工作副本');
    assert.deepEqual(await readdir(env.internal), [], '临时重建副本必须清理');
  } finally {
    await env.cleanup();
  }
});

test('100 项只发一次批处理；同稿同转换器命中缓存，新稿或换转换器重算', async () => {
  const eqs = makeEquations(100, (i) => (i % 2 === 0 ? 'display' : 'inline'));
  const queryNodes = eqs.map((eq, i) => ({ path: eq.path, mode: eq.mode, text: `L${i}` }));
  const env = await makeEnv({ queryNodes });
  try {
    const converter = new OfficeCliFormulaConverter(env.task);
    const idxA = makeIndex(eqs, 'a'.repeat(64));
    const rows = await roundTrip(env.task, idxA, converter);
    assert.equal(rows.size, 100);
    assert.equal(env.state.batchCalls.length, 1);
    assert.equal(env.state.batchCalls[0].items.length, 100);
    assert.equal(env.state.commandCalls.filter((c) => c.verb === 'query').length, 1);
    assert.equal(
      [...rows.values()].every(
        (r) => !r.error && typeof r.rebuilt === 'string' && r.rebuilt.includes('<m:oMath'),
      ),
      true,
    );

    // 同任务、同文档哈希、同转换器（含同版本新实例）命中缓存。
    await roundTrip(
      env.task,
      makeIndex(eqs, 'a'.repeat(64)),
      new OfficeCliFormulaConverter(env.task),
    );
    assert.equal(env.state.batchCalls.length, 1);
    assert.equal(env.state.commandCalls.filter((c) => c.verb === 'query').length, 1);

    // 更换转换器标识（例如后端版本变化）必须重算。
    const other = {
      id: 'officecli:9.9.9',
      ommlToLatexBatch: (items) => converter.ommlToLatexBatch(items),
      latexToOmmlBatch: (items) => converter.latexToOmmlBatch(items),
    };
    await roundTrip(env.task, idxA, other);
    assert.equal(env.state.batchCalls.length, 2);
    assert.equal(env.state.commandCalls.filter((c) => c.verb === 'query').length, 2);

    // 新草稿（内容哈希变化）必须重算。
    await roundTrip(env.task, makeIndex(eqs, 'b'.repeat(64)), converter);
    assert.equal(env.state.batchCalls.length, 3);
    assert.equal(env.state.commandCalls.filter((c) => c.verb === 'query').length, 3);

    // 无公式时不调用转换器、不发任何 CLI 命令。
    const beforeCalls = env.state.commandCalls.length;
    const emptyRows = await roundTrip(env.task, makeIndex([], 'c'.repeat(64)), converter);
    assert.equal(emptyRows.size, 0);
    assert.equal(env.state.commandCalls.length, beforeCalls);
    assert.equal(env.state.batchCalls.length, 3);
  } finally {
    await env.cleanup();
  }
});

test('无索引批量告警仅有唯一命令可归因；歧义时整组未证无损且不缓存', async () => {
  const eqs = makeEquations(3, () => 'inline');
  const queryNodes = [
    { path: eqs[0].path, mode: 'inline', text: '\\bar a' },
    { path: eqs[1].path, mode: 'inline', text: '\\bar b' },
    { path: eqs[2].path, mode: 'inline', text: 'x' },
  ];
  const env = await makeEnv({
    queryNodes,
    batchWarnings: [
      { code: 'unrecognized_latex_command', message: 'unrecognized_latex_command: \\bar' },
    ],
  });
  try {
    const converter = new OfficeCliFormulaConverter(env.task);
    const idx = makeIndex(eqs, 'a'.repeat(64));
    const rows = await roundTrip(env.task, idx, converter);
    for (const eq of eqs) {
      assert.equal(rows.get(eq.id).error, 'unattributed-warning');
      assert.ok(rows.get(eq.id).warnings.some((w) => w.includes('\\bar')));
    }
    assert.equal(env.state.batchCalls.length, 1);
    // 无法归因属瞬时未证，不写缓存：再次读取必须重新转换。
    const again = await roundTrip(env.task, idx, converter);
    assert.equal(again.get('eq-0').error, 'unattributed-warning');
    assert.equal(env.state.batchCalls.length, 2);
  } finally {
    await env.cleanup();
  }

  // 带明确索引的告警可归因到对应项。
  const env2 = await makeEnv({
    queryNodes: [
      { path: '/body/p[1]/oMath[1]', mode: 'inline', text: 'a' },
      { path: '/body/p[2]/oMath[1]', mode: 'inline', text: 'b' },
    ],
    batchWarnings: [{ code: 'UNSUPPORTED', message: 'UNSUPPORTED: ignored prop', index: 1 }],
  });
  try {
    const eqs2 = [makeEq(0, 'inline'), makeEq(1, 'inline')];
    const rows2 = await roundTrip(
      env2.task,
      makeIndex(eqs2, 'd'.repeat(64)),
      new OfficeCliFormulaConverter(env2.task),
    );
    assert.equal(rows2.get('eq-0').error, undefined);
    assert.equal(rows2.get('eq-1').error, 'UNSUPPORTED');
    assert.ok(rows2.get('eq-1').warnings.some((w) => w.includes('ignored prop')));
  } finally {
    await env2.cleanup();
  }
});

test('结果按 ID 对齐不随数组乱序移位；缺项整组 response-invalid 且不缓存', async () => {
  const eqs = makeEquations(3, () => 'inline');
  const env = await makeEnv();
  try {
    // 乱序返回：仍按 id 配对，不按数组下标配对。
    const shuffled = recordingConverter({
      phase1: (items) =>
        [...items].reverse().map((it) => ({ id: it.id, value: `L:${it.id}`, warnings: [] })),
      phase2: (items) =>
        [...items].reverse().map((it) => ({ id: it.id, value: `R:${it.value}`, warnings: [] })),
    });
    const idx = makeIndex(eqs, 'a'.repeat(64));
    const rows = await roundTrip(env.task, idx, shuffled);
    for (const eq of eqs) {
      assert.equal(rows.get(eq.id).latex, `L:${eq.id}`);
      assert.equal(rows.get(eq.id).rebuilt, `R:L:${eq.id}`);
      assert.equal(rows.get(eq.id).error, undefined);
    }
    // 第二阶段不提供原 OMML 或路径，仅 {id,mode,value}。
    assert.deepEqual(Object.keys(shuffled.calls.p2Items[0][0]).sort(), ['id', 'mode', 'value']);
    await roundTrip(env.task, makeIndex(eqs, 'a'.repeat(64)), shuffled);
    assert.equal(shuffled.calls.p1, 1);
    assert.equal(shuffled.calls.p2, 1);

    // 第一阶段缺项：整组 response-invalid，不进入重建，不缓存。
    const missing = recordingConverter({
      phase1: (items) => items.slice(0, 1).map((it) => ({ id: it.id, value: 'L', warnings: [] })),
    });
    const rowsMissing = await roundTrip(env.task, makeIndex(eqs, 'b'.repeat(64)), missing);
    for (const eq of eqs) assert.equal(rowsMissing.get(eq.id).error, 'response-invalid');
    assert.equal(missing.calls.p2, 0);
    await roundTrip(env.task, makeIndex(eqs, 'b'.repeat(64)), missing);
    assert.equal(missing.calls.p1, 2);

    // 重复/未知 ID 同样不能配对。
    const dup = recordingConverter({
      phase1: (items) =>
        [items[0], items[0]].map((it) => ({ id: it.id, value: 'L', warnings: [] })),
    });
    const rowsDup = await roundTrip(env.task, makeIndex(eqs, 'c'.repeat(64)), dup);
    assert.equal(rowsDup.get('eq-0').error, 'response-invalid');
    assert.equal(rowsDup.get('eq-2').error, 'response-invalid');

    // 第二阶段缺项：已有 latex 但无 rebuilt，整组 response-invalid，不缓存。
    const partial = recordingConverter({
      phase1: (items) => items.map((it) => ({ id: it.id, value: `L:${it.id}`, warnings: [] })),
      phase2: (items) =>
        items.slice(0, 1).map((it) => ({ id: it.id, value: `R:${it.value}`, warnings: [] })),
    });
    const rowsPartial = await roundTrip(env.task, makeIndex(eqs, 'd'.repeat(64)), partial);
    for (const eq of eqs) {
      assert.equal(rowsPartial.get(eq.id).latex, `L:${eq.id}`);
      assert.equal(rowsPartial.get(eq.id).rebuilt, undefined);
      assert.equal(rowsPartial.get(eq.id).error, 'response-invalid');
    }
    await roundTrip(env.task, makeIndex(eqs, 'd'.repeat(64)), partial);
    assert.equal(partial.calls.p1, 2);
  } finally {
    await env.cleanup();
  }
});

test('get 子节点补齐超链接公式；空/缺失/模式不符返回可读失败项，取消不清理他人', async () => {
  const eqs = [
    makeEq(0, 'inline', { path: '/body/p[1]/oMath[1]', id: 'eq-0' }),
    makeEq(1, 'inline', { path: '/body/p[1]/hyperlink[1]/oMath[1]', id: 'eq-1' }),
    makeEq(2, 'inline', { path: '/body/p[2]/oMath[1]', id: 'eq-2' }),
    makeEq(3, 'inline', { path: '/body/p[3]/oMath[1]', id: 'eq-3' }),
    makeEq(4, 'display', { path: '/body/p[4]/oMath[1]', id: 'eq-4' }),
  ];
  const queryNodes = [
    { path: '/body/p[1]/oMath[1]', text: 'q0', mode: 'inline' },
    { path: '/body/p[3]/oMath[1]', text: '   ', mode: 'inline' },
    { path: '/body/p[4]/oMath[1]', text: 'q4', mode: 'inline' }, // 模式与索引不符
  ];
  const getChildren = {
    '/body/p[1]': [{ path: '/body/p[1]/hyperlink[1]/oMath[1]', text: 'hl', mode: 'inline' }],
  };
  const env = await makeEnv({ queryNodes, getChildren });
  try {
    const converter = new OfficeCliFormulaConverter(env.task);
    const rows = await roundTrip(env.task, makeIndex(eqs, 'a'.repeat(64)), converter);
    assert.equal(rows.get('eq-0').latex, 'q0');
    assert.equal(rows.get('eq-1').latex, 'hl', '超链接内公式须由 get 子节点补齐');
    assert.equal(rows.get('eq-2').error, 'not-aligned');
    assert.ok(rows.get('eq-2').warnings.length > 0);
    assert.equal(rows.get('eq-3').error, 'empty-latex');
    assert.equal(rows.get('eq-4').error, 'mode-mismatch');
    const getCalls = env.state.commandCalls.filter((c) => c.verb === 'get');
    assert.deepEqual(getCalls.map((c) => c.args[0]).sort(), ['/body/p[1]', '/body/p[2]']);
    assert.equal(env.state.batchCalls.length, 1);
    assert.deepEqual(
      env.state.batchCalls[0].items.map((it) => it.props.formula),
      ['q0', 'hl'],
    );
    assert.equal(rows.get('eq-1').error, undefined);
    assert.ok(rows.get('eq-1').rebuilt?.includes('<m:oMath'));

    // 直接调用时缺路径也不能猜测。
    const direct = await converter.ommlToLatexBatch([
      { id: 'x', mode: 'inline', value: `<m:oMath xmlns:m="${M_NS}"/>` },
    ]);
    assert.equal(direct[0].id, 'x');
    assert.equal(direct[0].error, 'not-aligned');
  } finally {
    await env.cleanup();
  }
});

test('w14:paraId 段落路径按索引映射归一；重复 paraId 拒绝猜测', async () => {
  const eqs = [
    makeEq(0, 'inline', { id: 'eq-0', path: '/body/p[2]/oMath[1]' }),
    makeEq(1, 'inline', { id: 'eq-1', path: '/body/p[2]/oMath[2]' }),
    makeEq(2, 'inline', { id: 'eq-2', path: '/body/p[3]/oMath[1]' }),
  ];
  const env = await makeEnv({
    queryNodes: [
      { path: '/body/p[@paraId=aaaa1111]/oMath[1]', mode: 'inline', text: 'a+b' },
      { path: '/body/p[@paraId=AAAA1111]/oMath[2]', mode: 'inline', text: 'c+d' },
    ],
    getChildren: {
      '/body/p[3]': [{ path: '/body/p[@paraId=BBBB2222]/oMath[1]', mode: 'inline', text: 'e+f' }],
    },
  });
  try {
    await writeParaIdDocx(env.workFile, [
      paraXml('CCCC3333', '<w:r><w:t>标题</w:t></w:r>'),
      paraXml('AAAA1111', omathXml('a+b') + omathXml('c+d')),
      paraXml('BBBB2222', omathXml('e+f')),
    ]);
    const paraIds = await readDocxParaIds(env.workFile);
    assert.equal(paraIds['aaaa1111'], '/body/p[2]');
    assert.equal(paraIds['bbbb2222'], '/body/p[3]');
    const rows = await roundTrip(
      env.task,
      makeIndex(eqs, 'e'.repeat(64)),
      new OfficeCliFormulaConverter(env.task),
    );
    assert.equal(rows.get('eq-0').latex, 'a+b');
    assert.equal(rows.get('eq-1').latex, 'c+d');
    assert.equal(rows.get('eq-2').latex, 'e+f', 'get 子节点中的 paraId 路径也须归一');
    for (const r of rows.values()) assert.equal(r.error, undefined);
    assert.deepEqual(
      env.state.commandCalls.filter((c) => c.verb === 'get').map((c) => c.args[0]),
      ['/body/p[3]'],
    );
  } finally {
    await env.cleanup();
  }

  // 重复 paraId 不能确定段落归属：索引记空串，转换器不猜测。
  const env2 = await makeEnv({
    queryNodes: [{ path: '/body/p[@paraId=DDDD4444]/oMath[1]', mode: 'inline', text: 'x' }],
  });
  try {
    await writeParaIdDocx(env2.workFile, [
      paraXml('DDDD4444', omathXml('x')),
      paraXml('DDDD4444', omathXml('y')),
    ]);
    const paraIds = await readDocxParaIds(env2.workFile);
    assert.equal(paraIds['dddd4444'], '');
    const eqs2 = [makeEq(0, 'inline', { id: 'eq-0', path: '/body/p[1]/oMath[1]' })];
    const rows = await roundTrip(
      env2.task,
      makeIndex(eqs2, 'f'.repeat(64)),
      new OfficeCliFormulaConverter(env2.task),
    );
    assert.equal(rows.get('eq-0').error, 'not-aligned');
  } finally {
    await env2.cleanup();
  }
});

test('取消向上传播且清理临时副本；普通 CLI 失败逐项报错且不缓存瞬时失败', async () => {
  const eqs = [makeEq(0, 'inline')];
  const idx = makeIndex(eqs, 'a'.repeat(64));

  // 读取阶段取消。
  const env1 = await makeEnv({
    queryNodes: [{ path: eqs[0].path, mode: 'inline', text: 'x' }],
    onCommand: ({ verb }) => {
      if (verb === 'query') throw abortError('用户取消');
    },
  });
  try {
    await assert.rejects(
      roundTrip(env1.task, idx, new OfficeCliFormulaConverter(env1.task)),
      (e) => e.code === 'aborted',
    );
    assert.equal(env1.state.batchCalls.length, 0);
    assert.deepEqual(await readdir(env1.internal), []);
  } finally {
    await env1.cleanup();
  }

  // 重建阶段取消：临时副本仍需清理。
  const env2 = await makeEnv({
    queryNodes: [{ path: eqs[0].path, mode: 'inline', text: 'x' }],
    onBatch: () => {
      throw abortError('用户取消');
    },
  });
  try {
    await assert.rejects(
      roundTrip(env2.task, idx, new OfficeCliFormulaConverter(env2.task)),
      (e) => e.code === 'aborted',
    );
    assert.equal(env2.state.batchCalls.length, 1);
    assert.deepEqual(await readdir(env2.internal), []);
  } finally {
    await env2.cleanup();
  }

  // 普通 CLI 失败不抛出进程细节，逐项给出 conversion-failed，且不缓存以便重试。
  const env3 = await makeEnv({
    queryNodes: [{ path: eqs[0].path, mode: 'inline', text: 'x' }],
    onBatch: () => {
      throw fail('cli-exit', '模拟执行失败');
    },
  });
  const workBefore = await sha256File(env3.workFile);
  try {
    const rows = await roundTrip(env3.task, idx, new OfficeCliFormulaConverter(env3.task));
    assert.equal(rows.get('eq-0').error, 'conversion-failed');
    assert.ok(rows.get('eq-0').warnings.some((w) => w.includes('模拟执行失败')));
    assert.equal(await sha256File(env3.workFile), workBefore);
    assert.deepEqual(await readdir(env3.internal), []);
    await roundTrip(env3.task, idx, new OfficeCliFormulaConverter(env3.task));
    assert.equal(env3.state.batchCalls.length, 2, '瞬时失败不缓存');
  } finally {
    await env3.cleanup();
  }
});

test('空模板是无宏无外链的最小合法文档，转换只读资产副本', async () => {
  const names = await listZipNames(TEMPLATE);
  assert.equal(
    names.some((n) => /vbaProject/i.test(n)),
    false,
  );
  assert.equal(names.includes('word/document.xml'), true);
  const rels = await readFile(TEMPLATE).catch(() => null);
  assert.ok(rels, '资产可读取');
  const beforeNames = (await readdir(ASSET_DIR)).sort();
  const beforeHash = await sha256File(TEMPLATE);
  const emptyIdx = await indexDocx({ workFile: TEMPLATE });
  assert.equal(emptyIdx.equations.length, 0);
  assert.equal(emptyIdx.blocks.length, 0);

  const eqs = [
    makeEq(0, 'inline', { path: '/body/p[1]/oMath[1]' }),
    makeEq(1, 'display', { path: '/body/oMathPara[2]' }),
  ];
  const queryNodes = [
    { path: eqs[0].path, mode: 'inline', text: 'a+b' },
    { path: eqs[1].path, mode: 'display', text: '\\frac{a}{b}' },
  ];
  const env = await makeEnv({ queryNodes });
  try {
    const rows = await roundTrip(
      env.task,
      makeIndex(eqs, 'a'.repeat(64)),
      new OfficeCliFormulaConverter(env.task),
    );
    assert.equal(rows.get('eq-0').error, undefined);
    assert.equal(rows.get('eq-1').error, undefined);
    assert.equal(await sha256File(TEMPLATE), beforeHash);
    assert.deepEqual((await readdir(ASSET_DIR)).sort(), beforeNames);
    assert.deepEqual(await readdir(env.internal), []);
  } finally {
    await env.cleanup();
  }
});
