// Word 3.6：officecli_styles 混合工具（列表/详情/使用情况/比较与安全写入）离线专项测试。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { styles } from '../lib/src/core/styles.js';
import { edit, exec } from '../lib/src/core/edit.js';
import { parseRequest, REQUEST_SCHEMAS } from '../lib/src/core/requests.js';
import { readZipXmlEntries } from '../lib/src/core/docx/index.js';
import { enforceStyleGuard, snapshotStyleGuard } from '../lib/src/core/docx/style-edit.js';
import { sha256File } from '../lib/src/core/paths.js';
import { createFakeEditorCli, makeEditTask } from './fixtures/editor.mjs';
import { buildDocx, R_NS, W_NS } from './fixtures/docx.mjs';
import { createFakeTaskContext } from './fixtures/task.mjs';

const STYLES = `<w:styles xmlns:w="${W_NS}">
  <w:docDefaults>
    <w:pPrDefault><w:pPr><w:widowControl/><w:spacing w:after="120" w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault>
    <w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="正文"/><w:qFormat/>
    <w:pPr><w:ind w:firstLineChars="200"/><w:jc w:val="both"/></w:pPr>
    <w:rPr><w:sz w:val="22"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="标题 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:link w:val="Heading2Char"/><w:qFormat/>
    <w:pPr><w:outlineLvl w:val="1"/><w:keepNext/><w:spacing w:before="240"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="336699"/></w:rPr>
  </w:style>
  <w:style w:type="character" w:styleId="Heading2Char"><w:name w:val="标题 2 字符"/><w:link w:val="Heading2"/><w:rPr><w:i/></w:rPr></w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="Chapter"><w:name w:val="章名"/><w:basedOn w:val="Heading2"/><w:next w:val="Normal"/>
    <w:pPr><w:pageBreakBefore/><w:spacing w:before="240" w:after="120"/></w:pPr>
    <w:rPr><w:color w:val="224466"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="Derived"><w:name w:val="派生章名"/><w:basedOn w:val="Chapter"/></w:style>
  <w:style w:type="character" w:customStyle="1" w:styleId="ResearchTerm"><w:name w:val="研究术语"/><w:rPr><w:i/></w:rPr></w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="UnusedCustom"><w:name w:val="未用自定义"/></w:style>
  <w:style w:type="paragraph" w:styleId="Unused"><w:name w:val="未用"/></w:style>
</w:styles>`;

const BODY = [
  '<w:p><w:pPr><w:pStyle w:val="Chapter"/></w:pPr><w:r><w:t>第一章 概述</w:t></w:r></w:p>',
  '<w:p><w:r><w:t>普通段落</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>研究方法</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:pStyle w:val="Chapter"/></w:pPr><w:r><w:t>第二章 结果</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:pStyle w:val="Derived"/></w:pPr><w:r><w:t>派生段落</w:t></w:r></w:p>',
  '<w:p><w:r><w:rPr><w:rStyle w:val="ResearchTerm"/></w:rPr><w:t>研究术语</w:t></w:r></w:p>',
].join('');

async function buildDoc({ stylesXml = STYLES, body = BODY, rels = [], parts = {} } = {}) {
  return await buildDocx({
    body,
    rels: [{ id: 'rIdS', type: `${R_NS}/styles`, target: 'styles.xml' }, ...rels],
    parts: { 'word/styles.xml': stylesXml, ...parts },
  });
}

async function setupDoc(options = {}) {
  const root = await mkdtemp(path.join(os.tmpdir(), 'dsh-style-mgmt-'));
  const workDir = path.join(root, 'work');
  await mkdir(workDir);
  const workFile = path.join(workDir, 'draft.docx');
  await writeFile(workFile, options.bytes ?? (await buildDoc(options)));
  const { cli, state } = createFakeEditorCli({
    workFile,
    ...options.cliOptions,
  });
  const task = makeEditTask({ cli, workFile, workDir });
  const ctx = createFakeTaskContext({ sessionId: 'sess-style', cwd: root });
  return {
    root,
    workDir,
    workFile,
    cli,
    state,
    task,
    ctx,
    cleanup: async () => {
      await rm(root, { recursive: true, force: true });
    },
  };
}

async function stylesXmlOf(file) {
  const zip = await readZipXmlEntries(file);
  return zip.entries.get('word/styles.xml')?.toString('utf8') ?? '';
}

function styleBlock(xml, id) {
  const match = new RegExp(`<w:style[^>]*w:styleId="${id}"[^>]*>[\\s\\S]*?</w:style>`).exec(xml);
  return match?.[0] ?? '';
}

test('styles 请求校验：严格字段、动作必填项与共享 schema', () => {
  assert.equal(REQUEST_SCHEMAS.styles.type, 'object');
  assert.equal(REQUEST_SCHEMAS.styles.additionalProperties, false);
  assert.ok(REQUEST_SCHEMAS.styles.properties.action);
  assert.ok(REQUEST_SCHEMAS.styles.properties.run);
  assert.deepEqual(parseRequest('styles', { task: 't' }), { task: 't', action: 'list' });
  assert.equal(parseRequest('styles', { task: 't', action: 'get', id: 'x' }).detail, 'full');
  assert.equal(parseRequest('styles', { task: 't', action: 'usage', id: 'x' }).start, undefined);
  assert.equal(
    parseRequest('styles', {
      task: 't',
      action: 'create',
      id: 'A',
      name: 'A',
      type: 'character',
    }).type,
    'character',
  );
  for (const bad of [
    { task: 't', action: 'list', id: 'x' },
    { task: 't', action: 'get' },
    { task: 't', action: 'compare', id: 'x' },
    { task: 't', action: 'update', id: 'x', type: 'paragraph' },
    { task: 't', action: 'update', id: 'x' },
    { task: 't', action: 'create', id: 'A', name: 'A', type: 'table' },
    { task: 't', action: 'create', id: 'A', name: 'A', type: 'character', next: 'Normal' },
    {
      task: 't',
      action: 'create',
      id: 'A',
      name: 'A',
      type: 'character',
      paragraph: { align: 'center' },
    },
    { task: 't', action: 'create', id: 'A', name: 'A', type: 'paragraph', run: {} },
    { task: 't', action: 'create', id: 'A', name: 'A', type: 'paragraph', run: { sizePt: 0 } },
    { task: 't', action: 'create', id: 'A', name: 'A', type: 'paragraph', run: { color: 'red' } },
    { task: 't', action: 'batch', operations: [] },
    { task: 't', action: 'batch', operations: [{ action: 'batch', operations: [] }] },
    { task: 't', action: 'batch', operations: [{ action: 'remove', id: 'x', task: 't' }] },
    { task: 't', action: 'copy', id: 'x', newId: 'y', name: 'z', extra: true },
    { task: 't', action: 'list', limit: 101 },
    { task: 't', action: 'list', start: 0 },
  ]) {
    assert.throws(
      () => parseRequest('styles', bad),
      (err) => err.code === 'invalid-argument',
      JSON.stringify(bad),
    );
  }
});

test('list：默认轻量、customOnly/type/name 过滤与分页（含固定样本）', async () => {
  // 固定样本 paragraph-styles.docx：仅 Chapter 是自定义样式。
  const sampleBytes = await readFile(
    path.join(process.cwd(), 'test/fixtures/documents/paragraph-styles.docx'),
  );
  const env = await setupDoc({ bytes: sampleBytes });
  try {
    const all = await styles(env.task, { task: 't', action: 'list' });
    assert.equal(all.totalStyles, 6);
    assert.equal('docDefaults' in all, false);
    for (const entry of all.styles) {
      assert.equal('paragraph' in entry, false);
      assert.equal('run' in entry, false);
    }
    const custom = await styles(env.task, { task: 't', action: 'list', customOnly: true });
    assert.deepEqual(
      custom.styles.map((entry) => entry.id),
      ['Chapter'],
    );
    assert.equal(custom.totalStyles, 1);
    assert.equal('paragraph' in custom.styles[0], false);
    const paged = await styles(env.task, { task: 't', action: 'list', start: 2, limit: 2 });
    assert.equal(paged.totalStyles, 6);
    assert.equal(paged.styles.length, 2);
    assert.equal(paged.hasMore, true);
    const filtered = await styles(env.task, {
      task: 't',
      action: 'list',
      type: 'character',
      name: '章节',
    });
    assert.deepEqual(
      filtered.styles.map((entry) => entry.id),
      ['ChapterChar'],
    );
  } finally {
    await env.cleanup();
  }

  const env2 = await setupDoc();
  try {
    const custom = await styles(env2.task, { task: 't', action: 'list', customOnly: true });
    assert.deepEqual(
      custom.styles.map((entry) => entry.id),
      ['Chapter', 'Derived', 'ResearchTerm', 'UnusedCustom'],
    );
    assert.equal('docDefaults' in custom, false);
    const byName = await styles(env2.task, { task: 't', action: 'list', name: '章' });
    assert.deepEqual(
      byName.styles.map((entry) => entry.id),
      ['Chapter', 'Derived'],
    );
  } finally {
    await env2.cleanup();
  }
});

test('get：direct/effective/full 粒度与 docDefaults', async () => {
  const env = await setupDoc();
  try {
    const direct = await styles(env.task, {
      task: 't',
      action: 'get',
      id: 'Chapter',
      detail: 'direct',
    });
    assert.equal(direct.style.id, 'Chapter');
    assert.equal(direct.style.name, '章名');
    assert.equal(direct.style.customStyle, true);
    assert.equal(direct.style.paragraph.direct.pageBreakBefore, true);
    assert.equal('effective' in direct.style.paragraph, false);
    assert.equal('docDefaults' in direct, false);
    assert.equal(direct.style.run.direct.color, '#224466');

    const effective = await styles(env.task, {
      task: 't',
      action: 'get',
      id: 'Chapter',
      detail: 'effective',
    });
    assert.equal(effective.style.paragraph.effective.outlineLevel, 1);
    assert.equal(effective.style.paragraph.effective.spacing.beforePt, 12);
    assert.equal(effective.style.paragraph.effective.spacing.afterPt, 6);
    assert.equal('direct' in effective.style.paragraph, false);
    assert.ok(effective.style.paragraph.sources);
    assert.equal(effective.docDefaults.run.fontSizePt, 11);
    assert.equal(effective.docDefaults.paragraph.spacing.afterPt, 6);

    const full = await styles(env.task, {
      task: 't',
      action: 'get',
      id: 'Chapter',
      detail: 'full',
    });
    assert.equal(full.style.paragraph.direct.pageBreakBefore, true);
    assert.equal(full.style.paragraph.effective.outlineLevel, 1);
    assert.ok(full.style.paragraph.sources);
    assert.equal(full.style.run.effective.color, '#224466');
    await assert.rejects(
      () => styles(env.task, { task: 't', action: 'get', id: 'NoSuchStyle' }),
      (err) => err.code === 'style-not-found',
    );
  } finally {
    await env.cleanup();
  }
});

test('usage：直接引用、派生样式、间接引用与位置分页，不把间接冒充实际影响', async () => {
  const env = await setupDoc();
  try {
    const chapter = await styles(env.task, { task: 't', action: 'usage', id: 'Chapter' });
    assert.equal(chapter.id, 'Chapter');
    assert.equal(chapter.directReferences, 2);
    assert.deepEqual(chapter.derivedStyles, ['Derived']);
    assert.equal(chapter.indirectReferences, 1);
    assert.equal(chapter.totalLocations, 3);
    assert.equal(chapter.complete, true);
    assert.deepEqual(
      chapter.locations.map((hit) => hit.path),
      ['/body/p[1]', '/body/p[4]', '/body/p[5]'],
    );
    assert.deepEqual(
      chapter.locations.map((hit) => hit.reference),
      ['direct', 'direct', 'indirect'],
    );
    assert.equal(chapter.locations[0].preview, '第一章 概述');
    assert.equal(chapter.locations[2].styleId, 'Derived');

    const heading = await styles(env.task, { task: 't', action: 'usage', id: 'Heading2' });
    assert.equal(heading.directReferences, 1);
    assert.deepEqual(heading.derivedStyles, ['Chapter', 'Derived']);
    assert.equal(heading.indirectReferences, 3);
    assert.equal(heading.totalLocations, 4);

    const term = await styles(env.task, { task: 't', action: 'usage', id: 'ResearchTerm' });
    assert.equal(term.directReferences, 1);
    assert.equal(term.locations[0].path, '/body/p[6]');
    assert.equal(term.locations[0].kind, 'run');

    const page = await styles(env.task, {
      task: 't',
      action: 'usage',
      id: 'Chapter',
      start: 2,
      limit: 1,
    });
    assert.equal(page.totalLocations, 3);
    assert.equal(page.locations.length, 1);
    assert.equal(page.locations[0].path, '/body/p[4]');
    assert.equal(page.hasMore, true);
    const last = await styles(env.task, {
      task: 't',
      action: 'usage',
      id: 'Chapter',
      start: 3,
      limit: 10,
    });
    assert.equal(last.locations.length, 1);
    assert.equal(last.hasMore, false);

    await assert.rejects(
      () => styles(env.task, { task: 't', action: 'usage', id: 'Missing' }),
      (err) => err.code === 'style-not-found',
    );
  } finally {
    await env.cleanup();
  }
});

test('usage：内容部件缺失时不完整，删除未引用自定义样式也拒绝', async () => {
  const env = await setupDoc({
    rels: [{ id: 'rIdH', type: `${R_NS}/header`, target: 'header1.xml' }],
  });
  try {
    const chapter = await styles(env.task, { task: 't', action: 'usage', id: 'Chapter' });
    assert.equal(chapter.complete, false);
    assert.ok(chapter.warnings.some((warning) => warning.startsWith('content-part-missing:')));
    assert.equal(chapter.directReferences, 2);
    await assert.rejects(
      () =>
        styles(env.task, {
          task: 't',
          action: 'remove',
          id: 'UnusedCustom',
        }),
      (err) => err.code === 'style-references-incomplete',
    );
  } finally {
    await env.cleanup();
  }
});

test('compare：元数据与有效/直接格式字段差异，同一样式无差异', async () => {
  const env = await setupDoc();
  try {
    const same = await styles(env.task, {
      task: 't',
      action: 'compare',
      id: 'Chapter',
      otherId: 'Chapter',
    });
    assert.equal(same.id, 'Chapter');
    assert.equal(same.otherId, 'Chapter');
    assert.deepEqual(same.differences, []);
    const diff = await styles(env.task, {
      task: 't',
      action: 'compare',
      id: 'Heading2',
      otherId: 'Chapter',
    });
    const fields = diff.differences.map((entry) => entry.field);
    assert.ok(fields.includes('name'));
    assert.ok(fields.includes('basedOn'));
    assert.ok(fields.some((field) => field.startsWith('run.')));
    assert.ok(fields.some((field) => field.startsWith('paragraph.')));
    const nameDiff = diff.differences.find((entry) => entry.field === 'name');
    assert.equal(nameDiff.left, '标题 2');
    assert.equal(nameDiff.right, '章名');
    // 派生样式 Chapter 与 Heading2 有效格式存在差异但基于链不同。
    await assert.rejects(
      () =>
        styles(env.task, {
          task: 't',
          action: 'compare',
          id: 'Chapter',
          otherId: 'Missing',
        }),
      (err) => err.code === 'style-not-found',
    );
  } finally {
    await env.cleanup();
  }
});

test('写入工作流：create/copy/update/compare/remove 保留未指定内容与主题', async () => {
  const env = await setupDoc();
  try {
    const beforeXml = await stylesXmlOf(env.workFile);
    assert.ok(beforeXml.includes('w:styleId="Normal"'));
    const created = await styles(env.task, {
      task: 't',
      action: 'batch',
      operations: [
        {
          action: 'create',
          id: 'ThesisTitle',
          name: '论文一级标题',
          type: 'paragraph',
          basedOn: 'Normal',
          next: 'Normal',
          qFormat: true,
          run: { fonts: { eastAsia: '黑体' }, sizePt: 16, bold: true },
          paragraph: {
            align: 'center',
            outlineLevel: 0,
            keepNext: true,
            spacing: { beforePt: 12, afterPt: 6, lineMultiple: 1.5 },
          },
        },
        {
          action: 'create',
          id: 'Term2',
          name: '研究术语二',
          type: 'character',
          run: { italic: true },
        },
      ],
    });
    assert.equal(created.results.length, 2);
    assert.deepEqual(
      created.results.map((entry) => entry.action),
      ['create', 'create'],
    );
    assert.ok(created.results[0].changedFields.length > 0);
    assert.equal(typeof created.results[0].impact.directReferences, 'number');

    const copied = await styles(env.task, {
      task: 't',
      action: 'copy',
      id: 'ThesisTitle',
      newId: 'TitleSnapshot',
      name: '标题副本',
    });
    assert.equal(copied.results[0].action, 'copy');
    assert.equal(copied.results[0].id, 'TitleSnapshot');

    let xml = await stylesXmlOf(env.workFile);
    const titleBefore = styleBlock(xml, 'ThesisTitle');
    assert.ok(titleBefore.includes('w:customStyle="1"'));
    assert.ok(titleBefore.includes('w:rFonts w:eastAsia="黑体"'));
    assert.ok(titleBefore.includes('<w:sz w:val="32"'));
    assert.ok(
      titleBefore.includes('w:spacing w:before="240" w:after="120" w:line="360" w:lineRule="auto"'),
    );
    assert.ok(titleBefore.includes('w:jc w:val="center"'));
    assert.ok(titleBefore.includes('w:outlineLvl w:val="0"'));
    const snapshotBefore = styleBlock(xml, 'TitleSnapshot');
    assert.ok(snapshotBefore.includes('w:customStyle="1"'));
    assert.ok(snapshotBefore.includes('w:basedOn w:val="Normal"'));
    assert.ok(snapshotBefore.includes('<w:sz w:val="32"'));
    assert.equal(snapshotBefore.includes('w:default='), false);
    // 原有样式与主题声明保持。
    assert.equal(xml.includes('w:styleId="Heading2Char"'), true);
    assert.equal(xml.includes('w:color w:val="336699"'), true);

    const updated = await styles(env.task, {
      task: 't',
      action: 'update',
      id: 'ThesisTitle',
      run: { sizePt: 18, color: '#114477' },
    });
    assert.equal(updated.results[0].action, 'update');
    assert.ok(updated.results[0].changedFields.some((field) => field.includes('sizePt')));

    xml = await stylesXmlOf(env.workFile);
    const titleAfter = styleBlock(xml, 'ThesisTitle');
    assert.ok(titleAfter.includes('<w:sz w:val="36"'));
    assert.ok(titleAfter.includes('<w:color w:val="114477"'));
    assert.ok(titleAfter.includes('w:rFonts w:eastAsia="黑体"'));
    assert.ok(
      titleAfter.includes('w:spacing w:before="240" w:after="120" w:line="360" w:lineRule="auto"'),
    );
    const snapshotAfter = styleBlock(xml, 'TitleSnapshot');
    assert.ok(snapshotAfter.includes('<w:sz w:val="32"'));
    assert.equal(snapshotAfter.includes('114477'), false);

    const diff = await styles(env.task, {
      task: 't',
      action: 'compare',
      id: 'ThesisTitle',
      otherId: 'TitleSnapshot',
    });
    assert.ok(diff.differences.length > 0);
    const got = await styles(env.task, {
      task: 't',
      action: 'get',
      id: 'ThesisTitle',
      detail: 'full',
    });
    assert.equal(got.style.name, '论文一级标题');
    assert.equal(got.style.run.effective.fontSizePt, 18);
    assert.equal(got.style.run.effective.color, '#114477');
    assert.equal(got.style.paragraph.effective.outlineLevel, 0);

    const removed = await styles(env.task, { task: 't', action: 'remove', id: 'TitleSnapshot' });
    assert.equal(removed.results[0].action, 'remove');
    xml = await stylesXmlOf(env.workFile);
    assert.equal(xml.includes('w:styleId="TitleSnapshot"'), false);
    assert.ok(xml.includes('w:styleId="ThesisTitle"'));
    await assert.rejects(
      () => styles(env.task, { task: 't', action: 'get', id: 'TitleSnapshot' }),
      (err) => err.code === 'style-not-found',
    );
  } finally {
    await env.cleanup();
  }
});

test('写入保护：内置/默认/引用/派生/循环/悬挂/重复与整批回滚', async () => {
  const env = await setupDoc();
  try {
    const baseline = await sha256File(env.workFile);
    const baselineXml = await stylesXmlOf(env.workFile);

    await assert.rejects(
      () => styles(env.task, { task: 't', action: 'update', id: 'Normal', run: { bold: true } }),
      (err) => err.code === 'style-protected',
    );
    await assert.rejects(
      () => styles(env.task, { task: 't', action: 'update', id: 'Heading2', name: '改名' }),
      (err) => err.code === 'style-protected',
    );
    await assert.rejects(
      () => styles(env.task, { task: 't', action: 'remove', id: 'Heading2' }),
      (err) => err.code === 'style-protected',
    );
    assert.equal(await sha256File(env.workFile), baseline);

    // 被正文引用 / 被派生样式引用的自定义样式不能删除。
    await assert.rejects(
      () => styles(env.task, { task: 't', action: 'remove', id: 'Chapter' }),
      (err) => err.code === 'style-referenced',
    );
    await assert.rejects(
      () => styles(env.task, { task: 't', action: 'remove', id: 'ResearchTerm' }),
      (err) => err.code === 'style-referenced',
    );
    assert.equal(await sha256File(env.workFile), baseline);

    // 整批原子：第一项合法修改，第二项触碰内置样式 → 整批不落盘。
    await assert.rejects(
      () =>
        styles(env.task, {
          task: 't',
          action: 'batch',
          operations: [
            { action: 'update', id: 'ResearchTerm', run: { italic: false } },
            { action: 'update', id: 'Normal', run: { bold: true } },
          ],
        }),
      (err) => err.code === 'style-protected',
    );
    assert.equal(await sha256File(env.workFile), baseline);
    assert.equal(await stylesXmlOf(env.workFile), baselineXml);

    // 重复 ID、内置 ID/名称、悬挂关系、基于循环、循环批处理。
    await assert.rejects(
      () =>
        styles(env.task, {
          task: 't',
          action: 'create',
          id: 'Chapter',
          name: '重复',
          type: 'paragraph',
        }),
      (err) => err.code === 'style-duplicate',
    );
    await assert.rejects(
      () =>
        styles(env.task, {
          task: 't',
          action: 'create',
          id: 'Heading5',
          name: '自定义五级',
          type: 'paragraph',
        }),
      (err) => err.code === 'style-protected',
    );
    await assert.rejects(
      () =>
        styles(env.task, {
          task: 't',
          action: 'create',
          id: 'Bad Id',
          name: '坏 ID',
          type: 'paragraph',
        }),
      (err) => err.code === 'invalid-argument',
    );
    await assert.rejects(
      () =>
        styles(env.task, {
          task: 't',
          action: 'create',
          id: 'Orphan',
          name: '悬挂',
          type: 'paragraph',
          basedOn: 'MissingStyle',
        }),
      (err) => err.code === 'style-dangling',
    );
    await assert.rejects(
      () =>
        styles(env.task, {
          task: 't',
          action: 'batch',
          operations: [
            { action: 'create', id: 'CycleA', name: 'A', type: 'paragraph', basedOn: 'CycleB' },
            { action: 'create', id: 'CycleB', name: 'B', type: 'paragraph', basedOn: 'CycleA' },
          ],
        }),
      (err) => err.code === 'style-cycle',
    );
    await assert.rejects(
      () =>
        styles(env.task, {
          task: 't',
          action: 'update',
          id: 'Chapter',
          basedOn: 'Derived',
        }),
      (err) => err.code === 'style-cycle',
    );
    assert.equal(await sha256File(env.workFile), baseline);

    // 派生样式在被删前阻止基样式删除；同一批先删派生再删基样式可成功。
    const created = await styles(env.task, {
      task: 't',
      action: 'batch',
      operations: [
        { action: 'create', id: 'BaseX', name: '基样式', type: 'paragraph' },
        { action: 'create', id: 'DerivedX', name: '派生样式', type: 'paragraph', basedOn: 'BaseX' },
      ],
    });
    assert.equal(created.results.length, 2);
    await assert.rejects(
      () => styles(env.task, { task: 't', action: 'remove', id: 'BaseX' }),
      (err) => err.code === 'style-referenced',
    );
    const removedPair = await styles(env.task, {
      task: 't',
      action: 'batch',
      operations: [
        { action: 'remove', id: 'DerivedX' },
        { action: 'remove', id: 'BaseX' },
      ],
    });
    assert.deepEqual(
      removedPair.results.map((entry) => entry.action),
      ['remove', 'remove'],
    );
    const xml = await stylesXmlOf(env.workFile);
    assert.equal(xml.includes('w:styleId="BaseX"'), false);
    assert.equal(xml.includes('w:styleId="DerivedX"'), false);

    // 未引用自定义样式可删除；剩余原样式不受影响。
    const removedCustom = await styles(env.task, {
      task: 't',
      action: 'remove',
      id: 'UnusedCustom',
    });
    assert.equal(removedCustom.results[0].changedFields[0], 'removed');
    assert.equal((await stylesXmlOf(env.workFile)).includes('w:styleId="UnusedCustom"'), false);
  } finally {
    await env.cleanup();
  }
});

test('edit/exec 样式保护：底层写结果不能绕过内置/默认样式保护，自定义样式通用写仍可用', async () => {
  const env = await setupDoc();
  try {
    const baseline = await sha256File(env.workFile);
    await assert.rejects(
      () =>
        edit(env.ctx, env.task, [
          { op: 'set', path: '/styles/Normal', props: { color: 'CC0000' } },
        ]),
      (err) => err.code === 'style-protected',
    );
    assert.equal(await sha256File(env.workFile), baseline);
    assert.equal((await stylesXmlOf(env.workFile)).includes('CC0000'), false);

    await assert.rejects(
      () =>
        exec(env.ctx, env.task, {
          task: env.task.taskId,
          verb: 'set',
          args: ['/styles/Normal', '--prop', 'color=CC0000'],
        }),
      (err) => err.code === 'style-protected',
    );
    assert.equal(await sha256File(env.workFile), baseline);

    await assert.rejects(
      () =>
        edit(env.ctx, env.task, [
          { op: 'set', path: '/styles/Heading2', props: { color: 'CC0000' } },
        ]),
      (err) => err.code === 'style-protected',
    );
    assert.equal(await sha256File(env.workFile), baseline);

    // 既有自定义样式通过通用 set 修改仍被允许。
    await edit(env.ctx, env.task, [
      { op: 'set', path: '/styles/Chapter', props: { color: 'CC0000' } },
    ]);
    const xml = await stylesXmlOf(env.workFile);
    assert.ok(styleBlock(xml, 'Chapter').includes('<w:color w:val="CC0000"'));
  } finally {
    await env.cleanup();
  }
});

const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

test('remove：扫描完整 stylesRoot（docDefaults、其他样式与 MC），批内先删引用者可再删目标', async () => {
  const refStyles = `<w:styles xmlns:w="${W_NS}" xmlns:mc="${MC_NS}">
    <w:docDefaults>
      <w:pPrDefault><w:pPr><w:pStyle w:val="DefaultParaRef"/></w:pPr></w:pPrDefault>
      <w:rPrDefault><w:rPr><w:rStyle w:val="DefaultRunRef"/></w:rPr></w:rPrDefault>
    </w:docDefaults>
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="正文"/></w:style>
    <w:style w:type="paragraph" w:customStyle="1" w:styleId="DefaultParaRef"><w:name w:val="默认段落引用"/></w:style>
    <w:style w:type="character" w:customStyle="1" w:styleId="DefaultRunRef"><w:name w:val="默认字符引用"/></w:style>
    <w:style w:type="character" w:customStyle="1" w:styleId="StyleRunRef"><w:name w:val="样式内引用"/></w:style>
    <w:style w:type="character" w:customStyle="1" w:styleId="McRefTarget"><w:name w:val="MC扩展引用"/></w:style>
    <w:style w:type="character" w:customStyle="1" w:styleId="McRootTarget"><w:name w:val="MC根级引用"/></w:style>
    <w:style w:type="paragraph" w:customStyle="1" w:styleId="Holder"><w:name w:val="引用持有者"/>
      <w:rPr><w:rStyle w:val="StyleRunRef"/></w:rPr>
    </w:style>
    <w:style w:type="paragraph" w:customStyle="1" w:styleId="McWrapper"><w:name w:val="MC包装样式"/>
      <w:extLst><w:ext uri="urn:test:mc"><mc:AlternateContent><mc:Choice Requires="w14"><w:rPr><w:rStyle w:val="McRefTarget"/></w:rPr></mc:Choice></mc:AlternateContent></w:ext></w:extLst>
    </w:style>
    <mc:AlternateContent><mc:Choice Requires="w14"><w:style w:type="paragraph" w:styleId="McStyle"><w:name w:val="MC包装定义"/><w:rPr><w:rStyle w:val="McRootTarget"/></w:rPr></w:style></mc:Choice></mc:AlternateContent>
  </w:styles>`;
  const env = await setupDoc({
    stylesXml: refStyles,
    body: '<w:p><w:r><w:t>正文</w:t></w:r></w:p>',
  });
  try {
    for (const id of [
      'DefaultParaRef',
      'DefaultRunRef',
      'StyleRunRef',
      'McRefTarget',
      'McRootTarget',
    ]) {
      await assert.rejects(
        () => styles(env.task, { task: 't', action: 'remove', id }),
        (err) => err.code === 'style-referenced',
        `${id} 被 stylesRoot 内引用时必须拒绝删除`,
      );
    }
    const removed = await styles(env.task, {
      task: 't',
      action: 'batch',
      operations: [
        { action: 'remove', id: 'Holder' },
        { action: 'remove', id: 'StyleRunRef' },
      ],
    });
    assert.deepEqual(
      removed.results.map((entry) => entry.id),
      ['Holder', 'StyleRunRef'],
    );
    const xml = await stylesXmlOf(env.workFile);
    assert.equal(xml.includes('w:styleId="Holder"'), false);
    assert.equal(xml.includes('w:styleId="StyleRunRef"'), false);
  } finally {
    await env.cleanup();
  }
});

test('写入回读：保留扩展文本/注释/CDATA/PI，容忍 CDATA→文本，按完整 stylesRoot 验篡改并回滚', async () => {
  const richStyles = `<w:styles xmlns:w="${W_NS}" xmlns:x="urn:test:x">
    <!--root-comment--><?root-pi root-data?>
    <w:latentStyles w:defLockedState="0"/>
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="正文"/></w:style>
    <w:style w:type="paragraph" w:customStyle="1" w:styleId="Rich"><w:name w:val="富样式"/>
      <w:rPr><w:color w:val="112233"/></w:rPr>
      <w:extLst><w:ext uri="urn:test:ext"><x:payload><!--inner-comment-->ext text<![CDATA[cdata <text>]]><?inner-pi inner-data?></x:payload></w:ext></w:extLst>
    </w:style>
  </w:styles>`;
  const body = '<w:p><w:r><w:t>富文本样式测试</w:t></w:r></w:p>';
  const env = await setupDoc({ stylesXml: richStyles, body });
  try {
    await styles(env.task, {
      task: 't',
      action: 'update',
      id: 'Rich',
      run: { color: '445566' },
    });
    const xml = await stylesXmlOf(env.workFile);
    for (const needle of [
      '<!--root-comment-->',
      '<?root-pi root-data?>',
      '<w:latentStyles',
      '<!--inner-comment-->',
      'ext text',
      '<![CDATA[cdata <text>]]>',
      '<?inner-pi inner-data?>',
      'w:color w:val="445566"',
    ]) {
      assert.ok(xml.includes(needle), `写后应保留：${needle}`);
    }
  } finally {
    await env.cleanup();
  }

  const toleranceEnv = await setupDoc({
    stylesXml: richStyles,
    body,
    cliOptions: {
      mutateItem: (item) => {
        if (item.command !== 'raw-set' || item.part !== '/styles') return item;
        return {
          ...item,
          xml: String(item.xml).replace('<![CDATA[cdata <text>]]>', 'cdata &lt;text&gt;'),
        };
      },
    },
  });
  try {
    await styles(toleranceEnv.task, {
      task: 't',
      action: 'update',
      id: 'Rich',
      run: { color: '556677' },
    });
    const xml = await stylesXmlOf(toleranceEnv.workFile);
    assert.ok(xml.includes('w:color w:val="556677"'));
    assert.ok(xml.includes('cdata &lt;text&gt;'));
  } finally {
    await toleranceEnv.cleanup();
  }

  let mutate = (item) => item;
  const faultEnv = await setupDoc({
    stylesXml: richStyles,
    body,
    cliOptions: { mutateItem: (item) => mutate(item) },
  });
  try {
    const baseline = await sha256File(faultEnv.workFile);
    const faults = [
      (item) => ({ ...item, xml: String(item.xml).replace('<!--inner-comment-->', '') }),
      (item) => ({ ...item, xml: String(item.xml).replace('ext text', '') }),
      (item) => ({ ...item, xml: String(item.xml).replace('<?inner-pi inner-data?>', '') }),
      (item) => ({
        ...item,
        action: 'append',
        xpath: '/w:styles',
        xml: item.xml,
      }),
      (item) => ({
        ...item,
        action: 'append',
        xpath: '/w:styles',
        xml: '<w:latentStyles w:defLockedState="0"/>',
      }),
    ];
    for (const fault of faults) {
      mutate = fault;
      await assert.rejects(
        () =>
          styles(faultEnv.task, {
            task: 't',
            action: 'update',
            id: 'Rich',
            run: { color: '667788' },
          }),
        (err) => err.code === 'write-unverified',
      );
      assert.equal(await sha256File(faultEnv.workFile), baseline);
    }
  } finally {
    await faultEnv.cleanup();
  }
});

test('update：自定义样式改名为内置名称被拒绝，不落盘', async () => {
  const env = await setupDoc();
  try {
    const baseline = await sha256File(env.workFile);
    for (const name of ['Heading 1', '标题 1']) {
      await assert.rejects(
        () => styles(env.task, { task: 't', action: 'update', id: 'Chapter', name }),
        (err) => err.code === 'style-protected',
      );
    }
    assert.equal(await sha256File(env.workFile), baseline);
    const xml = await stylesXmlOf(env.workFile);
    assert.ok(styleBlock(xml, 'Chapter').includes('w:val="章名"'));
  } finally {
    await env.cleanup();
  }
});

test('usage：sdt 同路径、MC、文本框与表格包装不误给路径并标不完整', async () => {
  const cases = [
    {
      name: 'sdt',
      body:
        `<w:p><w:pPr><w:pStyle w:val="Chapter"/></w:pPr><w:r><w:t>直接</w:t></w:r></w:p>` +
        `<w:sdt><w:sdtContent><w:p><w:pPr><w:pStyle w:val="Chapter"/></w:pPr><w:r><w:t>控件</w:t></w:r></w:p></w:sdtContent></w:sdt>`,
      id: 'Chapter',
      warning: 'content-partial:ambiguous-path:/body/p[1]',
      preview: '直接',
    },
    {
      name: 'mc',
      body:
        `<w:p><w:r><w:t>普通</w:t></w:r></w:p>` +
        `<mc:AlternateContent xmlns:mc="${MC_NS}"><mc:Choice Requires="w14"><w:p><w:pPr><w:pStyle w:val="Chapter"/></w:pPr><w:r><w:t>替代内容</w:t></w:r></w:p></mc:Choice><mc:Fallback><w:p><w:r><w:t>回退</w:t></w:r></w:p></mc:Fallback></mc:AlternateContent>`,
      id: 'Chapter',
      warning: 'content-partial:alternate-content',
      preview: '替代内容',
    },
    {
      name: 'textbox',
      body:
        `<w:p><w:r><w:drawing><w:txbxContent><w:p><w:pPr><w:pStyle w:val="Chapter"/></w:pPr>` +
        `<w:r><w:rPr><w:rStyle w:val="ResearchTerm"/></w:rPr><w:t>文本框内容</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p>`,
      id: 'Chapter',
      warning: 'content-partial:textbox',
      preview: '文本框内容',
    },
    {
      name: 'table-wrapper',
      body:
        `<w:tbl><w:tr><w:sdt><w:sdtContent><w:tc><w:p><w:pPr><w:pStyle w:val="Chapter"/></w:pPr>` +
        `<w:r><w:t>包装单元格</w:t></w:r></w:p></w:tc></w:sdtContent></w:sdt></w:tr></w:tbl>`,
      id: 'Chapter',
      warning: 'content-partial:table-wrapper',
      preview: '包装单元格',
    },
  ];
  for (const entry of cases) {
    const env = await setupDoc({ body: entry.body });
    try {
      const usage = await styles(env.task, {
        task: 't',
        action: 'usage',
        id: entry.id,
      });
      assert.equal(usage.complete, false, `${entry.name} 必须标记为不完整`);
      assert.ok(usage.directReferences >= 1, `${entry.name} 不得漏扫引用`);
      assert.ok(
        usage.warnings.includes(entry.warning),
        `${entry.name} 应给出对应 partial 警告：${JSON.stringify(usage.warnings)}`,
      );
      for (const location of usage.locations) {
        assert.equal(location.path, undefined, `${entry.name} 不能唯一定位时不得给出路径`);
      }
      assert.equal(usage.locations[0].preview, entry.preview);
    } finally {
      await env.cleanup();
    }
  }

  const env = await setupDoc({
    body:
      '<w:p><w:r><w:drawing><w:txbxContent><w:p><w:pPr><w:pStyle w:val="Chapter"/></w:pPr>' +
      '<w:r><w:rPr><w:rStyle w:val="ResearchTerm"/></w:rPr><w:t>文本框内容</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p>',
  });
  try {
    const term = await styles(env.task, { task: 't', action: 'usage', id: 'ResearchTerm' });
    assert.equal(term.directReferences, 1);
    assert.equal(term.complete, false);
    assert.equal(term.locations[0].path, undefined);
    assert.equal(term.locations[0].kind, 'run');
  } finally {
    await env.cleanup();
  }
});

test('edit/exec 样式保护：禁止删样式/改 ID/变受保护身份/重复定义，允许新建内建样式', async () => {
  const env = await setupDoc();
  try {
    const baseline = await sha256File(env.workFile);
    await assert.rejects(
      () => edit(env.ctx, env.task, [{ op: 'remove', path: '/styles/Chapter' }]),
      (err) => err.code === 'style-protected',
    );
    assert.equal(await sha256File(env.workFile), baseline);
    await assert.rejects(
      () =>
        exec(env.ctx, env.task, {
          task: env.task.taskId,
          verb: 'remove',
          args: ['/styles/Chapter'],
        }),
      (err) => err.code === 'style-protected',
    );
    assert.equal(await sha256File(env.workFile), baseline);

    const baseXml = await stylesXmlOf(env.workFile);
    const chapter = styleBlock(baseXml, 'Chapter');
    const before = await snapshotStyleGuard(env.workFile);
    const guardCases = [
      ['删除样式', baseXml.replace(chapter, '')],
      ['更改样式 ID', baseXml.replace('w:styleId="Chapter"', 'w:styleId="ChapterRenamed"')],
      ['改为内置名称', baseXml.replace('<w:name w:val="章名"/>', '<w:name w:val="Heading 1"/>')],
      [
        '改为默认样式',
        baseXml.replace(
          '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Chapter">',
          '<w:style w:type="paragraph" w:customStyle="1" w:default="1" w:styleId="Chapter">',
        ),
      ],
      ['重复定义', baseXml.replace('</w:styles>', `${chapter}</w:styles>`)],
    ];
    for (const [label, stylesXml] of guardCases) {
      const tmp = await setupDoc({
        stylesXml,
        body: '<w:p><w:r><w:t>守卫测试</w:t></w:r></w:p>',
      });
      try {
        const after = await snapshotStyleGuard(tmp.workFile);
        assert.throws(
          () => enforceStyleGuard(before, after, '编辑'),
          (err) => err.code === 'style-protected',
          `${label} 应被守卫拒绝`,
        );
      } finally {
        await tmp.cleanup();
      }
    }

    const added = await setupDoc({
      stylesXml: baseXml.replace(
        '</w:styles>',
        '<w:style w:type="paragraph" w:styleId="Heading9"><w:name w:val="heading 9"/></w:style></w:styles>',
      ),
      body: '<w:p><w:r><w:t>新增内建样式</w:t></w:r></w:p>',
    });
    try {
      const after = await snapshotStyleGuard(added.workFile);
      assert.doesNotThrow(() => enforceStyleGuard(before, after, '编辑'));
    } finally {
      await added.cleanup();
    }

    await edit(env.ctx, env.task, [
      { op: 'set', path: '/styles/Chapter', props: { color: 'CC0000' } },
    ]);
    assert.ok(styleBlock(await stylesXmlOf(env.workFile), 'Chapter').includes('CC0000'));
  } finally {
    await env.cleanup();
  }
});
