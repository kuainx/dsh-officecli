// 第三点五阶段：结构化样式目录、段落 w:pPr 继承与标题识别（离线动态 DOCX）。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { read } from '../lib/src/core/read.js';
import { indexDocx } from '../lib/src/core/docx/index.js';
import { parseRequest, REQUEST_SCHEMAS } from '../lib/src/core/requests.js';
import { buildDocx, partXml, R_NS, W_NS } from './fixtures/docx.mjs';

const STYLES = `<w:styles xmlns:w="${W_NS}">
  <w:docDefaults>
    <w:pPrDefault><w:pPr><w:widowControl/><w:spacing w:after="120" w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault>
    <w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="正文"/><w:qFormat/>
    <w:pPr><w:ind w:firstLineChars="200"/><w:jc w:val="both"/></w:pPr>
    <w:rPr><w:sz w:val="22"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="2"><w:name w:val="标题 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:link w:val="LinkOnly"/><w:qFormat/>
    <w:pPr><w:outlineLvl w:val="1"/><w:keepNext/><w:spacing w:before="240"/><w:tabs><w:tab w:val="right" w:pos="720"/></w:tabs></w:pPr>
    <w:rPr><w:b/><w:color w:val="336699"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="1"><w:name w:val="普通样式"/><w:basedOn w:val="Normal"/></w:style>
  <w:style w:type="character" w:styleId="CharLink"><w:name w:val="关联字符"/><w:link w:val="2"/><w:rPr><w:i/></w:rPr></w:style>
  <w:style w:type="table" w:styleId="TableStyle"><w:name w:val="表格样式"/></w:style>
  <w:style w:type="numbering" w:styleId="NumStyle"><w:name w:val="编号样式"/></w:style>
  <w:style w:type="paragraph" w:styleId="Mid"><w:name w:val="中间"/><w:basedOn w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="3"><w:name w:val="终"/><w:basedOn w:val="Mid"/></w:style>
  <w:style w:type="paragraph" w:styleId="NameHeading"><w:name w:val="标题 4"/><w:basedOn w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="5"><w:name w:val="我的标题"/><w:basedOn w:val="NameHeading"/><w:rPr><w:color w:val="00AA00"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="HeaderOnly"><w:name w:val="页眉专用"/></w:style>
  <w:style w:type="paragraph" w:styleId="CommentOnly"><w:name w:val="批注专用"/></w:style>
  <w:style w:type="paragraph" w:styleId="Unused"><w:name w:val="未用"/></w:style>
  <w:style w:type="character" w:styleId="LinkOnly"><w:name w:val="Link Only"/><w:link w:val="2"/><w:rPr><w:u w:val="single"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Unused"><w:name w:val="重复未用"/></w:style>
</w:styles>`;

const BODY = [
  '<w:p><w:pPr><w:pStyle w:val="2"/></w:pPr><w:r><w:t>p1</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>p2</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:pStyle w:val="5"/></w:pPr><w:r><w:t>p3</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:pStyle w:val="3"/></w:pPr><w:r><w:t>p4</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:pStyle w:val="2"/><w:outlineLvl w:val="9"/></w:pPr><w:r><w:t>p5</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:pStyle w:val="2"/><w:outlineLvl w:val="2"/></w:pPr><w:r><w:t>p6</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:pStyle w:val="2"/><w:keepNext w:val="0"/><w:tabs><w:tab w:val="clear" w:pos="720"/><w:tab w:val="left" w:pos="360"/></w:tabs><w:spacing w:line="400" w:lineRule="exact"/><w:jc w:val="left"/><w:ind w:leftChars="150" w:rightChars="50" w:firstLineChars="300"/><w:pageBreakBefore/><w:pBdr><w:top w:val="single" w:sz="16" w:color="FF0000"/></w:pBdr><w:shd w:val="solid" w:fill="AABBCC"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>p7</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:rPr><w:rStyle w:val="CharLink"/></w:rPr><w:t>p8</w:t></w:r></w:p>',
  '<w:p xmlns:x="urn:example"><w:pPr><x:pStyle x:val="Unused"/></w:pPr><w:r><w:t>p9</w:t></w:r></w:p>',
  '<w:tbl><w:tblPr><w:tblStyle w:val="TableStyle"/></w:tblPr><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
].join('');

async function buildCustomDocx() {
  const header = partXml(
    '<w:p><w:pPr><w:pStyle w:val="HeaderOnly"/></w:pPr><w:r><w:t>header</w:t></w:r></w:p>',
    'hdr',
  );
  const comments = partXml(
    '<w:p><w:pPr><w:pStyle w:val="CommentOnly"/></w:pPr><w:r><w:t>comment</w:t></w:r></w:p>',
    'comments',
  );
  return await buildDocx({
    body: BODY,
    rels: [
      { id: 'rIdS', type: `${R_NS}/styles`, target: 'styles.xml' },
      { id: 'rIdH', type: `${R_NS}/header`, target: 'header1.xml' },
      { id: 'rIdC', type: `${R_NS}/comments`, target: 'comments.xml' },
    ],
    parts: {
      'word/styles.xml': STYLES,
      'word/header1.xml': header,
      'word/comments.xml': comments,
    },
  });
}

async function setup(bytes, format = 'docx') {
  const root = await mkdtemp(path.join(os.tmpdir(), 'dsh-para-styles-'));
  const workFile = path.join(root, 'draft.docx');
  await writeFile(workFile, bytes);
  const task = { source: { format }, workFile };
  return {
    root,
    task,
    cleanup: async () => {
      await rm(root, { recursive: true, force: true });
    },
  };
}

test('样式目录：元数据、inUse 直接/默认/间接、link 防反向与按需格式', async () => {
  const env = await setup(await buildCustomDocx());
  try {
    const catalog = await read(env.task, { scope: 'styles' });
    assert.equal(catalog.totalStyles, 14);
    assert.equal(catalog.resolution, 'partial');
    assert.ok(catalog.warnings.includes('style-duplicate:Unused'));
    const byId = Object.fromEntries(catalog.styles.map((style) => [style.id, style]));
    assert.equal(byId.Normal.name, '正文');
    assert.equal(byId.Normal.isDefault, true);
    assert.equal(byId.Normal.qFormat, true);
    assert.equal(byId.Normal.customStyle, false);
    assert.deepEqual(byId.Normal.inUse, { direct: false, default: true, indirect: false });
    assert.equal(byId.Normal.resolution, 'complete');
    assert.equal('warnings' in byId.Normal, false);

    assert.equal(byId['2'].name, '标题 2');
    assert.equal(byId['2'].basedOn, 'Normal');
    assert.equal(byId['2'].next, 'Normal');
    assert.equal(byId['2'].link, 'LinkOnly');
    assert.equal(byId['2'].qFormat, true);
    assert.equal(byId['2'].customStyle, false);
    assert.deepEqual(byId['2'].inUse, { direct: true, default: false, indirect: false });
    assert.equal(byId['2'].paragraph.effective.outlineLevel, 1);
    assert.equal(byId['2'].paragraph.effective.keepNext, true);
    assert.deepEqual(byId['2'].paragraph.effective.tabs, [{ positionPt: 36, alignment: 'right' }]);
    assert.equal(byId['2'].paragraph.effective.spacing.beforePt, 12);
    assert.equal(byId['2'].paragraph.effective.spacing.afterPt, undefined);
    assert.equal(byId['2'].paragraph.effective.indent.firstLineChars, 2);
    assert.deepEqual(byId['2'].paragraph.sources.outlineLevel, {
      kind: 'paragraphStyle',
      styleId: '2',
    });
    assert.deepEqual(byId['2'].run.direct, { bold: true, color: '#336699' });
    assert.equal(byId['2'].run.effective.bold, true);
    assert.equal(byId['2'].run.effective.fontSizePt, 11);
    assert.deepEqual(byId['2'].run.sources.fontSizePt, {
      kind: 'paragraphStyle',
      styleId: 'Normal',
    });

    assert.equal(byId['5'].customStyle, true);
    assert.equal('direct' in byId['5'].paragraph, false);
    assert.equal(byId['5'].paragraph.effective.indent.firstLineChars, 2);
    assert.equal(byId['5'].run.effective.color, '#00AA00');

    assert.deepEqual(byId.Mid.inUse, { direct: false, default: false, indirect: true });
    assert.deepEqual(byId['3'].inUse, { direct: true, default: false, indirect: false });
    assert.deepEqual(byId.NameHeading.inUse, { direct: false, default: false, indirect: true });
    assert.deepEqual(byId.LinkOnly.inUse, { direct: false, default: false, indirect: true });
    assert.deepEqual(byId.CharLink.inUse, { direct: true, default: false, indirect: false });
    assert.deepEqual(byId.HeaderOnly.inUse, { direct: true, default: false, indirect: false });
    assert.deepEqual(byId.CommentOnly.inUse, { direct: true, default: false, indirect: false });
    assert.deepEqual(byId.TableStyle.inUse, { direct: true, default: false, indirect: false });
    assert.equal(byId.TableStyle.type, 'table');
    assert.equal('paragraph' in byId.TableStyle, false);
    assert.equal('run' in byId.TableStyle, false);
    assert.equal(byId.NumStyle.type, 'numbering');
    assert.deepEqual(byId.NumStyle.inUse, { direct: false, default: false, indirect: false });
    assert.deepEqual(byId.Unused.inUse, { direct: false, default: false, indirect: false });
    assert.equal(byId.Unused.name, '未用');
    assert.equal(byId.Unused.resolution, 'partial');
    assert.deepEqual(byId.Unused.warnings, ['style-duplicate:Unused']);

    assert.deepEqual(catalog.docDefaults.paragraph, {
      spacing: { afterPt: 6, line: 360, lineRule: 'auto', lineMultiple: 1.5 },
      widowControl: true,
    });
    assert.deepEqual(catalog.docDefaults.run, { fonts: { ascii: 'Arial' }, fontSizePt: 11 });

    const light = await read(env.task, { scope: 'styles', includeFormatting: false });
    assert.equal('docDefaults' in light, false);
    for (const style of light.styles) {
      assert.equal('paragraph' in style, false);
      assert.equal('run' in style, false);
    }
    assert.equal(Object.fromEntries(light.styles.map((s) => [s.id, s])).Normal.qFormat, true);

    const page = await read(env.task, {
      scope: 'styles',
      styleType: 'paragraph',
      start: 2,
      limit: 3,
      includeFormatting: false,
    });
    assert.equal(page.totalStyles, 10);
    assert.equal(page.hasMore, true);
    assert.deepEqual(
      page.styles.map((style) => style.id),
      ['2', '1', 'Mid'],
    );
    const beyond = await read(env.task, {
      scope: 'styles',
      styleType: 'paragraph',
      start: 100,
      limit: 1,
      includeFormatting: false,
    });
    assert.equal(beyond.totalStyles, 10);
    assert.equal(beyond.hasMore, false);
    assert.deepEqual(beyond.styles, []);

    const byName = await read(env.task, {
      scope: 'styles',
      styleName: 'LINK',
      includeFormatting: false,
    });
    assert.equal(byName.totalStyles, 1);
    assert.deepEqual(
      byName.styles.map((style) => style.id),
      ['LinkOnly'],
    );
    const exact = await read(env.task, {
      scope: 'styles',
      styleId: 'Normal',
      includeFormatting: false,
    });
    assert.equal(exact.totalStyles, 1);
    assert.equal(exact.styles[0].name, '正文');
    const missing = await read(env.task, {
      scope: 'styles',
      styleId: 'missing',
      includeFormatting: false,
    });
    assert.equal(missing.totalStyles, 0);
    assert.deepEqual(missing.styles, []);
    assert.equal(missing.hasMore, false);
  } finally {
    await env.cleanup();
  }
});

test('段落继承：direct/effective/full、逐字段来源、标题优先级与 compact', async () => {
  const env = await setup(await buildCustomDocx());
  try {
    const outline = await read(env.task, { scope: 'outline' });
    assert.deepEqual(
      outline.headings.map((heading) => heading.level),
      [2, 4, 3, 2],
    );
    assert.deepEqual(
      outline.headings.map((heading) => heading.text),
      ['p1', 'p3', 'p6', 'p7'],
    );

    const full = await read(env.task, { scope: 'content', paragraphDetail: 'full' });
    assert.deepEqual(
      full.blocks.slice(0, 9).map((block) => block.headingLevel),
      [2, undefined, 4, undefined, undefined, 3, 2, undefined, undefined],
    );

    const first = full.blocks[0].paragraphFormat;
    assert.deepEqual(first.direct, {});
    assert.equal(first.resolution, 'complete');
    assert.equal(first.effective.align, 'both');
    assert.equal(first.effective.outlineLevel, 1);
    assert.equal(first.effective.keepNext, true);
    assert.equal(first.effective.widowControl, true);
    assert.equal(first.effective.spacing.beforePt, 12);
    assert.equal(first.effective.spacing.afterPt, 6);
    assert.equal(first.effective.spacing.line, 360);
    assert.equal(first.effective.spacing.lineRule, 'auto');
    assert.equal(first.effective.spacing.lineMultiple, 1.5);
    assert.equal(first.effective.indent.firstLineChars, 2);
    assert.deepEqual(first.effective.tabs, [{ positionPt: 36, alignment: 'right' }]);
    assert.deepEqual(first.sources.align, { kind: 'paragraphStyle', styleId: 'Normal' });
    assert.deepEqual(first.sources.outlineLevel, { kind: 'paragraphStyle', styleId: '2' });
    assert.deepEqual(first.sources.keepNext, { kind: 'paragraphStyle', styleId: '2' });
    assert.deepEqual(first.sources.widowControl, { kind: 'documentDefaults' });
    assert.deepEqual(first.sources.spacing.afterPt, { kind: 'documentDefaults' });
    assert.deepEqual(first.sources.spacing.beforePt, { kind: 'paragraphStyle', styleId: '2' });
    assert.deepEqual(first.sources.indent.firstLineChars, {
      kind: 'paragraphStyle',
      styleId: 'Normal',
    });
    assert.deepEqual(first.sources.tabs, [
      { positionPt: 36, source: { kind: 'paragraphStyle', styleId: '2' } },
    ]);

    const bodyOff = full.blocks[4].paragraphFormat;
    assert.equal(bodyOff.effective.outlineLevel, 9);
    assert.equal(bodyOff.direct.outlineLevel, 9);
    assert.equal(full.blocks[4].headingLevel, undefined);
    const directLevel = full.blocks[5].paragraphFormat;
    assert.equal(directLevel.effective.outlineLevel, 2);
    assert.equal(directLevel.direct.outlineLevel, 2);
    assert.equal(full.blocks[5].headingLevel, 3);

    const overridden = full.blocks[6].paragraphFormat;
    assert.equal(overridden.effective.align, 'left');
    assert.equal(overridden.effective.keepNext, false);
    assert.equal(overridden.effective.pageBreakBefore, true);
    assert.equal(overridden.effective.outlineLevel, 1);
    assert.deepEqual(overridden.effective.tabs, [{ positionPt: 18, alignment: 'left' }]);
    assert.equal(overridden.effective.spacing.beforePt, 12);
    assert.equal(overridden.effective.spacing.afterPt, 6);
    assert.equal(overridden.effective.spacing.line, 400);
    assert.equal(overridden.effective.spacing.lineRule, 'exact');
    assert.equal(overridden.effective.spacing.linePt, 20);
    assert.equal(overridden.effective.spacing.lineMultiple, undefined);
    assert.equal(overridden.effective.indent.leftChars, 1.5);
    assert.equal(overridden.effective.indent.rightChars, 0.5);
    assert.equal(overridden.effective.indent.firstLineChars, 3);
    assert.equal(overridden.effective.widowControl, true);
    assert.deepEqual(overridden.effective.numbering, { numId: 3, ilvl: 1 });
    assert.deepEqual(overridden.direct.numbering, { numId: 3, ilvl: 1 });
    assert.equal(overridden.resolution, 'partial');
    assert.ok(overridden.warnings.includes('numbering-not-resolved'));
    assert.deepEqual(overridden.effective.borders, {
      top: { val: 'single', sizePt: 2, color: '#FF0000' },
    });
    assert.deepEqual(overridden.effective.shading, {
      pattern: 'solid',
      fill: '#AABBCC',
    });
    assert.deepEqual(overridden.direct.tabs, [
      { positionPt: 36, alignment: 'clear' },
      { positionPt: 18, alignment: 'left' },
    ]);
    assert.equal(overridden.direct.spacing.linePt, 20);
    assert.deepEqual(overridden.sources.keepNext, { kind: 'direct' });
    assert.deepEqual(overridden.sources.align, { kind: 'direct' });
    assert.deepEqual(overridden.sources.pageBreakBefore, { kind: 'direct' });
    assert.deepEqual(overridden.sources.spacing.line, { kind: 'direct' });
    assert.deepEqual(overridden.sources.spacing.linePt, { kind: 'direct' });
    assert.deepEqual(overridden.sources.numbering, {
      numId: { kind: 'direct' },
      ilvl: { kind: 'direct' },
    });
    assert.deepEqual(overridden.sources.borders.top, { kind: 'direct' });
    assert.deepEqual(overridden.sources.shading, {
      pattern: { kind: 'direct' },
      fill: { kind: 'direct' },
    });
    assert.deepEqual(overridden.sources.tabs, [{ positionPt: 18, source: { kind: 'direct' } }]);

    const effectiveOnly = await read(env.task, {
      scope: 'content',
      paragraphDetail: 'effective',
      start: 1,
      limit: 1,
    });
    const effectiveFormat = effectiveOnly.blocks[0].paragraphFormat;
    assert.deepEqual(Object.keys(effectiveFormat).sort(), ['effective', 'resolution']);
    assert.equal(effectiveFormat.resolution, 'complete');

    const directOnly = await read(env.task, {
      scope: 'content',
      paragraphDetail: 'direct',
      start: 7,
      limit: 1,
    });
    const directFormat = directOnly.blocks[0].paragraphFormat;
    assert.deepEqual(Object.keys(directFormat), ['direct']);
    assert.equal(directFormat.direct.spacing.linePt, 20);

    const noParagraphDetail = await read(env.task, {
      scope: 'content',
      formatDetail: 'full',
      start: 1,
      limit: 1,
    });
    assert.equal('paragraphFormat' in noParagraphDetail.blocks[0], false);

    const formattingOff = await read(env.task, {
      scope: 'content',
      paragraphDetail: 'full',
      includeFormatting: false,
      start: 1,
      limit: 6,
    });
    assert.equal('paragraphFormat' in formattingOff.blocks[0], false);
    assert.equal(formattingOff.blocks[0].headingLevel, 2);
    assert.equal(formattingOff.blocks[4].headingLevel, undefined);
    assert.equal(formattingOff.blocks[5].headingLevel, 3);

    const compact = await read(env.task, { scope: 'content', view: 'compact' });
    assert.deepEqual(
      compact.blocks.slice(0, 9).map((block) => block.headingLevel),
      [2, undefined, 4, undefined, undefined, 3, 2, undefined, undefined],
    );
    assert.ok(compact.blocks[0].styleHints.includes('bold'));
    assert.equal('paragraphFormat' in compact.blocks[0], false);
  } finally {
    await env.cleanup();
  }
});

test('query 标题覆盖/清除与段落格式，includeFormatting:false 优先', async () => {
  const bytes = await buildCustomDocx();
  const env = await setup(bytes);
  try {
    const makeResults = () => [
      { path: '/body/p[5]', type: 'paragraph', text: 'p5', headingLevel: 1 },
      { path: '/body/p[6]', type: 'paragraph', text: 'p6', headingLevel: 1 },
      { path: '/body/p[1]', type: 'paragraph', text: 'p1' },
    ];
    env.task.cli = {
      runCommand: async () => ({
        exitCode: 0,
        data: { matches: 3, results: makeResults() },
        warnings: [],
        items: [],
      }),
    };
    const query = await read(env.task, {
      scope: 'query',
      selector: 'p:contains("p")',
      paragraphDetail: 'full',
    });
    assert.equal(query.matches, 3);
    assert.equal('headingLevel' in query.results[0], false);
    assert.equal(query.results[0].paragraphFormat.effective.outlineLevel, 9);
    assert.deepEqual(query.results[0].paragraphFormat.sources.outlineLevel, {
      kind: 'direct',
    });
    assert.equal(query.results[1].headingLevel, 3);
    assert.equal(query.results[1].paragraphFormat.direct.outlineLevel, 2);
    assert.equal(query.results[2].headingLevel, 2);
    assert.equal(query.results[2].paragraphFormat.effective.outlineLevel, 1);

    const off = await read(env.task, {
      scope: 'query',
      selector: 'p:contains("p")',
      paragraphDetail: 'full',
      includeFormatting: false,
    });
    assert.equal('paragraphFormat' in off.results[0], false);
    assert.equal('headingLevel' in off.results[0], false);
    assert.equal(off.results[1].headingLevel, 3);
    assert.equal(off.results[2].headingLevel, 2);
  } finally {
    await env.cleanup();
  }
});

test('段落/样式范围校验与缺失样式降级', async () => {
  const env = await setup(await buildCustomDocx());
  try {
    await assert.rejects(
      read(env.task, { scope: 'outline', paragraphDetail: 'full' }),
      (error) => error.code === 'unsupported-scope' && /paragraphDetail/.test(error.message),
    );
    await assert.rejects(
      read(env.task, { scope: 'styles', paragraphDetail: 'full' }),
      (error) => error.code === 'unsupported-scope' && /paragraphDetail/.test(error.message),
    );
    await assert.rejects(
      read(env.task, { scope: 'content', view: 'compact', paragraphDetail: 'effective' }),
      (error) => error.code === 'invalid-argument' && /paragraphDetail/.test(error.message),
    );
    await assert.rejects(
      read(env.task, { scope: 'styles', view: 'compact' }),
      (error) => error.code === 'unsupported-scope' && /compact/.test(error.message),
    );
    const outline = await read(env.task, {
      scope: 'outline',
      paragraphDetail: 'full',
      includeFormatting: false,
    });
    assert.deepEqual(
      outline.headings.map((heading) => heading.level),
      [2, 4, 3, 2],
    );

    const pptxTask = {
      source: { format: 'pptx' },
      workFile: env.task.workFile,
      cli: { runCommand: async () => ({ data: {} }) },
    };
    await assert.rejects(
      read(pptxTask, { scope: 'content', paragraphDetail: 'direct' }),
      (error) => error.code === 'unsupported-format' && /DOCX/.test(error.message),
    );
    await assert.rejects(
      read(pptxTask, { scope: 'styles' }),
      (error) => error.code === 'unsupported-scope' && /DOCX/.test(error.message),
    );
  } finally {
    await env.cleanup();
  }

  const noStyles = await setup(await buildDocx({ body: '<w:p><w:r><w:t>plain</w:t></w:r></w:p>' }));
  try {
    const catalog = await read(noStyles.task, { scope: 'styles' });
    assert.equal(catalog.totalStyles, 0);
    assert.deepEqual(catalog.styles, []);
    assert.equal(catalog.resolution, 'partial');
    assert.ok(catalog.warnings.includes('styles-part-missing'));
    assert.equal('docDefaults' in catalog, false);
  } finally {
    await noStyles.cleanup();
  }
});

test('read 请求 schema/解析支持 paragraphDetail 与样式过滤', () => {
  const properties = REQUEST_SCHEMAS.read.properties;
  assert.ok(properties.scope.enum.includes('styles'));
  assert.deepEqual(properties.paragraphDetail.enum, ['direct', 'effective', 'full']);
  assert.deepEqual(properties.styleType.enum, ['paragraph', 'character', 'table', 'numbering']);
  const parsed = parseRequest('read', {
    task: 't',
    scope: 'styles',
    styleId: 'S',
    styleType: 'paragraph',
    styleName: '标',
    paragraphDetail: 'full',
  });
  assert.equal(parsed.scope, 'styles');
  assert.equal(parsed.styleId, 'S');
  assert.equal(parsed.styleType, 'paragraph');
  assert.equal(parsed.styleName, '标');
  assert.equal(parsed.paragraphDetail, 'full');
  assert.throws(
    () => parseRequest('read', { task: 't', paragraphDetail: 'basic' }),
    (error) => error.code === 'invalid-argument' && /paragraphDetail/.test(error.message),
  );
  assert.throws(
    () => parseRequest('read', { task: 't', styleType: 'other' }),
    (error) => error.code === 'invalid-argument' && /styleType/.test(error.message),
  );
});

test('歧义路径：query 不把同名段落格式填给首项，paragraphDetail node 拒绝', async () => {
  const body = [
    '<w:p><w:pPr><w:pStyle w:val="2"/></w:pPr><w:r><w:t>outer</w:t></w:r></w:p>',
    '<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:pPr><w:pStyle w:val="2"/></w:pPr><w:r><w:t>inner</w:t></w:r></w:p></w:sdtContent></w:sdt>',
    '<w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>unique</w:t></w:r></w:p>',
  ].join('');
  const env = await setup(
    await buildDocx({
      body,
      rels: [{ id: 'rIdS', type: `${R_NS}/styles`, target: 'styles.xml' }],
      parts: { 'word/styles.xml': STYLES },
    }),
  );
  try {
    env.task.cli = {
      runCommand: async () => ({
        exitCode: 0,
        data: {
          matches: 3,
          results: [
            { path: '/body/p[1]', type: 'paragraph', text: 'outer', headingLevel: 9 },
            { path: '/body/p[1]', type: 'paragraph', text: 'inner', headingLevel: 9 },
            { path: '/body/p[2]', type: 'paragraph', text: 'unique', headingLevel: 7 },
          ],
        },
        warnings: [],
        items: [],
      }),
    };
    const query = await read(env.task, {
      scope: 'query',
      selector: 'p:contains("p")',
      paragraphDetail: 'effective',
    });
    for (const result of query.results.slice(0, 2)) {
      assert.equal(result.path, '/body/p[1]');
      assert.equal(result.headingLevel, 9);
      assert.equal('segments' in result, false);
      assert.equal('annotatedPreview' in result, false);
      assert.equal('paragraphFormat' in result, false);
    }
    const unique = query.results[2];
    assert.equal(unique.path, '/body/p[2]');
    assert.equal('headingLevel' in unique, false);
    assert.equal(unique.segments[0].text, 'unique');
    assert.equal(unique.paragraphFormat.resolution, 'complete');

    await assert.rejects(
      read(env.task, {
        scope: 'node',
        path: '/body/p[1]',
        paragraphDetail: 'effective',
      }),
      (error) => error.code === 'ambiguous-path' && /body\/p\[1\]/.test(error.message),
    );
    const node = await read(env.task, { scope: 'node', path: '/body/p[1]' });
    assert.equal(node.blocks[0].segments[0].text, 'outer');
  } finally {
    await env.cleanup();
  }
});

test('段落格式惰性：indexDocx 不提前解析，访问段落属性时才计算', async () => {
  const body = Array.from(
    { length: 4 },
    (_, index) =>
      `<w:p><w:pPr><w:pStyle w:val="2"/></w:pPr><w:r><w:t>p${index + 1}</w:t></w:r></w:p>`,
  ).join('');
  const env = await setup(
    await buildDocx({
      body,
      rels: [{ id: 'rIdS', type: `${R_NS}/styles`, target: 'styles.xml' }],
      parts: { 'word/styles.xml': STYLES },
    }),
  );
  try {
    const index = await indexDocx(env.task, undefined, { paragraphDetail: 'effective' });
    const block = index.blocks[0];
    const descriptor = Object.getOwnPropertyDescriptor(block, 'paragraphFormat');
    assert.equal(typeof descriptor?.get, 'function');
    assert.equal(descriptor?.value, undefined);
    assert.equal(Object.keys(block).includes('paragraphFormat'), true);
    assert.equal(block.paragraphFormat.effective.outlineLevel, 1);
    assert.equal(block.paragraphFormat.resolution, 'complete');
  } finally {
    await env.cleanup();
  }
});

test('样式部件去重：小写目标含失败只解析一次，精确 R_NS，缺失/损坏内容部件 partial', async () => {
  const styles = `<w:styles xmlns:w="${W_NS}">
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="正文"/></w:style>
    <w:style w:type="paragraph" w:styleId="HeaderStyle"><w:name w:val="页眉样式"/></w:style>
    <w:style w:type="paragraph" w:styleId="FooterStyle"><w:name w:val="页脚样式"/></w:style>
  </w:styles>`;
  const footer = partXml(
    '<w:p><w:pPr><w:pStyle w:val="FooterStyle"/></w:pPr><w:r><w:t>footer</w:t></w:r></w:p>',
    'ftr',
  );
  const env = await setup(
    await buildDocx({
      body: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
      rels: [
        { id: 'rIdS', type: `${R_NS}/styles`, target: 'styles.xml' },
        { id: 'rIdH1', type: `${R_NS}/header`, target: 'header1.xml' },
        { id: 'rIdH2', type: `${R_NS}/header`, target: 'HEADER1.XML' },
        { id: 'rIdM1', type: `${R_NS}/header`, target: 'missing.xml' },
        { id: 'rIdM2', type: `${R_NS}/header`, target: 'MISSING.XML' },
        { id: 'rIdF', type: `${R_NS}/footer`, target: 'footer1.xml' },
        { id: 'rIdX', type: 'urn:example/header', target: 'spoof.xml' },
      ],
      parts: {
        'word/styles.xml': styles,
        'word/header1.xml': `<w:hdr xmlns:w="${W_NS}"><w:p>`,
        'word/footer1.xml': footer,
      },
    }),
  );
  try {
    const catalog = await read(env.task, { scope: 'styles' });
    assert.equal(catalog.resolution, 'partial');
    assert.equal(catalog.totalStyles, 3);
    const byId = Object.fromEntries(catalog.styles.map((style) => [style.id, style]));
    assert.equal(byId.FooterStyle.inUse.direct, true);
    assert.equal(
      catalog.warnings.filter((warning) => warning === 'content-part-invalid:word/header1.xml')
        .length,
      1,
    );
    assert.equal(
      catalog.warnings.filter((warning) => warning === 'content-part-missing:word/missing.xml')
        .length,
      1,
    );
    assert.equal(
      catalog.warnings.some((warning) => warning.includes('spoof')),
      false,
    );
    assert.equal(byId.FooterStyle.resolution, 'partial');
  } finally {
    await env.cleanup();
  }
});

test('编号层级：继承样式实例而非样式层级，正文可显式指定层级', async () => {
  const styles = `<w:styles xmlns:w="${W_NS}">
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="正文"/></w:style>
    <w:style w:type="paragraph" w:styleId="Parent"><w:name w:val="编号父"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="2"/><w:numId w:val="5"/></w:numPr></w:pPr></w:style>
    <w:style w:type="paragraph" w:styleId="NumChild"><w:name w:val="编号子"/><w:basedOn w:val="Parent"/></w:style>
  </w:styles>`;
  const body = [
    '<w:p><w:pPr><w:pStyle w:val="NumChild"/></w:pPr><w:r><w:t>styled</w:t></w:r></w:p>',
    '<w:p><w:pPr><w:pStyle w:val="Normal"/><w:numPr><w:numId w:val="3"/><w:ilvl w:val="1"/></w:numPr></w:pPr><w:r><w:t>num+level</w:t></w:r></w:p>',
    '<w:p><w:pPr><w:pStyle w:val="Normal"/><w:numPr><w:ilvl w:val="2"/></w:numPr></w:pPr><w:r><w:t>level</w:t></w:r></w:p>',
    '<w:p><w:pPr><w:pStyle w:val="Normal"/><w:numPr><w:numId w:val="4"/></w:numPr></w:pPr><w:r><w:t>num</w:t></w:r></w:p>',
  ].join('');
  const env = await setup(
    await buildDocx({
      body,
      rels: [{ id: 'rIdS', type: `${R_NS}/styles`, target: 'styles.xml' }],
      parts: { 'word/styles.xml': styles },
    }),
  );
  try {
    const catalog = await read(env.task, { scope: 'styles' });
    const byId = Object.fromEntries(catalog.styles.map((style) => [style.id, style]));
    assert.deepEqual(byId.Parent.paragraph.direct.numbering, { numId: 5, ilvl: 2 });
    assert.deepEqual(byId.Parent.paragraph.effective.numbering, { numId: 5 });
    assert.equal(byId.Parent.resolution, 'partial');
    assert.ok(byId.Parent.warnings.includes('numbering-not-resolved'));
    assert.deepEqual(byId.NumChild.paragraph.effective.numbering, { numId: 5 });
    assert.equal('direct' in byId.NumChild.paragraph, false);
    assert.equal(byId.NumChild.resolution, 'partial');

    const content = await read(env.task, {
      scope: 'content',
      paragraphDetail: 'full',
      start: 1,
      limit: 4,
    });
    const formats = content.blocks.map((block) => block.paragraphFormat);

    assert.deepEqual(formats[0].effective.numbering, { numId: 5 });
    assert.equal(formats[0].sources.numbering.numId.styleId, 'Parent');
    assert.deepEqual(formats[0].direct, {});
    assert.equal(formats[0].resolution, 'partial');
    assert.ok(formats[0].warnings.includes('numbering-not-resolved'));

    assert.deepEqual(formats[1].effective.numbering, { numId: 3, ilvl: 1 });
    assert.deepEqual(formats[1].direct.numbering, { numId: 3, ilvl: 1 });
    assert.deepEqual(formats[1].sources.numbering, {
      numId: { kind: 'direct' },
      ilvl: { kind: 'direct' },
    });
    assert.equal(formats[1].resolution, 'partial');
    assert.ok(formats[1].warnings.includes('numbering-not-resolved'));

    assert.equal(formats[2].effective.numbering, undefined);
    assert.deepEqual(formats[2].direct.numbering, { ilvl: 2 });
    assert.equal(formats[2].resolution, 'partial');
    assert.ok(formats[2].warnings.includes('numbering-not-resolved'));

    assert.deepEqual(formats[3].effective.numbering, { numId: 4 });
    assert.deepEqual(formats[3].direct.numbering, { numId: 4 });
    assert.equal(formats[3].resolution, 'partial');
  } finally {
    await env.cleanup();
  }
});

test('首行与悬挂：同层并存 effective 优先悬挂，direct 完整保留', async () => {
  const styles = `<w:styles xmlns:w="${W_NS}">
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="正文"/></w:style>
    <w:style w:type="paragraph" w:styleId="HangStyle"><w:name w:val="悬挂样式"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="240" w:firstLine="200" w:hanging="100"/></w:pPr></w:style>
  </w:styles>`;
  const body = [
    '<w:p><w:pPr><w:pStyle w:val="HangStyle"/></w:pPr><w:r><w:t>styled</w:t></w:r></w:p>',
    '<w:p><w:pPr><w:pStyle w:val="HangStyle"/><w:ind w:firstLine="300" w:hanging="150"/></w:pPr><w:r><w:t>direct</w:t></w:r></w:p>',
  ].join('');
  const env = await setup(
    await buildDocx({
      body,
      rels: [{ id: 'rIdS', type: `${R_NS}/styles`, target: 'styles.xml' }],
      parts: { 'word/styles.xml': styles },
    }),
  );
  try {
    const catalog = await read(env.task, { scope: 'styles', styleId: 'HangStyle' });
    const style = catalog.styles[0];
    assert.deepEqual(style.paragraph.direct.indent, {
      leftPt: 12,
      firstLinePt: 10,
      hangingPt: 5,
    });
    assert.deepEqual(style.paragraph.effective.indent, { leftPt: 12, hangingPt: 5 });
    assert.equal(style.paragraph.sources.indent.hangingPt.kind, 'paragraphStyle');

    const content = await read(env.task, {
      scope: 'content',
      paragraphDetail: 'full',
      start: 1,
      limit: 2,
    });
    const styled = content.blocks[0].paragraphFormat;
    assert.deepEqual(styled.effective.indent, { leftPt: 12, hangingPt: 5 });
    assert.equal(styled.effective.indent.firstLinePt, undefined);
    assert.deepEqual(styled.sources.indent, {
      leftPt: { kind: 'paragraphStyle', styleId: 'HangStyle' },
      hangingPt: { kind: 'paragraphStyle', styleId: 'HangStyle' },
    });

    const direct = content.blocks[1].paragraphFormat;
    assert.deepEqual(direct.direct.indent, { firstLinePt: 15, hangingPt: 7.5 });
    assert.deepEqual(direct.effective.indent, { leftPt: 12, hangingPt: 7.5 });
    assert.deepEqual(direct.sources.indent, {
      leftPt: { kind: 'paragraphStyle', styleId: 'HangStyle' },
      hangingPt: { kind: 'direct' },
    });
  } finally {
    await env.cleanup();
  }
});
