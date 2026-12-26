// T10：DOCX 部件安全解析、逻辑路径与字面 XPath 对齐、公式定位回归。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { DOMParser } from '@xmldom/xmldom';
import { indexDocx, locate, M_NS } from '../lib/src/core/docx/index.js';
import { buildDocx, partXml, relsXml, REL_TYPE, zipEntries, wrapBody } from './fixtures/docx.mjs';

const W_OPEN =
  '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">';

async function indexBytes(bytes) {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'dsh-docx-index-'));
  try {
    const file = path.join(dir, 'sample.docx');
    await writeFile(file, bytes);
    return await indexDocx({ workFile: file });
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}

function parseXmlStandalone(xml) {
  const errors = [];
  const doc = new DOMParser({
    onError: (level, msg) => errors.push(`${level}:${msg}`),
  }).parseFromString(xml, 'application/xml');
  assert.deepEqual(errors, [], `序列化 OMML 应为独立合法 XML：${errors.join('; ')}`);
  return doc;
}

function textContentOf(node) {
  let out = '';
  const visit = (n) => {
    if (n.nodeType === 3 || n.nodeType === 4) out += n.nodeValue ?? '';
    else if (n.childNodes) for (const c of n.childNodes) visit(c);
  };
  visit(node);
  return out;
}

const EQ_INLINE = '<m:oMath><m:r><m:t>a+b</m:t></m:r></m:oMath>';

test('包装段落不占逻辑 p 序号，超链接与嵌套表格公式路径正确', async () => {
  const body = [
    '<w:p><w:r><w:t>普通段</w:t></w:r></w:p>',
    `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><m:oMathPara><m:oMath><m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath></m:oMathPara></w:p>`,
    `<w:p><w:r><w:t>混排：</w:t></w:r>${EQ_INLINE}<w:r><w:t> 与 </w:t></w:r><w:hyperlink r:id="rIdLink"><w:r><w:t>链接</w:t></w:r>${EQ_INLINE}</w:hyperlink>${EQ_INLINE}</w:p>`,
    '<w:tbl><w:tr>',
    `<w:tc><w:p>${EQ_INLINE}</w:p></w:tc>`,
    `<w:tc><w:tbl><w:tr><w:tc><w:p><w:r><w:t>deep</w:t></w:r><m:oMath><m:r><m:t>deepEq</m:t></m:r></m:oMath></w:p></w:tc></w:tr></w:tbl></w:tc>`,
    '</w:tr><w:tr><w:tc><w:p><w:r><w:t>r2</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
  ].join('');
  const idx = await indexBytes(await buildDocx({ body }));

  // 关键对齐：纯公式包装段占用字面 w:p[2]，但不占 /body/p 序号；混排段为 /body/p[2] = w:p[3]。
  assert.equal(locate(idx, '/body/p[2]/oMath[2]').xpath, '/w:document/w:body/w:p[3]/m:oMath[2]');
  assert.equal(locate(idx, '/body/p[2]/oMath[1]').xpath, '/w:document/w:body/w:p[3]/m:oMath[1]');

  assert.deepEqual(
    idx.blocks.map((b) => [b.type, b.path]),
    [
      ['paragraph', '/body/p[1]'],
      ['equation', '/body/oMathPara[1]'],
      ['paragraph', '/body/p[2]'],
      ['table', '/body/tbl[1]'],
    ],
  );

  // 块级公式：取整套 oMathPara 子树，对齐信息与基线保留。
  const disp = locate(idx, '/body/oMathPara[1]');
  assert.equal(disp.mode, 'display');
  assert.equal(disp.align, 'center');
  assert.equal(disp.baseline, 22);
  assert.equal(disp.parent, '/body');
  assert.equal(disp.xpath, '/w:document/w:body/w:p[2]/m:oMathPara[1]');
  assert.equal(idx.blocks[1].xpath, disp.xpath);
  assert.equal(idx.blocks[1].equationId, disp.id);
  assert.equal(disp.omml.includes('<m:oMathPara'), true);
  assert.equal(disp.omml.includes('<m:f>'), true);
  const dispParsed = parseXmlStandalone(disp.omml);
  assert.equal(dispParsed.documentElement.namespaceURI, M_NS);
  assert.equal(dispParsed.documentElement.localName, 'oMathPara');

  // 混排段保序与批注式预览：文本、行内公式、超链接内公式、同文异位公式。
  const mixed = idx.blocks[2];
  assert.deepEqual(
    mixed.segments.map((s) => s.type),
    ['text', 'equation', 'text', 'hyperlink', 'equation'],
  );
  assert.deepEqual(
    mixed.segments[3].segments.map((s) => s.type),
    ['text', 'equation'],
  );
  assert.equal(
    mixed.annotatedPreview,
    '混排：<<eq:/body/p[2]/oMath[1]>> 与 链接<<eq:/body/p[2]/hyperlink[1]/oMath[1]>><<eq:/body/p[2]/oMath[2]>>',
  );
  const linkEq = locate(idx, '/body/p[2]/hyperlink[1]/oMath[1]');
  assert.equal(linkEq.xpath, '/w:document/w:body/w:p[3]/w:hyperlink[1]/m:oMath[1]');
  assert.equal(linkEq.mode, 'inline');
  assert.equal(linkEq.parent, '/body/p[2]/hyperlink[1]');

  // 相同公式文本不构成身份：两个 a+b 拥有不同 id 与 xpath。
  const eq1 = locate(idx, '/body/p[2]/oMath[1]');
  const eq2 = locate(idx, '/body/p[2]/oMath[2]');
  assert.notEqual(eq1.id, eq2.id);
  assert.notEqual(eq1.xpath, eq2.xpath);
  assert.equal(new Set(idx.equations.map((e) => e.id)).size, idx.equations.length);

  // 嵌套表格：逻辑路径逐层 tc/tr 编号，字面 XPath 保留外层结构。
  const outer = idx.blocks[3];
  assert.equal(outer.rows, 2);
  assert.equal(outer.cols, 2);
  assert.equal(outer.children.length, 3);
  const cellEq = locate(idx, '/body/tbl[1]/tr[1]/tc[1]/p[1]/oMath[1]');
  assert.equal(cellEq.xpath, '/w:document/w:body/w:tbl[1]/w:tr[1]/w:tc[1]/w:p[1]/m:oMath[1]');
  const nested = outer.children[1];
  assert.equal(nested.type, 'table');
  assert.equal(nested.path, '/body/tbl[1]/tr[1]/tc[2]/tbl[1]');
  assert.equal(nested.rows, 1);
  assert.equal(nested.cols, 1);
  const deepEq = locate(idx, '/body/tbl[1]/tr[1]/tc[2]/tbl[1]/tr[1]/tc[1]/p[1]/oMath[1]');
  assert.equal(
    deepEq.xpath,
    '/w:document/w:body/w:tbl[1]/w:tr[1]/w:tc[2]/w:tbl[1]/w:tr[1]/w:tc[1]/w:p[1]/m:oMath[1]',
  );
  assert.equal(idx.equations.length, 6);
});

test('复用页眉去重，页脚、脚注、尾注公式可定位且忽略外部超链接关系', async () => {
  const rels = [
    { id: 'rIdH1', type: REL_TYPE.header, target: 'header1.xml' },
    { id: 'rIdH2', type: REL_TYPE.header, target: 'header1.xml' },
    { id: 'rIdH3', type: REL_TYPE.header, target: 'header2.xml' },
    { id: 'rIdF1', type: REL_TYPE.footer, target: 'footer1.xml' },
    { id: 'rIdFN', type: REL_TYPE.footnotes, target: 'footnotes.xml' },
    { id: 'rIdEN', type: REL_TYPE.endnotes, target: 'endnotes.xml' },
    {
      id: 'rIdLink',
      type: REL_TYPE.hyperlink,
      target: 'https://example.com/doc',
      mode: 'External',
    },
  ];
  const parts = {
    'word/header1.xml': partXml(
      '<w:p><w:r><w:t>页眉</w:t></w:r></w:p><w:p><m:oMath><m:r><m:t>h</m:t></m:r></m:oMath></w:p>',
      'hdr',
    ),
    'word/header2.xml': partXml('<w:p><m:oMath><m:r><m:t>h2</m:t></m:r></m:oMath></w:p>', 'hdr'),
    'word/footer1.xml': partXml('<w:p><m:oMath><m:r><m:t>f</m:t></m:r></m:oMath></w:p>', 'ftr'),
    'word/footnotes.xml': partXml(
      [
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:t>sep</w:t></w:r></w:p></w:footnote>',
        '<w:footnote w:id="1"><w:p><m:oMath><m:r><m:t>fn</m:t></m:r></m:oMath></w:p></w:footnote>',
      ].join(''),
      'footnotes',
    ),
    'word/endnotes.xml': partXml(
      [
        '<w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:t>sep</w:t></w:r></w:p></w:endnote>',
        '<w:endnote w:id="1"><w:p><m:oMath><m:r><m:t>en</m:t></m:r></m:oMath></w:p></w:endnote>',
      ].join(''),
      'endnotes',
    ),
  };
  const buf = await buildDocx({ body: '<w:p><w:r><w:t>正文</w:t></w:r></w:p>', rels, parts });
  const idx = await indexBytes(buf);

  assert.deepEqual(Object.keys(idx.parts), [
    '/document',
    '/header[1]',
    '/header[2]',
    '/footer[1]',
    '/footnotes',
    '/endnotes',
  ]);
  const headerEqs = idx.equations.filter((e) => e.part === '/header[1]');
  assert.equal(headerEqs.length, 1, '同一页眉部件被多个关系引用时只索引一次');
  const h1 = locate(idx, '/header[1]/p[2]/oMath[1]');
  assert.equal(h1.xpath, '/w:hdr/w:p[2]/m:oMath[1]');
  assert.equal(h1.container, '/header[1]');
  assert.equal(locate(idx, '/header[2]/p[1]/oMath[1]').xpath, '/w:hdr/w:p[1]/m:oMath[1]');
  assert.equal(locate(idx, '/footer[1]/p[1]/oMath[1]').xpath, '/w:ftr/w:p[1]/m:oMath[1]');

  // 分隔符脚注不占逻辑序号，但字面 XPath 仍按实际 w:footnote 位置计数。
  const fn = locate(idx, '/footnotes/footnote[1]/p[1]/oMath[1]');
  assert.equal(fn.xpath, '/w:footnotes/w:footnote[2]/w:p[1]/m:oMath[1]');
  const en = locate(idx, '/endnotes/endnote[1]/p[1]/oMath[1]');
  assert.equal(en.xpath, '/w:endnotes/w:endnote[2]/w:p[1]/m:oMath[1]');
  assert.equal(idx.equations.length, 5);
});

test('同一块支持多 oMath，oMathPara 整体保留，非标准前缀归一为 w/m', async () => {
  const multi = await indexBytes(
    await buildDocx({
      body: '<w:p><m:oMathPara><m:oMath><m:r><m:t>y</m:t></m:r></m:oMath><m:oMath><m:r><m:t>z</m:t></m:r></m:oMath></m:oMathPara></w:p><w:p><w:r><w:t>后段</w:t></w:r></w:p>',
    }),
  );
  assert.deepEqual(
    multi.blocks.map((b) => b.path),
    ['/body/oMathPara[1]', '/body/p[1]'],
  );
  assert.equal(multi.blocks[1].xpath, '/w:document/w:body/w:p[2]');
  assert.equal(multi.equations.length, 1);
  const loc = locate(multi, '/body/oMathPara[1]');
  assert.equal(loc.xpath, '/w:document/w:body/w:p[1]/m:oMathPara[1]');
  assert.equal(loc.omml.includes('y'), true);
  assert.equal(loc.omml.includes('z'), true);
  const parsed = parseXmlStandalone(loc.omml);
  assert.equal(parsed.documentElement.localName, 'oMathPara');
  assert.equal(parsed.documentElement.namespaceURI, M_NS);
  assert.equal(textContentOf(parsed.documentElement), 'yz');

  // 异前缀文档：逻辑路径与字面 XPath 统一使用规范 w/m 前缀，OMML 保留原始前缀且可独立解析。
  const altXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w0:document xmlns:w0="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mm="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<w0:body><w0:p><w0:r><w0:t>前缀</w0:t></w0:r><mm:oMath><mm:r><mm:t>pref</mm:t></mm:r></mm:oMath></w0:p></w0:body></w0:document>';
  const alt = await indexBytes(await buildDocx({ documentXml: altXml }));
  assert.deepEqual(
    alt.blocks.map((b) => [b.type, b.path]),
    [['paragraph', '/body/p[1]']],
  );
  const altEq = locate(alt, '/body/p[1]/oMath[1]');
  assert.equal(altEq.xpath, '/w:document/w:body/w:p[1]/m:oMath[1]');
  assert.equal(altEq.omml.includes('<mm:oMath'), true);
  const altParsed = parseXmlStandalone(altEq.omml);
  assert.equal(altParsed.documentElement.localName, 'oMath');
  assert.equal(altParsed.documentElement.namespaceURI, M_NS);
  assert.equal(textContentOf(altParsed.documentElement), 'pref');
});

test('拒绝 DTD/实体、过深 XML、重复/越界/加密/超限条目与外部关键关系', async () => {
  const rejects = async (bytes, code, pattern) => {
    await assert.rejects(
      indexBytes(bytes),
      (err) => err.code === code && (!pattern || pattern.test(err.message)),
      `${code} ${pattern ?? ''}`,
    );
  };
  const xmlHead = `<?xml version="1.0"?><!DOCTYPE w:document [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>`;
  const dtdBody =
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>&xxe;</w:t></w:r></w:p></w:body></w:document>';
  await rejects(await buildDocx({ documentXml: `${xmlHead}${dtdBody}` }), 'xml-dtd', /DTD|实体/);

  const deepBody = `${'<w:p>'.repeat(300)}${'</w:p>'.repeat(300)}`;
  await rejects(await buildDocx({ documentXml: wrapBody(deepBody) }), 'xml-depth');

  await rejects(
    await buildDocx({
      body: '',
      extraEntries: [
        ['word/dup.xml', '<a/>'],
        ['word/dup.xml', '<b/>'],
      ],
    }),
    'invalid-zip',
    /重复/,
  );
  const backslashBase = await buildDocx({
    body: '<w:p/>',
    extraEntries: [['word/bad.xml', '<a/>']],
  });
  const backslash = Buffer.from(backslashBase);
  for (
    let i = backslash.indexOf('word/bad.xml');
    i >= 0;
    i = backslash.indexOf('word/bad.xml', i + 1)
  ) {
    backslash.write('word\\bad.xml', i, 'ascii');
  }
  await rejects(backslash, 'invalid-zip');

  // yazl 拒绝写入 ../，用等长文件名在后端替换字节后仍被读取端拒绝。
  const plain = await buildDocx({ body: '<w:p/>', extraEntries: [['word/a.xml', '<a/>']] });
  const traversal = Buffer.from(plain);
  for (
    let i = traversal.indexOf('word/a.xml');
    i >= 0;
    i = traversal.indexOf('word/a.xml', i + 1)
  ) {
    traversal.write('../evil.xml', i, 'ascii');
  }
  await rejects(traversal, 'invalid-zip');

  // 置位中央目录加密标志。
  const encBase = await buildDocx({ body: '<w:p/>', extraEntries: [['word/enc.xml', '<a/>']] });
  const enc = Buffer.from(encBase);
  let cd = enc.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]));
  while (cd >= 0) {
    const nameLen = enc.readUInt16LE(cd + 28);
    const name = enc.subarray(cd + 46, cd + 46 + nameLen).toString('utf8');
    if (name === 'word/enc.xml') enc.writeUInt16LE(enc.readUInt16LE(cd + 8) | 0x0001, cd + 8);
    cd = enc.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]), cd + 4);
  }
  await rejects(enc, 'invalid-zip', /加密/);

  await rejects(
    await buildDocx({
      body: '',
      extraEntries: [['word/huge.xml', Buffer.alloc(25 * 1024 * 1024, 0x41)]],
    }),
    'invalid-zip',
    /体积超限/,
  );

  // 关键关系外部化或越出包根一律拒绝；正文内普通外部超链接则在索引阶段忽略。
  await rejects(
    await buildDocx({
      body: '<w:p/>',
      rels: [
        {
          id: 'rId1',
          type: REL_TYPE.header,
          target: 'https://evil.example/h.xml',
          mode: 'External',
        },
      ],
    }),
    'external-relationship',
  );
  await rejects(
    await buildDocx({
      body: '<w:p/>',
      rels: [{ id: 'rId1', type: REL_TYPE.header, target: '../../evil.xml' }],
    }),
    'external-relationship',
  );
  await rejects(
    await buildDocx({
      body: '<w:p/>',
      rootRelsXml: relsXml([
        {
          id: 'rId1',
          type: REL_TYPE.officeDocument,
          target: 'https://evil.example/x.docx',
          mode: 'External',
        },
      ]),
    }),
    'external-relationship',
  );
  await rejects(
    await buildDocx({
      body: '<w:p/>',
      rels: [{ id: 'rId1', type: REL_TYPE.footer, target: 'missing.xml' }],
    }),
    'missing-part',
  );
  await rejects(await buildDocx({ body: '<w:p/>', omitEntries: ['_rels/.rels'] }), 'invalid-docx');

  // 非 ZIP 输入。
  await rejects(Buffer.from('not a zip'), 'invalid-zip');
});

test('locate 不猜测：缺失与歧义逻辑路径均明确报错', async () => {
  const idx = await indexBytes(await buildDocx({ body: `<w:p>${EQ_INLINE}</w:p>` }));
  assert.throws(
    () => locate(idx, '/body/p[9]/oMath[1]'),
    (err) => err.code === 'path-not-found',
  );
  const ambiguous = {
    ...idx,
    equations: [
      { id: 'a', part: '/document', xpath: '/x', path: '/body/p[1]/oMath[1]' },
      { id: 'b', part: '/document', xpath: '/y', path: '/body/p[1]/oMath[1]' },
    ],
  };
  assert.throws(
    () => locate(ambiguous, '/body/p[1]/oMath[1]'),
    (err) => err.code === 'ambiguous-equation',
  );
});

test('真实桌面 Word 保存的回归样本（已清除个人信息）索引对齐', async () => {
  const fixture = path.join(
    path.dirname(fileURLToPath(import.meta.url)),
    'fixtures',
    'word-math.docx',
  );
  const raw = await readFile(fixture);
  assert.equal(raw.includes('KUAI'), false, '夹具不得包含个人元数据');
  const idx = await indexDocx({ workFile: fixture });

  assert.deepEqual(
    idx.blocks.map((b) => [b.type, b.path]),
    [
      ['paragraph', '/body/p[1]'],
      ['equation', '/body/oMathPara[1]'],
      ['paragraph', '/body/p[2]'],
      ['paragraph', '/body/p[3]'],
    ],
  );
  // Word 样本正文：普通段、居中块公式、含两条行内公式的混排段、结束段。
  const disp = locate(idx, '/body/oMathPara[1]');
  assert.equal(disp.mode, 'display');
  assert.equal(disp.align, 'center');
  assert.equal(disp.xpath, '/w:document/w:body/w:p[2]/m:oMathPara[1]');
  const dispParsed = parseXmlStandalone(disp.omml);
  assert.equal(dispParsed.documentElement.localName, 'oMathPara');
  assert.equal(dispParsed.documentElement.namespaceURI, M_NS);
  assert.ok(disp.omml.includes('<m:f>'));
  assert.ok(disp.omml.includes('<m:sSup>'));

  const inl1 = locate(idx, '/body/p[2]/oMath[1]');
  assert.equal(inl1.xpath, '/w:document/w:body/w:p[3]/m:oMath[1]');
  assert.equal(inl1.mode, 'inline');
  const inlParsed = parseXmlStandalone(inl1.omml);
  assert.equal(inlParsed.documentElement.localName, 'oMath');
  assert.equal(inlParsed.documentElement.namespaceURI, M_NS);
  assert.ok(inl1.omml.includes('<m:rad>'));

  const inl2 = locate(idx, '/body/p[2]/oMath[2]');
  assert.equal(inl2.xpath, '/w:document/w:body/w:p[3]/m:oMath[2]');
  assert.equal(textContentOf(parseXmlStandalone(inl2.omml).documentElement), 'z=2');
  assert.equal(idx.equations.length, 3);
});
