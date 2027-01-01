import { REL_TYPE, R_NS, W_NS, relsXml, wrapBody, zipEntries } from '../fixtures/docx.mjs';

const red = '<w:color w:val="FF0000"/>';
const run = (text, props = '') =>
  `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ''}<w:t>${text}</w:t></w:r>`;
const char = (id) => `<w:rStyle w:val="${id}"/>`;
const pStyle = (id) => `<w:pPr><w:pStyle w:val="${id}"/></w:pPr>`;

// docDefaults 提供四个字体槽、字号与颜色基线；Normal→Mid→Leaf 覆盖不同槽位与字段，
// CharBase→CharLeaf 再叠加字符样式。段落首 run 保留 INHERIT-编号，便于直接按路径定位。
const styles = `<w:styles xmlns:w="${W_NS}">
  <w:docDefaults><w:rPrDefault><w:rPr>
    <w:rFonts w:ascii="BaseAscii" w:hAnsi="BaseHAnsi" w:eastAsia="宋体" w:cs="BaseCS"/>
    <w:color w:val="111111"/><w:sz w:val="20"/>
  </w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>
    <w:rPr><w:rFonts w:hAnsi="NormalHAnsi" w:cs="NormalCS"/><w:b/><w:u w:val="single"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Mid"><w:name w:val="Mid"/><w:basedOn w:val="Normal"/>
    <w:rPr><w:rFonts w:hAnsi="MidHAnsi"/><w:i/><w:color w:val="00AA00"/><w:sz w:val="24"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Leaf"><w:name w:val="Leaf"/><w:basedOn w:val="Mid"/>
    <w:rPr><w:rFonts w:ascii="LeafAscii" w:eastAsia="黑体"/><w:color w:val="0000FF"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Bare"><w:name w:val="Bare"/></w:style>
  <w:style w:type="character" w:styleId="CharBase"><w:name w:val="Char Base"/>
    <w:rPr><w:rFonts w:hAnsi="CharHAnsi"/><w:strike/><w:sz w:val="28"/></w:rPr>
  </w:style>
  <w:style w:type="character" w:styleId="CharLeaf"><w:name w:val="Char Leaf"/>
    <w:basedOn w:val="CharBase"/>
    <w:rPr><w:rFonts w:cs="CharCS"/><w:b/><w:color w:val="333333"/></w:rPr>
  </w:style>
  <w:style w:type="character" w:styleId="CharItalic"><w:name w:val="Char Italic"/>
    <w:rPr><w:i/></w:rPr>
  </w:style>
</w:styles>`;

function paragraphs() {
  const rows = [];
  const add = (text, props = '', ppr = '') =>
    rows.push(
      `<w:p>${ppr}${run(`INHERIT-${String(rows.length + 1).padStart(2, '0')} ${text}`, props)}</w:p>`,
    );
  add('普通段落继承');
  add('多级段落继承 中文', '', pStyle('Leaf'));
  add('段落加字符样式 中文', char('CharLeaf'), pStyle('Leaf'));
  add(
    '直接覆盖颜色字体 中文',
    '<w:rFonts w:ascii="Arial" w:eastAsia="楷体"/>' + red,
    pStyle('Leaf'),
  );
  add(
    '显式关闭粗斜体下划线',
    '<w:b w:val="0"/><w:i w:val="0"/><w:u w:val="none"/>',
    pStyle('Leaf'),
  );
  add('字符样式后关闭斜体', char('CharItalic') + '<w:i w:val="0"/>', pStyle('Leaf'));
  rows.push(
    `<w:p>${pStyle('Leaf')}` +
      run('INHERIT-07 继承自段落样式') +
      run('字符样式', char('CharLeaf')) +
      run('直接覆盖', '<w:rFonts w:eastAsia="楷体"/>' + red) +
      '</w:p>',
  );
  add('仅文档默认值', '', pStyle('Bare'));
  return rows.join('');
}

export async function buildStyleInheritance() {
  const types = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
    <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  </Types>`;
  return zipEntries([
    ['[Content_Types].xml', types],
    [
      '_rels/.rels',
      relsXml([{ id: 'rId1', type: REL_TYPE.officeDocument, target: 'word/document.xml' }]),
    ],
    ['word/document.xml', wrapBody(paragraphs())],
    [
      'word/_rels/document.xml.rels',
      relsXml([{ id: 'rId1', type: `${R_NS}/styles`, target: 'styles.xml' }]),
    ],
    ['word/styles.xml', styles],
  ]);
}
