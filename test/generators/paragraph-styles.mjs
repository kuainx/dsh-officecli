import { REL_TYPE, R_NS, W_NS, relsXml, wrapBody, zipEntries } from '../fixtures/docx.mjs';

// 不依赖本机 Word 的内建样式名；样式 ID、显示名和大纲级别刻意分离。
const styles = `<w:styles xmlns:w="${W_NS}">
  <w:docDefaults><w:pPrDefault><w:pPr><w:widowControl/><w:spacing w:after="120" w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="正文"/><w:qFormat/>
    <w:pPr><w:ind w:firstLineChars="200"/><w:jc w:val="both"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="11"><w:name w:val="标题 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:link w:val="ChapterChar"/><w:qFormat/>
    <w:pPr><w:keepNext/><w:keepLines/><w:tabs><w:tab w:val="right" w:pos="1440"/></w:tabs><w:spacing w:before="240"/><w:ind w:firstLineChars="0"/><w:jc w:val="center"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>
  <w:style w:type="character" w:styleId="ChapterChar"><w:name w:val="章节强调"/><w:link w:val="11"/><w:rPr><w:i/></w:rPr></w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="Chapter"><w:name w:val="章名"/><w:basedOn w:val="11"/><w:next w:val="Normal"/>
    <w:pPr><w:pageBreakBefore/><w:pBdr><w:bottom w:val="single" w:sz="8" w:color="224466"/></w:pBdr><w:shd w:val="clear" w:fill="DDEEFF"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="标题 2"/><w:basedOn w:val="11"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Unused"><w:name w:val="未使用的引用"/></w:style>
</w:styles>`;

function paragraph(text, id, props = '', run = '') {
  const style = id ? `<w:pStyle w:val="${id}"/>` : '';
  return `<w:p><w:pPr>${style}${props}</w:pPr><w:r>${run}<w:t>${text}</w:t></w:r></w:p>`;
}

export function buildParagraphStyles() {
  const body = [
    paragraph('第一章 概述', 'Chapter'),
    paragraph('采用默认正文样式。'),
    paragraph('研究方法', 'Heading2'),
    paragraph('保留标题外观，明确取消大纲级别。', 'Heading2', '<w:outlineLvl w:val="9"/>'),
    paragraph('第二章 结果', '11'),
    paragraph(
      '直接调整段落级别',
      'Chapter',
      '<w:keepNext w:val="0"/><w:tabs><w:tab w:val="clear" w:pos="1440"/><w:tab w:val="left" w:pos="720"/></w:tabs><w:spacing w:line="400" w:lineRule="exact"/><w:jc w:val="left"/><w:outlineLvl w:val="2"/>',
    ),
    paragraph('应用关联字符样式。', 'Normal', '', '<w:rPr><w:rStyle w:val="ChapterChar"/></w:rPr>'),
  ].join('');
  return zipEntries([
    [
      '[Content_Types].xml',
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
      <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`,
    ],
    [
      '_rels/.rels',
      relsXml([{ id: 'rId1', type: REL_TYPE.officeDocument, target: 'word/document.xml' }]),
    ],
    ['word/document.xml', wrapBody(body)],
    [
      'word/_rels/document.xml.rels',
      relsXml([{ id: 'rId1', type: `${R_NS}/styles`, target: 'styles.xml' }]),
    ],
    ['word/styles.xml', styles],
  ]);
}
