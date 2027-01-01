import { REL_TYPE, R_NS, W_NS, relsXml, wrapBody, zipEntries } from '../fixtures/docx.mjs';

// 一页中文论文示例：全部自定义样式使用真实 w:customStyle="1"、中文显示名与显式 EastAsia 字体。
// P12 保留无 rPr 的普通文本 run（供套用字符样式）与仅含直接色 C00000 的对照 run。
export const CHINESE_STYLES_PLAIN_RUN = '任何写作辅助工具的使用都应以作者的真实参与为前提';
export const CHINESE_STYLES_DIRECT_COLOR_RUN = '对超出辅助范围的内容应主动说明并承担相应责任';
export const CHINESE_STYLES_DIRECT_COLOR = '#C00000';

const escapeXml = (text) =>
  text.replace(/[&<>]/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[ch]);

const fonts = (eastAsia, ascii = 'Times New Roman') =>
  `<w:rFonts w:ascii="${ascii}" w:hAnsi="${ascii}" w:eastAsia="${eastAsia}" w:cs="${ascii}"/>`;
const size = (halfPoints) => `<w:sz w:val="${halfPoints}"/><w:szCs w:val="${halfPoints}"/>`;
const color = (hex) => `<w:color w:val="${hex}"/>`;
const char = (id) => `<w:rStyle w:val="${id}"/>`;

function textRun(text, { style, rPr } = {}) {
  const props = style ? char(style) + (rPr ?? '') : (rPr ?? '');
  const space = /^[ \t\r\n]|[ \t\r\n]$/.test(text) ? ' xml:space="preserve"' : '';
  return `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ''}<w:t${space}>${escapeXml(text)}</w:t></w:r>`;
}

function paragraph(style, runs) {
  return `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>${runs.join('')}</w:p>`;
}

function paragraphStyle({ id, name, basedOn = 'Normal', next, pPr, rPr }) {
  return (
    `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${name}"/>` +
    `<w:basedOn w:val="${basedOn}"/>${next ? `<w:next w:val="${next}"/>` : ''}<w:qFormat/>` +
    `<w:pPr>${pPr}</w:pPr><w:rPr>${rPr}</w:rPr></w:style>`
  );
}

function characterStyle({ id, name, rPr }) {
  return (
    `<w:style w:type="character" w:customStyle="1" w:styleId="${id}"><w:name w:val="${name}"/>` +
    `<w:basedOn w:val="DefaultParagraphFont"/><w:qFormat/><w:rPr>${rPr}</w:rPr></w:style>`
  );
}

const bodyRunFonts = fonts('宋体');
const abstractRunFonts = fonts('楷体');

const paragraphStyles = [
  paragraphStyle({
    id: 'PaperTitle',
    name: '论文标题',
    next: 'PaperAuthor',
    pPr:
      '<w:keepNext/><w:keepLines/>' +
      '<w:spacing w:before="0" w:after="120" w:line="320" w:lineRule="auto"/>' +
      '<w:jc w:val="center"/>',
    rPr: fonts('黑体') + '<w:b/>' + color('1F3A5F') + '<w:spacing w:val="20"/>' + size(44),
  }),
  paragraphStyle({
    id: 'PaperAuthor',
    name: '作者',
    next: 'PaperBody',
    pPr:
      '<w:keepNext/><w:spacing w:before="0" w:after="40" w:line="280" w:lineRule="auto"/>' +
      '<w:jc w:val="center"/>',
    rPr: fonts('楷体') + color('444444') + size(24),
  }),
  paragraphStyle({
    id: 'PaperAffiliation',
    name: '作者单位',
    next: 'PaperBody',
    pPr:
      '<w:keepNext/><w:spacing w:before="0" w:after="240" w:line="260" w:lineRule="auto"/>' +
      '<w:jc w:val="center"/>',
    rPr: bodyRunFonts + color('666666') + size(18),
  }),
  paragraphStyle({
    id: 'PaperAbstract',
    name: '论文摘要',
    next: 'PaperKeywords',
    pPr:
      '<w:keepLines/><w:spacing w:before="120" w:after="60" w:line="300" w:lineRule="auto"/>' +
      '<w:ind w:firstLineChars="200"/><w:jc w:val="both"/>',
    rPr: abstractRunFonts + size(21),
  }),
  paragraphStyle({
    id: 'PaperKeywords',
    name: '论文关键词',
    next: 'PaperHeading',
    pPr:
      '<w:spacing w:before="0" w:after="240" w:line="300" w:lineRule="auto"/>' +
      '<w:ind w:firstLineChars="0"/><w:jc w:val="both"/>',
    rPr: abstractRunFonts + size(21),
  }),
  paragraphStyle({
    id: 'PaperHeading',
    name: '一级标题',
    next: 'PaperBody',
    pPr:
      '<w:keepNext/><w:keepLines/>' +
      '<w:spacing w:before="240" w:after="120" w:line="300" w:lineRule="auto"/>' +
      '<w:ind w:firstLineChars="0"/><w:jc w:val="left"/><w:outlineLvl w:val="0"/>',
    rPr: fonts('黑体') + '<w:b/>' + color('1F3A5F') + size(28),
  }),
  paragraphStyle({
    id: 'PaperBody',
    name: '论文正文',
    pPr:
      '<w:widowControl/><w:spacing w:before="0" w:after="120" w:line="360" w:lineRule="auto"/>' +
      '<w:ind w:firstLineChars="200"/><w:jc w:val="both"/>',
    rPr: bodyRunFonts + size(24),
  }),
  paragraphStyle({
    id: 'PaperQuote',
    name: '引文',
    next: 'PaperBody',
    pPr:
      '<w:keepLines/><w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="8EA9C1"/></w:pBdr>' +
      '<w:spacing w:before="60" w:after="120" w:line="300" w:lineRule="auto"/>' +
      '<w:ind w:startChars="200" w:endChars="200" w:firstLineChars="0"/><w:jc w:val="both"/>',
    rPr: abstractRunFonts + color('333333') + size(21),
  }),
  paragraphStyle({
    id: 'PaperReferenceHeading',
    name: '参考文献标题',
    next: 'PaperReference',
    pPr:
      '<w:keepNext/><w:keepLines/>' +
      '<w:spacing w:before="240" w:after="60" w:line="300" w:lineRule="auto"/>' +
      '<w:ind w:firstLineChars="0"/><w:jc w:val="left"/><w:outlineLvl w:val="9"/>',
    rPr: fonts('黑体') + '<w:b/>' + color('1F3A5F') + size(24),
  }),
  paragraphStyle({
    id: 'PaperReference',
    name: '参考文献条目',
    pPr:
      '<w:spacing w:before="0" w:after="40" w:line="260" w:lineRule="auto"/>' +
      '<w:ind w:startChars="200" w:hangingChars="200"/><w:jc w:val="left"/>',
    rPr: bodyRunFonts + size(18),
  }),
];

const characterStyles = [
  characterStyle({
    id: 'PaperEmphasis',
    name: '重点强调',
    rPr: fonts('黑体') + '<w:b/>' + color('1F3A5F'),
  }),
  characterStyle({
    id: 'PaperKeyTerm',
    name: '关键术语',
    rPr: fonts('楷体') + '<w:b/>' + color('8C2F1B'),
  }),
  characterStyle({
    id: 'PaperCitation',
    name: '文献引用',
    rPr: bodyRunFonts + color('1F3A5F') + '<w:vertAlign w:val="superscript"/>',
  }),
  characterStyle({
    id: 'PaperLatin',
    name: '西文标题',
    rPr: bodyRunFonts + '<w:i/>',
  }),
];

const styles = `<w:styles xmlns:w="${W_NS}">
  <w:docDefaults>
    <w:rPrDefault><w:rPr>${fonts('宋体')}${size(21)}<w:lang w:val="en-US" w:eastAsia="zh-CN"/></w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr><w:widowControl/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="正文"/><w:qFormat/>
    <w:pPr><w:widowControl/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
    <w:rPr>${bodyRunFonts}${size(21)}</w:rPr></w:style>
  <w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="默认段落字体"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>
  ${paragraphStyles.join('\n  ')}
  ${characterStyles.join('\n  ')}
</w:styles>`;

function paragraphs() {
  return [
    paragraph('PaperTitle', [textRun('人工智能辅助学术写作的规范与边界')]),
    paragraph('PaperAuthor', [textRun('李明　张华　王芳')]),
    paragraph('PaperAffiliation', [textRun('（清源大学计算机学院，北京 100084）')]),
    paragraph('PaperAbstract', [
      textRun('摘　要：', { style: 'PaperEmphasis' }),
      textRun(
        '生成式人工智能正深刻改变学术写作方式。本文从学术诚信、作者责任与质量评价三个维度，梳理人工智能辅助写作的适用边界，并提出相应的披露与核查建议。',
      ),
    ]),
    paragraph('PaperKeywords', [
      textRun('关键词：', { style: 'PaperEmphasis' }),
      textRun('人工智能；学术写作；科研诚信；披露规范'),
    ]),
    paragraph('PaperHeading', [textRun('一、引言')]),
    paragraph('PaperBody', [
      textRun(
        '近年来，生成式人工智能迅速进入文献检索、提纲拟定、文字润色与数据分析等写作环节。它在提升效率的同时，也带来了署名争议、事实失真与责任模糊等风险',
      ),
      textRun('[1]', { style: 'PaperCitation' }),
      textRun('。因此，明确'),
      textRun('可用与不可用的边界', { style: 'PaperKeyTerm' }),
      textRun('，已成为科研诚信建设的重要议题。'),
    ]),
    paragraph('PaperBody', [
      textRun('已有研究多从技术能力出发讨论写作辅助工具，较少关注写作过程中的责任分配'),
      textRun('[2]', { style: 'PaperCitation' }),
      textRun(
        '。本文认为，作者始终是论文内容的最终责任人，任何工具都不能替代作者对事实、引文与论证的核查。为此，本文提出三项原则：',
      ),
      textRun('透明披露、实质参与和可复核', { style: 'PaperEmphasis' }),
      textRun('。'),
    ]),
    paragraph('PaperHeading', [textRun('二、规范建议')]),
    paragraph('PaperBody', [
      textRun(
        '第一，作者应在方法或致谢部分说明工具及其具体用途；第二，作者应对生成内容逐项核实，并对引用文献的真实性负责；第三，期刊与高校应建立相应审查流程，避免以',
      ),
      textRun('简单检测', { style: 'PaperKeyTerm' }),
      textRun('替代学术判断。'),
    ]),
    paragraph('PaperQuote', [
      textRun('学术写作的核心是作者对知识的诚实表达，技术工具不能替代这一过程'),
      textRun('[2]', { style: 'PaperCitation' }),
      textRun('。'),
    ]),
    paragraph('PaperBody', [
      textRun('需要强调的是，'),
      textRun(CHINESE_STYLES_PLAIN_RUN),
      textRun('，'),
      textRun(CHINESE_STYLES_DIRECT_COLOR_RUN, { rPr: '<w:color w:val="C00000"/>' }),
      textRun('。'),
    ]),
    paragraph('PaperReferenceHeading', [textRun('参考文献')]),
    paragraph('PaperReference', [
      textRun('[1] 张三. 生成式人工智能与学术写作[J]. 科研管理, 2024, 45(3): 12-20.'),
    ]),
    paragraph('PaperReference', [
      textRun('[2] 李四, 王五. 科研诚信的基本问题[M]. 北京: 科学出版社, 2023: 45-60.'),
    ]),
    paragraph('PaperReference', [
      textRun('[3] UNESCO. '),
      textRun('Guidance for generative AI in education and research', { style: 'PaperLatin' }),
      textRun('[R]. Paris: UNESCO, 2023.'),
    ]),
  ].join('');
}

// A4（11906×16838 twips），上下 2cm、左右 2.5cm；不写 docGrid，避免不同渲染器行距叠加差异。
const section =
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
  '<w:pgMar w:top="1134" w:right="1418" w:bottom="1134" w:left="1418" w:header="708" w:footer="708" w:gutter="0"/>' +
  '<w:cols w:space="425"/></w:sectPr>';

export async function buildChineseStyles() {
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
    ['word/document.xml', wrapBody(paragraphs() + section)],
    [
      'word/_rels/document.xml.rels',
      relsXml([{ id: 'rId1', type: `${R_NS}/styles`, target: 'styles.xml' }]),
    ],
    ['word/styles.xml', styles],
  ]);
}
