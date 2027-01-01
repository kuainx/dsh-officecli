import { REL_TYPE, R_NS, W_NS, relsXml, wrapBody, zipEntries } from '../fixtures/docx.mjs';

const fonts = '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/>';
const red = '<w:color w:val="FF0000"/>';
const blue = '<w:color w:val="0000FF"/>';
const shade = '<w:shd w:val="clear" w:fill="FFFF00"/>';
const highlight = '<w:highlight w:val="green"/>';
const underline = '<w:u w:val="single"/>';
const bi = '<w:b/><w:i/>';
const size = (n) => `<w:sz w:val="${n}"/>`;
const run = (text, props = '') =>
  `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ''}<w:t>${text}</w:t></w:r>`;
const char = (id) => `<w:rStyle w:val="${id}"/>`;

const styles = `<w:styles xmlns:w="${W_NS}">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="BlueText"><w:name w:val="Blue Text"/><w:basedOn w:val="Normal"/><w:rPr>${blue}</w:rPr></w:style>
  <w:style w:type="character" w:styleId="StrongText"><w:name w:val="Strong Text"/><w:rPr><w:b/></w:rPr></w:style>
  <w:style w:type="character" w:styleId="ItalicText"><w:name w:val="Italic Text"/><w:rPr><w:i/></w:rPr></w:style>
</w:styles>`;

// 每段第一个 run 带编号，便于直接用 /body/p[n]/r[1] 定位；不靠 CLI 生成期望值。
function paragraphs() {
  const rows = [];
  const add = (text, props = '', rest = '', style = '') => {
    const id = `STYLE-${String(rows.length + 1).padStart(2, '0')}`;
    const pPr = style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : '';
    rows.push(`<w:p>${pPr}${run(`${id} ${text}`, props)}${rest}</w:p>`);
  };
  add('普通文字 ABC123');
  add('红色文字 ABC123', red);
  add('蓝色文字 ABC123', blue);
  add('黄色底纹 ABC123', shade);
  add('绿色高亮 ABC123', highlight);
  add('加粗文字 ABC123', '<w:b/>');
  add('倾斜文字 ABC123', '<w:i/>');
  add('单下划线 ABC123', underline);
  add('双下划线 ABC123', '<w:u w:val="double"/>');
  add('删除线 ABC123', '<w:strike/>', run('双删除线', '<w:dstrike/>'));
  add('宋体与 Calibri', fonts);
  add('字号 10.5pt', size(21), run('、12pt', size(24)) + run('、16pt', size(32)));
  add('H', '', run('2', '<w:vertAlign w:val="subscript"/>') + run('O'));
  add('X', '', run('2', '<w:vertAlign w:val="superscript"/>'));
  add('粗斜体 ABC123', bi);
  add('加粗下划线 ABC123', '<w:b/>' + underline);
  add('红字黄底 ABC123', red + shade);
  add('蓝色粗斜体下划线 ABC123', bi + blue + underline);
  add('混合字体与字号 ABC123', fonts + red + size(28));
  add('高亮与底纹 ABC123', highlight + shade);
  add(
    '左侧',
    red,
    run('中间', fonts + bi + red + size(28) + underline + shade) + run('右侧', blue),
  );
  const equation = `<m:oMath><m:r><m:rPr><m:sty m:val="bi"/></m:rPr><w:rPr>${red}${underline}${shade}</w:rPr><m:t>x+1</m:t></m:r></m:oMath>`;
  add('中文 ABC123 公式：', bi + blue, equation + run('。公式后文字', highlight));
  add('段落继承蓝色', '', '', 'BlueText');
  add('字符继承加粗', char('StrongText'));
  add('直接红色覆盖蓝色', red, '', 'BlueText');
  add('显式取消加粗', char('StrongText') + '<w:b w:val="0"/>');
  add('显式取消倾斜', char('ItalicText') + '<w:i w:val="0"/>');
  add('清除直接格式后的继承', '', run('直接覆盖对照', red), 'BlueText');
  return rows.join('');
}

export async function buildTextStyles() {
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
