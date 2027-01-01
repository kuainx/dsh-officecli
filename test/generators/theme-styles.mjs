import { REL_TYPE, R_NS, W_NS, relsXml, wrapBody, zipEntries } from '../fixtures/docx.mjs';

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const THEME_NS = `${R_NS}/theme`;
const SETTINGS_NS = `${R_NS}/settings`;
const STYLES_NS = `${R_NS}/styles`;

const run = (text, props = '') =>
  `<w:r>${props === '' ? '' : `<w:rPr>${props}</w:rPr>`}<w:t>${text}</w:t></w:r>`;
const para = (inner, pStyle) =>
  `<w:p>${pStyle === undefined ? '' : `<w:pPr><w:pStyle w:val="${pStyle}"/></w:pPr>`}${inner}</w:p>`;

// 完整独立主题：覆盖 sysClr/srgbClr、major/minor 四槽与中文等脚本字体。
const fmtScheme =
  '<a:fmtScheme name="Theme Styles">' +
  '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
  '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
  '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>' +
  '<a:lnStyleLst><a:ln w="6350" cap="flat"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
  '<a:ln w="12700" cap="flat"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
  '<a:ln w="19050" cap="flat"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
  '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>' +
  '<a:effectStyle><a:effectLst/></a:effectStyle>' +
  '<a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
  '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
  '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
  '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>' +
  '</a:fmtScheme>';

const theme =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  `<a:theme xmlns:a="${A_NS}" name="Theme Styles">` +
  '<a:themeElements>' +
  '<a:clrScheme name="Theme Styles">' +
  '<a:dk1><a:sysClr val="windowText" lastClr="111111"/></a:dk1>' +
  '<a:lt1><a:sysClr val="window" lastClr="F2F2F2"/></a:lt1>' +
  '<a:dk2><a:srgbClr val="223344"/></a:dk2>' +
  '<a:lt2><a:srgbClr val="EEDDCC"/></a:lt2>' +
  '<a:accent1><a:srgbClr val="4472C4"/></a:accent1>' +
  '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
  '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>' +
  '<a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
  '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>' +
  '<a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
  '<a:hlink><a:srgbClr val="0563C1"/></a:hlink>' +
  '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>' +
  '</a:clrScheme>' +
  '<a:fontScheme name="Theme Styles">' +
  '<a:majorFont><a:latin typeface="Major Latin Serif"/><a:ea typeface="Major EA Song"/>' +
  '<a:cs typeface="Major CS Arabic"/>' +
  '<a:font script="Hans" typeface="思源宋体"/><a:font script="Hant" typeface="思源宋體"/>' +
  '<a:font script="Jpan" typeface="Noto Serif JP"/><a:font script="Hang" typeface="맑은 고딕"/>' +
  '</a:majorFont>' +
  '<a:minorFont><a:latin typeface="Minor Latin Sans"/><a:ea typeface="Minor EA DengXian"/>' +
  '<a:cs typeface="Minor CS"/>' +
  '<a:font script="Hans" typeface="等线"/><a:font script="Hant" typeface="等線"/>' +
  '</a:minorFont>' +
  '</a:fontScheme>' +
  fmtScheme +
  '</a:themeElements></a:theme>';

// themeFontLang 在 clrSchemeMapping 之前；映射把 text1/background1/hyperlink 指到非同名槽位。
const settings =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  `<w:settings xmlns:w="${W_NS}">` +
  '<w:themeFontLang w:val="en-US" w:eastAsia="zh-CN"/>' +
  '<w:clrSchemeMapping w:bg1="light2" w:t1="dark2" w:bg2="light1" w:t2="dark1" ' +
  'w:accent1="accent1" w:accent2="accent2" w:accent3="accent3" w:accent4="accent4" ' +
  'w:accent5="accent5" w:accent6="accent6" w:hyperlink="accent3" w:followedHyperlink="accent4"/>' +
  '</w:settings>';

// Advanced 样式提供主题色与高级字符属性的继承基线，供直接格式覆盖/反转。
const styles =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  `<w:styles xmlns:w="${W_NS}">` +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Advanced"><w:name w:val="Advanced"/>' +
  '<w:rPr><w:caps/><w:smallCaps w:val="0"/><w:vanish/>' +
  '<w:color w:val="FF0000" w:themeColor="accent1"/>' +
  '<w:spacing w:val="40"/><w:w w:val="150"/></w:rPr></w:style>' +
  '</w:styles>';

const paragraphs = [
  // 01–03：标准地图色 accent1/accent2 的 tint/shade；fallback 均与主题结果不同。
  para(
    run(
      'THEME-01 accent1 tint99',
      '<w:color w:val="FF0000" w:themeColor="accent1" w:themeTint="99"/>',
    ),
  ),
  para(
    run(
      'THEME-02 accent1 shadeBF',
      '<w:color w:val="FF0000" w:themeColor="accent1" w:themeShade="BF"/>',
    ),
  ),
  para(
    run(
      'THEME-03 accent2 shadeBF',
      '<w:color w:val="00FF00" w:themeColor="accent2" w:themeShade="BF"/>',
    ),
  ),
  // 04–08：clrSchemeMapping 自定义映射与 sysClr@lastClr。
  para(run('THEME-04 text1 mapped dark2', '<w:color w:val="FF0000" w:themeColor="text1"/>')),
  para(
    run(
      'THEME-05 background1 mapped light2',
      '<w:color w:val="FF0000" w:themeColor="background1"/>',
    ),
  ),
  para(
    run('THEME-06 hyperlink mapped accent3', '<w:color w:val="FF0000" w:themeColor="hyperlink"/>'),
  ),
  para(
    run(
      'THEME-07 followed mapped accent4',
      '<w:color w:val="00FF00" w:themeColor="followedHyperlink"/>',
    ),
  ),
  para(run('THEME-08 sysClr lastClr', '<w:color w:val="FF0000" w:themeColor="dark1"/>')),
  // 09：四槽主题字体，ascii/hAnsi 分别用 majorAscii/minorAscii，中文按 themeFontLang→Hans 脚本。
  para(
    run(
      'THEME-09 theme fonts and Hans script',
      '<w:rFonts w:ascii="Fallback A" w:hAnsi="Fallback H" w:eastAsia="备用中文字体" w:cs="Fallback CS" ' +
        'w:asciiTheme="majorAscii" w:hAnsiTheme="minorAscii" w:eastAsiaTheme="majorEastAsia" w:cstheme="majorBidi"/>',
    ),
  ),
  // 10：同一段两个 run 分别验证下划线主题色与 tint。
  para(
    run(
      'THEME-10a underline theme color',
      '<w:u w:val="single" w:color="00FF00" w:themeColor="hyperlink"/>',
    ) +
      run(
        'THEME-10b underline tint',
        '<w:u w:val="double" w:color="00FF00" w:themeColor="accent1" w:themeTint="99"/>',
      ),
  ),
  // 11：底纹前景色（themeColor）与填充（themeFill）分别解析，fallback 均不同。
  para(
    run(
      'THEME-11 shading fill and color',
      '<w:shd w:val="pct25" w:color="00FF00" w:themeColor="accent2" w:fill="FFFF00" ' +
        'w:themeFill="accent1" w:themeFillTint="99"/>',
    ),
  ),
  // 12–13：段落样式继承主题色/高级属性；直接格式关闭 caps/hidden、开启 smallCaps 并覆盖数值与颜色。
  para(run('THEME-12 style inherited'), 'Advanced'),
  para(
    run(
      'THEME-13 direct overrides style',
      '<w:caps w:val="0"/><w:smallCaps w:val="1"/><w:vanish w:val="0"/><w:color w:val="123456"/>' +
        '<w:spacing w:val="-10"/><w:w w:val="80"/>',
    ),
    'Advanced',
  ),
  // 14–15：直接声明高级属性与显式关闭；caps/smallCaps 互斥，样本只启用 caps。
  para(
    run('THEME-14 direct advanced', '<w:caps/><w:vanish/><w:spacing w:val="0"/><w:w w:val="200"/>'),
  ),
  para(
    run(
      'THEME-15 explicit off',
      '<w:caps w:val="0"/><w:smallCaps w:val="false"/><w:vanish w:val="0"/>',
    ),
  ),
];

export async function buildThemeStyles() {
  const types =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' +
    '<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
    '</Types>';
  return zipEntries([
    ['[Content_Types].xml', types],
    [
      '_rels/.rels',
      relsXml([{ id: 'rId1', type: REL_TYPE.officeDocument, target: 'word/document.xml' }]),
    ],
    ['word/document.xml', wrapBody(paragraphs.join(''))],
    [
      'word/_rels/document.xml.rels',
      relsXml([
        { id: 'rIdStyles', type: STYLES_NS, target: 'styles.xml' },
        { id: 'rIdSettings', type: SETTINGS_NS, target: 'settings.xml' },
        { id: 'rIdTheme', type: THEME_NS, target: 'theme/theme1.xml' },
      ]),
    ],
    ['word/styles.xml', styles],
    ['word/settings.xml', settings],
    ['word/theme/theme1.xml', theme],
  ]);
}
