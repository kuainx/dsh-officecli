// style-inheritance.docx 的独立期望值：不调用被测样式解析器推算。
const doc = { kind: 'documentDefaults' };
const p = (styleId) => ({ kind: 'paragraphStyle', styleId });
const c = (styleId) => ({ kind: 'characterStyle', styleId });
const direct = { kind: 'direct' };
const leafFonts = { ascii: 'LeafAscii', hAnsi: 'MidHAnsi', eastAsia: '黑体', cs: 'NormalCS' };
const leafFontSources = { ascii: p('Leaf'), hAnsi: p('Mid'), eastAsia: p('Leaf'), cs: p('Normal') };
const singleUnderline = { style: p('Normal') };

export const STYLE_INHERITANCE = [
  // 01：无 pStyle 时应用默认段落样式 Normal，其余字段来自 docDefaults。
  {
    formats: [
      {
        direct: {},
        effective: {
          bold: true,
          underline: { style: 'single' },
          color: '#111111',
          fontSizePt: 10,
          fonts: {
            ascii: 'BaseAscii',
            hAnsi: 'NormalHAnsi',
            eastAsia: '宋体',
            cs: 'NormalCS',
          },
        },
        resolution: 'complete',
        sources: {
          bold: p('Normal'),
          underline: singleUnderline,
          color: doc,
          fontSizePt: doc,
          fonts: { ascii: doc, hAnsi: p('Normal'), eastAsia: doc, cs: p('Normal') },
        },
      },
    ],
    hints: ['bold', 'underline:single', 'color:#111111'],
  },
  // 02：Normal→Mid→Leaf 三级的颜色、字号、粗斜体与四个字体槽。
  {
    formats: [
      {
        direct: {},
        effective: {
          bold: true,
          italic: true,
          underline: { style: 'single' },
          color: '#0000FF',
          fontSizePt: 12,
          fonts: leafFonts,
        },
        resolution: 'complete',
        sources: {
          bold: p('Normal'),
          italic: p('Mid'),
          underline: singleUnderline,
          color: p('Leaf'),
          fontSizePt: p('Mid'),
          fonts: leafFontSources,
        },
      },
    ],
    hints: ['bold', 'italic', 'underline:single', 'color:#0000FF'],
  },
  // 03：字符样式 CharBase→CharLeaf 叠加段落链；CharLeaf 的粗体反转 Normal 的粗体。
  {
    formats: [
      {
        direct: {},
        characterStyle: 'CharLeaf',
        effective: {
          bold: false,
          italic: true,
          underline: { style: 'single' },
          strike: true,
          color: '#333333',
          fontSizePt: 14,
          fonts: { ascii: 'LeafAscii', hAnsi: 'CharHAnsi', eastAsia: '黑体', cs: 'CharCS' },
        },
        resolution: 'complete',
        sources: {
          bold: c('CharLeaf'),
          italic: p('Mid'),
          underline: singleUnderline,
          strike: c('CharBase'),
          color: c('CharLeaf'),
          fontSizePt: c('CharBase'),
          fonts: {
            ascii: p('Leaf'),
            hAnsi: c('CharBase'),
            eastAsia: p('Leaf'),
            cs: c('CharLeaf'),
          },
        },
      },
    ],
    hints: [
      'characterStyle:CharLeaf',
      'bold:off',
      'italic',
      'underline:single',
      'strike',
      'color:#333333',
    ],
  },
  // 04：直接格式覆盖颜色与 ascii/eastAsia 字体槽，其余继承。
  {
    formats: [
      {
        direct: { color: '#FF0000', fonts: { ascii: 'Arial', eastAsia: '楷体' } },
        effective: {
          bold: true,
          italic: true,
          underline: { style: 'single' },
          color: '#FF0000',
          fontSizePt: 12,
          fonts: { ascii: 'Arial', hAnsi: 'MidHAnsi', eastAsia: '楷体', cs: 'NormalCS' },
        },
        resolution: 'complete',
        sources: {
          bold: p('Normal'),
          italic: p('Mid'),
          underline: singleUnderline,
          color: direct,
          fontSizePt: p('Mid'),
          fonts: { ascii: direct, hAnsi: p('Mid'), eastAsia: direct, cs: p('Normal') },
        },
      },
    ],
    hints: ['color:#FF0000', 'bold', 'italic', 'underline:single'],
  },
  // 05：直接格式显式关闭粗体、斜体与下划线。
  {
    formats: [
      {
        direct: { bold: false, italic: false, underline: { style: 'none' } },
        effective: {
          bold: false,
          italic: false,
          underline: { style: 'none' },
          color: '#0000FF',
          fontSizePt: 12,
          fonts: leafFonts,
        },
        resolution: 'complete',
        sources: {
          bold: direct,
          italic: direct,
          underline: { style: direct },
          color: p('Leaf'),
          fontSizePt: p('Mid'),
          fonts: leafFontSources,
        },
      },
    ],
    hints: ['bold:off', 'italic:off', 'underline:off', 'explicitOff', 'color:#0000FF'],
  },
  // 06：字符样式 CharItalic 反转斜体，再由直接格式显式关闭。
  {
    formats: [
      {
        direct: { italic: false },
        characterStyle: 'CharItalic',
        effective: {
          bold: true,
          italic: false,
          underline: { style: 'single' },
          color: '#0000FF',
          fontSizePt: 12,
          fonts: leafFonts,
        },
        resolution: 'complete',
        sources: {
          bold: p('Normal'),
          italic: direct,
          underline: singleUnderline,
          color: p('Leaf'),
          fontSizePt: p('Mid'),
          fonts: leafFontSources,
        },
      },
    ],
    hints: [
      'italic:off',
      'characterStyle:CharItalic',
      'explicitOff',
      'bold',
      'underline:single',
      'color:#0000FF',
    ],
  },
  // 07：同段三个 run 分别继承段落、引用字符样式、直接覆盖。
  {
    formats: [
      {
        direct: {},
        effective: {
          bold: true,
          italic: true,
          underline: { style: 'single' },
          color: '#0000FF',
          fontSizePt: 12,
          fonts: leafFonts,
        },
        resolution: 'complete',
        sources: {
          bold: p('Normal'),
          italic: p('Mid'),
          underline: singleUnderline,
          color: p('Leaf'),
          fontSizePt: p('Mid'),
          fonts: leafFontSources,
        },
      },
      {
        direct: {},
        characterStyle: 'CharLeaf',
        effective: {
          bold: false,
          italic: true,
          underline: { style: 'single' },
          strike: true,
          color: '#333333',
          fontSizePt: 14,
          fonts: { ascii: 'LeafAscii', hAnsi: 'CharHAnsi', eastAsia: '黑体', cs: 'CharCS' },
        },
        resolution: 'complete',
        sources: {
          bold: c('CharLeaf'),
          italic: p('Mid'),
          underline: singleUnderline,
          strike: c('CharBase'),
          color: c('CharLeaf'),
          fontSizePt: c('CharBase'),
          fonts: {
            ascii: p('Leaf'),
            hAnsi: c('CharBase'),
            eastAsia: p('Leaf'),
            cs: c('CharLeaf'),
          },
        },
      },
      {
        direct: { color: '#FF0000', fonts: { eastAsia: '楷体' } },
        effective: {
          bold: true,
          italic: true,
          underline: { style: 'single' },
          color: '#FF0000',
          fontSizePt: 12,
          fonts: { ascii: 'LeafAscii', hAnsi: 'MidHAnsi', eastAsia: '楷体', cs: 'NormalCS' },
        },
        resolution: 'complete',
        sources: {
          bold: p('Normal'),
          italic: p('Mid'),
          underline: singleUnderline,
          color: direct,
          fontSizePt: p('Mid'),
          fonts: { ascii: p('Leaf'), hAnsi: p('Mid'), eastAsia: direct, cs: p('Normal') },
        },
      },
    ],
    hints: [
      'bold',
      'italic',
      'underline:single',
      'color:#0000FF',
      'characterStyle:CharLeaf',
      'bold:off',
      'strike',
      'color:#333333',
      'color:#FF0000',
      'mixedFont',
      'mixedSize',
    ],
  },
  // 08：显式 pStyle Bare 且无 rPr，仅继承 docDefaults。
  {
    formats: [
      {
        direct: {},
        effective: {
          color: '#111111',
          fontSizePt: 10,
          fonts: { ascii: 'BaseAscii', hAnsi: 'BaseHAnsi', eastAsia: '宋体', cs: 'BaseCS' },
        },
        resolution: 'complete',
        sources: {
          color: doc,
          fontSizePt: doc,
          fonts: { ascii: doc, hAnsi: doc, eastAsia: doc, cs: doc },
        },
      },
    ],
    hints: ['color:#111111'],
  },
];
