// theme-styles.docx 的独立期望值：不调用被测主题/样式解析器推算。
const direct = { kind: 'direct' };
const paragraph = (styleId) => ({ kind: 'paragraphStyle', styleId });
const themeColor = (ref, scheme, extra = {}) => ({ kind: 'color', ref, scheme, ...extra });
const themeFont = (ref, family, extra = {}) => ({ kind: 'font', ref, family, ...extra });
const directColor = (ref, scheme, extra = {}) => ({
  ...direct,
  theme: themeColor(ref, scheme, extra),
});

export const THEME_STYLES = [
  // 01–03：标准地图色 tint/shade（含 Python colorsys 参考值与 fallback 覆盖）。
  {
    formats: [
      {
        direct: { color: '#FF0000' },
        effective: { color: '#8FAADC' },
        resolution: 'complete',
        sources: { color: directColor('accent1', 'accent1', { tint: '99' }) },
      },
    ],
    hints: ['color:#8FAADC'],
  },
  {
    formats: [
      {
        direct: { color: '#FF0000' },
        effective: { color: '#2F5496' },
        resolution: 'complete',
        sources: { color: directColor('accent1', 'accent1', { shade: 'BF' }) },
      },
    ],
    hints: ['color:#2F5496'],
  },
  {
    formats: [
      {
        direct: { color: '#00FF00' },
        effective: { color: '#C55A11' },
        resolution: 'complete',
        sources: { color: directColor('accent2', 'accent2', { shade: 'BF' }) },
      },
    ],
    hints: ['color:#C55A11'],
  },
  // 04–08：clrSchemeMapping 自定义映射与 sysClr@lastClr。
  {
    formats: [
      {
        direct: { color: '#FF0000' },
        effective: { color: '#223344' },
        resolution: 'complete',
        sources: { color: directColor('text1', 'dk2') },
      },
    ],
    hints: ['color:#223344'],
  },
  {
    formats: [
      {
        direct: { color: '#FF0000' },
        effective: { color: '#EEDDCC' },
        resolution: 'complete',
        sources: { color: directColor('background1', 'lt2') },
      },
    ],
    hints: ['color:#EEDDCC'],
  },
  {
    formats: [
      {
        direct: { color: '#FF0000' },
        effective: { color: '#A5A5A5' },
        resolution: 'complete',
        sources: { color: directColor('hyperlink', 'accent3') },
      },
    ],
    hints: ['color:#A5A5A5'],
  },
  {
    formats: [
      {
        direct: { color: '#00FF00' },
        effective: { color: '#FFC000' },
        resolution: 'complete',
        sources: { color: directColor('followedHyperlink', 'accent4') },
      },
    ],
    hints: ['color:#FFC000'],
  },
  {
    formats: [
      {
        direct: { color: '#FF0000' },
        effective: { color: '#111111' },
        resolution: 'complete',
        sources: { color: directColor('dark1', 'dk1') },
      },
    ],
    hints: ['color:#111111'],
  },
  // 09：四槽主题字体与中文 Hans 脚本；fallback 字体值全部与主题不同。
  {
    formats: [
      {
        direct: {
          fonts: {
            ascii: 'Fallback A',
            hAnsi: 'Fallback H',
            eastAsia: '备用中文字体',
            cs: 'Fallback CS',
          },
        },
        effective: {
          fonts: {
            ascii: 'Major Latin Serif',
            hAnsi: 'Minor Latin Sans',
            eastAsia: '思源宋体',
            cs: 'Major CS Arabic',
          },
        },
        resolution: 'complete',
        sources: {
          fonts: {
            ascii: { ...direct, theme: themeFont('majorAscii', 'major') },
            hAnsi: { ...direct, theme: themeFont('minorAscii', 'minor') },
            eastAsia: { ...direct, theme: themeFont('majorEastAsia', 'major', { script: 'Hans' }) },
            cs: { ...direct, theme: themeFont('majorBidi', 'major') },
          },
        },
      },
    ],
  },
  // 10：下划线主题色与 tint；fallback 颜色不同。
  {
    formats: [
      {
        direct: { underline: { style: 'single', color: '#00FF00' } },
        effective: { underline: { style: 'single', color: '#A5A5A5' } },
        resolution: 'complete',
        sources: {
          underline: { style: direct, color: directColor('hyperlink', 'accent3') },
        },
      },
      {
        direct: { underline: { style: 'double', color: '#00FF00' } },
        effective: { underline: { style: 'double', color: '#8FAADC' } },
        resolution: 'complete',
        sources: {
          underline: {
            style: direct,
            color: directColor('accent1', 'accent1', { tint: '99' }),
          },
        },
      },
    ],
    hints: ['underline:single', 'underline:double'],
  },
  // 11：底纹 pattern 来自直接值，fill/color 由 themeFill/themeColor 解析覆盖。
  {
    formats: [
      {
        direct: { shading: { pattern: 'pct25', color: '#00FF00', fill: '#FFFF00' } },
        effective: { shading: { pattern: 'pct25', fill: '#8FAADC', color: '#ED7D31' } },
        resolution: 'complete',
        sources: {
          shading: {
            pattern: direct,
            fill: directColor('accent1', 'accent1', { tint: '99' }),
            color: directColor('accent2', 'accent2'),
          },
        },
      },
    ],
    hints: ['shading:pct25', 'shading:#8FAADC'],
  },
  // 12：段落样式 Advanced 继承主题色与高级字符属性（样式中 smallCaps=0 表示不切换，不产生字段）。
  {
    formats: [
      {
        direct: {},
        effective: {
          caps: true,
          hidden: true,
          color: '#4472C4',
          spacingPt: 2,
          scalePercent: 150,
        },
        resolution: 'complete',
        sources: {
          caps: paragraph('Advanced'),
          hidden: paragraph('Advanced'),
          color: { ...paragraph('Advanced'), theme: themeColor('accent1', 'accent1') },
          spacingPt: paragraph('Advanced'),
          scalePercent: paragraph('Advanced'),
        },
      },
    ],
    hints: ['caps', 'hidden', 'spacing:2pt', 'scale:150%', 'color:#4472C4'],
  },
  // 13：直接格式关闭 caps/hidden、按 toggle 反转出 smallCaps，并覆盖数值与颜色。
  {
    formats: [
      {
        direct: {
          caps: false,
          smallCaps: true,
          hidden: false,
          color: '#123456',
          spacingPt: -0.5,
          scalePercent: 80,
        },
        effective: {
          caps: false,
          smallCaps: true,
          hidden: false,
          color: '#123456',
          spacingPt: -0.5,
          scalePercent: 80,
        },
        resolution: 'complete',
        sources: {
          caps: direct,
          smallCaps: direct,
          hidden: direct,
          color: direct,
          spacingPt: direct,
          scalePercent: direct,
        },
      },
    ],
    hints: [
      'caps:off',
      'smallCaps',
      'hidden:off',
      'spacing:-0.5pt',
      'scale:80%',
      'color:#123456',
      'explicitOff',
    ],
  },
  // 14：直接高级字符属性。
  {
    formats: [
      {
        direct: {
          caps: true,
          hidden: true,
          spacingPt: 0,
          scalePercent: 200,
        },
        effective: {
          caps: true,
          hidden: true,
          spacingPt: 0,
          scalePercent: 200,
        },
        resolution: 'complete',
        sources: {
          caps: direct,
          hidden: direct,
          spacingPt: direct,
          scalePercent: direct,
        },
      },
    ],
    hints: ['caps', 'hidden', 'spacing:0pt', 'scale:200%'],
  },
  // 15：显式关闭高级字符属性，compact 追加 explicitOff。
  {
    formats: [
      {
        direct: { caps: false, smallCaps: false, hidden: false },
        effective: { caps: false, smallCaps: false, hidden: false },
        resolution: 'complete',
        sources: {
          caps: direct,
          smallCaps: direct,
          hidden: direct,
        },
      },
    ],
    hints: ['caps:off', 'smallCaps:off', 'hidden:off', 'explicitOff'],
  },
];
