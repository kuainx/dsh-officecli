// T12：六条 OMML 规范化规则与逐式无损判定的正反例。
import test from 'node:test';
import assert from 'node:assert/strict';
import { compareFormula } from '../lib/src/core/docx/compare.js';
import {
  DEFAULT_RPR,
  M_NS,
  W_NS,
  defaultRun,
  delim,
  frac,
  func,
  math,
  nary,
  r,
  wrpr,
} from './fixtures/omml.mjs';

function check({
  original,
  rebuilt,
  mode = 'inline',
  rtMode,
  latex = 'x',
  baseline = 22,
  align,
  error,
  warnings = [],
}) {
  const loc = {
    id: 'eq-1',
    part: '/document',
    xpath: '/w:document/w:body/w:p[1]/m:oMath[1]',
    path: '/body/p[1]/oMath[1]',
    parent: '/body/p[1]',
    mode,
    omml: original,
    ...(align ? { align } : {}),
    baseline,
  };
  const rt = {
    id: 'eq-1',
    path: loc.path,
    mode: rtMode ?? mode,
    original: original ?? '',
    ...(latex !== undefined ? { latex } : {}),
    ...(rebuilt !== undefined ? { rebuilt } : {}),
    warnings,
    ...(error ? { error } : {}),
  };
  return compareFormula(loc, rt);
}

function expectLoosy(verdict, pattern) {
  assert.equal(verdict.lossless, false);
  assert.ok(verdict.lossyReasons.length > 0, '有损判定必须给出首个差异原因');
  if (pattern) assert.match(verdict.lossyReasons[0], pattern);
}

test('词法差异可合并，语义与样式边界不可合并', () => {
  // 规则 1/2/3/6：不同前缀、缩进空白、xml:space、默认字体包装与等价相邻 run 可合并。
  const prefixOnly = {
    original: math(defaultRun('a') + defaultRun('+b')),
    rebuilt:
      `<mm:oMath xmlns:mm="${M_NS}" xmlns:w="${W_NS}">\n` +
      `  <mm:r><mm:t xml:space="preserve">a+b</mm:t></mm:r>\n` +
      `</mm:oMath>`,
  };
  assert.equal(check(prefixOnly).lossless, true);
  // 对称：默认包装只出现在重建侧同样可合并。
  assert.equal(
    check({ original: math(r('a+b')), rebuilt: math(defaultRun('a') + defaultRun('+b')) }).lossless,
    true,
  );

  const wrongNamespace = {
    original: math(r('x')),
    rebuilt: `<m:oMath xmlns:m="${M_NS}/wrong"><m:r><m:t>x</m:t></m:r></m:oMath>`,
  };
  assert.equal(check(wrongNamespace).lossless, false);
  assert.match(check(wrongNamespace).lossyReasons[0], /^namespace-diff:/);

  // 积分主体被截断：scope 边界差异必须暴露，不受标签预判影响。
  const shortIntegral = {
    original: math(
      nary(r('0'), r('∞'), r('f(x)dx'), '<m:chr m:val="∫"/><m:limLoc m:val="subSup"/>'),
    ),
    rebuilt: math(nary(r('0'), r('∞'), r('f'), '<m:limLoc m:val="subSup"/>') + r('(x)dx')),
  };
  expectLoosy(check(shortIntegral), /m:nary.*m:e/);
  assert.equal(check(shortIntegral).lossyReasons[0].startsWith('scope-diff:'), true);
});

test('六条规范化规则的正反例', () => {
  // 规则 1：属性无序，m:t 内正文字符与空格严格保留。
  assert.equal(
    check({
      original: math(
        r('x', {
          wrpr: wrpr('<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'),
        }),
      ),
      rebuilt: math(
        r('x', {
          wrpr: wrpr('<w:rFonts w:hAnsi="Times New Roman" w:ascii="Times New Roman"/>'),
        }),
      ),
    }).lossless,
    true,
  );
  assert.equal(
    check({
      original: math(delim(r('x'), '<m:begChr m:val="["/><m:endChr m:val="]"/>')),
      rebuilt: math(delim(r('x'), '<m:begChr m:val="["/><m:endChr m:val="]"/>')),
    }).lossless,
    true,
  );
  assert.equal(
    check({
      original: math(r('a b', { tAttrs: ' xml:space="preserve"' })),
      rebuilt: math(r('a b')),
    }).lossless,
    true,
  );
  expectLoosy(check({ original: math(r('a b')), rebuilt: math(r('ab')) }), /\/m:t/);
  expectLoosy(check({ original: math(r('a b')), rebuilt: math(r('a  b')) }), /\/m:t/);

  // 规则 2：默认 ctrlPr/proofErr/rsid/书签锚点剥离；修订、OLE、绘图必须保留。
  assert.equal(
    check({
      original: math(
        frac(
          defaultRun('a'),
          defaultRun('b'),
          `<m:ctrlPr>${DEFAULT_RPR}</m:ctrlPr><m:type m:val="bar"/>`,
        ),
      ),
      rebuilt: math(frac(r('a'), r('b'))),
    }).lossless,
    true,
  );
  expectLoosy(
    check({
      original: math(frac(r('a'), r('b'), `<m:ctrlPr>${wrpr('<w:b/>')}</m:ctrlPr>`)),
      rebuilt: math(frac(r('a'), r('b'))),
    }),
    /m:ctrlPr|w:b/,
  );
  assert.equal(
    check({
      original: math(
        `<w:bookmarkStart w:id="0" w:name="bm"/>` +
          `<w:proofErr w:type="spellStart"/>` +
          defaultRun('x').replace('<m:r>', '<m:r w:rsidR="00AB12CD">') +
          `<w:bookmarkEnd w:id="0"/>`,
      ),
      rebuilt: math(r('x')),
    }).lossless,
    true,
  );
  expectLoosy(
    check({
      original: math(`<w:ins w:id="1" w:author="a">${r('x')}</w:ins>`),
      rebuilt: math(r('x')),
    }),
    /w:ins/,
  );
  expectLoosy(
    check({
      original: math(`<w:object>${r('x')}</w:object>`),
      rebuilt: math(r('x')),
    }),
    /w:object/,
  );
  expectLoosy(
    check({
      original: math(`<w:drawing/>${r('x')}`),
      rebuilt: math(r('x')),
    }),
    /w:drawing/,
  );

  // 规则 3：默认 Cambria Math、语言、与宿主一致的基线字号消解；样式保留参与比对。
  assert.equal(
    check({
      original: math(
        r('x', {
          wrpr: wrpr(
            `<w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>` +
              `<w:lang w:val="en-US"/><w:sz w:val="22"/><w:szCs w:val="22"/>`,
          ),
        }),
      ),
      rebuilt: math(r('x')),
    }).lossless,
    true,
  );
  expectLoosy(
    check({
      original: math(
        r('x', {
          wrpr: wrpr(`<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>`),
        }),
      ),
      rebuilt: math(r('x')),
    }),
    /w:rFonts/,
  );
  expectLoosy(
    check({
      original: math(r('x', { wrpr: wrpr('<w:rFonts w:ascii="Cambria Math" w:hAnsi="宋体"/>') })),
      rebuilt: math(r('x')),
    }),
    /w:rFonts/,
  );
  expectLoosy(
    check({
      original: math(r('x', { wrpr: wrpr('<w:sz w:val="32"/>') })),
      rebuilt: math(r('x')),
    }),
    /w:sz/,
  );
  assert.equal(
    check({
      original: math(r('x', { wrpr: wrpr('<w:sz w:val="32"/><w:szCs w:val="32"/>') })),
      rebuilt: math(r('x', { wrpr: wrpr('<w:sz w:val="32"/><w:szCs w:val="32"/>') })),
      baseline: 32,
    }).lossless,
    true,
  );
  assert.equal(
    check({
      original: math(r('x', { wrpr: wrpr('<w:color w:val="FF0000"/>') })),
      rebuilt: math(r('x', { wrpr: wrpr('<w:color w:val="FF0000"/>') })),
    }).lossless,
    true,
  );
  expectLoosy(
    check({
      original: math(r('x', { wrpr: wrpr('<w:color w:val="FF0000"/>') })),
      rebuilt: math(r('x')),
    }),
    /w:color/,
  );
  expectLoosy(
    check({
      original: math(r('x', { wrpr: wrpr('<w:shd w:val="clear" w:fill="FFFF00"/>') })),
      rebuilt: math(r('x')),
    }),
    /w:shd/,
  );
  expectLoosy(
    check({
      original: math(r('x', { wrpr: wrpr('<w:u w:val="single"/>') })),
      rebuilt: math(r('x')),
    }),
    /w:u/,
  );

  // 规则 4：布尔属性统一与默认属性折叠。
  const rad = (radPr) =>
    math(
      `<m:rad>${radPr ? `<m:radPr>${radPr}</m:radPr>` : ''}<m:deg/><m:e>${r('x')}</m:e></m:rad>`,
    );
  assert.equal(
    check({ original: rad('<m:degHide m:val="1"/>'), rebuilt: rad('<m:degHide m:val="true"/>') })
      .lossless,
    true,
  );
  assert.equal(
    check({ original: rad('<m:degHide m:val="on"/>'), rebuilt: rad('<m:degHide/>') }).lossless,
    true,
  );
  assert.equal(check({ original: rad('<m:degHide m:val="0"/>'), rebuilt: rad('') }).lossless, true);
  expectLoosy(check({ original: rad('<m:degHide m:val="true"/>'), rebuilt: rad('') }), /m:degHide/);
  assert.equal(
    check({
      original: math(frac(r('a'), r('b'), '<m:type m:val="bar"/>')),
      rebuilt: math(frac(r('a'), r('b'))),
    }).lossless,
    true,
  );
  expectLoosy(
    check({
      original: math(frac(r('a'), r('b'), '<m:type m:val="skw"/>')),
      rebuilt: math(frac(r('a'), r('b'))),
    }),
    /m:type/,
  );
  assert.equal(
    check({
      original: math(delim(r('x'), '<m:begChr m:val="("/><m:endChr m:val=")"/>')),
      rebuilt: math(delim(r('x'))),
    }).lossless,
    true,
  );
  expectLoosy(
    check({
      original: math(delim(r('x'), '<m:begChr m:val="["/><m:endChr m:val="]"/>')),
      rebuilt: math(delim(r('x'))),
    }),
    /m:begChr/,
  );
  assert.equal(
    check({
      original: math(nary(r('0'), r('1'), r('x'), '<m:chr m:val="∫"/>')),
      rebuilt: math(nary(r('0'), r('1'), r('x'))),
    }).lossless,
    true,
  );
  expectLoosy(
    check({
      original: math(nary(r('0'), r('1'), r('x'), '<m:chr m:val="∑"/>')),
      rebuilt: math(nary(r('0'), r('1'), r('x'))),
    }),
    /m:chr/,
  );
  const groupChr = (pr) =>
    math(
      `<m:groupChr>${pr ? `<m:groupChrPr>${pr}</m:groupChrPr>` : ''}<m:e>${r('x')}</m:e></m:groupChr>`,
    );
  assert.equal(
    check({
      original: groupChr('<m:vertJc m:val="bot"/>'),
      rebuilt: groupChr(''),
    }).lossless,
    true,
  );
  expectLoosy(
    check({
      original: groupChr('<m:vertJc m:val="top"/>'),
      rebuilt: groupChr(''),
    }),
    /m:vertJc/,
  );
  assert.equal(
    check({
      original: math(r('x', { wrpr: wrpr('<w:b w:val="1"/>') })),
      rebuilt: math(r('x', { wrpr: wrpr('<w:b/>') })),
    }).lossless,
    true,
  );

  // 规则 5：正体函数节点归一；带额外属性或样式的复合函数参数不猜测。
  const uprightSin = r('sin', { mrpr: '<m:rPr><m:nor/></m:rPr>' });
  assert.equal(
    check({
      original: math(func(r('sin'), r('x'))),
      rebuilt: math(uprightSin + r('x')),
    }).lossless,
    true,
  );
  assert.equal(
    check({
      original: math(func(r('sin'), frac(r('1'), r('x')))),
      rebuilt: math(uprightSin + frac(r('1'), r('x'))),
    }).lossless,
    true,
  );
  expectLoosy(
    check({
      original: math(func(r('sin'), r('x'), `<m:ctrlPr>${wrpr('<w:b/>')}</m:ctrlPr>`)),
      rebuilt: math(uprightSin + r('x')),
    }),
    /m:func/,
  );
  expectLoosy(
    check({
      original: math(func(r('sin', { wrpr: wrpr('<w:color w:val="FF0000"/>') }), r('x'))),
      rebuilt: math(uprightSin + r('x')),
    }),
    /m:func/,
  );

  // 规则 6：同父相邻同样式 run 合并与空 run 剔除；不跨越容器边界。
  assert.equal(check({ original: math(r('x') + r('+y')), rebuilt: math(r('x+y')) }).lossless, true);
  assert.equal(
    check({
      original: math(`<m:r><m:t></m:t></m:r>` + r('a')),
      rebuilt: math(r('a')),
    }).lossless,
    true,
  );
  expectLoosy(
    check({
      original: math(r('x') + r('y', { wrpr: wrpr('<w:color w:val="FF0000"/>') })),
      rebuilt: math(r('xy', { wrpr: wrpr('<w:color w:val="FF0000"/>') })),
    }),
    /m:r/,
  );
  assert.equal(
    check({
      original: math(frac(r('a') + r('b'), r('c') + r('d'))),
      rebuilt: math(frac(r('ab'), r('cd'))),
    }).lossless,
    true,
  );
  expectLoosy(
    check({
      original: math(`<m:sSup><m:e>${r('x')}</m:e><m:sup>${r('2')}</m:sup></m:sSup>`),
      rebuilt: math(r('x2')),
    }),
    /m:sSup/,
  );
  expectLoosy(
    check({
      original: math(frac(r('a'), r('b'))),
      rebuilt: math(frac(r('ab'), '')),
    }),
    /m:f\/m:num/,
  );
});

test('复杂公式结构、块级对齐与转换失败均不能判无损', () => {
  // m:sPre 被压平、m:phant 可见化、m:box 丢失。
  expectLoosy(
    check({
      original: math(
        `<m:sPre><m:sPrePr/><m:sub>${r('a')}</m:sub><m:sup>${r('b')}</m:sup>` +
          `<m:e>${r('X')}</m:e></m:sPre>`,
      ),
      rebuilt: math(r('a') + r('b') + r('X')),
    }),
    /m:sPre/,
  );
  expectLoosy(
    check({
      original: math(`<m:phant><m:phantPr/><m:e>${r('x')}</m:e></m:phant>`),
      rebuilt: math(r('x')),
    }),
    /m:phant/,
  );
  expectLoosy(
    check({
      original: math(`<m:box><m:boxPr/><m:e>${r('x')}</m:e></m:box>`),
      rebuilt: math(r('x')),
    }),
    /m:box/,
  );

  // 块级公式对齐信息：一致可无损，丢失或含额外排版属性则有损。
  const para = (inner) =>
    math(`${inner}<m:oMath><m:f><m:num>${r('a')}</m:num><m:den>${r('b')}</m:den></m:f></m:oMath>`, {
      root: 'oMathPara',
    });
  const jc = '<m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>';
  assert.equal(
    check({
      original: para(jc),
      rebuilt: para(jc),
      mode: 'display',
    }).lossless,
    true,
  );
  expectLoosy(
    check({
      original: para(jc),
      rebuilt: para(''),
      mode: 'display',
    }),
    /m:oMathParaPr|m:jc/,
  );
  expectLoosy(
    check({
      original: para('<m:oMathParaPr><m:jc m:val="center"/><m:extra m:val="1"/></m:oMathParaPr>'),
      rebuilt: para(jc),
      mode: 'display',
    }),
    /m:extra/,
  );

  // 转换错误、告警与空输出一律不能判无损。
  expectLoosy(
    check({ original: math(r('x')), rebuilt: '', latex: undefined, error: 'empty-latex' }),
    /^conversion-error:empty-latex$/,
  );
  expectLoosy(
    check({
      original: math(r('x')),
      rebuilt: math(r('x')),
      warnings: ['unrecognized_latex_command: \\foo'],
    }),
    /^conversion-warning:.*unrecognized_latex_command/,
  );
  expectLoosy(check({ original: math(r('x')) }), /^missing-rebuilt$/);
  expectLoosy(check({ original: math(r('x')), rebuilt: '   ' }), /^empty-rebuilt$/);
  expectLoosy(check({ original: math(r('x')), rebuilt: math(r('x')), latex: '' }), /^empty-latex$/);
  expectLoosy(check({ rebuilt: math(r('x')) }), /^missing-original-omml$/);
  expectLoosy(
    check({
      original:
        '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x',
      rebuilt: math(r('x')),
    }),
    /^invalid-original-omml:/,
  );
  expectLoosy(
    check({
      original: `<m:oMath xmlns:m="${M_NS}"><!DOCTYPE x><m:r><m:t>x</m:t></m:r></m:oMath>`,
      rebuilt: math(r('x')),
    }),
    /^invalid-original-omml:/,
  );
  expectLoosy(
    check({ original: math(r('x')), rebuilt: '<m:oMath><m:r></m:oMath>' }),
    /^invalid-rebuilt-omml:/,
  );

  // 不把规范化结果写回原 XML，重复判定稳定。
  const original = math(defaultRun('a') + defaultRun('+b'));
  const input = { original, rebuilt: math(r('a+b')) };
  const first = check(input);
  const second = check(input);
  assert.deepEqual(first, { lossless: true, lossyReasons: [] });
  assert.deepEqual(second, first);
  assert.equal(input.original, original);
});
