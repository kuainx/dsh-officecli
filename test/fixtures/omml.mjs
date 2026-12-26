// T12+ 共用夹具：构造 OMML / WordprocessingML 片段，便于成对测试规范化规则。
export const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export function escapeText(text) {
  return String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

/** 包装为公式根元素（默认 m:oMath），可指定前缀、命名空间 URI 与根元素名。 */
export function math(inner, { prefix = 'm', ns = M_NS, root = 'oMath', xmlAttrs = '' } = {}) {
  return (
    `<${prefix}:${root} xmlns:${prefix}="${ns}" xmlns:w="${W_NS}"${xmlAttrs}>` +
    `${inner}</${prefix}:${root}>`
  );
}

/** 公式文本 run；可选择附加 m:rPr、w:rPr 与 m:t 属性。 */
export function r(text, { mrpr = '', wrpr = '', tAttrs = '' } = {}) {
  return `<m:r>${mrpr}${wrpr}<m:t${tAttrs}>${escapeText(text)}</m:t></m:r>`;
}

export function wrpr(inner) {
  return `<w:rPr>${inner}</w:rPr>`;
}

export function rfonts(attrs = 'w:ascii="Cambria Math" w:hAnsi="Cambria Math"') {
  return `<w:rFonts ${attrs}/>`;
}

export const DEFAULT_RPR = wrpr(rfonts());

export function defaultRun(text, options = {}) {
  return r(text, { wrpr: DEFAULT_RPR, ...options });
}

export function frac(num, den, fpr = '') {
  return `<m:f>${fpr ? `<m:fPr>${fpr}</m:fPr>` : ''}<m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;
}

export function delim(body, dpr = '') {
  return `<m:d>${dpr ? `<m:dPr>${dpr}</m:dPr>` : ''}<m:e>${body}</m:e></m:d>`;
}

export function nary(sub, sup, body, naryPr = '') {
  return (
    `<m:nary>${naryPr ? `<m:naryPr>${naryPr}</m:naryPr>` : ''}` +
    `<m:sub>${sub}</m:sub><m:sup>${sup}</m:sup><m:e>${body}</m:e></m:nary>`
  );
}

export function func(fName, body, funcPr = '') {
  return (
    `<m:func>${funcPr ? `<m:funcPr>${funcPr}</m:funcPr>` : ''}` +
    `<m:fName>${fName}</m:fName><m:e>${body}</m:e></m:func>`
  );
}
