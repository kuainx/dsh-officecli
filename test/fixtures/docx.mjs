// T10+ 共用测试夹具：用 yazl 构造最小 OOXML 包，供 DOCX 索引与公式测试使用。
import yazl from 'yazl';

export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
export const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

export const REL_TYPE = {
  officeDocument:
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
  header: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
  footer: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
  footnotes: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes',
  endnotes: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes',
  hyperlink: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
  image: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
};

export function zipEntries(entries) {
  return new Promise((resolve, reject) => {
    const zip = new yazl.ZipFile();
    const chunks = [];
    zip.outputStream.on('data', (chunk) => chunks.push(chunk));
    zip.outputStream.on('error', reject);
    zip.outputStream.on('end', () => resolve(Buffer.concat(chunks)));
    for (const [name, data] of entries) {
      zip.addBuffer(Buffer.isBuffer(data) ? data : Buffer.from(data, 'utf8'), name);
    }
    zip.end();
  });
}

export function relsXml(rels) {
  const items = rels
    .map(
      (r) =>
        `<Relationship Id="${r.id}" Type="${r.type}" Target="${r.target}"${r.mode ? ` TargetMode="${r.mode}"` : ''}/>`,
    )
    .join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PKG_REL_NS}">${items}</Relationships>`;
}

export function wrapBody(body, { w = 'w', m = 'm' } = {}) {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<${w}:document xmlns:${w}="${W_NS}" xmlns:${m}="${M_NS}" xmlns:r="${R_NS}">` +
    `<${w}:body>${body}</${w}:body></${w}:document>`
  );
}

export function partXml(inner, root = 'hdr', { w = 'w', m = 'm' } = {}) {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<${w}:${root} xmlns:${w}="${W_NS}" xmlns:${m}="${M_NS}" xmlns:r="${R_NS}">${inner}</${w}:${root}>`
  );
}

/**
 * 构造最小 DOCX 包：
 * - `body` 或完整 `documentXml` 决定主文档；
 * - `rels` 写 word/_rels/document.xml.rels；
 * - `parts` 为 { 'word/header1.xml': '<w:hdr ...>' } 形式的附加部件；
 * - `extraEntries` 追加原样条目（可制造重复条目），`omitEntries` 可省略默认条目。
 */
export async function buildDocx({
  mainContentType = false,
  body = '',
  documentXml,
  rels = [],
  relsXmlOverride,
  parts = {},
  extraEntries = [],
  omitEntries = [],
  rootRelsXml,
} = {}) {
  const omit = new Set(omitEntries);
  const entries = [];
  entries.push([
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      (mainContentType
        ? '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        : '') +
      '</Types>',
  ]);
  if (!omit.has('_rels/.rels')) {
    entries.push([
      '_rels/.rels',
      rootRelsXml ??
        relsXml([{ id: 'rId1', type: REL_TYPE.officeDocument, target: 'word/document.xml' }]),
    ]);
  }
  for (const [name, data] of Object.entries(parts)) {
    entries.push([name.startsWith('word/') ? name : `word/${name}`, data]);
  }
  entries.push(['word/document.xml', documentXml ?? wrapBody(body)]);
  if (!omit.has('word/_rels/document.xml.rels')) {
    entries.push(['word/_rels/document.xml.rels', relsXmlOverride ?? relsXml(rels)]);
  }
  for (const [name, data] of extraEntries) entries.push([name, data]);
  return zipEntries(entries);
}
