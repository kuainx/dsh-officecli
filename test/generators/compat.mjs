// DOCX 兼容性固定样本生成器（显式运行，不依赖原生 officecli，也不被测试自动调用）。
//
// 用法：node test/generators/compat.mjs [--force]
// 以 assets/empty.docx 为底包，确定性写出 old/new/mixed/conflict 四份小型 DOCX 与独立 manifest.json。
// 已存在的目标默认拒绝覆盖；确认覆盖必须显式传入 --force。
import { createHash } from 'node:crypto';
import { lstat, mkdir, readFile, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import yazl from 'yazl';
import yauzl from 'yauzl';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const PROJECT_ROOT = path.resolve(HERE, '../..');
const COMPAT_DIR = path.join(PROJECT_ROOT, 'test', 'fixtures', 'compat');
const BASE_DOCX = path.join(PROJECT_ROOT, 'assets', 'empty.docx');
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
// yazl 的 DOS 时间戳使用本地时间字段；固定为本地 2020-01-01 00:00:00 并启用
// forceDosTimestamp（不写依赖时区的 UTC 扩展时间戳），再配合 store，保证跨时区字节一致。
const FIXED_DOS_TIMESTAMP = new Date(2020, 0, 1, 0, 0, 0);

export const COMPAT_SAMPLE_NAMES = Object.freeze([
  'old.docx',
  'new.docx',
  'mixed.docx',
  'conflict.docx',
]);
export const COMPAT_MANIFEST_NAME = 'manifest.json';

const OLD_DIRECTIONS = ['btLr', 'lrTb', 'lrTbV', 'tbLrV', 'tbRl', 'tbRlV'];
const NEW_DIRECTIONS = ['lr', 'tb', 'tbV', 'lrV', 'rl', 'rlV'];
const MIXED_BODY_DIRECTIONS = ['lr', 'lrTb', 'tbV', 'tbLrV', 'tbRl', 'rlV'];
const MIXED_STYLE_DIRECTIONS = ['btLr', 'tb', 'lrTbV', 'lrV', 'rl', 'tbRlV'];
const STYLE_IDS = [
  'Normal',
  'CompatBase',
  'Case0',
  'Case1',
  'Case2',
  'Case3',
  'Case4',
  'Case5',
  'Derived',
  'Emphasis',
  'CompatRemovable',
  'CompatTableBase',
  'CompatTable',
];
const FIRST_PARAGRAPH_TEXT = 'Compat target ABC';

const sha256 = (data) => createHash('sha256').update(data).digest('hex');

function directions(mode, where) {
  if (mode === 'old') return OLD_DIRECTIONS;
  if (mode === 'new') return NEW_DIRECTIONS;
  if (mode === 'mixed') return where === 'styles' ? MIXED_STYLE_DIRECTIONS : MIXED_BODY_DIRECTIONS;
  // conflict：正文直接用新写法六种，样式用旧写法右移一位，使直接格式与继承方向冲突。
  return where === 'styles'
    ? OLD_DIRECTIONS.map((_, i) => OLD_DIRECTIONS[(i + 1) % OLD_DIRECTIONS.length])
    : NEW_DIRECTIONS;
}

function baseDirection(mode) {
  return mode === 'conflict' ? OLD_DIRECTIONS[0] : directions(mode, 'styles')[0];
}

function tabs(mode, i) {
  if (mode === 'old')
    return [
      ['left', 461],
      ['right', 982],
    ];
  if (mode === 'new')
    return [
      ['start', 461],
      ['end', 982],
    ];
  if (mode === 'mixed') {
    return i % 2 === 0
      ? [
          ['left', 461],
          ['end', 982],
        ]
      : [
          ['start', 461],
          ['right', 982],
        ];
  }
  return [
    ['left', 461],
    ['start', 461],
    ['right', 982],
    ['end', 982],
  ];
}

function tabsXml(mode, i) {
  return `<w:tabs>${tabs(mode, i)
    .map(([val, pos]) => `<w:tab w:val="${val}" w:pos="${pos}"/>`)
    .join('')}</w:tabs>`;
}

// 保留原始属性写法；new 用 start/end + startChars/endChars，old 用 left/right + leftChars/rightChars。
function indAttrs(mode, i) {
  if (mode === 'old' || mode === 'new') {
    const [a, b] = mode === 'old' ? ['left', 'right'] : ['start', 'end'];
    return i % 3 === 0
      ? `w:${a}="721" w:${b}="1439"`
      : `w:${a}Chars="123" w:${b}Chars="267"${i % 3 === 2 ? ' w:firstLineChars="0"' : ''}`;
  }
  if (mode === 'mixed') {
    switch (i % 4) {
      case 0:
        return 'w:left="721" w:end="1439"';
      case 1:
        return 'w:start="721" w:right="1439"';
      case 2:
        return 'w:leftChars="123" w:endChars="267"';
      default:
        return 'w:startChars="123" w:rightChars="267" w:firstLineChars="0"';
    }
  }
  if (i % 2 === 0) return 'w:left="721" w:right="1439" w:start="700" w:end="1400"';
  return `w:leftChars="123" w:rightChars="267" w:startChars="200" w:endChars="300"${i % 3 === 2 ? ' w:firstLineChars="0"' : ''}`;
}

function normalIndAttrs(mode) {
  if (mode === 'old') return 'w:leftChars="123" w:rightChars="267" w:firstLineChars="0"';
  if (mode === 'new') return 'w:startChars="123" w:endChars="267" w:firstLineChars="0"';
  if (mode === 'mixed') return 'w:leftChars="123" w:endChars="267"';
  return 'w:leftChars="123" w:rightChars="267" w:startChars="200" w:endChars="300"';
}

function normalJc(mode) {
  return { old: 'left', new: 'start', mixed: 'end', conflict: 'start' }[mode];
}

function bodyJc(mode, i) {
  if (mode === 'old') return i % 2 === 0 ? 'left' : 'right';
  if (mode === 'new') return i % 2 === 0 ? 'start' : 'end';
  if (mode === 'mixed') return i % 2 === 0 ? 'left' : 'end';
  return i % 2 === 0 ? 'left' : 'right';
}

function styleJc(mode, i) {
  if (mode === 'new') return i % 2 === 0 ? 'start' : 'end';
  if (mode === 'mixed') return i % 2 === 0 ? 'left' : 'end';
  return i % 2 === 0 ? 'left' : 'right';
}

function bodyBidi(mode, i) {
  if (mode === 'conflict') return i % 2 === 0 ? '<w:bidi/>' : '<w:bidi w:val="0"/>';
  return i % 2 === 1 ? '<w:bidi/>' : '';
}

function styleBidi(mode, i) {
  return i % 2 === 1 ? '<w:bidi/>' : '';
}

function bodyCasePPr(mode, i) {
  return (
    `<w:pPr><w:pStyle w:val="Case${i}"/>${tabsXml(mode, i)}${bodyBidi(mode, i)}` +
    `<w:ind ${indAttrs(mode, i)}/><w:jc w:val="${bodyJc(mode, i)}"/>` +
    `<w:textDirection w:val="${directions(mode, 'body')[i]}"/></w:pPr>`
  );
}

function caseStylePPr(mode, i) {
  return `<w:pPr>${styleBidi(mode, i)}<w:textDirection w:val="${directions(mode, 'styles')[i]}"/></w:pPr>`;
}

function compatBasePPr(mode) {
  return (
    `<w:pPr>${tabsXml(mode, 0)}<w:ind ${indAttrs(mode, 0)}/>` +
    `<w:jc w:val="${styleJc(mode, 0)}"/>` +
    `<w:textDirection w:val="${baseDirection(mode)}"/></w:pPr>`
  );
}

function normalPPr(mode) {
  return `<w:pPr><w:ind ${normalIndAttrs(mode)}/><w:jc w:val="${normalJc(mode)}"/></w:pPr>`;
}

function overridePPr(mode) {
  // 与 Case2 继承的方向不同，验证直接格式覆盖。
  const direction = directions(mode, 'body')[4];
  return `<w:pPr><w:pStyle w:val="Case2"/><w:jc w:val="${bodyJc(mode, 0)}"/><w:textDirection w:val="${direction}"/></w:pPr>`;
}

function bidiPPr(mode) {
  const direction = mode === 'old' || mode === 'mixed' ? 'tbRl' : 'rl';
  const jc = mode === 'old' || mode === 'mixed' ? 'right' : mode === 'conflict' ? 'right' : 'end';
  return (
    `<w:pPr><w:pStyle w:val="CompatBase"/><w:bidi/><w:jc w:val="${jc}"/>` +
    `<w:textDirection w:val="${direction}"/></w:pPr>`
  );
}

function runProps(i) {
  const flags = ['true', '1', 'on', 'false', '0', 'off'];
  return (
    `<w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="SimSun"/><w:b w:val="${flags[i % 6]}"/>` +
    `<w:i/><w:color w:val="abC12d"/><w:sz w:val="024"/></w:rPr>`
  );
}

function borderSides(mode) {
  if (mode === 'old') return ['top', 'left', 'bottom', 'right'];
  if (mode === 'new') return ['top', 'start', 'bottom', 'end'];
  if (mode === 'mixed') return ['top', 'left', 'bottom', 'end'];
  // 经验证的共存顺序：top,left,start,bottom,right,end
  return ['top', 'left', 'start', 'bottom', 'right', 'end'];
}

function borderXml(mode, kind = 'table') {
  const top = kind === 'table' ? ['single', 4, '00FF00'] : ['single', 6, '112233'];
  const bottom = kind === 'table' ? ['single', 4, '00FF00'] : ['single', 8, '445566'];
  const left = ['single', 40, 'FF0000'];
  const right = ['double', 80, '0000FF'];
  const values = { top, bottom, left, start: left, right, end: right };
  return borderSides(mode)
    .map(
      (side) =>
        `<w:${side} w:val="${values[side][0]}" w:sz="${values[side][1]}" w:space="0" w:color="${values[side][2]}"/>`,
    )
    .join('');
}

function marginXml(mode, kind = 'table') {
  const values =
    kind === 'table'
      ? { top: 20, bottom: 60, left: 100, right: 300 }
      : { top: 30, bottom: 70, left: 120, right: 340 };
  const attrs = {
    top: values.top,
    bottom: values.bottom,
    left: values.left,
    start: values.left,
    right: values.right,
    end: values.right,
  };
  return borderSides(mode)
    .map((name) => `<w:${name} w:w="${attrs[name]}" w:type="dxa"/>`)
    .join('');
}

function tableStyleXml(mode) {
  const base =
    `<w:style w:type="table" w:styleId="CompatTableBase"><w:name w:val="Compat Table Base"/>` +
    `<w:tblPr><w:jc w:val="right"/><w:tblBorders>${borderXml(mode)}</w:tblBorders>` +
    `<w:tblCellMar>${marginXml(mode)}</w:tblCellMar></w:tblPr></w:style>`;
  const derived =
    `<w:style w:type="table" w:styleId="CompatTable"><w:name w:val="Compat Table"/>` +
    `<w:basedOn w:val="CompatTableBase"/><w:tblPr><w:jc w:val="center"/></w:tblPr></w:style>`;
  return base + derived;
}

function tableXml(mode) {
  const rows = [1, 2]
    .map((row) => {
      const cells = [1, 2]
        .map(
          (col) =>
            `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:tcBorders>${borderXml(mode, 'cell')}</w:tcBorders>` +
            `<w:tcMar>${marginXml(mode, 'cell')}</w:tcMar></w:tcPr>` +
            `<w:p><w:r><w:t>Cell R${row}C${col}</w:t></w:r></w:p></w:tc>`,
        )
        .join('');
      return `<w:tr>${cells}</w:tr>`;
    })
    .join('');
  return (
    `<w:tbl><w:tblPr><w:tblStyle w:val="CompatTable"/><w:bidiVisual/><w:tblW w:w="6000" w:type="dxa"/>` +
    `<w:jc w:val="center"/><w:tblBorders>${borderXml(mode)}</w:tblBorders>` +
    `<w:tblCellMar>${marginXml(mode)}</w:tblCellMar></w:tblPr>` +
    `<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`
  );
}

function documentXml(mode) {
  const cases = [0, 1, 2, 3, 4, 5]
    .map((i) => `<w:p>${bodyCasePPr(mode, i)}<w:r>${runProps(i)}<w:t>Case${i}</w:t></w:r></w:p>`)
    .join('');
  const inherited =
    `<w:p><w:pPr><w:pStyle w:val="Derived"/></w:pPr>` +
    `<w:r>${runProps(1)}<w:t>Inherited</w:t></w:r></w:p>`;
  const override = `<w:p>${overridePPr(mode)}<w:r>${runProps(2)}<w:t>Override</w:t></w:r></w:p>`;
  const bidi =
    `<w:p>${bidiPPr(mode)}<w:r><w:rPr><w:rStyle w:val="Emphasis"/><w:rtl/></w:rPr>` +
    `<w:t>Bidi RTL</w:t></w:r></w:p>`;
  const afterTable =
    `<w:p w:rsidR="00AB12CD" w14:paraId="1A2B0011" w14:textId="1A2B0012">` +
    `<w:r><w:t>After table</w:t></w:r></w:p>`;
  const removable = `<w:p><w:r><w:t>Compat removable paragraph</w:t></w:r></w:p>`;
  const alternate =
    `<mc:AlternateContent><mc:Choice Requires="w14"><w:p w14:paraId="1A2B0020">` +
    `<w:r><w:t>Compat alternate choice</w:t></w:r></w:p></mc:Choice>` +
    `<mc:Fallback><w:p><w:r><w:t>Compat alternate fallback</w:t></w:r></w:p></mc:Fallback>` +
    `</mc:AlternateContent>`;
  return (
    `<?xml version="1.0" encoding="utf-8"?>` +
    `<w:document xmlns:w="${W_NS}" xmlns:w14="${W14_NS}" xmlns:mc="${MC_NS}" mc:Ignorable="w14">` +
    `<w:body><w:p><w:r><w:t>${FIRST_PARAGRAPH_TEXT}</w:t></w:r></w:p>` +
    `${cases}${inherited}${override}${bidi}${tableXml(mode)}${afterTable}${removable}${alternate}` +
    `</w:body></w:document>`
  );
}

function stylesXml(mode) {
  const cases = [0, 1, 2, 3, 4, 5]
    .map(
      (i) =>
        `<w:style w:type="paragraph" w:customStyle="1" w:styleId="Case${i}">` +
        `<w:name w:val="Compat Case ${i}"/><w:basedOn w:val="CompatBase"/>` +
        `<w:next w:val="Normal"/><w:qFormat/>${caseStylePPr(mode, i)}${runProps(i)}</w:style>`,
    )
    .join('');
  return (
    `<?xml version="1.0" encoding="utf-8"?><w:styles xmlns:w="${W_NS}">` +
    `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>` +
    `<w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>` +
    `<w:spacing w:after="120" w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/>` +
    `${normalPPr(mode)}<w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="22"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:customStyle="1" w:styleId="CompatBase">` +
    `<w:name w:val="Compat Base"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>` +
    `${compatBasePPr(mode)}</w:style>` +
    `${cases}` +
    `<w:style w:type="paragraph" w:customStyle="1" w:styleId="Derived">` +
    `<w:name w:val="Compat Derived"/><w:basedOn w:val="Case1"/><w:next w:val="Normal"/>` +
    `<w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>` +
    `<w:style w:type="character" w:customStyle="1" w:styleId="Emphasis"><w:name w:val="Compat Emphasis"/>` +
    `<w:rPr><w:i/><w:color w:val="abC12d"/></w:rPr></w:style>` +
    `<w:style w:type="character" w:customStyle="1" w:styleId="CompatRemovable">` +
    `<w:name w:val="Compat Removable"/></w:style>` +
    tableStyleXml(mode) +
    `</w:styles>`
  );
}

async function readZipEntries(file) {
  const zip = await yauzl.openPromise(file);
  try {
    const entries = [];
    for await (const entry of zip.eachEntry()) {
      if (entry.fileName.endsWith('/')) continue;
      const chunks = [];
      for await (const chunk of await zip.openReadStreamPromise(entry)) chunks.push(chunk);
      entries.push([entry.fileName, Buffer.concat(chunks)]);
    }
    return entries;
  } finally {
    zip.close();
  }
}

function zipEntries(entries) {
  return new Promise((resolve, reject) => {
    const zip = new yazl.ZipFile();
    const chunks = [];
    zip.outputStream.on('data', (chunk) => chunks.push(chunk));
    zip.outputStream.on('error', reject);
    zip.outputStream.on('end', () => resolve(Buffer.concat(chunks)));
    for (const [name, data] of entries) {
      zip.addBuffer(data, name, {
        mtime: FIXED_DOS_TIMESTAMP,
        forceDosTimestamp: true,
        mode: 0o100644,
        compress: false,
      });
    }
    zip.end();
  });
}

function describe(name) {
  const mode = name.replace('.docx', '');
  return {
    mode,
    target: { paragraph: '/body/p[1]', run: '/body/p[1]/r[1]', text: FIRST_PARAGRAPH_TEXT },
    styleIds: STYLE_IDS,
    directions: { body: [...directions(mode, 'body')], styles: [...directions(mode, 'styles')] },
  };
}

/** 纯构建：返回固定样本与独立清单的确定性字节，供生成器与离线测试复用。 */
export async function buildCompatFixtures() {
  const baseEntries = await readZipEntries(BASE_DOCX);
  const files = [];
  const fixtures = {};
  for (const name of COMPAT_SAMPLE_NAMES) {
    const mode = name.replace('.docx', '');
    const entries = baseEntries.map(([entryName, data]) => {
      if (entryName === 'word/document.xml')
        return [entryName, Buffer.from(documentXml(mode), 'utf8')];
      if (entryName === 'word/styles.xml') return [entryName, Buffer.from(stylesXml(mode), 'utf8')];
      return [entryName, data];
    });
    const data = await zipEntries(entries);
    files.push({ name, data });
    fixtures[name] = { ...describe(name), bytes: data.length, sha256: sha256(data) };
  }
  const generatorSource = await readFile(fileURLToPath(import.meta.url));
  const base = await readFile(BASE_DOCX);
  const manifest = {
    schemaVersion: 1,
    source: {
      generator: 'test/generators/compat.mjs',
      generatorSha256: sha256(generatorSource),
      base: 'assets/empty.docx',
      baseSha256: sha256(base),
      deterministic: true,
    },
    fixtures,
  };
  const manifestData = Buffer.from(`${JSON.stringify(manifest, null, 2)}\n`, 'utf8');
  files.push({ name: COMPAT_MANIFEST_NAME, data: manifestData });
  return { files, manifest };
}

const USAGE = `用法：node test/generators/compat.mjs [--force]

  不使用原生 officecli，确定性生成固定 DOCX 兼容样本及独立 manifest.json：
    test/fixtures/compat/{old,new,mixed,conflict}.docx 与 manifest.json
  已存在的目标默认拒绝覆盖；确认覆盖必须显式传入 --force。
  本脚本不会被测试或探测脚本自动调用。
`;

async function exists(file) {
  try {
    await lstat(file);
    return true;
  } catch (error) {
    if (error?.code === 'ENOENT') return false;
    throw error;
  }
}

export async function main(argv = process.argv.slice(2)) {
  if (argv.includes('--help') || argv.includes('-h')) {
    process.stdout.write(USAGE);
    return 0;
  }
  const force = argv.includes('--force');
  const unknown = argv.filter((arg) => arg !== '--force');
  if (unknown.length > 0) throw new Error(`未知参数：${unknown.join(' ')}。\n${USAGE}`);
  const names = [...COMPAT_SAMPLE_NAMES, COMPAT_MANIFEST_NAME];
  if (!force) {
    for (const name of names) {
      if (await exists(path.join(COMPAT_DIR, name))) {
        throw new Error('目标固定样本已存在，默认拒绝覆盖。确认覆盖请显式传入 --force。');
      }
    }
  }
  const { files } = await buildCompatFixtures();
  await mkdir(COMPAT_DIR, { recursive: true });
  for (const file of files) {
    await writeFile(path.join(COMPAT_DIR, file.name), file.data);
    process.stdout.write(
      `wrote test/fixtures/compat/${file.name} (${file.data.length} bytes, sha256 ${sha256(file.data)})\n`,
    );
  }
  return 0;
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  main().then(
    (code) => {
      process.exitCode = code;
    },
    (error) => {
      process.stderr.write(
        `compat 生成失败：${error instanceof Error ? error.message : String(error)}\n`,
      );
      process.exitCode = 1;
    },
  );
}
