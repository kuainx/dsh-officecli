// DOCX 兼容性固定样本的离线测试：不需要原生 officecli，也不导入生产读取实现。
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdir, mkdtemp, readFile, rm } from 'node:fs/promises';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import {
  COMPAT_DIR,
  COMPAT_FIXTURES,
  COMPAT_MANIFEST_NAME,
  compatFixtureProblems,
  diffCompat,
  inspectCompat,
  readCompatManifest,
  stageCompatFixture,
  verifyCompatFixture,
} from './fixtures/compat.mjs';
import { buildCompatFixtures, main as runGenerator } from './generators/compat.mjs';
import {
  categorizeDifferences,
  compareReports,
  formatProbeReport,
} from './integration/compat-probe.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const PROJECT_ROOT = path.resolve(HERE, '..');
const TEST_TMP = path.join(PROJECT_ROOT, 'test', '.tmp');
const sha256 = (data) => createHash('sha256').update(data).digest('hex');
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
const OLD_DIRECTIONS = ['btLr', 'lrTb', 'lrTbV', 'tbLrV', 'tbRl', 'tbRlV'];
const NEW_DIRECTIONS = ['lr', 'tb', 'tbV', 'lrV', 'rl', 'rlV'];
const EXPECTED = {
  old: { body: OLD_DIRECTIONS, styles: OLD_DIRECTIONS },
  new: { body: NEW_DIRECTIONS, styles: NEW_DIRECTIONS },
  mixed: {
    body: ['lr', 'lrTb', 'tbV', 'tbLrV', 'tbRl', 'rlV'],
    styles: ['btLr', 'tb', 'lrTbV', 'lrV', 'rl', 'tbRlV'],
  },
  conflict: {
    body: NEW_DIRECTIONS,
    styles: ['lrTb', 'lrTbV', 'tbLrV', 'tbRl', 'tbRlV', 'btLr'],
  },
};

const inspectFixture = (name) => inspectCompat(path.join(COMPAT_DIR, name));
const styleById = (snapshot, id) => snapshot.styles.styles.find((style) => style.id === id);
const bodyDirections = (snapshot) =>
  snapshot.document.paragraphs.slice(1, 7).map((paragraph) => paragraph.paragraph.textDirection);
const styleDirections = (snapshot) =>
  Array.from({ length: 6 }, (_, index) => styleById(snapshot, `Case${index}`).pPr.textDirection);

test('固定样本通过独立清单与哈希校验', async () => {
  assert.deepEqual(await compatFixtureProblems(), []);
  const manifest = await readCompatManifest();
  assert.equal(manifest.schemaVersion, 1);
  assert.deepEqual(Object.keys(manifest.fixtures), COMPAT_FIXTURES);
  for (const name of COMPAT_FIXTURES) {
    const verified = await verifyCompatFixture(name);
    assert.equal(verified.sha256, manifest.fixtures[name].sha256);
    assert.equal(manifest.fixtures[name].target.paragraph, '/body/p[1]');
    assert.equal(manifest.fixtures[name].target.run, '/body/p[1]/r[1]');
    assert.equal(manifest.fixtures[name].target.text, 'Compat target ABC');
    assert.deepEqual(manifest.fixtures[name].styleIds, STYLE_IDS);
  }
  await assert.rejects(() => verifyCompatFixture('missing.docx'), /未知兼容样本/);
});

test('显式生成器可重复产出与固定样本完全一致的字节', async () => {
  const first = await buildCompatFixtures();
  const second = await buildCompatFixtures();
  assert.deepEqual(
    first.files.map(({ name, data }) => [name, sha256(data)]),
    second.files.map(({ name, data }) => [name, sha256(data)]),
  );
  assert.deepEqual(
    first.files.map(({ name }) => name),
    [...COMPAT_FIXTURES, COMPAT_MANIFEST_NAME],
  );
  for (const file of first.files) {
    const onDisk = await readFile(path.join(COMPAT_DIR, file.name));
    assert.ok(file.data.equals(onDisk), `${file.name} 与生成器输出不一致`);
  }
  assert.deepEqual(
    JSON.parse(await readFile(path.join(COMPAT_DIR, COMPAT_MANIFEST_NAME), 'utf8')),
    first.manifest,
  );
});

test('生成器默认拒绝覆盖已有固定样本', async () => {
  await assert.rejects(() => runGenerator([]), /已存在/);
});

test('stageCompatFixture 独占复制且不修改固定样本', async () => {
  await mkdir(TEST_TMP, { recursive: true });
  const workDir = await mkdtemp(path.join(TEST_TMP, 'compat-stage-'));
  try {
    const sourcePath = path.join(COMPAT_DIR, 'old.docx');
    const sourceBefore = await readFile(sourcePath);
    const staged = await stageCompatFixture('old.docx', workDir);
    assert.equal(staged.name, 'old.docx');
    assert.equal(staged.path, path.join(workDir, 'old.docx'));
    assert.equal(staged.sha256, sha256(sourceBefore));
    assert.ok((await readFile(staged.path)).equals(sourceBefore));
    await assert.rejects(
      () => stageCompatFixture('old.docx', workDir),
      (error) => error.code === 'EEXIST',
    );
    await assert.rejects(
      () => stageCompatFixture('new.docx', path.join(workDir, 'missing')),
      /暂存目录不可用/,
    );
    await assert.rejects(() => stageCompatFixture('new.docx', staged.path), /暂存路径不是目录/);
    assert.ok((await readFile(sourcePath)).equals(sourceBefore));
    assert.deepEqual(await compatFixtureProblems(), []);
  } finally {
    await rm(workDir, { recursive: true, force: true });
  }
});

test('固定样本具备首段目标、六种方向与样式继承', async () => {
  for (const name of COMPAT_FIXTURES) {
    const snapshot = await inspectFixture(name);
    const mode = name.replace('.docx', '');
    assert.equal(snapshot.document.paragraphs.length, 12, name);
    assert.equal(snapshot.document.tables.length, 1, name);
    assert.equal(snapshot.document.alternateContent.length, 1, name);
    assert.equal(snapshot.document.paragraphs[0].path, '/body/p[1]');
    assert.equal(snapshot.document.paragraphs[0].text, 'Compat target ABC');
    assert.equal(snapshot.document.paragraphs[0].runs.length, 1);
    assert.equal(snapshot.document.paragraphs[0].runs[0].text, 'Compat target ABC');
    assert.equal(snapshot.document.paragraphs[0].paragraph, null);
    assert.equal(snapshot.document.paragraphs[0].runs[0].format, null);
    assert.deepEqual(snapshot.document.ignorable, ['w14']);
    assert.deepEqual(
      snapshot.styles.styles.map((style) => style.id),
      STYLE_IDS,
    );
    assert.deepEqual(bodyDirections(snapshot), EXPECTED[mode].body, `${name} 正文方向`);
    assert.deepEqual(styleDirections(snapshot), EXPECTED[mode].styles, `${name} 样式方向`);

    // 样式继承链：Normal ← CompatBase ← CaseN，Derived ← Case1 且自身不重复声明方向。
    assert.equal(styleById(snapshot, 'Normal').styleDefault, true);
    assert.equal(styleById(snapshot, 'CompatBase').basedOn, 'Normal');
    for (let index = 0; index < 6; index += 1) {
      assert.equal(styleById(snapshot, `Case${index}`).basedOn, 'CompatBase');
    }
    assert.equal(styleById(snapshot, 'Derived').basedOn, 'Case1');
    assert.equal(styleById(snapshot, 'Derived').pPr.textDirection, null);
    assert.equal(snapshot.document.paragraphs[7].paragraph.styleId, 'Derived');
    assert.equal(snapshot.document.paragraphs[7].paragraph.textDirection, null);

    // 直接格式覆盖 Case2 的继承方向。
    const case2Direction = styleById(snapshot, 'Case2').pPr.textDirection;
    assert.equal(snapshot.document.paragraphs[8].paragraph.styleId, 'Case2');
    assert.notEqual(snapshot.document.paragraphs[8].paragraph.textDirection, case2Direction);

    // 双向段落、运行与表格；Run 的 rtl 与段落 bidi 都显式存在。
    const bidiParagraph = snapshot.document.paragraphs[9];
    assert.equal(bidiParagraph.paragraph.styleId, 'CompatBase');
    assert.equal(bidiParagraph.paragraph.bidi, true);
    assert.equal(bidiParagraph.runs[0].format.rStyle, 'Emphasis');
    assert.equal(bidiParagraph.runs[0].format.rtl, true);
    assert.equal(snapshot.document.tables[0].style, 'CompatTable');
    assert.equal(snapshot.document.tables[0].properties.bidiVisual, true);

    // 扩展标记与 rsid 保留，但 w14:paraId/textId 不进入语义快照。
    assert.deepEqual(snapshot.document.alternateContent[0], {
      choice: { requires: 'w14', text: 'Compat alternate choice' },
      fallback: { text: 'Compat alternate fallback' },
    });
    const afterTable = snapshot.document.paragraphs[10];
    assert.equal(afterTable.path, '/body/p[11]');
    assert.equal(afterTable.text, 'After table');
    assert.equal(afterTable.rsid.r, '00AB12CD');
    assert.equal(afterTable.rsid.rPr, null);
    assert.equal(snapshot.document.paragraphs[11].text, 'Compat removable paragraph');
    assert.ok(!JSON.stringify(afterTable).includes('1A2B'));
  }

  const newSnapshot = await inspectFixture('new.docx');
  assert.equal(styleById(newSnapshot, 'CompatBase').pPr.textDirection, 'lr');
  assert.equal(styleById(newSnapshot, 'Case1').pPr.textDirection, 'tb');
  assert.equal(newSnapshot.document.paragraphs[9].paragraph.textDirection, 'rl');
  assert.equal(newSnapshot.document.paragraphs[9].paragraph.jc, 'end');

  const oldSnapshot = await inspectFixture('old.docx');
  assert.equal(styleById(oldSnapshot, 'CompatBase').pPr.textDirection, 'btLr');
  assert.equal(styleById(oldSnapshot, 'Case1').pPr.textDirection, 'lrTb');
  assert.equal(oldSnapshot.document.paragraphs[9].paragraph.textDirection, 'tbRl');
  assert.equal(oldSnapshot.document.paragraphs[9].paragraph.jc, 'right');

  const mixedSnapshot = await inspectFixture('mixed.docx');
  assert.equal(mixedSnapshot.document.paragraphs[1].paragraph.jc, 'left');
  assert.equal(mixedSnapshot.document.paragraphs[2].paragraph.jc, 'end');
  assert.equal(mixedSnapshot.document.paragraphs[3].paragraph.ind.leftChars, '123');
  assert.equal(mixedSnapshot.document.paragraphs[3].paragraph.ind.endChars, '267');
  assert.equal(mixedSnapshot.document.paragraphs[4].paragraph.ind.startChars, '123');
  assert.equal(mixedSnapshot.document.paragraphs[4].paragraph.ind.rightChars, '267');

  const conflictSnapshot = await inspectFixture('conflict.docx');
  assert.equal(styleById(conflictSnapshot, 'CompatBase').pPr.textDirection, 'btLr');
  assert.equal(conflictSnapshot.document.paragraphs[8].paragraph.textDirection, 'rl');
  assert.equal(styleById(conflictSnapshot, 'Case2').pPr.textDirection, 'tbLrV');
});

test('固定样本覆盖新旧缩进、制表位、对齐、边框与表格结构', async () => {
  const oldSnapshot = await inspectFixture('old.docx');
  const newSnapshot = await inspectFixture('new.docx');
  const mixedSnapshot = await inspectFixture('mixed.docx');
  const conflictSnapshot = await inspectFixture('conflict.docx');

  const oldP2 = oldSnapshot.document.paragraphs[1].paragraph;
  assert.deepEqual(oldP2.tabs, [
    { val: 'left', pos: 461 },
    { val: 'right', pos: 982 },
  ]);
  assert.deepEqual(oldP2.ind, { left: '721', right: '1439' });
  assert.equal(oldP2.jc, 'left');
  assert.deepEqual(oldSnapshot.document.paragraphs[2].paragraph.ind, {
    leftChars: '123',
    rightChars: '267',
  });
  assert.equal(oldSnapshot.document.paragraphs[3].paragraph.ind.firstLineChars, '0');

  const newP2 = newSnapshot.document.paragraphs[1].paragraph;
  assert.deepEqual(newP2.tabs, [
    { val: 'start', pos: 461 },
    { val: 'end', pos: 982 },
  ]);
  assert.deepEqual(newP2.ind, { start: '721', end: '1439' });
  assert.equal(newP2.jc, 'start');
  assert.equal(newSnapshot.document.paragraphs[2].paragraph.jc, 'end');
  assert.deepEqual(newSnapshot.document.paragraphs[2].paragraph.ind, {
    startChars: '123',
    endChars: '267',
  });

  assert.deepEqual(mixedSnapshot.document.paragraphs[1].paragraph.tabs, [
    { val: 'left', pos: 461 },
    { val: 'end', pos: 982 },
  ]);
  assert.deepEqual(mixedSnapshot.document.paragraphs[2].paragraph.tabs, [
    { val: 'start', pos: 461 },
    { val: 'right', pos: 982 },
  ]);
  assert.deepEqual(mixedSnapshot.document.paragraphs[2].paragraph.ind, {
    start: '721',
    right: '1439',
  });

  const conflictP2 = conflictSnapshot.document.paragraphs[1].paragraph;
  assert.deepEqual(conflictP2.tabs, [
    { val: 'left', pos: 461 },
    { val: 'start', pos: 461 },
    { val: 'right', pos: 982 },
    { val: 'end', pos: 982 },
  ]);
  assert.deepEqual(conflictP2.ind, { left: '721', right: '1439', start: '700', end: '1400' });
  assert.deepEqual(conflictSnapshot.document.paragraphs[2].paragraph.ind, {
    leftChars: '123',
    rightChars: '267',
    startChars: '200',
    endChars: '300',
  });

  for (const [label, snapshot, leftSide, rightSide] of [
    ['old', oldSnapshot, 'left', 'right'],
    ['new', newSnapshot, 'start', 'end'],
  ]) {
    const table = snapshot.document.tables[0];
    assert.equal(table.rows.length, 2, label);
    assert.equal(table.rows[0].cells.length, 2, label);
    assert.equal(table.rows[0].cells[0].text, 'Cell R1C1', label);
    assert.equal(table.rows[1].cells[1].text, 'Cell R2C2', label);
    assert.notEqual(table.properties.borders.top, null, label);
    assert.notEqual(table.properties.borders[leftSide], null, label);
    assert.notEqual(table.properties.borders[rightSide], null, label);
    assert.equal(table.properties.borders[leftSide === 'left' ? 'start' : 'left'], null, label);
    assert.equal(table.properties.borders[rightSide === 'right' ? 'end' : 'right'], null, label);
    assert.notEqual(table.properties.cellMar[leftSide], null, label);
    assert.notEqual(table.properties.cellMar[rightSide], null, label);
    const cell = table.rows[0].cells[0];
    assert.notEqual(cell.properties.borders[leftSide], null, label);
    assert.notEqual(cell.properties.margins[rightSide], null, label);
  }

  for (const snapshot of [mixedSnapshot, conflictSnapshot]) {
    const table = snapshot.document.tables[0];
    assert.notEqual(table.properties.borders.left, null);
    assert.notEqual(table.properties.cellMar.left, null);
    assert.notEqual(table.rows[0].cells[0].properties.borders.left, null);
    assert.notEqual(table.rows[0].cells[0].properties.margins.left, null);
  }
  const mixedTable = mixedSnapshot.document.tables[0];
  assert.equal(mixedTable.properties.borders.right, null);
  assert.notEqual(mixedTable.properties.borders.end, null);
  assert.equal(mixedTable.properties.cellMar.right, null);
  assert.notEqual(mixedTable.properties.cellMar.end, null);
  assert.notEqual(conflictSnapshot.document.tables[0].properties.borders.start, null);
  assert.notEqual(conflictSnapshot.document.tables[0].properties.borders.end, null);
  assert.notEqual(conflictSnapshot.document.tables[0].properties.borders.right, null);
  assert.notEqual(conflictSnapshot.document.tables[0].properties.cellMar.right, null);

  assert.equal(styleById(mixedSnapshot, 'CompatTable').basedOn, 'CompatTableBase');
  assert.equal(styleById(mixedSnapshot, 'CompatTableBase').tblPr.jc, 'right');
  assert.equal(styleById(mixedSnapshot, 'CompatTable').tblPr.jc, 'center');
  assert.notEqual(styleById(mixedSnapshot, 'CompatTableBase').tblPr.borders, null);
  assert.notEqual(styleById(mixedSnapshot, 'CompatTableBase').tblPr.cellMar, null);
  assert.equal(styleById(mixedSnapshot, 'CompatRemovable').type, 'character');
  assert.equal(styleById(mixedSnapshot, 'Emphasis').type, 'character');
});

test('inspectCompat 稳定只读，diffCompat 报告语义路径变化', async () => {
  const oldSnapshot = await inspectFixture('old.docx');
  const oldAgain = await inspectFixture('old.docx');
  assert.deepEqual(oldAgain, oldSnapshot);
  assert.deepEqual(diffCompat(oldSnapshot, oldAgain), []);
  assert.deepEqual(await compatFixtureProblems(), []);

  const newSnapshot = await inspectFixture('new.docx');
  const differences = diffCompat(oldSnapshot, newSnapshot);
  const byPath = new Map(differences.map((entry) => [entry.path, entry]));

  assert.deepEqual(byPath.get('document.paragraphs[1].paragraph.textDirection'), {
    path: 'document.paragraphs[1].paragraph.textDirection',
    kind: 'changed',
    before: 'btLr',
    after: 'lr',
  });
  assert.equal(byPath.get('document.paragraphs[1].paragraph.tabs[0].val').before, 'left');
  assert.equal(byPath.get('document.paragraphs[1].paragraph.tabs[0].val').after, 'start');
  assert.deepEqual(byPath.get('document.paragraphs[1].paragraph.ind.left'), {
    path: 'document.paragraphs[1].paragraph.ind.left',
    kind: 'removed',
    before: '721',
  });
  assert.equal(byPath.get('document.paragraphs[1].paragraph.ind.start').kind, 'added');
  assert.equal(byPath.get('document.paragraphs[1].paragraph.ind.start').after, '721');
  assert.equal(byPath.get('document.paragraphs[1].paragraph.jc').before, 'left');
  assert.equal(byPath.get('document.paragraphs[1].paragraph.jc').after, 'start');
  assert.equal(byPath.get('styles.styles[2].pPr.textDirection').before, 'btLr');
  assert.equal(byPath.get('styles.styles[2].pPr.textDirection').after, 'lr');
  assert.equal(byPath.get('styles.styles[1].pPr.ind.left').kind, 'removed');

  const conflictSnapshot = await inspectFixture('conflict.docx');
  const tableDifferences = diffCompat(newSnapshot, conflictSnapshot);
  assert.ok(
    tableDifferences.some(
      (entry) =>
        entry.path === 'document.tables[0].properties.borders.left' &&
        entry.kind === 'changed' &&
        entry.before === null &&
        entry.after !== null,
    ),
  );
  assert.ok(
    tableDifferences.some(
      (entry) =>
        entry.path === 'styles.styles[11].tblPr.borders.left' &&
        entry.kind === 'changed' &&
        entry.before === null &&
        entry.after !== null,
    ),
  );
});

test('两版本差异摘要区分方向丢失增减与其他变化', () => {
  const makeOp = (name, differences) => {
    const { counts, categories } = categorizeDifferences(differences);
    return {
      name,
      ok: true,
      sha256Before: 'a',
      sha256After: 'b',
      bytesChanged: true,
      differenceCount: differences.length,
      counts,
      categories,
      differences,
    };
  };
  const directionLoss = {
    path: 'document.paragraphs[1].paragraph.textDirection',
    kind: 'changed',
    before: 'lr',
    after: null,
  };
  const indentLoss = {
    path: 'document.paragraphs[1].paragraph.ind.left',
    kind: 'removed',
    before: '721',
  };
  const jcChange = {
    path: 'document.paragraphs[1].paragraph.jc',
    kind: 'changed',
    before: 'start',
    after: 'left',
  };
  const binary = (label, env, path, version, differences) => ({
    label,
    env,
    path,
    version,
    error: null,
    fixtures: {
      'old.docx': { name: 'old.docx', ops: { 'set-text': makeOp('set-text', differences) } },
    },
  });
  const primary = binary('primary', 'OFFICECLI_BIN', 'a', '1.0.166', [directionLoss, indentLoss]);
  const alternate = binary('alternate', 'OFFICECLI_ALT_BIN', 'b', '1.0.170', [jcChange]);

  assert.equal(compareReports([primary]), null);
  const comparison = compareReports([primary, alternate]);
  assert.equal(comparison.comparedOps, 1);
  assert.equal(comparison.identicalOps, 0);
  assert.equal(comparison.totals.primary.directionLost, 1);
  assert.equal(comparison.totals.alternate.directionLost, 0);
  assert.equal(comparison.totals.directionLostDelta, -1);
  assert.equal(comparison.totals.primary.other, 1);
  assert.equal(comparison.totals.alternate.other, 1);
  assert.deepEqual(comparison.differences[0].directionLost.onlyPrimary, [directionLoss]);
  assert.deepEqual(comparison.differences[0].other.onlyPrimary, [indentLoss]);
  assert.deepEqual(comparison.differences[0].other.onlyAlternate, [jcChange]);

  const report = { fixedInputsUnchanged: true, binaries: [primary, alternate], comparison };
  const text = formatProbeReport(report);
  assert.match(text, /版本差异摘要（primary 1\.0\.166 vs alternate 1\.0\.170）/);
  assert.match(text, /方向丢失 primary 1 → alternate 0/);
  assert.match(text, /仅 primary: document\.paragraphs\[1\]\.paragraph\.textDirection/);
  assert.match(text, /仅 alternate: document\.paragraphs\[1\]\.paragraph\.jc/);
  assert.match(
    formatProbeReport({ fixedInputsUnchanged: true, binaries: [primary], comparison: null }),
    /未设置 OFFICECLI_ALT_BIN/,
  );
});
