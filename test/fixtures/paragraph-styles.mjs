import assert from 'node:assert/strict';

// 离线与真实工具入口使用同一份手写期望，不以解析器输出生成快照。
export async function checkParagraphStyles(read) {
  const catalog = await read({ scope: 'styles' });
  assert.equal(catalog.totalStyles, 6);
  const byId = Object.fromEntries(catalog.styles.map((style) => [style.id, style]));
  assert.equal(byId.Normal.isDefault, true);
  assert.equal(byId['11'].name, '标题 1');
  assert.equal(byId['11'].link, 'ChapterChar');
  assert.equal(byId.Chapter.basedOn, '11');
  assert.equal(byId.Chapter.next, 'Normal');
  assert.equal(byId.Chapter.paragraph.effective.outlineLevel, 0);
  assert.equal(byId.ChapterChar.inUse.direct, true);
  assert.deepEqual(byId.Unused.inUse, { direct: false, default: false, indirect: false });
  const page = await read({
    scope: 'styles',
    styleType: 'paragraph',
    start: 2,
    limit: 1,
    includeFormatting: false,
  });
  assert.equal(page.totalStyles, 5);
  assert.deepEqual(
    page.styles.map((s) => s.id),
    ['11'],
  );
  assert.equal('paragraph' in page.styles[0], false);
  assert.equal('run' in page.styles[0], false);
  const { headings } = await read({ scope: 'outline' });
  assert.deepEqual(
    headings.map((h) => h.level),
    [1, 2, 1, 3],
  );
  const { blocks } = await read({ scope: 'content', paragraphDetail: 'full' });
  const compact = await read({ scope: 'content', view: 'compact' });
  for (const items of [blocks, compact.blocks]) {
    assert.deepEqual(
      items.map((p) => p.headingLevel),
      [1, undefined, 2, undefined, 1, 3, undefined],
    );
  }
  assert.equal(blocks[3].paragraphFormat.effective.outlineLevel, 9);
  assert.equal(blocks[1].paragraphFormat.effective.indent.firstLineChars, 2);
  const first = blocks[0].paragraphFormat;
  assert.equal(first.effective.spacing.lineMultiple, 1.5);
  assert.equal(first.effective.spacing.beforePt, 12);
  assert.equal(first.effective.spacing.afterPt, 6);
  assert.equal(first.sources.spacing.afterPt.kind, 'documentDefaults');
  assert.equal(first.sources.spacing.beforePt.styleId, '11');
  assert.equal(first.effective.borders.bottom.sizePt, 1);
  assert.equal(first.effective.shading.fill, '#DDEEFF');
  const lastTitle = blocks[5].paragraphFormat;
  assert.equal(lastTitle.effective.keepNext, false);
  assert.equal(lastTitle.sources.keepNext.kind, 'direct');
  assert.equal(lastTitle.effective.spacing.linePt, 20);
  assert.equal(lastTitle.effective.pageBreakBefore, true);
  assert.deepEqual(lastTitle.effective.tabs, [{ positionPt: 36, alignment: 'left' }]);
}
