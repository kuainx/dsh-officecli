import assert from 'node:assert/strict';
import { sha256File } from '../fixtures/documents.mjs';
import { THEME_STYLES } from '../fixtures/theme-styles.mjs';

export async function verifyThemeStyles(call, staged) {
  const opened = (await call('officecli_open', { path: staged.path, mode: 'read' })).data;
  assert.equal(opened.format, 'docx', '主题样式样本 open format');
  assert.equal(opened.mode, 'read', '主题样式样本 open mode');
  const task = opened.taskId;
  try {
    const readContent = async (formatDetail) =>
      (
        await call('officecli_read', {
          task,
          scope: 'content',
          includeFormatting: true,
          formatDetail,
          limit: 100,
        })
      ).data;
    const effective = await readContent('effective');
    const full = await readContent('full');
    assert.equal(effective.totalBlocks, THEME_STYLES.length);
    assert.equal(full.totalBlocks, THEME_STYLES.length);
    THEME_STYLES.forEach((expected, index) => {
      const block = full.blocks[index];
      assert.equal(
        block.segments.length,
        expected.formats.length,
        `THEME 段落 ${index + 1} run 数`,
      );
      block.segments.forEach((segment, run) => {
        const want = expected.formats[run];
        assert.deepEqual(segment.format, want, `THEME 段落 ${index + 1} run ${run + 1} full`);
        assert.deepEqual(
          effective.blocks[index].segments[run].format,
          { effective: want.effective, resolution: want.resolution },
          `THEME 段落 ${index + 1} run ${run + 1} effective`,
        );
      });
    });

    const compact = (
      await call('officecli_read', {
        task,
        scope: 'content',
        view: 'compact',
        limit: 100,
      })
    ).data;
    assert.equal(compact.view, 'compact');
    assert.equal(compact.totalBlocks, THEME_STYLES.length);
    THEME_STYLES.forEach((expected, index) => {
      assert.deepEqual(
        compact.blocks[index].styleHints,
        expected.hints,
        `THEME 段落 ${index + 1} styleHints`,
      );
      assert.equal('segments' in compact.blocks[index], false);
    });
  } finally {
    await call('officecli_close', { task });
  }
  assert.equal(await sha256File(staged.path), staged.sha256);
  console.log(
    'Word 主题样式样本：真实 OfficeCLI 只读打开、effective/full 主题来源与 compact styleHints 通过',
  );
}
