import assert from 'node:assert/strict';
import { sha256File } from '../fixtures/documents.mjs';
import { STYLE_INHERITANCE } from '../fixtures/style-inheritance.mjs';

export async function verifyStyleInheritance(call, staged) {
  const opened = (await call('officecli_open', { path: staged.path, mode: 'read' })).data;
  assert.equal(opened.format, 'docx', '样式继承样本 open format');
  assert.equal(opened.mode, 'read', '样式继承样本 open mode');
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
    assert.equal(effective.totalBlocks, STYLE_INHERITANCE.length);
    assert.equal(full.totalBlocks, STYLE_INHERITANCE.length);
    STYLE_INHERITANCE.forEach((expected, index) => {
      const block = full.blocks[index];
      assert.equal(block.segments.length, expected.formats.length, `INHERIT-${index + 1} run 数`);
      assert.equal(
        block.segments[0].text.startsWith(`INHERIT-${String(index + 1).padStart(2, '0')} `),
        true,
      );
      block.segments.forEach((segment, run) => {
        const want = expected.formats[run];
        assert.deepEqual(segment.format, want, `INHERIT-${index + 1} run ${run + 1} full`);
        assert.deepEqual(
          effective.blocks[index].segments[run].format,
          { effective: want.effective, resolution: want.resolution },
          `INHERIT-${index + 1} run ${run + 1} effective`,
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
    assert.equal(compact.totalBlocks, STYLE_INHERITANCE.length);
    STYLE_INHERITANCE.forEach((expected, index) => {
      assert.deepEqual(
        compact.blocks[index].styleHints,
        expected.hints,
        `INHERIT-${index + 1} styleHints`,
      );
      assert.equal('segments' in compact.blocks[index], false);
    });
  } finally {
    await call('officecli_close', { task });
  }
  assert.equal(await sha256File(staged.path), staged.sha256);
  console.log(
    'Word INHERIT-01–08：真实 OfficeCLI 只读打开、effective/full 与 compact styleHints 通过',
  );
}
