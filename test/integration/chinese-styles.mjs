import assert from 'node:assert/strict';
import path from 'node:path';
import { sha256File } from '../fixtures/documents.mjs';
import { W_NS } from '../fixtures/docx.mjs';
import { readPart } from '../fixtures/office-xml.mjs';

const all = (el, tag) => Array.from(el.getElementsByTagNameNS(W_NS, tag));
const val = (el, tag) => all(el, tag)[0]?.getAttributeNS(W_NS, 'val');
const id = 'StudyMarker';
const initial = '#15695C';
const revised = '#884721';

export async function verifyChineseStyles(call, staged) {
  const { taskId: task, workspaceDir } = (
    await call('officecli_open', { path: staged.path, mode: 'edit' })
  ).data;
  const draft = path.join(workspaceDir, 'draft', staged.name);
  const content = async (task) =>
    (await call('officecli_read', { task, scope: 'content', formatDetail: 'full', limit: 100 }))
      .data.blocks;
  try {
    const before = await content(task);
    // 同段内两个目标：普通文字随定义改色，直接设色的文字只继承字号。
    const targets = [
      [12, 2],
      [12, 4],
    ];
    assert.equal(before[11].segments[1].text, '任何写作辅助工具的使用都应以作者的真实参与为前提');
    assert.equal(before[11].segments[3].format.direct.color, '#C00000');
    const paths = targets.map(([p, r]) => `/body/p[${p}]/r[${r}]`);
    const check = async (active, file, color) => {
      const blocks = await content(active);
      const doc = await readPart(file, 'word/document.xml');
      const paragraphs = all(doc, 'p');
      assert.equal(
        all(doc, 'rStyle').filter((e) => e.getAttributeNS(W_NS, 'val') === id).length,
        2,
      );
      const styles = await readPart(file, 'word/styles.xml');
      const style = all(styles, 'style').find((e) => e.getAttributeNS(W_NS, 'styleId') === id);
      assert.equal(style.getAttributeNS(W_NS, 'type'), 'character');
      assert.equal(val(style, 'color'), color.slice(1));
      assert.equal(val(style, 'sz'), '26');
      const usage = (await call('officecli_styles', { task: active, action: 'usage', id })).data;
      assert.equal(usage.complete, true);
      assert.equal(usage.directReferences, 2);
      assert.deepEqual(
        usage.locations.map((loc) => loc.path).sort(),
        targets.map(([p]) => `/body/p[${p}]`).sort(),
      );
      assert.equal(blocks.length, before.length);
      for (const [i, block] of blocks.entries()) {
        assert.equal(block.style, before[i].style);
        assert.equal(block.segments.length, before[i].segments.length);
        for (const [j, seg] of block.segments.entries()) {
          const old = before[i].segments[j];
          const index = targets.findIndex(([p, r]) => p === i + 1 && r === j + 1);
          if (index < 0) {
            assert.deepEqual(seg, old, `相邻文字或格式变化：段 ${i + 1} 片段 ${j + 1}`);
            continue;
          }
          const run = all(paragraphs[i], 'r')[j];
          assert.equal(val(run, 'rStyle'), id);
          assert.equal(
            all(run, 't')
              .map((t) => t.textContent)
              .join(''),
            old.text,
          );
          assert.equal(seg.text, old.text);
          assert.equal(seg.format.characterStyle, id);
          assert.deepEqual(seg.format.direct, old.format.direct);
          assert.deepEqual(seg.format.effective.fonts, old.format.effective.fonts);
          assert.deepEqual(seg.format.sources.fonts, old.format.sources.fonts);
          assert.equal(seg.format.effective.fontSizePt, 13);
          assert.deepEqual(seg.format.sources.fontSizePt, { kind: 'characterStyle', styleId: id });
          const direct = index === 1 ? old.format.direct.color : undefined;
          if (index === 1) assert.match(direct, /^#[A-F0-9]{6}$/);
          assert.equal(val(run, 'color'), direct?.slice(1));
          assert.equal(seg.format.effective.color, direct ?? color);
          assert.deepEqual(
            seg.format.sources.color,
            direct ? { kind: 'direct' } : { kind: 'characterStyle', styleId: id },
          );
        }
      }
    };
    await call('officecli_styles', {
      task,
      action: 'create',
      id,
      type: 'character',
      name: '研究标记',
      run: { color: initial, sizePt: 13 },
    });
    await call('officecli_edit', {
      task,
      operations: paths.map((path) => ({ op: 'set', path, props: { rStyle: id } })),
    });
    await check(task, draft, initial);
    await call('officecli_styles', { task, action: 'update', id, run: { color: revised } });
    await check(task, draft, revised);
    const delivery = (
      await call('officecli_deliver', { task, fileName: `character-${staged.name}` })
    ).data;
    assert.equal(delivery.sha256, await sha256File(draft));
    const { taskId: reopened } = (
      await call('officecli_open', { path: delivery.path, mode: 'read' })
    ).data;
    try {
      await check(reopened, delivery.path, revised);
    } finally {
      await call('officecli_close', { task: reopened });
    }
    assert.equal(await sha256File(delivery.path), delivery.sha256);
  } finally {
    await call('officecli_close', { task, discard: true });
  }
  assert.equal(await sha256File(staged.path), staged.sha256);
  console.log('Word 中文字符样式：创建、套用、改色、直接覆盖、邻接保护及交付重开通过');
}
