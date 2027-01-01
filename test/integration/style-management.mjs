import assert from 'node:assert/strict';
import path from 'node:path';
import { sha256File } from '../fixtures/documents.mjs';
import { readPart } from '../fixtures/office-xml.mjs';
import { W_NS } from '../fixtures/docx.mjs';

export async function verifyStyleManagement(call, staged) {
  const { taskId: task, workspaceDir } = (
    await call('officecli_open', { path: staged.path, mode: 'edit' })
  ).data;
  const draft = path.join(workspaceDir, 'draft', staged.name);
  const styles = async (action, args = {}) =>
    (await call('officecli_styles', { task, action, ...args })).data;
  const id = 'ThesisTitle';
  const copy = 'TitleSnapshot';
  const char = 'ResearchTerm';
  const def = async (file, key) => {
    const doc = await readPart(file, 'word/styles.xml');
    return Array.from(doc.getElementsByTagNameNS(W_NS, 'style')).find(
      (el) => el.getAttributeNS(W_NS, 'styleId') === key,
    );
  };
  const val = (el, tag, attr = 'val') =>
    el.getElementsByTagNameNS(W_NS, tag)[0]?.getAttributeNS(W_NS, attr);
  try {
    const [cp] = (await call('officecli_checkpoint', { task, action: 'create' })).data.checkpoints;
    const list = await styles('list', { customOnly: true });
    assert.deepEqual(
      list.styles.map((s) => s.id),
      ['Chapter'],
    );
    assert.equal('paragraph' in list.styles[0], false);
    await styles('batch', {
      operations: [
        {
          action: 'create',
          id,
          name: '论文一级标题',
          type: 'paragraph',
          basedOn: 'Normal',
          next: 'Normal',
          qFormat: true,
          run: { fonts: { eastAsia: '黑体' }, sizePt: 16, bold: true },
          paragraph: {
            align: 'center',
            outlineLevel: 0,
            keepNext: true,
            spacing: { beforePt: 12, afterPt: 6, lineMultiple: 1.5 },
          },
        },
        { action: 'create', id: char, type: 'character', name: '研究术语', run: { italic: true } },
      ],
    });
    await styles('copy', { id, newId: copy, name: '标题副本' });
    await styles('update', { id, run: { sizePt: 18, color: '#114477' } });
    const original = await def(draft, id);
    assert.equal(val(original, 'sz'), '36');
    assert.equal(val(original, 'rFonts', 'eastAsia'), '黑体');
    assert.equal(val(original, 'spacing', 'before'), '240');
    assert.equal(val(original, 'spacing', 'line'), '360');
    assert.equal(val(await def(draft, copy), 'sz'), '32');
    assert.equal(val(await def(draft, copy), 'basedOn'), 'Normal');
    assert.ok((await styles('compare', { id, otherId: copy })).differences.length > 0);
    await styles('remove', { id: copy });
    assert.equal(await def(draft, copy), undefined);
    await call('officecli_edit', {
      task,
      operations: [{ op: 'set', path: '/body/p[2]', props: { style: id } }],
    });
    const usage = await styles('usage', { id });
    assert.equal(usage.directReferences, 1);
    assert.ok(usage.locations.some((hit) => hit.path === '/body/p[2]'));
    const before = await sha256File(draft);
    for (const attempt of [
      () => styles('remove', { id }),
      () =>
        call('officecli_edit', { task, operations: [{ op: 'remove', path: '/styles/Chapter' }] }),
      () => call('officecli_exec', { task, verb: 'remove', args: ['/styles/Chapter'] }),
      () =>
        call('officecli_exec', {
          task,
          verb: 'batch',
          batchItems: [{ command: 'remove', path: '/styles/Chapter' }],
        }),
      () =>
        styles('batch', {
          operations: [
            { action: 'update', id: char, run: { italic: false } },
            { action: 'update', id: 'Normal', run: { bold: true } },
          ],
        }),
      () =>
        call('officecli_edit', {
          task,
          operations: [{ op: 'set', path: '/styles/Normal', props: { color: 'CC0000' } }],
        }),
      () =>
        call('officecli_exec', {
          task,
          verb: 'set',
          args: ['/styles/Normal', '--prop', 'color=CC0000'],
        }),
    ]) {
      await assert.rejects(attempt);
      assert.equal(await sha256File(draft), before);
    }
    const delivery = (await call('officecli_deliver', { task, fileName: `managed-${staged.name}` }))
      .data;
    assert.equal(delivery.sha256, before);
    const opened = (await call('officecli_open', { path: delivery.path, mode: 'read' })).data;
    try {
      const result = (
        await call('officecli_styles', { task: opened.taskId, action: 'get', id, detail: 'full' })
      ).data;
      assert.equal(result.style.name, '论文一级标题');
      const { blocks } = (
        await call('officecli_read', {
          task: opened.taskId,
          scope: 'content',
          paragraphDetail: 'full',
          formatDetail: 'full',
        })
      ).data;
      assert.equal(blocks[1].headingLevel, 1);
      assert.equal(blocks[1].paragraphFormat.sources.outlineLevel.styleId, id);
      assert.equal(blocks[1].segments[0].format.effective.color, '#114477');
    } finally {
      await call('officecli_close', { task: opened.taskId });
    }
    await call('officecli_checkpoint', { task, action: 'restore', version: cp.version });
    assert.equal(await sha256File(draft), staged.sha256);
  } finally {
    await call('officecli_close', { task, discard: true });
  }
  assert.equal(await sha256File(staged.path), staged.sha256);
  console.log('Word 样式管理：九种操作、跨入口保护、批次回滚、交付重开和恢复通过');
}
