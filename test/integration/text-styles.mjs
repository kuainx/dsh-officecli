import assert from 'node:assert/strict';
import path from 'node:path';
import { sha256File } from '../fixtures/documents.mjs';
import { M_NS, W_NS } from '../fixtures/docx.mjs';
import { readPart } from '../fixtures/office-xml.mjs';
import { math, tree } from './formulas.mjs';

const elements = (node, name, ns = W_NS) => Array.from(node.getElementsByTagNameNS(ns, name));
const set = (p, r, props) => ({ op: 'set', path: `/body/p[${p}]/r[${r}]`, props });
const middle = '仅修改中间文字 ABC123';
const beforeMath = 'STYLE-22 改写中文 ABC123 公式：';

// 以源文件为基准，仅在独立 DOM 上更新允许变化的字段，保留相邻 run 和完整公式。
async function snapshot(file) {
  const doc = await readPart(file, 'word/document.xml');
  const styles = await readPart(file, 'word/styles.xml');
  return { rows: elements(doc, 'p'), styles: elements(styles, 'style').map(tree) };
}

function checkXml(actual, expected, label) {
  assert.deepEqual(actual.styles, expected.styles, `${label}：段落和字符样式定义`);
  assert.equal(actual.rows.length, 28, `${label}：段落数量`);
  actual.rows.forEach((row, i) => {
    const target = expected.rows[i];
    // 首次保存会给原本没有标识的段落补上 Word 2010 ID；已有 ID 仍须保持。
    const w14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
    for (const key of ['paraId', 'textId']) {
      if (!target.hasAttributeNS(w14, key) && row.hasAttributeNS(w14, key)) {
        assert.match(row.getAttributeNS(w14, key), /^[\da-f]{8}$/i);
        row.removeAttributeNS(w14, key);
      }
    }
    // OfficeCLI 写文字时可能增加 xml:space="preserve"；无首尾空白时语义相同。
    for (const node of [row, target]) {
      for (const t of elements(node, 't')) {
        if (t.textContent === t.textContent.trim()) {
          t.removeAttributeNS('http://www.w3.org/XML/1998/namespace', 'space');
        }
      }
    }
    assert.deepEqual(tree(row), tree(target), `${label}：STYLE-${i + 1} 文字、顺序、样式和公式`);
  });
}

// 只在没有继承开关的目标 run 允许“删除属性”或“明确关闭”两种等价形式。
function checkDisabled(rows) {
  for (const [p, key, off] of [
    [15, 'b', ['0', 'false', 'off']],
    [18, 'u', ['none']],
  ]) {
    const flags = elements(rows[p - 1], key);
    assert(flags.length <= 1, `STYLE-${p} 重复属性 ${key}`);
    if (flags.length) {
      assert(off.includes(flags[0].getAttributeNS(W_NS, 'val')), `STYLE-${p} 未取消 ${key}`);
      flags[0].parentNode.removeChild(flags[0]);
    }
  }
}

async function checkRead(call, task, equation, edited) {
  const { blocks } = (
    await call('officecli_read', {
      task,
      scope: 'content',
      includeFormatting: true,
      includeOmml: true,
      limit: 100,
    })
  ).data;
  assert.equal(blocks.length, 28);
  const text = (p, r = 1) => blocks[p - 1].segments[r - 1];
  assert.equal(text(2).color, '#FF0000');
  assert.equal(text(4).fill, '#FFFF00');
  assert.equal(text(5).highlight, 'green');
  assert.equal(text(6).bold, true);
  assert.equal(text(7).italic, true);
  assert.equal(text(17).color, '#FF0000');
  assert.equal(text(17).fill, edited ? '#00FFFF' : '#FFFF00');
  assert.equal(text(20).highlight, edited ? 'yellow' : 'green');
  assert.equal(text(20).fill, '#FFFF00');
  assert.equal(text(15).italic, true);
  assert.equal(Boolean(text(15).bold), !edited);
  assert.notEqual(text(26).bold, true);
  assert.notEqual(text(27).italic, true);
  const run = text(21, 2);
  assert.equal(run.text, edited ? middle : '中间');
  assert.equal(run.color, edited ? '#0000FF' : '#FF0000');
  assert.equal(run.fill, '#FFFF00');
  assert.equal(run.bold, true);
  assert.equal(run.italic, true);
  assert.deepEqual(
    blocks[21].segments.map((s) => s.type),
    ['text', 'equation', 'text'],
  );
  assert.equal(text(22).text, edited ? beforeMath : 'STYLE-22 中文 ABC123 公式：');
  assert.deepEqual(tree(math(text(22, 2).omml)), equation, '混排公式完整 OMML');
}

export async function verifyTextStyles(call, staged) {
  const source = await snapshot(staged.path);
  assert.equal(source.rows.length, 28);
  source.rows.forEach((row, i) =>
    assert(row.textContent.startsWith(`STYLE-${String(i + 1).padStart(2, '0')} `)),
  );
  const equation = tree(elements(source.rows[21], 'oMath', M_NS)[0]);
  const { taskId: task, workspaceDir } = (
    await call('officecli_open', { path: staged.path, mode: 'edit' })
  ).data;
  const draft = path.join(workspaceDir, 'draft', staged.name);
  await checkRead(call, task, equation, false);
  const [cp] = (
    await call('officecli_checkpoint', { task, action: 'create', note: '文字样式基线' })
  ).data.checkpoints;
  assert.equal(cp.sha256, staged.sha256);

  const expected = await snapshot(staged.path);
  const target = elements(expected.rows[20], 'r')[1];
  await call('officecli_edit', { task, operations: [set(21, 2, { color: '0000FF' })] });
  elements(target, 'color')[0].setAttributeNS(W_NS, 'w:val', '0000FF');
  checkXml(await snapshot(draft), expected, '仅改颜色');

  await call('officecli_edit', {
    task,
    operations: [
      set(21, 2, { text: middle }),
      set(22, 1, { text: beforeMath }),
      set(15, 1, { bold: false }),
      set(18, 1, { underline: 'none' }),
      set(17, 1, { fill: '#00FFFF' }),
      set(20, 1, { highlight: 'yellow' }),
    ],
  });
  elements(expected.rows[16], 'shd')[0].setAttributeNS(W_NS, 'w:fill', '00FFFF');
  elements(expected.rows[19], 'highlight')[0].setAttributeNS(W_NS, 'w:val', 'yellow');
  elements(target, 't')[0].textContent = middle;
  elements(expected.rows[21], 't')[0].textContent = beforeMath;
  for (const [p, key] of [
    [15, 'b'],
    [18, 'u'],
  ]) {
    const flag = elements(expected.rows[p - 1], key)[0];
    flag.parentNode.removeChild(flag);
  }
  const verifyEdited = async (file, label) => {
    const actual = await snapshot(file);
    checkDisabled(actual.rows);
    checkXml(actual, expected, label);
  };
  await verifyEdited(draft, '批量编辑');
  await checkRead(call, task, equation, true);
  const delivery = (await call('officecli_deliver', { task, fileName: `edited-${staged.name}` }))
    .data;
  assert.equal(await sha256File(delivery.path), delivery.sha256);
  await verifyEdited(delivery.path, '交付件');
  const reopened = (await call('officecli_open', { path: delivery.path, mode: 'read' })).data
    .taskId;
  await checkRead(call, reopened, equation, true);
  await call('officecli_close', { task: reopened });
  await call('officecli_checkpoint', { task, action: 'restore', version: cp.version });
  assert.equal(await sha256File(draft), cp.sha256);
  checkXml(await snapshot(draft), source, '检查点恢复');
  await checkRead(call, task, equation, false);
  await call('officecli_close', { task, discard: true });
  assert.equal(await sha256File(staged.path), staged.sha256);
  console.log(
    'Word STYLE-01–28：颜色、文字、取消加粗和下划线、邻接公式保护、交付重开及检查点恢复通过',
  );
}
