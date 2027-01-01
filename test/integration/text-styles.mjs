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
      formatDetail: 'direct',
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

  // 直接格式：只核对 run 上显式声明的 w:rPr，不推算继承后的最终渲染样式。
  const direct = (p, r = 1) => blocks[p - 1].segments[r - 1].format;
  assert.deepEqual(direct(1).direct, {}, 'STYLE-01 无显式直接格式');
  assert.equal(direct(2).direct.color, '#FF0000');
  assert.deepEqual(direct(4).direct.shading, { pattern: 'clear', fill: '#FFFF00' });
  assert.equal(direct(4).direct.highlight, undefined);
  assert.equal(direct(5).direct.highlight, 'green');
  assert.equal(direct(5).direct.shading, undefined, '仅高亮不得伪造底纹');
  assert.deepEqual(direct(8).direct.underline, { style: 'single' });
  assert.deepEqual(direct(9).direct.underline, { style: 'double' });
  assert.equal(direct(10).direct.strike, true);
  assert.equal(direct(10, 2).direct.doubleStrike, true);
  assert.deepEqual(direct(11).direct.fonts, {
    ascii: 'Calibri',
    hAnsi: 'Calibri',
    eastAsia: '宋体',
  });
  assert.equal(direct(12).direct.fontSizePt, 10.5);
  assert.equal(direct(12, 2).direct.fontSizePt, 12);
  assert.equal(direct(12, 3).direct.fontSizePt, 16);
  assert.equal(direct(13, 2).direct.verticalAlign, 'subscript');
  assert.equal(direct(14, 2).direct.verticalAlign, 'superscript');
  assert.equal(direct(15).direct.italic, true);
  if (edited) assert.notEqual(direct(15).direct.bold, true, 'STYLE-15 取消加粗');
  else assert.equal(direct(15).direct.bold, true);
  if (edited) assert.notEqual(direct(18).direct.underline?.style, 'single', 'STYLE-18 取消下划线');
  else assert.deepEqual(direct(18).direct.underline, { style: 'single' });
  assert.equal(direct(17).direct.color, '#FF0000');
  assert.equal(direct(17).direct.shading?.pattern, 'clear');
  assert.equal(direct(17).direct.shading?.fill, edited ? '#00FFFF' : '#FFFF00');
  assert.equal(direct(20).direct.highlight, edited ? 'yellow' : 'green');
  assert.deepEqual(direct(20).direct.shading, { pattern: 'clear', fill: '#FFFF00' });
  assert.equal(direct(21, 2).direct.bold, true);
  assert.equal(direct(21, 2).direct.italic, true);
  assert.equal(direct(21, 2).direct.color, edited ? '#0000FF' : '#FF0000');
  assert.equal(direct(21, 2).direct.fontSizePt, 14);
  assert.deepEqual(direct(21, 2).direct.fonts, {
    ascii: 'Calibri',
    hAnsi: 'Calibri',
    eastAsia: '宋体',
  });
  assert.deepEqual(direct(21, 2).direct.shading, { pattern: 'clear', fill: '#FFFF00' });
  assert.equal(direct(24).characterStyle, 'StrongText');
  assert.equal(direct(24).direct.bold, undefined, '字符样式引用不展开为直接属性');
  assert.equal(direct(26).characterStyle, 'StrongText');
  assert.equal(direct(26).direct.bold, false);
  assert.equal(direct(27).characterStyle, 'ItalicText');
  assert.equal(direct(27).direct.italic, false);

  // 继承样式：effective 输出逐 run 有效值；full 额外给出直接格式、字符样式与逐字段来源。
  const inherited = (
    await call('officecli_read', {
      task,
      scope: 'content',
      includeFormatting: true,
      formatDetail: 'effective',
      limit: 100,
    })
  ).data.blocks;
  const effective = (p, r = 1) => inherited[p - 1].segments[r - 1].format;
  assert.deepEqual(effective(23), { effective: { color: '#0000FF' }, resolution: 'complete' });
  assert.deepEqual(effective(24), { effective: { bold: true }, resolution: 'complete' });
  assert.deepEqual(effective(26), { effective: { bold: false }, resolution: 'complete' });
  assert.deepEqual(effective(27), { effective: { italic: false }, resolution: 'complete' });
  assert.deepEqual(effective(28, 1), {
    effective: { color: '#0000FF' },
    resolution: 'complete',
  });
  assert.deepEqual(effective(28, 2), {
    effective: { color: '#FF0000' },
    resolution: 'complete',
  });
  for (const fields of [effective(23), effective(24), effective(26), effective(27)]) {
    assert.equal('direct' in fields, false);
    assert.equal('sources' in fields, false);
    assert.equal('warnings' in fields, false);
  }

  const full = (
    await call('officecli_read', {
      task,
      scope: 'content',
      includeFormatting: true,
      formatDetail: 'full',
      limit: 100,
    })
  ).data.blocks;
  const fullFormat = (p, r = 1) => full[p - 1].segments[r - 1].format;
  assert.deepEqual(fullFormat(23), {
    direct: {},
    effective: { color: '#0000FF' },
    resolution: 'complete',
    sources: { color: { kind: 'paragraphStyle', styleId: 'BlueText' } },
  });
  assert.deepEqual(fullFormat(24), {
    direct: {},
    effective: { bold: true },
    resolution: 'complete',
    characterStyle: 'StrongText',
    sources: { bold: { kind: 'characterStyle', styleId: 'StrongText' } },
  });
  assert.deepEqual(fullFormat(26), {
    direct: { bold: false },
    effective: { bold: false },
    resolution: 'complete',
    characterStyle: 'StrongText',
    sources: { bold: { kind: 'direct' } },
  });
  assert.deepEqual(fullFormat(28, 1), {
    direct: {},
    effective: { color: '#0000FF' },
    resolution: 'complete',
    sources: { color: { kind: 'paragraphStyle', styleId: 'BlueText' } },
  });
  assert.deepEqual(fullFormat(28, 2), {
    direct: { color: '#FF0000' },
    effective: { color: '#FF0000' },
    resolution: 'complete',
    sources: { color: { kind: 'direct' } },
  });

  // includeFormatting:false 绝对优先：显式 full 也不输出 format。
  const unformatted = (
    await call('officecli_read', {
      task,
      scope: 'content',
      includeFormatting: false,
      formatDetail: 'full',
      limit: 1,
    })
  ).data.blocks;
  for (const segment of unformatted[0].segments) assert.equal('format' in segment, false);

  // compact 代表断言：先广读定位，占位符不是原文；写回提示为 false 且不输出 OMML。
  const compact = (
    await call('officecli_read', {
      task,
      scope: 'content',
      view: 'compact',
      limit: 100,
    })
  ).data;
  assert.equal(compact.view, 'compact');
  assert.equal(compact.blocks.length, 28);
  assert.equal('segments' in compact.blocks[0], false);
  assert.equal('annotatedPreview' in compact.blocks[0], false);
  assert.equal(compact.blocks[0].text.startsWith('STYLE-01 '), true);
  assert.equal(compact.blocks[1].styleHints.includes('color:#FF0000'), true);
  const boldExplicitOff = direct(15).direct.bold === false;
  assert.equal(compact.blocks[14].styleHints.includes('bold'), !edited, 'STYLE-15 加粗状态');
  assert.equal(
    compact.blocks[14].styleHints.includes('explicitOff'),
    boldExplicitOff,
    'STYLE-15 explicitOff 仅在 direct.bold===false 时出现（取消可能直接删除 w:b）',
  );
  if (boldExplicitOff) assert.equal(compact.blocks[14].styleHints.includes('bold:off'), true);
  assert.equal(compact.blocks[25].styleHints.includes('bold:off'), true, 'STYLE-26 显式关闭粗体');
  assert.equal(compact.blocks[25].styleHints.includes('explicitOff'), true);
  assert.equal(compact.blocks[26].styleHints.includes('italic:off'), true, 'STYLE-27 显式关闭斜体');
  assert.equal(compact.blocks[26].styleHints.includes('explicitOff'), true);
  assert.deepEqual(
    compact.blocks[22].styleHints,
    ['color:#0000FF'],
    'STYLE-23 默认 compact 提示继承的段落样式蓝字',
  );
  assert.deepEqual(compact.blocks[23].styleHints, ['characterStyle:StrongText', 'bold']);
  assert.equal(compact.blocks[25].styleHints.includes('bold'), false, 'STYLE-26 不得误报开启粗体');
  assert.equal(compact.blocks[25].styleHints.includes('bold:off'), true);
  assert.equal(compact.blocks[25].styleHints.includes('characterStyle:StrongText'), true);
  assert.deepEqual(compact.blocks[27].styleHints, ['color:#0000FF', 'color:#FF0000']);
  assert.equal(
    compact.blocks[21].text.includes('[eq:/body/p[22]/oMath[1]]'),
    true,
    'compact 公式为紧凑占位符',
  );
  const compactEq = compact.blocks[21].objectHints.find((hint) => hint.type === 'equation');
  assert.equal(compactEq.path, '/body/p[22]/oMath[1]');
  assert.equal(typeof compactEq.lossless, 'boolean');
  assert.equal(compactEq.writeBack, false);
  assert.equal('omml' in compactEq, false, 'compact 不输出完整 OMML');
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
