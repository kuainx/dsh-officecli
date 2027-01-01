import assert from 'node:assert/strict';
import path from 'node:path';
import { DOMParser } from '@xmldom/xmldom';
import { M_NS } from '../fixtures/docx.mjs';
import { sha256File } from '../fixtures/documents.mjs';
import { cases } from '../generators/formula-cases.mjs';

// 锁定实测基线，而非只要求有损总数。其他版本允许改善，但必须通过写回核验。
const losses166 = new Set([
  'CN-06',
  'CN-07',
  'CN-12',
  'LOSS-01',
  'LOSS-02',
  'LOSS-03',
  'LOSS-08',
  'LOSS-09',
  'LOSS-10',
  'LOSS-11',
  'LOSS-13',
  'LOSS-14',
]);

export function math(xml) {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const roots = doc.getElementsByTagNameNS(M_NS, 'oMath');
  assert.equal(roots.length, 1);
  return roots[0];
}

function textOf(xml) {
  return Array.from(math(xml).getElementsByTagNameNS(M_NS, 't'), (n) => n.textContent).join('');
}

// 原生回写精确比较属性和结构，不比较前缀、命名空间声明和外层段落。
export function tree(node) {
  if (node.nodeType !== 1) return node.nodeValue;
  const attrs = Array.from(node.attributes)
    .filter((a) => a.namespaceURI !== 'http://www.w3.org/2000/xmlns/')
    .map((a) => [a.namespaceURI, a.localName, a.value])
    .sort();
  return [node.namespaceURI, node.localName, attrs, Array.from(node.childNodes, tree)];
}

// 新增 LaTeX 可拆分 run；分别核对每个数学作用域的完整文本。
function scopes(xml) {
  return Array.from(math(xml).getElementsByTagNameNS(M_NS, '*'))
    .filter((n) => ['rad', 'f', 'num', 'den', 'sSub', 'e', 'sub'].includes(n.localName))
    .map((n) => [n.localName, n.textContent.replace(/[ \u2009]/g, '')]);
}

function checkText(sample, text) {
  assert(!text.includes('�'), sample.id);
  let offset = 0;
  for (const word of sample.requiredText) {
    const i = text.indexOf(word, offset);
    assert(i >= 0, `${sample.id} 缺少或错序：${word}，实际 ${text}`);
    offset = i + word.length;
  }
}

export async function verifyFormulas(call, staged, prefix, version) {
  const samples = cases.filter((c) => c.id.startsWith(prefix));
  const { taskId: task, workspaceDir } = (
    await call('officecli_open', { path: staged.path, mode: 'edit' })
  ).data;
  const draft = path.join(workspaceDir, 'draft', staged.name);
  const read = async (id) =>
    (await call('officecli_read', { task: id, scope: 'equations', includeOmml: true, limit: 100 }))
      .data.equations;
  const initial = await read(task);
  assert.equal(initial.length, samples.length);
  const before = await sha256File(draft);
  const operations = [];
  const losses = [];
  for (const [i, s] of samples.entries()) {
    const e = initial[i];
    assert.equal(e.mode, s.mode, s.id);
    assert.equal(textOf(e.omml), textOf(s.omml), s.id);
    assert.equal(typeof e.lossless, 'boolean', s.id);
    if (version === '1.0.166')
      assert.equal(e.lossless, !losses166.has(s.id), `${s.id} 往返判定变化：${e.lossyReasons}`);
    if (e.lossless) {
      if (s.latex) checkText(s, e.latex);
      operations.push({ op: 'set_equation', path: e.path, latex: e.latex });
    } else {
      losses.push(s.id);
      assert(e.lossyReasons?.length && e.previewNote?.includes('omml'), s.id);
      await assert.rejects(
        call('officecli_edit', {
          task,
          operations: [{ op: 'set_equation', path: e.path, latex: 'q=1' }],
        }),
        { code: 'lossy-overwrite' },
        s.id,
      );
      assert.equal(await sha256File(draft), before, s.id);
      operations.push({ op: 'set_equation', path: e.path, omml: e.omml });
    }
  }
  const additions = samples.filter((c) => c.latex);
  if (prefix === 'CN')
    additions.push({
      ...samples[6],
      id: 'CN-07-grouped',
      latex: String.raw`{E}_{\text{总}}={E}_{\text{动}}+{E}_{\text{势}}`,
    });
  for (const s of additions)
    operations.push({ op: 'add_equation', parent: '/body', mode: s.mode, latex: s.latex });
  await call('officecli_edit', { task, operations });
  const delivery = (await call('officecli_deliver', { task, fileName: `edited-${staged.name}` }))
    .data;
  await call('officecli_close', { task });
  assert.equal(await sha256File(staged.path), staged.sha256);
  const reopened = (await call('officecli_open', { path: delivery.path, mode: 'read' })).data
    .taskId;
  const result = await read(reopened);
  assert.equal(result.length, samples.length + additions.length);
  for (const [i, s] of [...samples, ...additions].entries()) {
    const e = result[i];
    assert.equal(e.mode, s.mode, s.id);
    const text = textOf(e.omml);
    checkText(s, text);
    if (i < samples.length) {
      assert.equal(text, textOf(s.omml), s.id);
      assert.equal(e.lossless, initial[i].lossless, `${s.id}: ${e.lossyReasons}`);
      if (!initial[i].lossless) assert.deepEqual(tree(math(e.omml)), tree(math(s.omml)), s.id);
      for (const tag of s.requiredOmmlElements)
        assert(math(e.omml).getElementsByTagNameNS(M_NS, tag).length, `${s.id} 缺少 ${tag}`);
    } else {
      assert.equal(text.replace(/[ \u2009]/g, ''), textOf(s.omml).replace('−', '-'), s.id);
      if (s.id === 'CN-07' && version === '1.0.166') {
        console.log('CN-07：检查 OfficeCLI 1.0.166 未分组下标的已知作用域差异');
        assert.deepEqual(scopes(e.omml), [
          ['sSub', 'E总'],
          ['e', 'E'],
          ['sub', '总'],
          ['sSub', '=E动'],
          ['e', '=E'],
          ['sub', '动'],
          ['sSub', '+E势'],
          ['e', '+E'],
          ['sub', '势'],
        ]);
      } else assert.deepEqual(scopes(e.omml), scopes(s.omml), s.id);
      if (version === '1.0.166')
        assert.equal(e.lossless, s.id !== 'CN-07-grouped', `${s.id}: ${e.lossyReasons}`);
    }
  }
  await call('officecli_close', { task: reopened });
  console.log(
    `${staged.name}：原生 ${initial.length}，新增 ${additions.length}，有损保护 ${losses.join(', ')}`,
  );
  return Object.fromEntries(
    [...samples, ...additions].map((s, i) => [
      i < samples.length ? s.id : `add-${s.id}`,
      { before: initial[i]?.lossyReasons ?? [], after: result[i].lossyReasons ?? [] },
    ]),
  );
}
