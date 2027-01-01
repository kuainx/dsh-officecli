import assert from 'node:assert/strict';
import path from 'node:path';
import { text } from 'node:stream/consumers';
import test from 'node:test';
import { DOMParser } from '@xmldom/xmldom';
import yauzl from 'yauzl';
import { compareFormula } from '../lib/src/core/docx/compare.js';
import { cases } from './generators/formula-cases.mjs';
import { M_NS, wrapBody } from './fixtures/docx.mjs';
import {
  DOCUMENT_FIXTURES,
  DOCUMENTS_DIR,
  readDocumentManifest,
  sha256,
  verifyDocumentFixture,
} from './fixtures/documents.mjs';

async function documentXml(name) {
  const zip = await yauzl.openPromise(path.join(DOCUMENTS_DIR, name));
  try {
    for await (const entry of zip.eachEntry()) {
      if (entry.fileName === 'word/document.xml')
        return await text(await zip.openReadStreamPromise(entry));
    }
    assert.fail(`${name} 缺少 word/document.xml`);
  } finally {
    zip.close();
  }
}

test('公式输入清单与独立 OMML 定义一致', async () => {
  assert.equal(
    (await readDocumentManifest()).source.formulaCasesSha256,
    sha256(JSON.stringify(cases)),
  );
});

for (const [name, prefix, count] of [
  [DOCUMENT_FIXTURES.chinese, 'CN', 12],
  [DOCUMENT_FIXTURES.complex, 'LOSS', 15],
]) {
  test(`${name}：核对原生公式序号、模式、完整 XML、文本及关键元素`, async () => {
    await verifyDocumentFixture(name);
    const selected = cases.filter((c) => c.id.startsWith(`${prefix}-`));
    assert.equal(selected.length, count);
    const xml = await documentXml(name);
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    const formulas = doc.getElementsByTagNameNS(M_NS, 'oMath');
    assert.equal(formulas.length, count);
    const paragraphs = selected.map((s, i) => {
      assert.equal(s.id, `${prefix}-${String(i + 1).padStart(2, '0')}`);
      const formula = formulas[i];
      const value = Array.from(
        formula.getElementsByTagNameNS(M_NS, 't'),
        (n) => n.textContent,
      ).join('');
      let offset = 0;
      for (const word of s.requiredText) {
        const found = value.indexOf(word, offset);
        assert(found >= 0, `${s.id} 缺少或错序：${word}`);
        offset = found + word.length;
      }
      for (const tag of s.requiredOmmlElements)
        assert(formula.getElementsByTagNameNS(M_NS, tag).length, `${s.id} 缺少 ${tag}`);
      assert(['display', 'inline'].includes(s.mode));
      return s.mode === 'display'
        ? `<w:p><m:oMathPara>${s.omml}</m:oMathPara></w:p>`
        : `<w:p>${s.omml}</w:p>`;
    });
    // 固定输入未经 Office 转换，整个部件可逐字符比较，包括数学属性和子节点顺序。
    assert.equal(xml, wrapBody(paragraphs.join('')));
  });
}

test('中文被删除、乱码或分子分母互换时不能判为无损', () => {
  for (const [id, change] of [
    ['CN-02', (xml) => xml.replace('利润', '')],
    ['CN-03', (xml) => xml.replace('平均值', '锟斤拷')],
    ['CN-04', (xml) => xml.replace(/路程|时间/g, (x) => (x === '时间' ? '路程' : '时间'))],
  ]) {
    const item = cases.find((c) => c.id === id);
    const location = { ...item, path: '/body/p[1]/oMath[1]', baseline: 22 };
    const compare = (rebuilt) =>
      compareFormula(location, {
        id,
        path: location.path,
        mode: item.mode,
        original: item.omml,
        latex: item.latex,
        rebuilt,
        warnings: [],
      });
    assert.equal(compare(item.omml).lossless, true, id);
    const verdict = compare(change(item.omml));
    assert.equal(verdict.lossless, false, id);
    assert.match(verdict.lossyReasons[0], /^(?:diff|scope-diff|style-diff):/);
  }
});
