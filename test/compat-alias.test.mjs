import assert from 'node:assert/strict';
import test from 'node:test';
import { DOMParser } from '@xmldom/xmldom';
import { canonicalStylesRoot } from '../lib/src/core/docx/style-edit.js';
import { compatProfile } from '../lib/src/core/docx/compat-profile.js';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const ver = '1.0.166';
function fingerprint(content, version = ver, parent = 'w:pPr') {
  const root = new DOMParser().parseFromString(
    `<w:styles xmlns:w="${W}" xmlns:e="urn:other"><w:style><${parent}>${content}</${parent}></w:style></w:styles>`,
    'application/xml',
  ).documentElement;
  return canonicalStylesRoot(root, version);
}

test('仅实测版本启用兼容规则，属性规划指纹仍然严格', () => {
  assert.deepEqual([...compatProfile(ver).lostDirections], ['tb', 'tbV', 'lrV', 'rlV']);
  for (const version of ['1.0.167', '1.0.166-preview', 'unknown', '', 'constructor']) {
    assert.equal(compatProfile(version), undefined);
    assert.notEqual(
      fingerprint('<w:jc w:val="start"/>', version),
      fingerprint('<w:jc w:val="left"/>', version),
    );
  }
});

test('四种缩进保留单位、侧别、数字和共存属性', () => {
  for (const [a, b] of [
    ['left', 'start'],
    ['right', 'end'],
    ['leftChars', 'startChars'],
    ['rightChars', 'endChars'],
  ]) {
    const key = (n, v = '123', more = '') => fingerprint(`<w:ind w:${n}="${v}" ${more}/>`);
    assert.equal(key(a), key(b));
    assert.notEqual(key(a), key(b, '124'));
    assert.notEqual(key(a), key(b, '123', `w:${a}="123"`));
    assert.notEqual(key(a, '123', `w:${b}="267"`), key(b, '123', `w:${a}="267"`));
  }
  assert.notEqual(fingerprint('<w:ind w:left="123"/>'), fingerprint('<w:ind w:startChars="123"/>'));
  assert.notEqual(fingerprint('<w:ind w:left="123"/>'), fingerprint('<w:ind w:end="123"/>'));
});

test('只接受段落内指定别名，不接受错误命名空间、表格、扩展改动、位置变化或节点消失', () => {
  for (const [a, b] of [
    ['left', 'start'],
    ['right', 'end'],
  ]) {
    for (const fn of [
      (v) => `<w:jc w:val="${v}"/>`,
      (v) => `<w:tabs><w:tab w:pos="461" w:val="${v}"/></w:tabs>`,
    ]) {
      assert.equal(fingerprint(fn(a)), fingerprint(fn(b)));
      for (const p of ['w:tblPr', 'e:pPr'])
        assert.notEqual(fingerprint(fn(a), ver, p), fingerprint(fn(b), ver, p));
    }
    for (const fn of [
      (v) => `<e:jc w:val="${v}"/>`,
      (v) => `<w:jc e:val="${v}"/>`,
      (v) => `<w:tab w:val="${v}"/>`,
      (v) => `<w:ind e:${v}="123"/>`,
    ])
      assert.notEqual(fingerprint(fn(a)), fingerprint(fn(b)));
  }
  assert.notEqual(
    fingerprint('<w:tabs><w:tab w:pos="461" w:val="left"/></w:tabs>'),
    fingerprint('<w:tabs><w:tab w:pos="462" w:val="start"/></w:tabs>'),
  );
  for (const [a, b] of [
    ['lr', 'btLr'],
    ['tb', 'lrTb'],
    ['tbV', 'lrTbV'],
    ['lrV', 'tbLrV'],
    ['rl', 'tbRl'],
    ['rlV', 'tbRlV'],
  ]) {
    const dir = (v) => fingerprint(`<w:textDirection w:val="${v}"/>`);
    assert.equal(dir(a), dir(b));
    assert.notEqual(dir(a), fingerprint(''));
    assert.notEqual(dir(a), dir('other'));
  }
});
