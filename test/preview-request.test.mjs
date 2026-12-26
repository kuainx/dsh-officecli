// T15：预览页码表达、DPI 边界、模式约束与渲染后端候选优先级。
import test from 'node:test';
import assert from 'node:assert/strict';
import {
  assertPagesWithin,
  candidates,
  normalizePreview,
} from '../lib/src/core/preview/request.js';

function parse(pages, extra = {}) {
  const req = { task: 't', ...extra };
  if (pages !== undefined) req.pages = pages;
  return normalizePreview(req);
}

function expectCode(fn, code) {
  assert.throws(fn, (e) => {
    assert.equal(e.code, code);
    return true;
  });
}

test('保留请求顺序且拒绝超量展开', () => {
  assert.deepEqual(parse('3,1,3,5-6').pages, [3, 1, 5, 6]);
  const one = parse('1');
  assert.deepEqual(one.pages, [1]);
  assert.equal(one.dpi, 120);
  assert.equal(one.mode, 'pages');
  assert.equal(one.backend, 'auto');
  assert.deepEqual(parse(undefined).pages, [1]);
  assert.deepEqual(parse([2, 2, 1]).pages, [2, 1]);
  assert.deepEqual(parse('1-8,1').pages, [1, 2, 3, 4, 5, 6, 7, 8]);
  assert.throws(
    () => parse('1-999999999'),
    (e) => {
      assert.equal(e.code, 'preview-page-limit');
      assert.match(e.message, /分批|mode:\s*"grid"/);
      return true;
    },
  );
});

test('拒绝非法页码表达', () => {
  for (const bad of [
    '0',
    [0],
    '1,0',
    '5-3',
    '1-0',
    '',
    '1,',
    ',1',
    '1--3',
    'a',
    [1.5],
    ['1'],
    [-1],
    [1, 2.5],
  ]) {
    expectCode(() => parse(bad), 'invalid-argument');
  }
  expectCode(() => parse([]), 'invalid-argument');
  expectCode(() => parse('999999999999999999999'), 'invalid-argument');
  expectCode(() => parse({ length: 1 }), 'invalid-argument');
});

test('页数上限与联系表宽限', () => {
  assert.deepEqual(parse('1-8').pages, [1, 2, 3, 4, 5, 6, 7, 8]);
  assert.deepEqual(parse([1, 2, 3, 4, 5, 6, 7, 8]).pages, [1, 2, 3, 4, 5, 6, 7, 8]);
  assert.throws(
    () => parse('1-9'),
    (e) => {
      assert.equal(e.code, 'preview-page-limit');
      assert.match(e.message, /8/);
      assert.match(e.message, /分批/);
      assert.match(e.message, /mode:\s*"grid"/);
      return true;
    },
  );
  expectCode(() => parse([1, 2, 3, 4, 5, 6, 7, 8, 9]), 'preview-page-limit');

  const gridNine = parse('1-9', { mode: 'grid' });
  assert.equal(gridNine.mode, 'grid');
  assert.deepEqual(gridNine.pages, [1, 2, 3, 4, 5, 6, 7, 8, 9]);
  assert.equal(parse('1-36', { mode: 'grid' }).pages.length, 36);
  expectCode(() => parse('1-37', { mode: 'grid' }), 'preview-page-limit');
});

test('DPI 边界与模式字段', () => {
  assert.equal(parse('1', { dpi: 72 }).dpi, 72);
  assert.equal(parse('1', { dpi: 200 }).dpi, 200);
  expectCode(() => parse('1', { dpi: 71 }), 'invalid-argument');
  expectCode(() => parse('1', { dpi: 201 }), 'invalid-argument');
  expectCode(() => parse('1', { dpi: Number.NaN }), 'invalid-argument');
  expectCode(() => parse('1', { dpi: '120' }), 'invalid-argument');
  expectCode(() => parse('1', { mode: 'unknown' }), 'invalid-argument');
  expectCode(() => parse('1', { backend: 'native' }), 'invalid-argument');

  const ranged = normalizePreview({ task: 't', mode: 'range', range: ' /body/p[2] ' });
  assert.equal(ranged.mode, 'range');
  assert.equal(ranged.range, '/body/p[2]');
  expectCode(() => normalizePreview({ task: 't', mode: 'range' }), 'invalid-argument');
  expectCode(() => normalizePreview({ task: 't', mode: 'range', range: '' }), 'invalid-argument');
  expectCode(
    () => normalizePreview({ task: 't', mode: 'pages', range: '/body/p[2]' }),
    'invalid-argument',
  );
});

test('后端候选顺序与显式限制', () => {
  const docx = parse('1');
  assert.deepEqual(candidates('docx', docx, 'auto'), ['word-com', 'libreoffice', 'html']);
  assert.deepEqual(candidates('docx', docx, 'word-com'), ['word-com', 'libreoffice', 'html']);
  assert.deepEqual(candidates('docx', docx, 'libreoffice'), ['libreoffice', 'html']);
  assert.deepEqual(candidates('docx', docx, 'html'), ['html']);

  const explicit = parse('1', { backend: 'html' });
  assert.deepEqual(candidates('docx', explicit, 'word-com'), ['html']);
  const explicitLibre = parse('1', { backend: 'libreoffice' });
  assert.deepEqual(candidates('docx', explicitLibre, 'auto'), ['libreoffice']);
  const explicitWord = parse('1', { backend: 'word-com' });
  assert.deepEqual(candidates('docx', explicitWord, 'libreoffice'), ['word-com']);

  assert.deepEqual(candidates('pptx', docx, 'auto'), ['html']);
  assert.deepEqual(candidates('xlsx', docx, 'auto'), ['html']);
  assert.deepEqual(candidates('pptx', docx, 'word-com'), ['html']);
  assert.deepEqual(candidates('pptx', docx, 'libreoffice'), ['libreoffice', 'html']);
  assert.deepEqual(candidates('pptx', explicitLibre, 'auto'), ['libreoffice']);
  assert.deepEqual(candidates('xlsx', explicitLibre, 'auto'), ['libreoffice']);
  assert.throws(
    () => candidates('pptx', explicitWord, 'auto'),
    (e) => {
      assert.equal(e.code, 'preview-backend-unavailable');
      assert.match(e.message, /word-com/);
      assert.match(e.message, /html/);
      return true;
    },
  );
  expectCode(() => candidates('xlsx', explicitWord, 'auto'), 'preview-backend-unavailable');

  const ranged = normalizePreview({ task: 't', mode: 'range', range: '/body/p[2]' });
  assert.deepEqual(candidates('docx', ranged, 'auto'), ['html']);
  assert.deepEqual(candidates('docx', ranged, 'word-com'), ['html']);
  assert.deepEqual(candidates('docx', ranged, 'html'), ['html']);

  const rangedWord = normalizePreview({
    task: 't',
    mode: 'range',
    range: '/body/p[2]',
    backend: 'word-com',
  });
  expectCode(() => candidates('docx', rangedWord, 'auto'), 'preview-backend-unavailable');
  const rangedLibre = normalizePreview({
    task: 't',
    mode: 'range',
    range: '/body/p[2]',
    backend: 'libreoffice',
  });
  expectCode(() => candidates('docx', rangedLibre, 'auto'), 'preview-backend-unavailable');
  expectCode(() => candidates('pdf', docx, 'auto'), 'invalid-argument');
});

test('已知总页数越界整批拒绝', () => {
  assert.doesNotThrow(() => assertPagesWithin([1, 2, 3], 3));
  assert.doesNotThrow(() => assertPagesWithin([], 3));
  assert.throws(
    () => assertPagesWithin([1, 4, 2, 9], 3),
    (e) => {
      assert.equal(e.code, 'preview-page-out-of-range');
      assert.match(e.message, /总页数\s*3/);
      assert.match(e.message, /4,\s*9/);
      assert.match(e.message, /mode:\s*"grid"|分批/);
      return true;
    },
  );
  expectCode(() => assertPagesWithin([1], 0), 'invalid-argument');
  expectCode(() => assertPagesWithin([1], Number.NaN), 'invalid-argument');
});
