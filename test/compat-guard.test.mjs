// 兼容性守卫离线故障回归：静默丢失、预处理异常、未知版本与批次序号泄漏。
import assert from 'node:assert/strict';
import test from 'node:test';
import { readFile } from 'node:fs/promises';
import { edit, exec } from '../lib/src/core/edit.js';
import { styles } from '../lib/src/core/styles.js';
import { readZipXmlEntries } from '../lib/src/core/docx/index.js';
import { planCompatibility } from '../lib/src/core/docx/compat.js';
import { fail } from '../lib/src/core/errors.js';
import { createFakeTaskContext } from './fixtures/task.mjs';
import { setupEditorEnv } from './fixtures/editor.mjs';
import { R_NS, W_NS } from './fixtures/docx.mjs';

const doc = (direction, extra = '') =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
  `<w:document xmlns:w="${W_NS}"><w:body>` +
  `<w:p><w:pPr><w:textDirection w:val="${direction}"/>${extra}</w:pPr><w:r><w:t>方向</w:t></w:r></w:p>` +
  `<w:p><w:r><w:t>目标</w:t></w:r></w:p>` +
  `<w:p><w:r><w:t>末尾</w:t></w:r></w:p>` +
  `</w:body></w:document>`;

const addParagraph = { op: 'add', parent: '/body', type: 'paragraph', props: { text: '新增' } };
test('无方向段落独立保护缩进、对齐和制表位；允许明确的对齐修改及结构位移', async () => {
  const fields = [
    '<w:ind w:left="500"/>',
    '<w:jc w:val="left"/>',
    '<w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs>',
  ];
  const xml = doc('lr', fields.join('')).replace('<w:textDirection w:val="lr"/>', '');
  const env = await setup({ documentXml: xml });
  try {
    const zip = await readZipXmlEntries(env.workFile);
    const guard = planCompatibility(env.task, zip, false);
    const verify = (source, items = []) => {
      const entries = new Map(zip.entries);
      entries.set('word/document.xml', Buffer.from(source));
      guard.verify({ ...zip, entries }, items);
    };
    for (const field of fields)
      assert.throws(() => verify(xml.replace(field, '')), { code: 'write-unverified' });
    const change = [{ command: 'set', path: '/body/p[1]', props: { alignment: 'center' } }];
    verify(xml.replace(fields[1], '<w:jc w:val="center"/>'), change);
    assert.throws(() => verify(xml.replace(fields[0], ''), change), { code: 'write-unverified' });
    const inserted = xml.replace('<w:body>', '<w:body><w:p/>');
    verify(inserted, [{ command: 'add' }]);
    assert.throws(() => verify(inserted.replace(fields[2], ''), [{ command: 'add' }]), {
      code: 'write-unverified',
    });
  } finally {
    await env.cleanup();
  }
});
const replaceTarget = {
  task: 'docx-1',
  verb: 'raw-set',
  args: [
    '/document',
    '--xpath',
    '/w:document/w:body/w:p[2]',
    '--action',
    'replace',
    '--xml',
    `<w:p xmlns:w="${W_NS}"><w:r><w:t>替换</w:t></w:r></w:p>`,
  ],
};

async function setup({ documentXml = doc('tb'), options = {}, parts, rels } = {}) {
  const env = await setupEditorEnv({
    documentXml,
    options,
    ...(parts ? { parts } : {}),
    ...(rels ? { rels } : {}),
  });
  env.ctx = createFakeTaskContext({ sessionId: 'sess-1', cwd: env.root });
  return env;
}

const stripRawSet = (pattern) => (item) =>
  item.command === 'raw-set' && item.part === '/document'
    ? { ...item, xml: item.xml.replace(pattern, '') }
    : item;

for (const [label, extra, pattern] of [
  ['方向', '', /<w:textDirection\b[^>]*\/>/],
  ['邻接缩进', '<w:ind w:left="100"/>', /<w:ind\b[^>]*\/>/],
]) {
  test(`成功但静默丢失${label}导致回滚并恢复原字节`, async () => {
    const env = await setup({
      documentXml: doc('tb', extra),
      options: { mutateItem: stripRawSet(pattern) },
    });
    try {
      const before = await readFile(env.workFile);
      await assert.rejects(edit(env.ctx, env.task, [addParagraph]), {
        code: 'write-unverified',
      });
      assert.deepEqual(await readFile(env.workFile), before);
      assert.equal(env.state.targetBatches.length, 1, '替身确实成功执行了含预处理的批次');
      assert.equal(env.state.targetBatches[0].items[0].command, 'raw-set');
    } finally {
      await env.cleanup();
    }
  });
}

test('预处理警告、取消与后续命令异常均原字节恢复', async () => {
  for (const scenario of ['warning', 'cancel', 'throw']) {
    const env = await setup();
    const controller = new AbortController();
    const before = await readFile(env.workFile);
    let changedBeforeFailure = false;
    const base = env.cli.runBatch.bind(env.cli);
    try {
      env.cli.runBatch = async (file, items, signal) => {
        const res = await base(file, items, signal);
        changedBeforeFailure = !(await readFile(file)).equals(before);
        if (scenario === 'warning') {
          return { ...res, exitCode: 2, warnings: [{ code: 'validation', message: '预处理警告' }] };
        }
        if (scenario === 'cancel') controller.abort();
        return res;
      };
      if (scenario === 'throw') {
        const baseCommand = env.cli.runCommand.bind(env.cli);
        env.cli.runCommand = async (file, verb, args, signal) => {
          if (verb === 'raw-set') throw fail('cli-exit', '模拟后续命令异常');
          return baseCommand(file, verb, args, signal);
        };
      }
      env.ctx.signal = controller.signal;
      await assert.rejects(exec(env.ctx, env.task, replaceTarget), (error) => {
        if (scenario === 'warning') return error.code === 'write-unverified';
        if (scenario === 'cancel') return error.code === 'aborted';
        return error.code === 'cli-exit';
      });
      assert.equal(changedBeforeFailure, true, '回滚前预处理已改写草稿');
      assert.deepEqual(await readFile(env.workFile), before);
      assert.equal(env.state.commandCalls.filter((c) => c.verb === 'raw-set').length, 0);
    } finally {
      await env.cleanup();
    }
  }
});

test('未知版本遇到遗留方向风险时阻止写入', async () => {
  const env = await setup();
  try {
    env.task.binary.version = '1.0.999';
    const before = await readFile(env.workFile);
    await assert.rejects(edit(env.ctx, env.task, [addParagraph]), {
      code: 'write-unverified',
    });
    assert.deepEqual(await readFile(env.workFile), before);
    assert.equal(env.state.targetBatches.length, 0);
  } finally {
    await env.cleanup();
  }
});

test('非风险文档不产生额外兼容命令', async () => {
  const env = await setup({ documentXml: doc('lr') });
  try {
    await edit(env.ctx, env.task, [addParagraph]);
    assert.equal(env.state.targetBatches.length, 1);
    assert.deepEqual(
      env.state.targetBatches[0].items.map((item) => item.command),
      ['add'],
    );
    await exec(env.ctx, env.task, replaceTarget);
    assert.equal(env.state.targetBatches.length, 1, '独立命令不得触发预处理批次');
    assert.equal(env.state.commandCalls.filter((c) => c.verb === 'raw-set').length, 1);
  } finally {
    await env.cleanup();
  }
});

test('批次输出隐藏内部序号但实际执行了方向预处理', async () => {
  const env = await setup();
  try {
    const base = env.cli.runBatch.bind(env.cli);
    env.cli.runBatch = async (file, items, signal) => {
      const res = await base(file, items, signal);
      res.items = items.map((item, index) => ({ index, command: item.command }));
      return res;
    };
    const res = await exec(env.ctx, env.task, {
      task: env.task.taskId,
      verb: 'batch',
      batchItems: [
        { command: 'set', path: '/body/p[2]', props: { text: '已改' } },
        { command: 'add', parent: '/body', type: 'paragraph', props: { text: '新增' } },
      ],
    });
    assert.deepEqual(
      env.state.targetBatches[0].items.map((item) => item.command),
      ['raw-set', 'set', 'add'],
    );
    assert.deepEqual(
      res.data.results.map((item) => item.index),
      [0, 1],
    );
    assert.equal(res.data.summary.total, 2);
    assert.equal(res.data.summary.executed, 2);
    assert.equal(res.data.summary.succeeded, 2);
    assert.deepEqual(
      res.items.map((item) => [item.index, item.command]),
      [
        [0, 'set'],
        [1, 'add'],
      ],
    );
    const xml = (await readZipXmlEntries(env.workFile)).entries
      .get('word/document.xml')
      .toString('utf8');
    assert.match(xml, /w:val="lrTb"/);
    assert.doesNotMatch(xml, /w:textDirection w:val="tb"/);
  } finally {
    await env.cleanup();
  }
});

test('样式写入经兼容预处理后静默丢失方向同样回滚', async () => {
  const stylesXml =
    `<w:styles xmlns:w="${W_NS}">` +
    `<w:style w:type="paragraph" w:customStyle="1" w:styleId="Custom">` +
    `<w:name w:val="自定义"/><w:rPr><w:color w:val="224466"/></w:rPr></w:style></w:styles>`;
  const env = await setup({
    parts: { 'word/styles.xml': stylesXml },
    rels: [{ id: 'rIdS', type: `${R_NS}/styles`, target: 'styles.xml' }],
    options: { mutateItem: stripRawSet(/<w:textDirection\b[^>]*\/>/) },
  });
  try {
    const before = await readFile(env.workFile);
    await assert.rejects(
      styles(env.task, { action: 'update', id: 'Custom', run: { color: '#FF0000' } }),
      { code: 'write-unverified' },
    );
    assert.deepEqual(await readFile(env.workFile), before);
    assert.equal(env.state.targetBatches.length, 1);
    assert.ok(env.state.targetBatches[0].items.some((item) => item.part === '/styles'));
  } finally {
    await env.cleanup();
  }
});
