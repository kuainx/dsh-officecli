// T06：权限入口收敛测试——禁用动词/路径标志/嵌套批处理/媒体 src 与合法只读/编辑。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile, symlink } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { createTasks } from '../lib/src/core/tasks.js';
import { planExec, planEdit } from '../lib/src/core/policy.js';
import { createFakeTaskContext, writeFakeDoc } from './fixtures/task.mjs';

async function setup() {
  const base = await mkdtemp(path.join(os.tmpdir(), 'dsh-policy-test-'));
  const file = await writeFakeDoc(base, '测试.docx', 'PK fake');
  const tasks = createTasks();
  const ctx = createFakeTaskContext({ sessionId: 's', cwd: base, home: path.join(base, 'home') });
  const ro = await tasks.open(ctx, file, 'read');
  const rw = await tasks.open(ctx, file, 'edit');
  return { base, tasks, ctx, ro, rw };
}

test('批中藏写入也整批拒绝；禁用动词/标志/路径参数全部拦截且不执行', async () => {
  const { base, ctx, ro, rw } = await setup();
  try {
    const tryCli = async (task, req) => {
      await assert.rejects(
        planExec(ctx, task, req),
        (e) => e.code === 'tool-denied',
        `应拒绝：${JSON.stringify(req)}`,
      );
    };

    // 禁用动词与大小写
    for (const verb of [
      'open',
      'close',
      'save',
      'watch',
      'create',
      'merge',
      'install',
      'update',
      'plugins',
      'mcp',
      'GET',
      ' get',
      'exec',
      'run',
    ]) {
      await tryCli(rw, { task: rw.taskId, verb, args: [] });
    }
    // 只读任务的写动词
    for (const verb of ['add', 'set', 'remove', 'move', 'swap', 'batch', 'raw-set']) {
      await tryCli(ro, { task: ro.taskId, verb, args: ['/body'] });
    }
    // 只读任务任何 batchItems（即使内部只读）
    await tryCli(ro, {
      task: ro.taskId,
      verb: 'batch',
      batchItems: [{ command: 'get', path: '/body/p[1]' }],
    });
    // 合法只读 get/query；编辑 set 返回待执行意图（尚未 spawn）
    const okRead = await planExec(ctx, ro, { task: ro.taskId, verb: 'get', args: ['/body/p[1]'] });
    assert.deepEqual(okRead, [{ kind: 'cli-read', verb: 'get', args: ['/body/p[1]'] }]);
    const okQuery = await planExec(ctx, rw, { task: rw.taskId, verb: 'query', args: ['equation'] });
    assert.equal(okQuery[0].kind, 'cli-read');
    const okSet = await planExec(ctx, rw, {
      task: rw.taskId,
      verb: 'set',
      args: ['/body/p[1]', '--prop', 'text=新文字'],
    });
    assert.equal(okSet[0].kind, 'cli-write');

    // 危险标志（含等号、短选项、大小写、引号内）
    for (const args of [
      ['/body/p[1]', '-o', 'C:/out.txt'],
      ['/body/p[1]', '--out', 'C:/out.txt'],
      ['/body/p[1]', '--save=C:/evil.docx'],
      ['/body/p[1]', '--save', 'x'],
      ['/body/p[1]', '--input', 'C:/x.json'],
      ['/body/p[1]', '--fixture', 'x'],
      ['/body/p[1]', '--data=x'],
      ['/body/p[1]', '--commands', 'open file'],
      ['/body/p[1]', '--best-effort'],
      ['/body/p[1]', '--output=C:/x'],
      ['/body/p[1]', '--render', 'auto'],
      ['/body/p[1]', '--render', 'native'],
      ['/body/p[1]', '--unknown-flag', '1'],
      ['/body/p[1]', '/tmp/other.docx'],
      ['/body/p[1]', 'C:/Users/x/secret.docx'],
      ['/body/p[1]', 'http://evil.test/a'],
      ['/body/p[1]', 'file:///etc/passwd'],
      ['/body/p[1]', 'x\u0000y'],
      ['/body/p[1]', '报告.DOCX'],
      ['/body/p[1]', '--prop', 'src=../secret.png'],
      ['/body/p[1]', '--prop', 'src=/etc/passwd'],
      ['/body/p[1]', '--prop', 'src=https://evil.test/x.png'],
    ]) {
      await tryCli(rw, { task: rw.taskId, verb: 'set', args });
    }

    // batch 隐藏写入：只读任务已覆盖；编辑任务中的嵌套 batch / 禁用动词 / 越界路径 / src 穿越
    for (const item of [
      { command: 'batch', path: '/body' },
      { command: 'save', path: '/body' },
      { command: 'set', path: '../x', props: { text: 'x' } },
      { command: 'set', path: '/body/p[1]', props: { src: '../x.png' } },
      { command: 'set', path: '/body/p[1]', props: { src: 'http://evil/x.png' } },
      { command: 'set', path: '/body/p[1]', extra: 'x' },
    ]) {
      await tryCli(rw, { task: rw.taskId, verb: 'batch', batchItems: [item] });
    }
    await tryCli(rw, { task: rw.taskId, verb: 'batch', batchItems: [] });

    // 合法编辑批处理
    const planned = await planExec(ctx, rw, {
      task: rw.taskId,
      verb: 'batch',
      batchItems: [
        { command: 'set', path: '/body/p[1]', props: { text: '新文字' } },
        { command: 'remove', path: '/body/tbl[1]' },
      ],
    });
    assert.equal(planned[0].kind, 'batch');
    assert.equal(planned[0].items.length, 2);
    assert.equal(planned[0].items[1].command, 'remove');

    // 合法 raw-set（受控 XML、唯一绝对 XPath）
    const raw = await planExec(ctx, rw, {
      task: rw.taskId,
      verb: 'raw-set',
      args: [
        '/document',
        '--xpath',
        '/w:document/w:body/w:p[1]',
        '--action',
        'replace',
        '--xml',
        '<w:p xmlns:w="http://x"/>',
      ],
    });
    assert.equal(raw[0].kind, 'raw');
    for (const args of [
      ['/styles', '--xpath', '/w:styles', '--action', 'remove'],
      ['/document', '--xpath', '//m:oMath[1]', '--action', 'remove'],
      [
        '/document',
        '--xpath',
        '/w:document/w:body',
        '--action',
        'replace',
        '--xml',
        '<!DOCTYPE x><x/>',
      ],
      ['/document', '--xpath', '/w:document/w:body', '--action', 'append'],
    ]) {
      await tryCli(rw, { task: rw.taskId, verb: 'raw-set', args });
    }

    // 重定向媒体：本地链接被拒绝
    const outside = await mkdtemp(path.join(os.tmpdir(), 'dsh-policy-out-'));
    try {
      await writeFile(path.join(outside, 'pic.png'), 'png');
      let linked = true;
      try {
        await symlink(path.join(outside, 'pic.png'), path.join(base, 'link.png'));
      } catch {
        linked = false;
      }
      if (linked) {
        await tryCli(rw, {
          task: rw.taskId,
          verb: 'set',
          args: ['/body/p[1]', '--prop', 'src=link.png'],
        });
      }
      // 合法本地媒体：复制进任务受管暂存
      await writeFile(path.join(base, 'pic.png'), 'pngdata');
      const media = await planExec(ctx, rw, {
        task: rw.taskId,
        verb: 'set',
        args: ['/body/p[1]', '--prop', 'src=pic.png'],
      });
      assert.equal(media[0].kind, 'cli-write');
      const srcArg = media[0].args.find((a) => a.startsWith('src='));
      assert.ok(srcArg.includes(path.join(rw.workspaceDir, '.internal', 'media', '')));
      assert.ok(ctx._authorizeCalls.some((c) => c.action === 'read' && c.path.endsWith('pic.png')));
    } finally {
      await rm(outside, { recursive: true, force: true });
    }

    // planEdit：合法通用操作生成 batch 意图，非法字段/路径拒绝
    const edit = await planEdit(ctx, rw, [
      { op: 'set', path: '/body/p[1]', props: { text: 'ok' } },
    ]);
    assert.equal(edit[0].kind, 'batch');
    const eq = await planEdit(ctx, rw, [
      { op: 'set_equation', path: '/body/p[1]/oMath[1]', latex: 'x^2' },
    ]);
    assert.equal(eq[0].kind, 'formula');
    await assert.rejects(
      planEdit(ctx, ro, [{ op: 'set', path: '/body/p[1]', props: { text: 'x' } }]),
      (e) => e.code === 'tool-denied',
    );
    await assert.rejects(
      planEdit(ctx, rw, [{ op: 'set', path: '../x', props: { text: 'x' } }]),
      (e) => e.code === 'tool-denied',
    );
    await assert.rejects(
      planEdit(ctx, rw, [{ op: 'destroy', path: '/body' }]),
      (e) => e.code === 'tool-denied',
    );
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});
