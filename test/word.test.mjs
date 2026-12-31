// T17：Word COM 隔离导出包装——参数约束、结果 JSON、独占输出、取消与失败清理。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, writeFile, readFile, readdir, rm, stat } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { wordPdf } from '../lib/src/core/preview/word.js';
import { createFakeSpawn, flagValue, makeRenderTask } from './fixtures/render.mjs';
import { createFakeCli } from './fixtures/task.mjs';

async function withRoot(fn) {
  const root = await mkdtemp(path.join(os.tmpdir(), 'dsh-word-test-'));
  try {
    await fn(root);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
}

function makeTask(root) {
  const workFile = path.join(root, 'draft.docx');
  const task = makeRenderTask({
    format: 'docx',
    workFile,
    cli: createFakeCli(),
    root,
    internal: path.join(root, '.internal'),
  });
  return { task, workFile };
}

async function absent(file) {
  await assert.rejects(stat(file), (err) => {
    assert.equal(err.code, 'ENOENT');
    return true;
  });
}

const PDF_BYTES = Buffer.from('%PDF-1.4\n% fake Word export\n%%EOF\n', 'latin1');

test('脚本参数仅工作副本、独占输出与超时', async () => {
  await withRoot(async (root) => {
    const { task, workFile } = makeTask(root);
    await writeFile(workFile, 'fake docx');
    const env = { PATH: process.env.PATH ?? '', FAKE_ENV: '1' };
    const outDir = path.join(root, 'out');
    const out = path.join(outDir, 'result.pdf');
    const expectedTimeout = 1234;
    let tempOutDuringCall = null;
    const fake = createFakeSpawn({
      'fake-python': async ({ args }) => {
        const target = flagValue(args, '--out');
        tempOutDuringCall = target;
        assert.equal(await stat(workFile).then(() => true), true);
        await writeFile(target, PDF_BYTES);
        return {
          code: 0,
          stdout: JSON.stringify({ ok: true, output: target, bytes: PDF_BYTES.length }) + '\n',
        };
      },
    });
    await wordPdf(task, out, undefined, {
      spawn: fake.spawn,
      pythonPath: 'fake-python',
      scriptPath: '/fake/docx_preview.py',
      env,
      timeoutMs: expectedTimeout,
    });
    assert.equal(fake.calls.length, 1);
    const call = fake.calls[0];
    assert.equal(call.command, 'fake-python');
    assert.equal(call.options.shell, false);
    assert.equal(call.options.windowsHide, true);
    assert.deepEqual(call.options.stdio, ['pipe', 'pipe', 'pipe']);
    assert.equal(call.options.env, env);
    const args = call.args;
    assert.equal(args.length, 6);
    assert.equal(args[0], '/fake/docx_preview.py');
    assert.equal(args[1], workFile);
    assert.equal(args[2], '--out');
    assert.equal(args[4], '--timeout-ms');
    assert.equal(args[5], String(expectedTimeout));
    const tempOut = args[3];
    assert.equal(tempOut, tempOutDuringCall);
    assert.equal(path.dirname(tempOut), outDir);
    assert.equal(path.basename(tempOut).startsWith('.word-'), true);
    assert.equal(tempOut.endsWith('.pdf'), true);
    assert.notEqual(tempOut, out);
    assert.deepEqual(await readFile(out), PDF_BYTES);
    await absent(tempOut);
    assert.deepEqual(await readdir(outDir), ['result.pdf']);
  });
});

test('超时绝不终止用户 Word：监护结果清理风险与错误透传', async () => {
  await withRoot(async (root) => {
    const { task } = makeTask(root);
    const out = path.join(root, 'out', 'timeout.pdf');
    const fake = createFakeSpawn({
      'fake-python': async () => ({
        code: 1,
        stdout:
          JSON.stringify({
            ok: false,
            code: 'word-timeout',
            error: 'Word 导出超时（30000ms）；已按已确认归属清理本次自有实例',
            cleanupRisk: true,
          }) + '\n',
      }),
    });
    await assert.rejects(
      wordPdf(task, out, undefined, {
        spawn: fake.spawn,
        pythonPath: 'fake-python',
        scriptPath: '/fake/docx_preview.py',
      }),
      (e) => {
        assert.equal(e.code, 'word-timeout');
        assert.match(e.message, /超时/);
        assert.match(e.hint ?? '', /WINWORD\.EXE/);
        return true;
      },
    );
    await absent(out);
    const tempOut = flagValue(fake.calls[0].args, '--out');
    await absent(tempOut);
    assert.deepEqual(await readdir(path.dirname(out)).catch(() => []), []);
  });
});

test('失败结果 JSON、伪 PDF、缺产物与脚本异常均拒绝且不发布', async () => {
  await withRoot(async (root) => {
    const { task } = makeTask(root);
    const outDir = path.join(root, 'out');
    const out = path.join(outDir, 'bad.pdf');
    const scenarios = [
      {
        name: 'json-failure',
        handler: async () => ({
          code: 1,
          stdout:
            JSON.stringify({
              ok: false,
              code: 'word-export-failed',
              error: 'Word 导出失败：Open 卡死',
              cleanupRisk: false,
            }) + '\n',
        }),
        code: 'word-export-failed',
      },
      {
        name: 'garbage-pdf',
        handler: async ({ args }) => {
          await writeFile(flagValue(args, '--out'), 'not a pdf');
          return { code: 0, stdout: JSON.stringify({ ok: true, output: '', bytes: 9 }) + '\n' };
        },
        code: 'invalid-pdf',
      },
      {
        name: 'missing-output',
        handler: async () => ({
          code: 0,
          stdout: JSON.stringify({ ok: true, output: '', bytes: 0 }) + '\n',
        }),
        code: 'preview-render-failed',
      },
      {
        name: 'missing-json',
        handler: async () => ({ code: 0, stdout: 'plain text not json\n' }),
        code: 'preview-render-failed',
      },
      {
        name: 'nonzero-plain',
        handler: async () => ({ code: 3, stderr: 'python crashed' }),
        code: 'word-preview-failed',
      },
      {
        name: 'spawn-enoent',
        handler: () => ({
          error: Object.assign(new Error('spawn fake-python ENOENT'), { code: 'ENOENT' }),
        }),
        code: 'preview-tool-missing',
      },
    ];
    for (const scenario of scenarios) {
      const fake = createFakeSpawn({ 'fake-python': scenario.handler });
      await assert.rejects(
        wordPdf(task, out, undefined, {
          spawn: fake.spawn,
          pythonPath: 'fake-python',
          scriptPath: '/fake/docx_preview.py',
        }),
        (e) => {
          assert.equal(e.code, scenario.code, scenario.name);
          return true;
        },
      );
      await absent(out);
      if (fake.calls.length > 0) {
        const tempOut = flagValue(fake.calls[0].args, '--out');
        await absent(tempOut);
      }
      const leftovers = await readdir(outDir).catch(() => []);
      assert.deepEqual(leftovers, [], scenario.name);
    }
  });
});

test('取消信号转交监护进程并等待其回收结果', async () => {
  await withRoot(async (root) => {
    const { task } = makeTask(root);
    const outDir = path.join(root, 'out');
    const out = path.join(outDir, 'cancel.pdf');
    const received = [];
    let childRef = null;
    let calls = 0;
    const fake = createFakeSpawn({
      'fake-python': ({ child }) => {
        calls += 1;
        childRef = child;
        child.stdin.on('data', (chunk) => {
          const text = chunk.toString('utf8');
          received.push(text);
          if (text.includes('cancel')) {
            child.stdout.write(
              JSON.stringify({
                ok: false,
                code: 'aborted',
                error: 'Word 导出已取消',
                cleanupRisk: true,
              }) + '\n',
            );
            child.stdout.end();
            setTimeout(() => child.emit('close', 1, null), 10);
          }
        });
        return 'hang';
      },
    });
    const controller = new AbortController();
    const pending = wordPdf(task, out, controller.signal, {
      spawn: fake.spawn,
      pythonPath: 'fake-python',
      scriptPath: '/fake/docx_preview.py',
      timeoutMs: 5000,
      cancelGraceMs: 1000,
    });
    while (calls === 0) await new Promise((resolve) => setImmediate(resolve));
    controller.abort();
    await assert.rejects(pending, (e) => {
      assert.equal(e.code, 'aborted');
      assert.match(e.message, /取消/);
      assert.match(e.hint ?? '', /WINWORD\.EXE/);
      return true;
    });
    assert.ok(childRef);
    assert.equal(
      received.some((text) => text.includes('cancel')),
      true,
    );
    await absent(out);

    const pre = new AbortController();
    pre.abort();
    let preSpawned = 0;
    await assert.rejects(
      wordPdf(task, out, pre.signal, {
        spawn: () => {
          preSpawned += 1;
          throw new Error('should not spawn');
        },
        pythonPath: 'fake-python',
        scriptPath: '/fake/docx_preview.py',
      }),
      (e) => e.code === 'aborted',
    );
    assert.equal(preSpawned, 0);
    assert.equal(calls, 1);
  });
});

test('外层超时先给 Python 正常清理宽限，回传的 word-timeout 结果不被清理风险覆盖', async () => {
  await withRoot(async (root) => {
    const { task } = makeTask(root);
    const out = path.join(root, 'out', 'late-cleanup.pdf');
    let cancelSeen = false;
    const fake = createFakeSpawn({
      'fake-python': ({ child }) => {
        child.stdin.on('data', (chunk) => {
          if (!chunk.toString('utf8').includes('cancel') || cancelSeen) return;
          cancelSeen = true;
          child.stdout.write(
            JSON.stringify({
              ok: false,
              code: 'word-timeout',
              error: 'Word 导出超时（20ms）；已按已确认归属清理本次自有实例',
              cleanupRisk: false,
            }) + '\n',
          );
          child.stdout.end();
          setTimeout(() => child.emit('close', 1, null), 5);
        });
        return 'hang';
      },
    });
    await assert.rejects(
      wordPdf(task, out, undefined, {
        spawn: fake.spawn,
        pythonPath: 'fake-python',
        scriptPath: '/fake/docx_preview.py',
        timeoutMs: 20,
        cancelGraceMs: 60,
      }),
      (e) => {
        assert.equal(e.code, 'word-timeout');
        assert.match(e.message, /超时/);
        assert.equal(e.hint, undefined);
        return true;
      },
    );
    assert.equal(cancelSeen, true);
    assert.equal(fake.calls.length, 1);
    assert.equal(fake.calls[0].child.killed, false);
    await absent(out);
    const tempOut = flagValue(fake.calls[0].args, '--out');
    await absent(tempOut);
  });
});

test('外层超时后 Python 回传取消且无法确认清理：同时保留超时原因与核查提示', async () => {
  await withRoot(async (root) => {
    const { task } = makeTask(root);
    const fake = createFakeSpawn({
      'fake-python': ({ child }) => {
        child.stdin.once('data', () => {
          child.stdout.end(
            JSON.stringify({
              ok: false,
              code: 'aborted',
              error: 'Word 导出已取消',
              cleanupRisk: true,
            }),
          );
          setImmediate(() => child.emit('close', 1, null));
        });
        return 'hang';
      },
    });
    await assert.rejects(
      wordPdf(task, path.join(root, 'out.pdf'), undefined, {
        spawn: fake.spawn,
        pythonPath: 'fake-python',
        scriptPath: '/fake/docx_preview.py',
        timeoutMs: 20,
        cancelGraceMs: 60,
      }),
      { code: 'word-timeout', message: /超时/, hint: /WINWORD\.EXE/, cleanupRisk: true },
    );
  });
});

test('外层超时且监护进程无退出事件时有限等待并报告 word-cleanup-risk', async () => {
  await withRoot(async (root) => {
    const { task } = makeTask(root);
    const out = path.join(root, 'out', 'stuck.pdf');
    let cancelSeen = false;
    const fake = createFakeSpawn({
      'fake-python': ({ child }) => {
        child.stdin.on('data', (chunk) => {
          if (chunk.toString('utf8').includes('cancel')) cancelSeen = true;
        });
        child.kill = () => {
          child.killed = true;
          return true;
        };
        return 'hang';
      },
    });
    const started = Date.now();
    await assert.rejects(
      wordPdf(task, out, undefined, {
        spawn: fake.spawn,
        pythonPath: 'fake-python',
        scriptPath: '/fake/docx_preview.py',
        timeoutMs: 20,
        cancelGraceMs: 30,
      }),
      (e) => {
        assert.equal(e.code, 'word-cleanup-risk');
        assert.match(e.message, /超时|清理/);
        assert.match(e.hint ?? '', /WINWORD\.EXE/);
        return true;
      },
    );
    assert.equal(cancelSeen, true);
    assert.equal(fake.calls.length, 1);
    assert.equal(fake.calls[0].command, 'fake-python');
    assert.equal(fake.calls[0].child.killed, true);
    assert.ok(Date.now() - started < 2000, '外层等待必须有界');
    await absent(out);
    const tempOut = flagValue(fake.calls[0].args, '--out');
    await absent(tempOut);
  });
});

test('取消后监护进程不退出：有限等待后仅终止本次监护进程并报告 word-cleanup-risk', async () => {
  await withRoot(async (root) => {
    const { task } = makeTask(root);
    const out = path.join(root, 'out', 'cancel-stuck.pdf');
    let cancelSeen = false;
    let calls = 0;
    const fake = createFakeSpawn({
      'fake-python': ({ child }) => {
        calls += 1;
        child.stdin.on('data', (chunk) => {
          if (chunk.toString('utf8').includes('cancel')) cancelSeen = true;
        });
        return 'hang';
      },
    });
    const controller = new AbortController();
    const pending = wordPdf(task, out, controller.signal, {
      spawn: fake.spawn,
      pythonPath: 'fake-python',
      scriptPath: '/fake/docx_preview.py',
      timeoutMs: 5000,
      cancelGraceMs: 30,
    });
    while (calls === 0) await new Promise((resolve) => setImmediate(resolve));
    controller.abort();
    await assert.rejects(pending, (e) => {
      assert.equal(e.code, 'word-cleanup-risk');
      assert.match(e.message, /取消|清理/);
      assert.match(e.hint ?? '', /WINWORD\.EXE/);
      return true;
    });
    assert.equal(cancelSeen, true);
    assert.equal(fake.calls.length, 1);
    assert.equal(fake.calls[0].command, 'fake-python');
    assert.equal(fake.calls[0].child.killed, true);
    await absent(out);
  });
});

test('取消后监护进程退出但未返回清理结果仍报告 word-cleanup-risk', async () => {
  await withRoot(async (root) => {
    const { task } = makeTask(root);
    const out = path.join(root, 'out', 'cancel-no-json.pdf');
    let calls = 0;
    const fake = createFakeSpawn({
      'fake-python': ({ child }) => {
        calls += 1;
        child.stdin.on('data', (chunk) => {
          if (chunk.toString('utf8').includes('cancel')) {
            setImmediate(() => child.emit('close', 1, null));
          }
        });
        return 'hang';
      },
    });
    const controller = new AbortController();
    const pending = wordPdf(task, out, controller.signal, {
      spawn: fake.spawn,
      pythonPath: 'fake-python',
      scriptPath: '/fake/docx_preview.py',
      timeoutMs: 5000,
      cancelGraceMs: 1000,
    });
    while (calls === 0) await new Promise((resolve) => setImmediate(resolve));
    controller.abort();
    await assert.rejects(pending, (e) => {
      assert.equal(e.code, 'word-cleanup-risk');
      assert.match(e.message, /取消|清理/);
      assert.match(e.hint ?? '', /WINWORD\.EXE/);
      return true;
    });
    assert.equal(fake.calls.length, 1);
    assert.equal(fake.calls[0].child.killed, false);
    await absent(out);
  });
});

test('监护进程强杀失败时不误报已终止并释放子进程句柄', async () => {
  await withRoot(async (root) => {
    const { task } = makeTask(root);
    const out = path.join(root, 'out', 'cancel-kill-failed.pdf');
    let calls = 0;
    let unrefCalled = false;
    const fake = createFakeSpawn({
      'fake-python': ({ child }) => {
        calls += 1;
        child.kill = () => false;
        child.unref = () => {
          unrefCalled = true;
        };
        return 'hang';
      },
    });
    const controller = new AbortController();
    const pending = wordPdf(task, out, controller.signal, {
      spawn: fake.spawn,
      pythonPath: 'fake-python',
      scriptPath: '/fake/docx_preview.py',
      timeoutMs: 5000,
      cancelGraceMs: 30,
    });
    while (calls === 0) await new Promise((resolve) => setImmediate(resolve));
    controller.abort();
    await assert.rejects(pending, (e) => {
      assert.equal(e.code, 'word-cleanup-risk');
      assert.match(e.message, /终止监护进程失败/);
      assert.doesNotMatch(e.message, /已终止监护进程/);
      assert.match(e.hint ?? '', /WINWORD\.EXE/);
      return true;
    });
    assert.equal(fake.calls.length, 1);
    assert.equal(fake.calls[0].child.killed, false);
    assert.equal(unrefCalled, true);
    await absent(out);
  });
});
