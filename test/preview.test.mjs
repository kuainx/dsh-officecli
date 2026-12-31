// T18：渲染调度、二级缓存、熔断与后端探测测试（假渲染进程 + 假 HTML 截图 CLI）。
import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, mkdir, writeFile, readFile, readdir, rm } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { PNG } from 'pngjs';
import { preview, probe } from '../lib/src/core/preview/render.js';
import { createFakeCli } from './fixtures/task.mjs';
import {
  createFakeSpawn,
  flagValue,
  makePngBuffer,
  makeRenderTask,
  writePng,
} from './fixtures/render.mjs';

const PDF = Buffer.from('%PDF-1.4\n% fake preview pdf\n%%EOF\n', 'latin1');
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

function makeState(overrides = {}) {
  return Object.assign(
    {
      totalPages: 6,
      wordExports: 0,
      loExports: 0,
      pdfinfoCalls: 0,
      rasterCalls: 0,
      htmlShots: 0,
      rasterLog: [],
      wordFail: null,
      rasterFail: null,
      sofficeFail: null,
      officeCliFail: false,
      wordDelayMs: 0,
      rasterDelayMs: 0,
      sofficeDelayMs: 0,
      pythonProbeResult: null,
    },
    overrides,
  );
}

function createFakes(state) {
  const handlers = {
    'fake-python': async ({ args }) => {
      if (args[0] === '-c') {
        if (state.pythonProbeResult) return state.pythonProbeResult();
        return {
          code: 0,
          stdout: JSON.stringify({ ok: true, missing: [], word: true, version: '3.13.0' }) + '\n',
        };
      }
      state.wordExports += 1;
      if (state.wordDelayMs) await sleep(state.wordDelayMs);
      if (state.wordFail) return state.wordFail();
      const out = flagValue(args, '--out');
      await writeFile(out, PDF);
      return {
        code: 0,
        stdout: JSON.stringify({ ok: true, output: out, bytes: PDF.length }) + '\n',
      };
    },
    'fake-soffice': async ({ args }) => {
      state.loExports += 1;
      if (state.sofficeDelayMs) await sleep(state.sofficeDelayMs);
      if (state.sofficeFail) return state.sofficeFail();
      const outdir = flagValue(args, '--outdir');
      const input = args[args.length - 1];
      const stem = path.basename(input, path.extname(input));
      await writeFile(path.join(outdir, `${stem}.pdf`), PDF);
      return { code: 0 };
    },
    'fake-pdfinfo': async () => {
      state.pdfinfoCalls += 1;
      return { code: 0, stdout: `Pages:       ${state.totalPages}\n` };
    },
    'fake-pdftoppm': async ({ args }) => {
      state.rasterCalls += 1;
      const page = Number(flagValue(args, '-f'));
      const dpi = Number(flagValue(args, '-r'));
      state.rasterLog.push({ page, dpi });
      if (state.rasterDelayMs) await sleep(state.rasterDelayMs);
      if (state.rasterFail && state.rasterFail(page, dpi)) {
        return { code: 1, stderr: 'fake pdftoppm failure' };
      }
      const prefix = args[args.length - 1];
      const width = Math.max(20, Math.round(dpi / 2));
      const height = Math.max(16, Math.round(dpi / 3));
      await writePng(`${prefix}.png`, width, height, [10, 20, 30]);
      return { code: 0 };
    },
    'fake-officecli': async ({ args }) => {
      if (state.officeCliFail) return { code: 1, stderr: 'officecli failure' };
      if (args.includes('--version')) return { code: 0, stdout: 'officecli 1.0.166\n' };
      return { code: 1, stderr: 'unexpected officecli call' };
    },
  };
  return createFakeSpawn(handlers);
}

function makeHtml(state, { delayMs = 0 } = {}) {
  const calls = [];
  const cli = createFakeCli();
  cli.handler = async (call) => {
    calls.push({ file: call.file, verb: call.verb, args: [...call.args] });
    state.htmlShots += 1;
    if (delayMs) await sleep(delayMs);
    const out = flagValue(call.args, '-o');
    if (call.args.includes('--range')) await writePng(out, 50, 30, [0, 180, 0]);
    else await writePng(out, 60, 40, [255, 0, 0]);
    return { exitCode: 0, data: null, warnings: [], items: [] };
  };
  return { cli, calls };
}

async function withSetup(options, fn) {
  if (typeof options === 'function') {
    fn = options;
    options = {};
  }
  const root = await mkdtemp(path.join(os.tmpdir(), 'dsh-preview-'));
  const state =
    options.state ?? makeState(options.totalPages ? { totalPages: options.totalPages } : {});
  const workFile = path.join(root, 'draft', 'sample.docx');
  await mkdir(path.dirname(workFile), { recursive: true });
  await writeFile(workFile, options.initial ?? 'draft-v1');
  const internal = path.join(root, '.internal');
  await mkdir(internal, { recursive: true });
  const html = makeHtml(state, options.html ?? {});
  const task = makeRenderTask({
    format: options.format ?? 'docx',
    workFile,
    cli: html.cli,
    root,
    internal,
  });
  const fake = createFakes(state);
  const deps = {
    env: {},
    spawn: fake.spawn,
    pythonPath: 'fake-python',
    scriptPath: '/fake/docx_preview.py',
    toolPath: { soffice: 'fake-soffice', pdfinfo: 'fake-pdfinfo', pdftoppm: 'fake-pdftoppm' },
    ...options.deps,
  };
  await probe(true, probeDepsFor(deps));
  try {
    await fn({ root, state, task, workFile, internal, deps, html, fake });
  } finally {
    await rm(root, { recursive: true, force: true });
  }
}

function probeDepsFor(deps) {
  return {
    env: deps.env,
    spawn: deps.spawn,
    pythonPath: deps.pythonPath,
    toolPath: deps.toolPath,
    officeCliPath: 'fake-officecli',
    now: deps.now,
    platform: 'win32',
  };
}

async function metaOf(imagePath) {
  return JSON.parse(await readFile(imagePath.replace(/\.(png|pdf)$/, '.json'), 'utf8'));
}

async function overwriteCachedPng(imagePath, bytes) {
  await writeFile(imagePath, bytes);
  const metaPath = imagePath.replace(/\.png$/, '.json');
  const meta = JSON.parse(await readFile(metaPath, 'utf8'));
  meta.bytes = bytes.length;
  meta.sha256 = createHash('sha256').update(bytes).digest('hex');
  meta.width = bytes.readUInt32BE(16);
  meta.height = bytes.readUInt32BE(20);
  await writeFile(metaPath, JSON.stringify(meta));
}

test('首两页再取第三页仅导 PDF 一次，改稿后重新导出', async () => {
  await withSetup(async ({ task, state, workFile, internal, deps, html }) => {
    const r1 = await preview(task, { task: task.taskId, pages: '1-2' }, 'auto', deps);
    assert.equal(r1.backend, 'word-com');
    assert.equal(r1.fidelity, 'native');
    assert.equal(r1.totalPages, 6);
    assert.equal(r1.dpi, 120);
    assert.deepEqual(r1.renderedPages, [1, 2]);
    assert.deepEqual(
      r1.images.map((img) => [img.kind, img.page]),
      [
        ['page', 1],
        ['page', 2],
      ],
    );
    assert.equal(state.wordExports, 1);
    assert.equal(state.rasterCalls, 2);
    assert.equal(html.cli.flushed, 1);
    assert.equal(html.calls.length, 0);
    const cacheRoot = path.join(internal, 'preview-cache');
    for (const img of r1.images) {
      assert.equal(path.dirname(img.path), cacheRoot);
      const meta = await metaOf(img.path);
      assert.equal(meta.backend, 'word-com');
      assert.equal(meta.dpi, 120);
    }

    const r2 = await preview(task, { task: task.taskId, pages: '3' }, 'auto', deps);
    assert.deepEqual(r2.renderedPages, [3]);
    assert.equal(r2.images[0].page, 3);
    assert.equal(r2.images[0].width, 60);
    assert.equal(r2.images[0].height, 40);
    assert.equal(state.wordExports, 1);
    assert.equal(state.rasterCalls, 3);
    assert.equal(html.cli.flushed, 2);

    await writeFile(workFile, 'draft-v2');
    const r3 = await preview(task, { task: task.taskId, pages: '1' }, 'auto', deps);
    assert.equal(state.wordExports, 2);
    assert.equal(state.rasterCalls, 4);
    assert.equal(state.pdfinfoCalls, 2);
    assert.equal(html.cli.flushed, 3);
    assert.notEqual(r3.images[0].path, r1.images[0].path);
    assert.equal(r3.images[0].width, 60);
  });
});

test('缓存核对存在性与文件身份，篡改或缺失时重新生成', async () => {
  await withSetup(async ({ task, state, internal, deps }) => {
    const r1 = await preview(task, { task: task.taskId, pages: '1' }, 'auto', deps);
    const pagePath = r1.images[0].path;
    await writePng(pagePath, 20, 20, [1, 2, 3]);

    const r2 = await preview(task, { task: task.taskId, pages: '1' }, 'auto', deps);
    assert.equal(state.wordExports, 1);
    assert.equal(state.rasterCalls, 2);
    assert.equal(r2.images[0].path, pagePath);
    assert.equal(r2.images[0].width, 60);
    assert.equal(r2.images[0].height, 40);

    const cacheRoot = path.join(internal, 'preview-cache');
    const pdfName = (await readdir(cacheRoot)).find((name) => name.endsWith('.pdf'));
    assert.ok(pdfName);
    await rm(path.join(cacheRoot, pdfName), { force: true });
    const r3 = await preview(task, { task: task.taskId, pages: '1' }, 'auto', deps);
    assert.equal(state.wordExports, 2);
    assert.equal(state.rasterCalls, 2);
    assert.deepEqual(
      r3.images.map((img) => img.page),
      [1],
    );

    const pdfName2 = (await readdir(cacheRoot)).find((name) => name.endsWith('.pdf'));
    await writeFile(path.join(cacheRoot, pdfName2), 'not a pdf');
    const r4 = await preview(task, { task: task.taskId, pages: '2' }, 'auto', deps);
    assert.equal(state.wordExports, 3);
    assert.equal(state.rasterCalls, 3);
    assert.equal(r4.images[0].page, 2);
    assert.equal(r4.images[0].width, 60);
  });
});

test('缓存 PNG 每次读取只计算一次摘要，元数据摘要不符仍重新渲染', async (t) => {
  await withSetup(async ({ task, state, deps }) => {
    const req = { task: task.taskId, pages: '1', backend: 'html' };
    const first = await preview(task, req, 'auto', deps);
    const file = first.images[0].path;
    const bytes = await readFile(file);
    const update = t.mock.method(Object.getPrototypeOf(createHash('sha256')), 'update');
    for (let i = 1; i <= 2; i++) {
      await preview(task, req, 'auto', deps);
      const reads = update.mock.calls.filter(
        ({ arguments: [data] }) => Buffer.isBuffer(data) && data.equals(bytes),
      );
      assert.equal(reads.length, i);
      assert.equal(state.htmlShots, 1);
    }
    const meta = await metaOf(file);
    meta.sha256 = '0'.repeat(64);
    await writeFile(file.replace(/\.png$/, '.json'), JSON.stringify(meta));
    await preview(task, req, 'auto', deps);
    assert.equal(state.htmlShots, 2);
  });
});

test('缓存 PNG 仅 IHDR、缺 IEND 或无法解码时即使元数据完全匹配也拒绝并重新生成', async () => {
  await withSetup(async ({ task, state, deps }) => {
    const req = { task: task.taskId, pages: '1' };
    const first = await preview(task, req, 'auto', deps);
    assert.equal(first.backend, 'word-com');
    const pagePath = first.images[0].path;
    const valid = makePngBuffer(60, 40, [255, 0, 0]);
    const corrupt = Buffer.from(valid);
    corrupt[50] ^= 0xff;
    const malformed = [
      ['only-ihdr', valid.subarray(0, 33)],
      ['no-iend', valid.subarray(0, valid.length - 12)],
      ['corrupt', corrupt],
    ];
    let expectedRaster = 1;
    for (const [name, bytes] of malformed) {
      await overwriteCachedPng(pagePath, bytes);
      expectedRaster += 1;
      const result = await preview(task, req, 'auto', deps);
      assert.equal(result.images[0].path, pagePath, name);
      assert.equal(state.rasterCalls, expectedRaster, name);
      assert.equal(state.wordExports, 1, name);
      const current = await readFile(pagePath);
      assert.equal(current.equals(bytes), false, name);
      const decoded = PNG.sync.read(current);
      assert.equal(decoded.width, 60, name);
      assert.equal(decoded.height, 40, name);
      const meta = await metaOf(pagePath);
      assert.equal(meta.sha256, createHash('sha256').update(current).digest('hex'), name);
      assert.equal(meta.bytes, current.length, name);
    }
  });
});

test('联系表缓存 PNG 损坏且元数据匹配时拒绝并重新合成', async () => {
  await withSetup(async ({ task, state, deps }) => {
    const req = { task: task.taskId, mode: 'grid', pages: '1-2' };
    const first = await preview(task, req, 'auto', deps);
    assert.equal(first.backend, 'word-com');
    const gridPath = first.images[0].path;
    const rasters = state.rasterCalls;
    const valid = await readFile(gridPath);
    const malformed = [
      ['only-ihdr', valid.subarray(0, 33)],
      ['no-iend', valid.subarray(0, valid.length - 12)],
      [
        'corrupt',
        (() => {
          const bad = Buffer.from(valid);
          bad[Math.min(50, bad.length - 13)] ^= 0xff;
          return bad;
        })(),
      ],
    ];
    for (const [name, bytes] of malformed) {
      await overwriteCachedPng(gridPath, bytes);
      const result = await preview(task, req, 'auto', deps);
      assert.equal(result.images[0].path, gridPath, name);
      assert.equal(result.images[0].kind, 'grid', name);
      assert.equal(state.rasterCalls, rasters, name);
      const current = await readFile(gridPath);
      assert.equal(current.equals(bytes), false, name);
      const decoded = PNG.sync.read(current);
      assert.equal(decoded.width, result.images[0].width, name);
      assert.equal(decoded.height, result.images[0].height, name);
      assert.ok(decoded.width * decoded.height <= 16_000_000, name);
    }
  });
});

test('Word 异常熔断覆盖 599999/600000 毫秒边界，自动降级并支持手动重检重置', async () => {
  await withSetup(async ({ task, state, workFile, deps }) => {
    let clock = 1_700_000_000_000;
    const d = { ...deps, now: () => clock };
    const probeDeps = probeDepsFor(d);
    const wordFail = () => ({
      code: 1,
      stdout:
        JSON.stringify({
          ok: false,
          code: 'word-export-failed',
          error: 'Word 导出失败：COM 异常',
          cleanupRisk: false,
        }) + '\n',
    });

    state.wordFail = wordFail;
    const r1 = await preview(task, { task: task.taskId, pages: '1' }, 'auto', d);
    assert.equal(r1.backend, 'libreoffice');
    assert.equal(r1.fidelity, 'libreoffice');
    assert.equal(r1.degradedFrom, 'word-com');
    assert.match(r1.reason, /COM 异常/);
    assert.equal(state.wordExports, 1);
    assert.equal(state.loExports, 1);

    clock += 599999;
    const stOpen = await probe(false, probeDeps);
    const openWord = stOpen.find((item) => item.backend === 'word-com');
    assert.equal(openWord.available, false);
    assert.equal(openWord.cooldownRemainingMs, 1);
    assert.match(openWord.reason, /熔断/);

    await assert.rejects(
      preview(task, { task: task.taskId, pages: '2', backend: 'word-com' }, 'auto', d),
      (err) => {
        assert.equal(err.code, 'preview-backend-unavailable');
        assert.match(err.message, /熔断|冷却/);
        assert.match(err.message, /libreoffice/);
        return true;
      },
    );
    assert.equal(state.wordExports, 1);

    state.wordFail = null;
    const r2 = await preview(task, { task: task.taskId, pages: '2' }, 'auto', d);
    assert.equal(r2.backend, 'libreoffice');
    assert.equal(r2.degradedFrom, 'word-com');
    assert.match(r2.reason, /熔断/);
    assert.equal(state.wordExports, 1);
    assert.equal(state.loExports, 1);

    clock += 1;
    const expired = await probe(false, probeDeps);
    assert.equal(expired.find((item) => item.backend === 'word-com').available, true);
    const r3 = await preview(task, { task: task.taskId, pages: '3' }, 'auto', d);
    assert.equal(r3.backend, 'word-com');
    assert.equal(r3.fidelity, 'native');
    assert.equal(r3.degradedFrom, undefined);
    assert.equal(state.wordExports, 2);

    await writeFile(workFile, 'draft-v3');
    state.wordFail = wordFail;
    const r4 = await preview(task, { task: task.taskId, pages: '4' }, 'auto', d);
    assert.equal(r4.backend, 'libreoffice');
    assert.equal(r4.degradedFrom, 'word-com');
    assert.equal(state.wordExports, 3);

    state.wordFail = null;
    const reset = await probe(true, probeDeps);
    const resetWord = reset.find((item) => item.backend === 'word-com');
    assert.equal(resetWord.available, true);
    assert.equal(resetWord.cooldownRemainingMs, undefined);
    const r5 = await preview(task, { task: task.taskId, pages: '5' }, 'auto', d);
    assert.equal(r5.backend, 'word-com');
    assert.equal(state.wordExports, 4);
  });
});

test('显式 Word 失败直接报错且不降级到 HTML，并列出可用后端', async () => {
  await withSetup(async ({ task, state, deps }) => {
    state.wordFail = () => ({
      code: 1,
      stdout:
        JSON.stringify({
          ok: false,
          code: 'word-export-failed',
          error: 'Word 导出失败：COM 异常',
          cleanupRisk: false,
        }) + '\n',
    });
    await assert.rejects(
      preview(task, { task: task.taskId, pages: '1', backend: 'word-com' }, 'auto', deps),
      (err) => {
        assert.equal(err.code, 'word-export-failed');
        assert.match(err.message, /不自动降级/);
        assert.match(err.message, /libreoffice/);
        assert.match(err.message, /html/);
        return true;
      },
    );
    assert.equal(state.wordExports, 1);
    assert.equal(state.loExports, 0);
    assert.equal(state.htmlShots, 0);
    assert.equal(state.rasterCalls, 0);

    await assert.rejects(
      preview(task, { task: task.taskId, pages: '2', backend: 'word-com' }, 'auto', deps),
      (err) => err.code === 'preview-backend-unavailable',
    );
    assert.equal(state.wordExports, 1);
  });
});

test('Word 熔断仅保留冷却期，后续 probe、自动降级与显式失败不回放原错误/错误码/路径/文档信息', async () => {
  await withSetup(async ({ root, task, state, deps }) => {
    let clock = 1_700_000_000_000;
    const d = { ...deps, now: () => clock };
    const probeDeps = probeDepsFor(d);
    const errorMarker = 'LEAK_ERROR_MARKER_7f3a9c';
    const codeMarker = 'leak-code-marker-7f3a9c';
    const docMarker = 'leak-doc-marker-7f3a9c';
    const pathMarker = `C:\\secret\\${docMarker}.docx`;
    state.wordFail = () => ({
      code: 1,
      stdout:
        JSON.stringify({
          ok: false,
          code: codeMarker,
          error: `Word 导出失败：${errorMarker}；${pathMarker}`,
          cleanupRisk: false,
        }) + '\n',
    });

    const r1 = await preview(task, { task: task.taskId, pages: '1' }, 'auto', d);
    assert.equal(r1.backend, 'libreoffice');
    assert.equal(r1.degradedFrom, 'word-com');
    assert.match(r1.reason, new RegExp(errorMarker), '当前请求错误应保持可见');

    const statuses = await probe(false, probeDeps);
    const wordStatus = statuses.find((item) => item.backend === 'word-com');
    assert.equal(wordStatus.available, false);
    assert.equal(wordStatus.cooldownRemainingMs, 600000);
    assert.match(wordStatus.reason, /熔断|冷却/);
    const statusText = JSON.stringify(statuses);
    for (const marker of [errorMarker, codeMarker, docMarker, pathMarker]) {
      assert.equal(statusText.includes(marker), false, `probe 泄露了熔断前信息：${marker}`);
    }

    const secondRoot = path.join(root, 'second-task');
    const workFile2 = path.join(secondRoot, 'draft', `${docMarker}.docx`);
    const internal2 = path.join(secondRoot, '.internal');
    await mkdir(path.dirname(workFile2), { recursive: true });
    await mkdir(internal2, { recursive: true });
    await writeFile(workFile2, 'second-task-draft');
    const task2 = makeRenderTask({
      format: 'docx',
      workFile: workFile2,
      cli: createFakeCli(),
      root: secondRoot,
      internal: internal2,
    });

    const r2 = await preview(task2, { task: task2.taskId, pages: '1' }, 'auto', d);
    assert.equal(r2.backend, 'libreoffice');
    assert.equal(r2.degradedFrom, 'word-com');
    assert.match(r2.reason, /熔断|冷却/);
    const r2Text = JSON.stringify(r2);
    for (const marker of [errorMarker, codeMarker, docMarker, pathMarker]) {
      assert.equal(r2Text.includes(marker), false, `后续自动降级泄露了熔断前信息：${marker}`);
    }

    await assert.rejects(
      preview(task2, { task: task2.taskId, pages: '2', backend: 'word-com' }, 'auto', d),
      (err) => {
        assert.equal(err.code, 'preview-backend-unavailable');
        assert.notEqual(err.code, codeMarker);
        assert.match(err.message, /熔断|冷却/);
        assert.match(err.message, /libreoffice/);
        const text = `${err.code}\n${err.message}\n${err.hint ?? ''}`;
        for (const marker of [errorMarker, codeMarker, docMarker, pathMarker]) {
          assert.equal(text.includes(marker), false, `显式失败泄露了熔断前信息：${marker}`);
        }
        return true;
      },
    );
    assert.equal(state.wordExports, 1);
  });
});

test('后端中途失败不混引擎，下一后端整组重做', async () => {
  await withSetup(async ({ task, state, deps }) => {
    let failedOnce = false;
    state.rasterFail = (page) => {
      if (!failedOnce && page === 2) {
        failedOnce = true;
        return true;
      }
      return false;
    };
    const r = await preview(task, { task: task.taskId, pages: '1,2' }, 'auto', deps);
    assert.equal(r.backend, 'libreoffice');
    assert.equal(r.fidelity, 'libreoffice');
    assert.equal(r.degradedFrom, 'word-com');
    assert.match(r.reason, /pdftoppm|栅格/);
    assert.deepEqual(r.renderedPages, [1, 2]);
    assert.equal(r.images.length, 2);
    for (const img of r.images) {
      const meta = await metaOf(img.path);
      assert.equal(meta.backend, 'libreoffice');
    }
    assert.equal(state.wordExports, 1);
    assert.equal(state.loExports, 1);
    assert.deepEqual(
      state.rasterLog.map((item) => item.page),
      [1, 2, 1, 2],
    );

    state.rasterFail = null;
    const r2 = await preview(task, { task: task.taskId, pages: '3' }, 'auto', deps);
    assert.equal(r2.backend, 'libreoffice');
    assert.equal(r2.degradedFrom, 'word-com');
    assert.match(r2.reason, /熔断/);
    assert.equal(state.wordExports, 1);
  });
});

test('相同请求并发去重共享导出的 PDF 与栅格产物', async () => {
  await withSetup(async ({ task, state, deps }) => {
    state.wordDelayMs = 30;
    state.rasterDelayMs = 25;
    const req = { task: task.taskId, pages: '1-2' };
    const [a, b] = await Promise.all([
      preview(task, req, 'auto', deps),
      preview(task, req, 'auto', deps),
    ]);
    assert.equal(a.backend, 'word-com');
    assert.equal(b.backend, 'word-com');
    assert.deepEqual(
      a.images.map((img) => img.path),
      b.images.map((img) => img.path),
    );
    assert.deepEqual(a.renderedPages, [1, 2]);
    assert.deepEqual(b.renderedPages, [1, 2]);
    assert.equal(state.wordExports, 1);
    assert.equal(state.rasterCalls, 2);
  });
});

test('切换 DPI 重新栅格，联系表按有序页集区分缓存', async () => {
  await withSetup(async ({ task, state, deps }) => {
    const p120 = await preview(task, { task: task.taskId, pages: '1', dpi: 120 }, 'auto', deps);
    assert.equal(p120.dpi, 120);
    assert.equal(p120.images[0].width, 60);
    assert.equal(state.rasterCalls, 1);

    const p200 = await preview(task, { task: task.taskId, pages: '1', dpi: 200 }, 'auto', deps);
    assert.equal(p200.dpi, 200);
    assert.equal(p200.images[0].width, 100);
    assert.notEqual(p200.images[0].path, p120.images[0].path);
    assert.equal(state.wordExports, 1);
    assert.equal(state.rasterCalls, 2);

    const again = await preview(task, { task: task.taskId, pages: '1', dpi: 200 }, 'auto', deps);
    assert.equal(again.images[0].path, p200.images[0].path);
    assert.equal(state.rasterCalls, 2);

    const g12 = await preview(
      task,
      { task: task.taskId, mode: 'grid', pages: '1-2', dpi: 120 },
      'auto',
      deps,
    );
    assert.equal(g12.images.length, 1);
    assert.equal(g12.images[0].kind, 'grid');
    assert.deepEqual(g12.images[0].pages, [1, 2]);
    assert.deepEqual(g12.renderedPages, [1, 2]);
    assert.equal(g12.totalPages, 6);
    assert.equal(state.wordExports, 1);
    assert.equal(state.rasterCalls, 3);
    const g12meta = await metaOf(g12.images[0].path);
    assert.equal(g12meta.kind, 'grid');
    assert.deepEqual(g12meta.pages, [1, 2]);
    assert.equal(g12meta.dpi, 120);

    const g21 = await preview(
      task,
      { task: task.taskId, mode: 'grid', pages: '2,1', dpi: 120 },
      'auto',
      deps,
    );
    assert.equal(g21.images[0].kind, 'grid');
    assert.deepEqual(g21.images[0].pages, [2, 1]);
    assert.notEqual(g21.images[0].path, g12.images[0].path);
    assert.deepEqual(g21.renderedPages, [2, 1]);
    assert.equal(state.rasterCalls, 3);
    assert.equal(state.wordExports, 1);

    const gAgain = await preview(
      task,
      { task: task.taskId, mode: 'grid', pages: '1-2', dpi: 120 },
      'auto',
      deps,
    );
    assert.equal(gAgain.images[0].path, g12.images[0].path);
    assert.equal(state.rasterCalls, 3);
  });
});

test('PPTX 默认走 HTML：不虚报物理 DPI 与总页数，页码缓存忽略 dpi', async () => {
  await withSetup({ format: 'pptx' }, async ({ task, state, deps, html }) => {
    const r1 = await preview(task, { task: task.taskId, pages: '1', dpi: 200 }, 'auto', deps);
    assert.equal(r1.backend, 'html');
    assert.equal(r1.fidelity, 'approximate-html');
    assert.equal(r1.dpi, null);
    assert.equal(r1.totalPages, null);
    assert.match(r1.totalPagesReason, /HTML|总页数|null/);
    assert.deepEqual(r1.renderedPages, [1]);
    assert.equal(r1.images[0].width, 60);
    assert.equal(state.htmlShots, 1);
    assert.equal(state.wordExports, 0);
    assert.equal(state.loExports, 0);
    const args = html.calls[0].args;
    assert.equal(args[args.indexOf('--render') + 1], 'html');
    assert.equal(args[args.indexOf('--page') + 1], '1');

    const r2 = await preview(task, { task: task.taskId, pages: '1', dpi: 100 }, 'auto', deps);
    assert.equal(r2.images[0].path, r1.images[0].path);
    assert.equal(r2.dpi, null);
    assert.equal(state.htmlShots, 1);
  });
});

test('HTML range 裁剪走显式 --render html，显式 LibreOffice 不支持 range', async () => {
  await withSetup({ format: 'pptx' }, async ({ task, state, deps, html }) => {
    const r = await preview(
      task,
      { task: task.taskId, mode: 'range', range: '/body/p[2]' },
      'auto',
      deps,
    );
    assert.equal(r.backend, 'html');
    assert.equal(r.fidelity, 'approximate-html');
    assert.equal(r.mode, 'range');
    assert.equal(r.range, '/body/p[2]');
    assert.equal(r.dpi, null);
    assert.equal(r.totalPages, null);
    assert.deepEqual(r.renderedPages, []);
    assert.equal(r.images.length, 1);
    assert.deepEqual(r.images[0], {
      kind: 'range',
      range: '/body/p[2]',
      path: r.images[0].path,
      width: 50,
      height: 30,
    });
    assert.equal(state.htmlShots, 1);
    const args = html.calls[0].args;
    assert.equal(args[args.indexOf('--render') + 1], 'html');
    assert.equal(args[args.indexOf('--range') + 1], '/body/p[2]');

    const again = await preview(
      task,
      { task: task.taskId, mode: 'range', range: '/body/p[2]' },
      'auto',
      deps,
    );
    assert.equal(again.images[0].path, r.images[0].path);
    assert.equal(state.htmlShots, 1);

    await assert.rejects(
      preview(
        task,
        { task: task.taskId, mode: 'range', range: '/body/p[2]', backend: 'libreoffice' },
        'auto',
        deps,
      ),
      (err) => err.code === 'preview-backend-unavailable',
    );
  });
});

test('PPTX 可显式选择 LibreOffice 渲染', async () => {
  await withSetup({ format: 'pptx' }, async ({ task, state, deps }) => {
    const r = await preview(
      task,
      { task: task.taskId, pages: '1', backend: 'libreoffice' },
      'auto',
      deps,
    );
    assert.equal(r.backend, 'libreoffice');
    assert.equal(r.fidelity, 'libreoffice');
    assert.equal(r.totalPages, 6);
    assert.equal(r.dpi, 120);
    assert.equal(state.loExports, 1);
    assert.equal(state.htmlShots, 0);
  });
});

test('自动模式按偏好起点回退并记录不适用原因', async () => {
  await withSetup({ format: 'pptx' }, async ({ task, state, deps }) => {
    const r = await preview(task, { task: task.taskId, pages: '1' }, 'word-com', deps);
    assert.equal(r.backend, 'html');
    assert.equal(r.degradedFrom, 'word-com');
    assert.match(r.reason, /word-com.*不适用/);
    assert.equal(state.htmlShots, 1);
  });
  await withSetup(async ({ task, state, deps }) => {
    const r = await preview(task, { task: task.taskId, pages: '1' }, 'libreoffice', deps);
    assert.equal(r.backend, 'libreoffice');
    assert.equal(r.fidelity, 'libreoffice');
    assert.equal(r.degradedFrom, undefined);
    assert.equal(state.loExports, 1);
  });
});

test('probe 探测三级后端条件并报告缺失原因', async () => {
  const state = makeState();
  const fake = createFakes(state);
  const base = {
    env: {},
    spawn: fake.spawn,
    pythonPath: 'fake-python',
    toolPath: { soffice: 'fake-soffice', pdfinfo: 'fake-pdfinfo', pdftoppm: 'fake-pdftoppm' },
    officeCliPath: 'fake-officecli',
    platform: 'win32',
    now: () => 1_700_000_000_000,
  };
  const full = await probe(true, base);
  assert.deepEqual(
    full.map((item) => item.backend),
    ['word-com', 'libreoffice', 'html'],
  );
  assert.deepEqual(
    full.map((item) => item.fidelity),
    ['native', 'libreoffice', 'approximate-html'],
  );
  assert.deepEqual(
    full.map((item) => item.available),
    [true, true, true],
  );
  assert.match(full[0].detail, /Word/);
  assert.match(full[0].detail, /Python/);
  assert.match(full[0].detail, /pywin32/);
  assert.match(full[0].detail, /pdftoppm/);
  assert.match(full[1].detail, /soffice/);
  assert.match(full[2].detail, /officecli 1\.0\.166/);

  const linux = await probe(false, { ...base, platform: 'linux' });
  assert.equal(linux[0].available, false);
  assert.match(linux[0].reason, /Windows/);

  state.pythonProbeResult = () => ({
    code: 0,
    stdout:
      JSON.stringify({ ok: false, missing: ['win32com.client'], word: true, version: '3.13.0' }) +
      '\n',
  });
  const noPywin32 = await probe(false, base);
  assert.equal(noPywin32[0].available, false);
  assert.match(noPywin32[0].reason, /pywin32|win32com/);
  assert.equal(noPywin32[1].available, true);

  state.pythonProbeResult = () => ({ code: 1, stderr: 'import failed' });
  const pythonBroken = await probe(false, base);
  assert.equal(pythonBroken[0].available, false);
  assert.match(pythonBroken[0].reason, /Python|pywin32|失败/);

  state.pythonProbeResult = null;
  const noTools = await probe(false, {
    ...base,
    toolPath: undefined,
    locateTool: (name) => {
      if (name === 'python') return 'fake-python';
      if (name === 'officecli') return 'fake-officecli';
      return null;
    },
  });
  assert.equal(noTools[0].available, false);
  assert.match(noTools[0].reason, /Poppler|pdftoppm|pdfinfo/);
  assert.equal(noTools[1].available, false);
  assert.match(noTools[1].reason, /soffice|Poppler|pdftoppm/);
  assert.equal(noTools[2].available, true);

  // 运行时解析钩子优先于静态路径：安装后无需重启即可探测到 officecli。
  const viaRuntime = await probe(false, {
    ...base,
    officeCliPath: 'ignored-officecli',
    locateOfficeCli: () => 'fake-officecli',
  });
  assert.equal(viaRuntime[2].available, true);
  const missingViaRuntime = await probe(false, {
    ...base,
    locateOfficeCli: () => null,
  });
  assert.equal(missingViaRuntime[2].available, false);
  assert.equal(missingViaRuntime[2].detail, '不可用（缺少 officecli）');

  state.officeCliFail = true;
  const noHtml = await probe(false, base);
  assert.equal(noHtml[2].available, false);
  assert.match(noHtml[2].reason, /officecli|失败/);
});

test('后端版本变化后不再复用旧缓存', async () => {
  await withSetup(async ({ task, state, deps }) => {
    const r1 = await preview(task, { task: task.taskId, pages: '1' }, 'auto', deps);
    assert.equal(r1.backend, 'word-com');
    assert.equal(state.wordExports, 1);
    assert.equal(state.rasterCalls, 1);

    const r2 = await preview(task, { task: task.taskId, pages: '1' }, 'auto', {
      ...deps,
      versions: { 'word-com': 'script@2' },
    });
    assert.equal(r2.backend, 'word-com');
    assert.equal(state.wordExports, 2);
    assert.equal(state.rasterCalls, 2);
    assert.notEqual(r2.images[0].path, r1.images[0].path);
    assert.equal((await metaOf(r2.images[0].path)).version, 'script@2');
  });
});

test('HTML pages/grid/range 预取消均不执行命令', async () => {
  await withSetup({ format: 'pptx' }, async ({ task, state, deps, html }) => {
    const requests = [
      { pages: '1' },
      { mode: 'grid', pages: '1-2' },
      { mode: 'range', range: '/body/p[2]' },
    ];
    for (const req of requests) {
      const controller = new AbortController();
      controller.abort();
      await assert.rejects(
        preview(task, { task: task.taskId, ...req }, 'auto', {
          ...deps,
          signal: controller.signal,
        }),
        (err) => err.code === 'aborted',
      );
    }
    assert.equal(html.calls.length, 0);
    assert.equal(html.cli.commands.length, 0);
    assert.equal(html.cli.flushed, 0);
    assert.equal(state.htmlShots, 0);
  });
});

test('复用缓存时取消也按 aborted 拒绝且不返回成功', async () => {
  await withSetup({ format: 'pptx' }, async ({ task, state, deps, html }) => {
    const warm = await preview(task, { task: task.taskId, pages: '1' }, 'auto', deps);
    assert.equal(warm.backend, 'html');
    const shots = state.htmlShots;
    const flushed = html.cli.flushed;
    const commands = html.cli.commands.length;

    const pre = new AbortController();
    pre.abort();
    await assert.rejects(
      preview(task, { task: task.taskId, pages: '1' }, 'auto', { ...deps, signal: pre.signal }),
      (err) => err.code === 'aborted',
    );
    assert.equal(state.htmlShots, shots);
    assert.equal(html.cli.flushed, flushed);
    assert.equal(html.cli.commands.length, commands);

    const mid = new AbortController();
    const originalFlush = html.cli.flushBeforeExternalRead.bind(html.cli);
    html.cli.flushBeforeExternalRead = async () => {
      await originalFlush();
      mid.abort();
    };
    await assert.rejects(
      preview(task, { task: task.taskId, pages: '1' }, 'auto', { ...deps, signal: mid.signal }),
      (err) => err.code === 'aborted',
    );
    assert.equal(state.htmlShots, shots);
    assert.equal(html.cli.commands.length, commands);
  });
});

test('HTML pages/grid/range 将同一 AbortSignal 传给 runCommand', async () => {
  await withSetup({ format: 'pptx' }, async ({ task, deps, html }) => {
    const cases = [
      { req: { pages: '2' }, expectedCalls: 1 },
      { req: { mode: 'grid', pages: '3-4' }, expectedCalls: 2 },
      { req: { mode: 'range', range: '/body/p[2]' }, expectedCalls: 1 },
    ];
    for (const entry of cases) {
      const controller = new AbortController();
      const before = html.cli.commands.length;
      const result = await preview(task, { task: task.taskId, ...entry.req }, 'auto', {
        ...deps,
        signal: controller.signal,
      });
      assert.equal(result.backend, 'html');
      const calls = html.cli.commands.slice(before);
      assert.equal(calls.length, entry.expectedCalls);
      for (const call of calls) {
        assert.equal(call.signal, controller.signal);
      }
    }
  });
});

test('取消不继续截图且忽略取消返回成功的命令不发布产物', async () => {
  await withSetup({ format: 'pptx' }, async ({ task, state, deps, html, internal }) => {
    const controller = new AbortController();
    let calls = 0;
    html.cli.handler = async (call) => {
      calls += 1;
      state.htmlShots += 1;
      const out = flagValue(call.args, '-o');
      await writePng(out, 60, 40, [255, 0, 0]);
      if (calls === 1) controller.abort();
      return { exitCode: 0, data: null, warnings: [], items: [] };
    };
    await assert.rejects(
      preview(task, { task: task.taskId, pages: '1-2' }, 'auto', {
        ...deps,
        signal: controller.signal,
      }),
      (err) => err.code === 'aborted',
    );
    assert.equal(calls, 1);
    assert.equal(html.cli.commands.length, 1);
    assert.equal(state.htmlShots, 1);
    const cacheEntries = await readdir(path.join(internal, 'preview-cache')).catch(() => []);
    assert.deepEqual(cacheEntries, []);
  });
});

test('取消不降级：仅 Word 清理风险触发熔断及无路径告警（auto/显式）', async (t) => {
  const warnings = [];
  t.mock.method(console, 'warn', (message) => warnings.push(message));
  for (const backend of ['auto', 'word-com']) {
    for (const [failureCode, cleanupRisk] of [
      ['aborted', false],
      ['aborted', true],
      ['word-cleanup-risk', true],
      ['word-timeout', true],
      ['word-ownership-unverified', true],
    ]) {
      warnings.length = 0;
      await withSetup(async ({ task, state, deps }) => {
        const controller = new AbortController();
        const clock = 1_700_000_000_000;
        const d = { ...deps, now: () => clock, signal: controller.signal };
        state.wordFail = () => {
          controller.abort();
          return {
            code: 1,
            stdout:
              JSON.stringify({
                ok: false,
                code: failureCode,
                error: 'Word 导出取消 secret.docx',
                cleanupRisk,
              }) + '\n',
          };
        };
        await assert.rejects(
          preview(
            task,
            { task: task.taskId, pages: '1', ...(backend === 'auto' ? {} : { backend }) },
            backend,
            d,
          ),
          (err) => {
            assert.equal(err.code, failureCode);
            assert.match(err.message, /取消|清理/);
            if (cleanupRisk) assert.match(err.hint ?? '', /WINWORD\.EXE/);
            return true;
          },
        );
        assert.equal(state.wordExports, 1, `${backend}/${failureCode}`);
        assert.equal(state.loExports, 0, `${backend}/${failureCode}`);
        assert.equal(state.htmlShots, 0, `${backend}/${failureCode}`);
        const statuses = await probe(false, probeDepsFor(d));
        const word = statuses.find((item) => item.backend === 'word-com');
        assert.equal(word.available, !cleanupRisk, `${backend}/${failureCode}`);
        assert.equal(word.cooldownRemainingMs, cleanupRisk ? 600000 : undefined);
        assert.equal(warnings.length, cleanupRisk ? 1 : 0);
        if (cleanupRisk) {
          assert.match(warnings[0], /word-cleanup-risk.*WINWORD\.EXE/);
          assert.doesNotMatch(warnings[0], /secret/);
        }
      });
    }
  }
});

test('Word 清理风险在自动降级结果中保留人工核查提示', async () => {
  await withSetup(async ({ task, state, deps }) => {
    state.wordFail = () => ({
      code: 1,
      stdout: JSON.stringify({
        ok: false,
        code: 'word-timeout',
        error: 'Word 导出超时',
        cleanupRisk: true,
      }),
    });
    const result = await preview(task, { task: task.taskId, pages: '1' }, 'auto', deps);
    assert.equal(result.backend, 'libreoffice');
    assert.match(result.reason, /超时.*WINWORD\.EXE/);
  });
});

test('预热缓存后在读取版本时取消仍按 aborted 拒绝且不新增命令', async () => {
  await withSetup({ format: 'pptx' }, async ({ task, state, deps, html }) => {
    const warm = await preview(task, { task: task.taskId, pages: '1' }, 'auto', deps);
    assert.equal(warm.backend, 'html');
    const commands = html.cli.commands.length;
    const shots = state.htmlShots;
    const controller = new AbortController();
    const versions = {};
    Object.defineProperty(versions, 'html', {
      enumerable: true,
      get() {
        queueMicrotask(() => controller.abort());
        return `officecli@${task.binary.version}`;
      },
    });
    await assert.rejects(
      preview(task, { task: task.taskId, pages: '1' }, 'auto', {
        ...deps,
        signal: controller.signal,
        versions,
      }),
      (err) => err.code === 'aborted',
    );
    assert.equal(html.cli.commands.length, commands);
    assert.equal(state.htmlShots, shots);
  });
});
