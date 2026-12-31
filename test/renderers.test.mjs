// T16：HTML 截图、LibreOffice PDF、Poppler 栅格化与本地联系表合成。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, writeFile, readFile, readdir, stat, rm } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { crc32, deflateSync } from 'node:zlib';
import { PNG } from 'pngjs';
import { buildDocx } from './fixtures/docx.mjs';
import { htmlShot, parsePngHeader } from '../lib/src/core/preview/html.js';
import { librePdf, pageCount, raster, grid, MAX_GRID_PIXELS } from '../lib/src/core/preview/pdf.js';
import {
  createHtmlCli,
  createFakeSpawn,
  makePngBuffer,
  writePng,
  makeRenderTask,
  flagValue,
  sofficeHandler,
  pdfinfoHandler,
  pdftoppmHandler,
} from './fixtures/render.mjs';

async function withRoot(fn) {
  const root = await mkdtemp(path.join(os.tmpdir(), 'dsh-render-test-'));
  try {
    await fn(root);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
}

function checkedNoDir(file) {
  return stat(file).then(
    () => {
      throw new Error(`临时目录未清理：${file}`);
    },
    (err) => {
      assert.equal(err.code, 'ENOENT');
    },
  );
}

test('页 1 与 3 生成两个 PNG', async () => {
  await withRoot(async (root) => {
    const { cli, calls } = createHtmlCli();
    const task = makeRenderTask({
      format: 'docx',
      workFile: path.join(root, 'doc.docx'),
      cli,
      root,
    });
    const outDir = path.join(root, 'out');
    const out1 = path.join(outDir, 'p1.png');
    const out3 = path.join(outDir, 'p3.png');
    const base = { mode: 'pages', range: null, dpi: 120, backend: 'html' };
    await htmlShot(task, { ...base, pages: [1], pageSpec: '1' }, out1);
    await htmlShot(task, { ...base, pages: [3], pageSpec: '3' }, out3);

    assert.deepEqual(
      calls.map((c) => c.verb),
      ['view', 'view'],
    );
    assert.deepEqual(
      calls.map((c) => flagValue(c.args, '--page')),
      ['1', '3'],
    );
    assert.deepEqual(
      calls.map((c) => flagValue(c.args, '--render')),
      ['html', 'html'],
    );
    assert.equal(
      calls.every((c) => c.file === task.workFile),
      true,
    );
    assert.equal(
      calls.every((c) => !c.args.includes('--grid') && !c.args.includes('--range')),
      true,
    );

    const p1 = PNG.sync.read(await readFile(out1));
    assert.equal(p1.width, 60);
    assert.equal(p1.height, 40);
    assert.deepEqual(Array.from(p1.data.slice(0, 4)), [255, 0, 0, 255]);
    const p3 = PNG.sync.read(await readFile(out3));
    assert.equal(p3.width, 60);
    assert.equal(p3.height, 45);
    assert.deepEqual(Array.from(p3.data.slice(0, 4)), [0, 0, 255, 255]);
    assert.deepEqual((await readdir(outDir)).sort(), ['p1.png', 'p3.png']);
  });
});

test('HTML 截图预取消不执行命令且不发布产物', async () => {
  await withRoot(async (root) => {
    const { cli, calls } = createHtmlCli();
    const task = makeRenderTask({
      format: 'docx',
      workFile: path.join(root, 'doc.docx'),
      cli,
      root,
    });
    const controller = new AbortController();
    controller.abort();
    const out = path.join(root, 'out', 'cancelled.png');
    const base = {
      mode: 'pages',
      pages: [1],
      pageSpec: '1',
      range: null,
      dpi: 120,
      backend: 'html',
    };
    await assert.rejects(htmlShot(task, base, out, controller.signal), (e) => e.code === 'aborted');
    assert.equal(calls.length, 0);
    assert.equal(cli.commands.length, 0);
    await checkedNoDir(out);
  });
});

test('HTML 截图命令忽略取消返回成功时仍按 aborted 拒绝且不发布', async () => {
  await withRoot(async (root) => {
    const controller = new AbortController();
    let seenSignal;
    const { cli, calls } = createHtmlCli(async (call) => {
      seenSignal = call.signal;
      const target = flagValue(call.args, '-o');
      await writePng(target, 60, 40, [255, 0, 0]);
      controller.abort();
      return { exitCode: 0, data: null, warnings: [], items: [] };
    });
    const task = makeRenderTask({
      format: 'docx',
      workFile: path.join(root, 'doc.docx'),
      cli,
      root,
    });
    const out = path.join(root, 'out', 'late.png');
    const base = {
      mode: 'pages',
      pages: [1],
      pageSpec: '1',
      range: null,
      dpi: 120,
      backend: 'html',
    };
    await assert.rejects(htmlShot(task, base, out, controller.signal), (e) => e.code === 'aborted');
    assert.equal(calls.length, 1);
    assert.equal(seenSignal, controller.signal);
    await checkedNoDir(out);
    assert.deepEqual(
      (await readdir(path.dirname(out))).filter((n) => n.includes('.shot-')),
      [],
    );
  });
});

test('HTML 截图拒绝伪 PNG、缺产物与失败退出码', async () => {
  await withRoot(async (root) => {
    const base = {
      mode: 'grid',
      pages: [2],
      pageSpec: '2',
      range: null,
      dpi: 120,
      backend: 'html',
    };
    const task = makeRenderTask({
      format: 'docx',
      workFile: path.join(root, 'doc.docx'),
      cli: createHtmlCli().cli,
      root,
    });

    for (const mode of ['garbage', 'missing', 'fail']) {
      const out = path.join(root, `${mode}.png`);
      const { cli } = createHtmlCli(async (call) => {
        const target = flagValue(call.args, '-o');
        if (mode === 'garbage') await writeFile(target, 'not a png');
        if (mode === 'fail') return { exitCode: 1, data: null, warnings: [], items: [] };
        return { exitCode: 0, data: null, warnings: [], items: [] };
      });
      task.cli = cli;
      await assert.rejects(htmlShot(task, base, out), (e) => {
        assert.equal(e.code, mode === 'garbage' ? 'invalid-png' : 'preview-render-failed');
        return true;
      });
      await checkedNoDir(out);
    }
    assert.deepEqual(
      (await readdir(root)).filter((n) => n.includes('.shot-') || n.includes('.tmp')),
      [],
    );
  });
});

test('range 透传并转换 @paraId，覆盖表格、幻灯片与 Excel 区域', async () => {
  await withRoot(async (root) => {
    const w14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
    const documentXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="${w14}">` +
      `<w:body><w:p w14:paraId="AAAA1111"><w:r><w:t>一</w:t></w:r></w:p>` +
      `<w:p w14:paraId="BBBB2222"><w:r><w:t>二</w:t></w:r></w:p></w:body></w:document>`;
    const docxPath = path.join(root, 'doc.docx');
    await writeFile(docxPath, await buildDocx({ documentXml }));

    const { cli, calls } = createHtmlCli();
    const task = makeRenderTask({ format: 'docx', workFile: docxPath, cli, root });
    const rangeReq = (range) => ({
      mode: 'range',
      pages: [1],
      pageSpec: '1',
      range,
      dpi: 120,
      backend: 'html',
    });

    await htmlShot(task, rangeReq('/body/p[@paraId=AAAA1111]'), path.join(root, 'a.png'));
    assert.equal(flagValue(calls[0].args, '--range'), '/body/p[1]');
    assert.equal(calls[0].args.includes('--page'), false);
    assert.equal(flagValue(calls[0].args, '--render'), 'html');
    assert.deepEqual(
      Array.from(PNG.sync.read(await readFile(path.join(root, 'a.png'))).data.slice(0, 4)),
      [0, 180, 0, 255],
    );

    const before = calls.length;
    await assert.rejects(
      htmlShot(task, rangeReq('/body/p[@paraId=DEAD0001]'), path.join(root, 'bad.png')),
      (e) => e.code === 'path-not-found',
    );
    assert.equal(calls.length, before);

    await htmlShot(task, rangeReq('/body/tbl[1]'), path.join(root, 'tbl.png'));
    assert.equal(flagValue(calls[calls.length - 1].args, '--range'), '/body/tbl[1]');

    const xlsx = makeRenderTask({ format: 'xlsx', workFile: path.join(root, 's.xlsx'), cli, root });
    await htmlShot(xlsx, rangeReq('Sheet1!A1:F12'), path.join(root, 'xlsx.png'));
    assert.equal(flagValue(calls[calls.length - 1].args, '--range'), 'Sheet1!A1:F12');

    const pptx = makeRenderTask({ format: 'pptx', workFile: path.join(root, 's.pptx'), cli, root });
    await htmlShot(pptx, rangeReq('/slide[1]/shape[2]'), path.join(root, 'pptx.png'));
    assert.equal(flagValue(calls[calls.length - 1].args, '--range'), '/slide[1]/shape[2]');
  });
});

test('LibreOffice 每次独占 profile 并校验产物', async () => {
  await withRoot(async (root) => {
    const { spawn, calls } = createFakeSpawn({ 'fake-soffice': sofficeHandler() });
    const work = path.join(root, 'doc.docx');
    await writeFile(work, 'fake docx');
    const task = makeRenderTask({ workFile: work, internal: path.join(root, '.internal'), root });
    const outDir = path.join(root, 'out');
    const outA = path.join(outDir, 'a.pdf');
    const outB = path.join(outDir, 'b.pdf');
    const deps = { spawn, toolPath: { soffice: 'fake-soffice' } };
    await librePdf(task, outA, deps);
    await librePdf(task, outB, deps);

    assert.equal(calls.length, 2);
    const profiles = calls.map((c) => {
      const arg = c.args.find((a) => a.startsWith('-env:UserInstallation='));
      assert.ok(arg, '缺少独占用户配置目录');
      const uri = arg.slice('-env:UserInstallation='.length);
      assert.equal(uri.startsWith('file:///'), true);
      return uri;
    });
    assert.notEqual(profiles[0], profiles[1]);
    const outDirs = calls.map((c) => flagValue(c.args, '--outdir'));
    assert.notEqual(outDirs[0], outDirs[1]);
    for (const call of calls) {
      assert.equal(call.options.shell, false);
      assert.equal(call.options.windowsHide, true);
      for (const flag of ['--headless', '--nologo', '--nofirststartwizard', '--norestore']) {
        assert.ok(call.args.includes(flag), `缺少 ${flag}`);
      }
      assert.equal(flagValue(call.args, '--convert-to'), 'pdf');
      assert.equal(call.args[call.args.length - 1], work);
    }
    for (const dir of [...outDirs, ...profiles.map((u) => fileURLToPath(u))])
      await checkedNoDir(dir);
    assert.equal((await readFile(outA)).subarray(0, 5).toString(), '%PDF-');
    assert.equal((await readFile(outB)).subarray(0, 5).toString(), '%PDF-');
    assert.deepEqual((await readdir(outDir)).sort(), ['a.pdf', 'b.pdf']);
  });
});

test('LibreOffice 失败、超时、空产物与非 PDF 均报错并清理本次目录', async () => {
  await withRoot(async (root) => {
    const work = path.join(root, 'doc.docx');
    await writeFile(work, 'fake docx');
    const task = makeRenderTask({ workFile: work, internal: path.join(root, '.internal'), root });

    const cases = [
      {
        name: 'fail',
        handler: sofficeHandler({ code: 1 }),
        code: 'preview-render-failed',
        timeoutMs: 500,
      },
      {
        name: 'empty',
        handler: sofficeHandler({ empty: true }),
        code: 'preview-render-failed',
        timeoutMs: 500,
      },
      {
        name: 'garbage',
        handler: sofficeHandler({ garbage: true }),
        code: 'preview-render-failed',
        timeoutMs: 500,
      },
      { name: 'hang', handler: () => 'hang', code: 'preview-timeout', timeoutMs: 40 },
    ];
    for (const c of cases) {
      const { spawn, calls } = createFakeSpawn({ 'fake-soffice': c.handler });
      const out = path.join(root, 'out', `${c.name}.pdf`);
      await writeFile(path.join(root, 'placeholder'), '');
      await assert.rejects(
        librePdf(task, out, {
          spawn,
          toolPath: { soffice: 'fake-soffice' },
          timeoutMs: c.timeoutMs,
        }),
        (e) => e.code === c.code,
      );
      await checkedNoDir(out);
      assert.equal(calls.length, 1);
      if (c.name === 'hang') assert.equal(calls[0].child.killed, true);
      const profile = calls[0].args
        .find((a) => a.startsWith('-env:UserInstallation='))
        .slice('-env:UserInstallation='.length);
      const dir = flagValue(calls[0].args, '--outdir');
      await checkedNoDir(dir);
      await checkedNoDir(fileURLToPath(profile));
    }
  });
});

test('pdfinfo 显式解析页数并拒绝空或非法 PDF', async () => {
  await withRoot(async (root) => {
    const pdf = path.join(root, 'doc.pdf');
    await writeFile(pdf, '%PDF-1.4\n%%EOF\n');
    const ok = createFakeSpawn({ 'fake-pdfinfo': pdfinfoHandler(4) });
    assert.equal(
      await pageCount(pdf, { spawn: ok.spawn, toolPath: { pdfinfo: 'fake-pdfinfo' } }),
      4,
    );
    assert.deepEqual(ok.calls[0].args, [pdf]);

    const cases = [
      {
        name: 'empty-file',
        file: path.join(root, 'empty.pdf'),
        bytes: Buffer.alloc(0),
        spawnHandler: pdfinfoHandler(1),
        code: 'invalid-pdf',
      },
      {
        name: 'garbage',
        file: path.join(root, 'garbage.pdf'),
        bytes: Buffer.from('not a pdf'),
        spawnHandler: pdfinfoHandler(1),
        code: 'invalid-pdf',
      },
      {
        name: 'zero-pages',
        file: pdf,
        bytes: null,
        spawnHandler: pdfinfoHandler(0),
        code: 'invalid-pdf',
      },
      {
        name: 'no-pages',
        file: pdf,
        bytes: null,
        spawnHandler: () => ({ code: 0, stdout: 'Title: x\n' }),
        code: 'invalid-pdf',
      },
      {
        name: 'exit-fail',
        file: pdf,
        bytes: null,
        spawnHandler: () => ({ code: 1, stderr: 'bad pdf' }),
        code: 'preview-render-failed',
      },
    ];
    for (const c of cases) {
      if (c.bytes) await writeFile(c.file, c.bytes);
      const fake = createFakeSpawn({ 'fake-pdfinfo': c.spawnHandler });
      await assert.rejects(
        pageCount(c.file, { spawn: fake.spawn, toolPath: { pdfinfo: 'fake-pdfinfo' } }),
        (e) => e.code === c.code,
      );
    }

    const missing = createFakeSpawn({});
    await assert.rejects(
      pageCount(pdf, { spawn: missing.spawn, env: { PATH: '' } }),
      (e) => e.code === 'preview-tool-missing',
    );
    assert.equal(missing.calls.length, 0);
  });
});

test('pdftoppm 精确参数、伪 PNG 拒绝与参数边界', async () => {
  await withRoot(async (root) => {
    const pdf = path.join(root, 'doc.pdf');
    await writeFile(pdf, '%PDF-1.4\n%%EOF\n');
    const outDir = path.join(root, 'out');
    const out = path.join(outDir, 'r2.png');
    const ok = createFakeSpawn({ 'fake-pdftoppm': pdftoppmHandler({}) });
    const deps = { spawn: ok.spawn, toolPath: { pdftoppm: 'fake-pdftoppm' } };
    await raster(pdf, 2, 150, out, deps);
    assert.deepEqual(ok.calls[0].args.slice(0, 9), [
      '-f',
      '2',
      '-l',
      '2',
      '-singlefile',
      '-png',
      '-r',
      '150',
      pdf,
    ]);
    const prefix = ok.calls[0].args[9];
    assert.equal(path.dirname(prefix), outDir);
    assert.equal(path.basename(prefix).startsWith('.raster-'), true);
    const png = PNG.sync.read(await readFile(out));
    assert.equal(png.width, 40);
    assert.equal(png.height, 30);
    assert.deepEqual(Array.from(png.data.slice(0, 4)), [200, 120, 40, 255]);
    await checkedNoDir(`${prefix}.png`);
    assert.deepEqual((await readdir(outDir)).sort(), ['r2.png']);

    const garbage = createFakeSpawn({ 'fake-pdftoppm': pdftoppmHandler({ garbage: true }) });
    const badOut = path.join(outDir, 'bad.png');
    await assert.rejects(
      raster(pdf, 1, 120, badOut, {
        spawn: garbage.spawn,
        toolPath: { pdftoppm: 'fake-pdftoppm' },
      }),
      (e) => e.code === 'invalid-png',
    );
    await checkedNoDir(badOut);
    assert.equal(
      (await readdir(outDir)).some((n) => n.startsWith('.raster-')),
      false,
    );

    const fail = createFakeSpawn({ 'fake-pdftoppm': pdftoppmHandler({ code: 1 }) });
    await assert.rejects(
      raster(pdf, 1, 120, path.join(outDir, 'fail.png'), {
        spawn: fail.spawn,
        toolPath: { pdftoppm: 'fake-pdftoppm' },
      }),
      (e) => e.code === 'preview-render-failed',
    );

    const hang = createFakeSpawn({ 'fake-pdftoppm': () => 'hang' });
    await assert.rejects(
      raster(pdf, 1, 120, path.join(outDir, 'hang.png'), {
        spawn: hang.spawn,
        toolPath: { pdftoppm: 'fake-pdftoppm' },
        timeoutMs: 40,
      }),
      (e) => e.code === 'preview-timeout',
    );
    assert.equal(hang.calls[0].child.killed, true);

    await assert.rejects(raster(pdf, 0, 120, badOut, deps), (e) => e.code === 'invalid-argument');
    await assert.rejects(raster(pdf, 1, 71, badOut, deps), (e) => e.code === 'invalid-argument');
    await assert.rejects(raster(pdf, 1, 201, badOut, deps), (e) => e.code === 'invalid-argument');
  });
});

test('联系表合成网格、标注页码并校验输入与像素上限', async () => {
  await withRoot(async (root) => {
    const red = await writePng(path.join(root, 'red.png'), 80, 60, [255, 0, 0]);
    const blue = await writePng(path.join(root, 'blue.png'), 80, 60, [0, 0, 255]);
    const green = await writePng(path.join(root, 'green.png'), 40, 30, [0, 200, 0]);
    const outDir = path.join(root, 'out');
    const out = path.join(outDir, 'grid.png');
    await grid(
      [
        { page: 1, path: red },
        { page: 3, path: blue },
        { page: 4, path: green },
      ],
      out,
    );
    const bytes = await readFile(out);
    const png = PNG.sync.read(bytes);
    assert.equal(bytes.readUInt32BE(16), png.width);
    assert.equal(bytes.readUInt32BE(20), png.height);
    assert.ok(png.width * png.height <= MAX_GRID_PIXELS);
    let redCount = 0;
    let blueCount = 0;
    let greenCount = 0;
    let darkCount = 0;
    for (let i = 0; i < png.data.length; i += 4) {
      const r = png.data[i];
      const g = png.data[i + 1];
      const b = png.data[i + 2];
      if (r === 255 && g === 0 && b === 0) redCount += 1;
      else if (r === 0 && g === 0 && b === 255) blueCount += 1;
      else if (r === 0 && g === 200 && b === 0) greenCount += 1;
      if (r < 40 && g < 40 && b < 40) darkCount += 1;
    }
    assert.ok(redCount > 1000, `red=${redCount}`);
    assert.ok(blueCount > 1000, `blue=${blueCount}`);
    assert.ok(greenCount > 200, `green=${greenCount}`);
    assert.ok(darkCount > 20, `dark=${darkCount}`);
    assert.deepEqual((await readdir(outDir)).sort(), ['grid.png']);

    const white1 = await writePng(path.join(root, 'w1.png'), 40, 30, [255, 255, 255]);
    const labelA = path.join(outDir, 'label1.png');
    const labelB = path.join(outDir, 'label8.png');
    await grid([{ page: 1, path: white1 }], labelA);
    await grid([{ page: 8, path: white1 }], labelB);
    const a = await readFile(labelA);
    const b = await readFile(labelB);
    assert.equal(a.equals(b), false);
    for (const buf of [a, b]) {
      const img = PNG.sync.read(buf);
      let dark = 0;
      for (let i = 0; i < img.data.length; i += 4) {
        if (img.data[i] < 40 && img.data[i + 1] < 40 && img.data[i + 2] < 40) dark += 1;
      }
      assert.ok(dark > 10);
    }

    const large = await writePng(path.join(root, 'large.png'), 800, 600, [120, 130, 140]);
    const largeOut = path.join(outDir, 'large-grid.png');
    await grid([{ page: 2, path: large }], largeOut);
    const largePng = PNG.sync.read(await readFile(largeOut));
    assert.ok(largePng.width < 400);
    assert.ok(largePng.height < 400);
    assert.ok(largePng.width * largePng.height <= MAX_GRID_PIXELS);

    await assert.rejects(
      grid([], path.join(outDir, 'none.png')),
      (e) => e.code === 'invalid-argument',
    );
    await assert.rejects(
      grid(
        [
          { page: 1, path: red },
          { page: 1, path: blue },
        ],
        path.join(outDir, 'dup.png'),
      ),
      (e) => e.code === 'invalid-argument',
    );
    const tooMany = Array.from({ length: 37 }, (_, i) => ({ page: i + 1, path: red }));
    await assert.rejects(
      grid(tooMany, path.join(outDir, 'many.png')),
      (e) => e.code === 'preview-page-limit',
    );

    const fake = path.join(root, 'fake.png');
    await writeFile(fake, 'not a png');
    await assert.rejects(
      grid([{ page: 1, path: fake }], path.join(outDir, 'fake-grid.png')),
      (e) => e.code === 'invalid-png',
    );

    const hugeHeader = Buffer.alloc(33);
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]).copy(hugeHeader, 0);
    hugeHeader.writeUInt32BE(13, 8);
    hugeHeader.write('IHDR', 12, 'latin1');
    hugeHeader.writeUInt32BE(0xffffff, 16);
    hugeHeader.writeUInt32BE(1, 20);
    const hugePath = path.join(root, 'huge.png');
    await writeFile(hugePath, hugeHeader);
    await assert.rejects(
      grid([{ page: 1, path: hugePath }], path.join(outDir, 'huge-grid.png')),
      (e) => e.code === 'invalid-png',
    );
    assert.deepEqual(
      (await readdir(outDir)).filter((n) => n.includes('.tmp')),
      [],
    );
  });
});

test('PNG 块 CRC 正确也必须验证完整 zlib、扫描行长度和调色板上限', () => {
  const chunk = (type, data) => {
    const bytes = Buffer.alloc(12 + data.length);
    bytes.writeUInt32BE(data.length);
    bytes.write(type, 4);
    data.copy(bytes, 8);
    bytes.writeUInt32BE(crc32(bytes.subarray(4, -4)), bytes.length - 4);
    return bytes;
  };
  const header = makePngBuffer(1, 1, [1, 2, 3]).subarray(0, 33);
  const compressed = deflateSync(Buffer.alloc(5));
  const png = (...parts) => Buffer.concat([header, ...parts, chunk('IEND', Buffer.alloc(0))]);
  const idat = chunk('IDAT', compressed);
  const palette = chunk('PLTE', Buffer.alloc(3));
  assert.deepEqual(
    parsePngHeader(
      png(chunk('IDAT', compressed.subarray(0, 3)), chunk('IDAT', compressed.subarray(3))),
      '分块',
    ),
    { width: 1, height: 1 },
  );
  for (const bytes of [
    png(chunk('IDAT', compressed.subarray(0, -4))),
    png(chunk('IDAT', deflateSync(Buffer.alloc(105)))),
    png(chunk('IDAT', Buffer.concat([compressed, Buffer.alloc(1)]))),
    png(chunk('PLTE', Buffer.alloc(257 * 3)), idat),
    png(palette, palette, idat),
    png(chunk('PLTE', Buffer.alloc(4)), idat),
  ])
    assert.throws(() => parsePngHeader(bytes, '坏图'), { code: 'invalid-png' });
});

test('PNG 完整校验：拒绝仅 IHDR、缺 IEND 与损坏不能解码的图片', async () => {
  await withRoot(async (root) => {
    const valid = makePngBuffer(60, 40, [255, 0, 0]);
    const corrupt = Buffer.from(valid);
    corrupt[50] ^= 0xff;
    const interlaced = Buffer.from(valid);
    interlaced[28] = 1;
    const dupIhdr = Buffer.concat([
      valid.subarray(0, 33),
      valid.subarray(8, 33),
      valid.subarray(33),
    ]);
    const cases = [
      ['only-ihdr', valid.subarray(0, 33)],
      ['no-iend', valid.subarray(0, valid.length - 12)],
      ['corrupt', corrupt],
      ['interlaced', interlaced],
      ['dup-ihdr', dupIhdr],
    ];
    const base = {
      mode: 'pages',
      pages: [1],
      pageSpec: '1',
      range: null,
      dpi: 120,
      backend: 'html',
    };
    for (const [name, bytes] of cases) {
      const { cli } = createHtmlCli(async (call) => {
        const target = flagValue(call.args, '-o');
        await writeFile(target, bytes);
        return { exitCode: 0, data: null, warnings: [], items: [] };
      });
      const task = makeRenderTask({
        format: 'docx',
        workFile: path.join(root, 'doc.docx'),
        cli,
        root,
      });
      const out = path.join(root, 'out', `${name}.png`);
      await assert.rejects(htmlShot(task, base, out), (e) => {
        assert.equal(e.code, 'invalid-png', name);
        assert.match(e.message, /IEND|IHDR|解码|PNG/, name);
        return true;
      });
      await checkedNoDir(out);
      assert.deepEqual(
        (await readdir(path.dirname(out)).catch(() => [])).filter((n) => n.includes('.shot-')),
        [],
        name,
      );
    }

    for (const [name, bytes] of cases) {
      const badIn = path.join(root, `bad-${name}.png`);
      await writeFile(badIn, bytes);
      const out = path.join(root, 'out', `grid-${name}.png`);
      await assert.rejects(grid([{ page: 1, path: badIn }], out), (e) => {
        assert.equal(e.code, 'invalid-png', name);
        return true;
      });
      await checkedNoDir(out);
      assert.deepEqual(
        (await readdir(path.dirname(out)).catch(() => [])).filter((n) => n.includes('.tmp')),
        [],
        name,
      );
    }

    // 合法 PNG 的尾部附加数据不影响解码；体积与像素限制仍由统一校验执行。
    const padded = Buffer.concat([valid, Buffer.alloc(32)]);
    const paddedPath = path.join(root, 'padded.png');
    await writeFile(paddedPath, padded);
    const out = path.join(root, 'out', 'padded-grid.png');
    const size = await grid([{ page: 1, path: paddedPath }], out);
    assert.equal(size.width > 0 && size.height > 0, true);
    assert.equal((await readFile(out)).subarray(0, 8).equals(valid.subarray(0, 8)), true);
  });
});
