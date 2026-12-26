// T16 渲染测试夹具：假 HTML 截图 CLI、假外部进程与 PNG/PDF 样本。
import { EventEmitter } from 'node:events';
import { PassThrough } from 'node:stream';
import { mkdir, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { PNG } from 'pngjs';
import { createFakeCli } from './task.mjs';

export function makePngBuffer(width, height, [r, g, b, a = 255]) {
  const png = new PNG({ width, height });
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      const i = (width * y + x) << 2;
      png.data[i] = r;
      png.data[i + 1] = g;
      png.data[i + 2] = b;
      png.data[i + 3] = a;
    }
  }
  return PNG.sync.write(png);
}

export async function writePng(file, width, height, color) {
  await mkdir(path.dirname(file), { recursive: true });
  await writeFile(file, makePngBuffer(width, height, color));
  return file;
}

export function flagValue(args, flag) {
  const index = args.indexOf(flag);
  return index >= 0 ? args[index + 1] : undefined;
}

export function flagValues(args, flag) {
  const values = [];
  for (let i = 0; i < args.length; i += 1) {
    if (args[i] === flag) values.push(args[i + 1]);
  }
  return values;
}

export function createHtmlCli(handler) {
  const calls = [];
  const cli = createFakeCli();
  cli.handler = async (call) => {
    calls.push({ file: call.file, verb: call.verb, args: [...call.args] });
    if (handler) return handler(call);
    const out = flagValue(call.args, '-o');
    const page = flagValue(call.args, '--page');
    const range = flagValue(call.args, '--range');
    if (out) {
      if (page === '3') await writePng(out, 60, 45, [0, 0, 255]);
      else if (range) await writePng(out, 50, 30, [0, 180, 0]);
      else await writePng(out, 60, 40, [255, 0, 0]);
    }
    return { exitCode: 0, data: null, warnings: [], items: [] };
  };
  return { cli, calls };
}

export function makeRenderTask({ format = 'docx', workFile, internal, cli, root }) {
  const dir = root ?? path.dirname(workFile);
  const source = {
    path: workFile,
    dir,
    name: path.basename(workFile),
    format,
    size: 0,
    sha256: '',
  };
  return {
    taskId: `t16-${format}`,
    sessionId: 'sess-render',
    mode: 'read',
    source,
    binary: { path: 'fake-officecli', version: '1.0.166', asset: 'fake.exe' },
    cli,
    workFile,
    workspaceDir: null,
    internal: internal ?? path.join(dir, '.internal'),
    ledger: {},
    draftHash: '',
    closed: false,
    closing: false,
  };
}

export function createFakeSpawn(handlers = {}) {
  const calls = [];
  const spawn = (command, args, options) => {
    const child = new EventEmitter();
    child.stdout = new PassThrough();
    child.stderr = new PassThrough();
    child.stdin = new PassThrough();
    child.killed = false;
    child.kill = () => {
      if (child.killed) return true;
      child.killed = true;
      setImmediate(() => child.emit('close', null, 'SIGTERM'));
      return true;
    };
    calls.push({ command, args: [...args], options, child });
    const handler = handlers[command] ?? handlers['*'];
    if (!handler) {
      setImmediate(() => child.emit('close', 1, null));
      return child;
    }
    Promise.resolve(handler({ command, args, options, child }))
      .then((res) => {
        if (res === 'hang') return;
        if (res?.stdout) child.stdout.write(res.stdout);
        if (res?.stderr) child.stderr.write(res.stderr);
        child.stdout.end();
        child.stderr.end();
        if (res?.error) {
          setImmediate(() => child.emit('error', res.error));
          return;
        }
        const code = res?.code ?? 0;
        const signal = res?.signal ?? null;
        setImmediate(() => child.emit('close', code, signal));
      })
      .catch((err) => {
        setImmediate(() => child.emit('error', err));
      });
    return child;
  };
  return { spawn, calls };
}

function fakePdfBytes() {
  return Buffer.from('%PDF-1.4\n% fake preview pdf\n%%EOF\n', 'latin1');
}

/** 假 soffice：按 `--outdir` 写出与输入同名的 PDF；可模拟空产物或非 PDF 产物。 */
export function sofficeHandler({ empty = false, garbage = false, code = 0 } = {}) {
  return async ({ args }) => {
    if (code !== 0) return { code, stderr: 'fake soffice failure' };
    const outdir = flagValue(args, '--outdir');
    const input = args[args.length - 1];
    const stem = path.basename(input, path.extname(input));
    const out = path.join(outdir, `${stem}.pdf`);
    if (empty) await writeFile(out, Buffer.alloc(0));
    else if (garbage) await writeFile(out, 'not a pdf');
    else await writeFile(out, fakePdfBytes());
    return { code: 0 };
  };
}

/** 假 pdfinfo：返回固定页数文本或原始 stdout。 */
export function pdfinfoHandler(pagesOrText) {
  return async () => {
    if (typeof pagesOrText === 'string') return { code: 0, stdout: pagesOrText };
    return {
      code: 0,
      stdout: `Title: fake\nPages:       ${pagesOrText}\nPage size: 595 x 842 pts\n`,
    };
  };
}

/** 假 pdftoppm：在输出前缀后加 `.png` 写出图片；可模拟伪 PNG。 */
export function pdftoppmHandler({ garbage = false, code = 0 } = {}) {
  return async ({ args }) => {
    if (code !== 0) return { code, stderr: 'fake pdftoppm failure' };
    const prefix = args[args.length - 1];
    if (garbage) await writeFile(`${prefix}.png`, 'not a png');
    else await writePng(`${prefix}.png`, 40, 30, [200, 120, 40]);
    return { code: 0 };
  };
}
