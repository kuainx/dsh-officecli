/**
 * 本地 PDF 渲染与联系表（设计稿 §7.1–§7.3）：
 * - LibreOffice 导出 PDF：独占临时 profile（file URI）与唯一输出目录，失败/超时/空产物均报错并只清理本次目录。
 * - Poppler `pdfinfo` 显式取总页数，`pdftoppm` 精确栅格化指定页；不猜测 PDF 页数、不遗留半成品。
 * - 联系表使用 pngjs 逐页缩放合成并标注原页号，限制单次 36 页与输出像素上限。
 */
import { spawn as nodeSpawn } from 'node:child_process';
import type { ChildProcess, SpawnOptions } from 'node:child_process';
import { randomBytes } from 'node:crypto';
import { constants as fsConstants } from 'node:fs';
import {
  access,
  mkdir,
  mkdtemp,
  open,
  readdir,
  readFile,
  rename,
  rm,
  stat,
} from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { PNG } from 'pngjs';
import { fail } from '../errors.js';
import type { Task } from '../tasks.js';
import { MAX_GRID_PAGES_PER_CALL, MAX_PREVIEW_DPI, MIN_PREVIEW_DPI } from './request.js';
import { assertPngFile, parsePngHeader, publishFile, writeFileAtomic } from './html.js';

export interface PageImage {
  page: number;
  path: string;
}

export interface PreviewToolPaths {
  soffice?: string;
  pdfinfo?: string;
  pdftoppm?: string;
}

export interface RenderDeps {
  spawn?: typeof nodeSpawn;
  env?: NodeJS.ProcessEnv;
  toolPath?: PreviewToolPaths;
  timeoutMs?: number;
  signal?: AbortSignal;
}

export const MAX_GRID_PIXELS = 16_000_000;

const GRID_MAX_CELL_WIDTH = 320;
const GRID_MAX_CELL_HEIGHT = 480;
const GRID_LABEL_SCALE = 2;
const GRID_LABEL_HEIGHT = 7 * GRID_LABEL_SCALE;
const GRID_LABEL_AREA = GRID_LABEL_HEIGHT + 8;
const MAX_PROCESS_OUTPUT = 4 * 1024 * 1024;
const DEFAULT_PROCESS_TIMEOUT_MS = 60_000;

const DIGIT_FONT: Readonly<Record<string, readonly string[]>> = {
  '0': ['01110', '10001', '10011', '10101', '11001', '10001', '01110'],
  '1': ['00100', '01100', '00100', '00100', '00100', '00100', '01110'],
  '2': ['01110', '10001', '00001', '00010', '00100', '01000', '11111'],
  '3': ['11110', '00001', '00001', '01110', '00001', '00001', '11110'],
  '4': ['00010', '00110', '01010', '10010', '11111', '00010', '00010'],
  '5': ['11111', '10000', '11110', '00001', '00001', '10001', '01110'],
  '6': ['00110', '01000', '10000', '11110', '10001', '10001', '01110'],
  '7': ['11111', '00001', '00010', '00100', '01000', '01000', '01000'],
  '8': ['01110', '10001', '10001', '01110', '10001', '10001', '01110'],
  '9': ['01110', '10001', '10001', '01111', '00001', '00010', '01100'],
};

function envPathValue(env: NodeJS.ProcessEnv): string {
  for (const key of Object.keys(env)) {
    if (key.toUpperCase() === 'PATH') return env[key] ?? '';
  }
  return '';
}

async function isExecutableFile(file: string): Promise<boolean> {
  try {
    const info = await stat(file);
    if (!info.isFile()) return false;
    if (process.platform !== 'win32') await access(file, fsConstants.X_OK);
    return true;
  } catch {
    return false;
  }
}

function knownToolPaths(name: string, env: NodeJS.ProcessEnv): string[] {
  if (name !== 'soffice') return [];
  if (process.platform === 'win32') {
    const roots = [env.ProgramFiles, env['ProgramFiles(x86)']].filter(
      (v): v is string => typeof v === 'string' && v.trim() !== '',
    );
    return roots.map((root) => path.join(root, 'LibreOffice', 'program', 'soffice.exe'));
  }
  if (process.platform === 'darwin')
    return ['/Applications/LibreOffice.app/Contents/MacOS/soffice'];
  return [];
}

export async function findPreviewTool(
  name: string,
  env: NodeJS.ProcessEnv = process.env,
): Promise<string | null> {
  if (typeof name !== 'string' || name.trim() === '') return null;
  const dirs = envPathValue(env)
    .split(path.delimiter)
    .map((entry) => entry.trim().replace(/^"(.*)"$/, '$1'))
    .filter((entry) => entry !== '');
  const suffixes = process.platform === 'win32' ? ['.exe', '.com'] : [''];
  const tried = new Set<string>();
  const accept = async (candidate: string): Promise<string | null> => {
    const abs = path.resolve(candidate);
    const key = process.platform === 'win32' ? abs.toLowerCase() : abs;
    if (tried.has(key)) return null;
    tried.add(key);
    return (await isExecutableFile(abs)) ? abs : null;
  };
  for (const dir of dirs) {
    for (const suffix of suffixes) {
      const found = await accept(path.join(dir, `${name}${suffix}`));
      if (found) return found;
    }
  }
  for (const known of knownToolPaths(name, env)) {
    const found = await accept(known);
    if (found) return found;
  }
  return null;
}

async function resolveTool(
  name: 'soffice' | 'pdfinfo' | 'pdftoppm',
  deps: RenderDeps,
): Promise<string> {
  const explicit = deps.toolPath?.[name];
  if (typeof explicit === 'string' && explicit.trim() !== '') return explicit;
  const found = await findPreviewTool(name, deps.env ?? process.env);
  if (!found) {
    throw fail(
      'preview-tool-missing',
      `未找到 ${name} 可执行文件（缺少本地预览依赖）；请安装对应工具并加入 PATH`,
      `缺少预览依赖：${name}`,
    );
  }
  return found;
}

interface ProcessOutput {
  stdout: string;
  stderr: string;
}

function runProcess(
  tool: string,
  args: string[],
  deps: RenderDeps,
  label: string,
  defaultTimeoutMs: number = DEFAULT_PROCESS_TIMEOUT_MS,
): Promise<ProcessOutput> {
  return new Promise((resolve, reject) => {
    const spawnImpl = deps.spawn ?? nodeSpawn;
    const timeoutMs = deps.timeoutMs ?? defaultTimeoutMs;
    if (typeof timeoutMs !== 'number' || !Number.isFinite(timeoutMs) || timeoutMs <= 0) {
      reject(fail('invalid-argument', `timeoutMs 必须是正数：${JSON.stringify(timeoutMs)}`));
      return;
    }
    if (deps.signal?.aborted) {
      const err = fail('aborted', '预览渲染已取消');
      err.name = 'AbortError';
      reject(err);
      return;
    }

    let settled = false;
    let timer: ReturnType<typeof setTimeout> | undefined;
    let child: ChildProcess | undefined;
    const outChunks: Buffer[] = [];
    const errChunks: Buffer[] = [];
    let outBytes = 0;
    let errBytes = 0;

    const killChild = () => {
      try {
        child?.kill();
      } catch {
        // ignore
      }
    };
    const cleanup = () => {
      if (timer) clearTimeout(timer);
      deps.signal?.removeEventListener('abort', onAbort);
    };
    const finishOk = (value: ProcessOutput) => {
      if (settled) return;
      settled = true;
      cleanup();
      resolve(value);
    };
    const finishErr = (err: Error) => {
      if (settled) return;
      settled = true;
      cleanup();
      reject(err);
    };
    const onAbort = () => {
      killChild();
      const err = fail('aborted', '预览渲染已取消');
      err.name = 'AbortError';
      finishErr(err);
    };

    const options: SpawnOptions = {
      shell: false,
      windowsHide: true,
      stdio: ['ignore', 'pipe', 'pipe'],
      env: deps.env ?? process.env,
    };
    try {
      child = spawnImpl(tool, args, options);
    } catch (err) {
      finishErr(
        fail(
          'preview-render-failed',
          `无法启动 ${label}：${err instanceof Error ? err.message : String(err)}`,
        ),
      );
      return;
    }
    deps.signal?.addEventListener('abort', onAbort, { once: true });
    timer = setTimeout(() => {
      killChild();
      finishErr(fail('preview-timeout', `${label} 超时（${timeoutMs}ms）`));
    }, timeoutMs);

    child.stdout?.on('data', (chunk: Buffer | string) => {
      if (settled) return;
      const b = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
      outBytes += b.length;
      if (outBytes > MAX_PROCESS_OUTPUT) {
        killChild();
        finishErr(fail('preview-render-failed', `${label} 标准输出超过安全上限`));
        return;
      }
      outChunks.push(b);
    });
    child.stderr?.on('data', (chunk: Buffer | string) => {
      if (settled) return;
      const b = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
      errBytes += b.length;
      if (errBytes > MAX_PROCESS_OUTPUT) {
        killChild();
        finishErr(fail('preview-render-failed', `${label} 错误输出超过安全上限`));
        return;
      }
      errChunks.push(b);
    });
    child.on('error', (err: NodeJS.ErrnoException) => {
      const code = err.code === 'ENOENT' ? 'preview-tool-missing' : 'preview-render-failed';
      finishErr(fail(code, `无法启动 ${label}：${err.message}`));
    });
    child.on('close', (code, signal) => {
      if (settled) return;
      const stdout = Buffer.concat(outChunks).toString('utf8');
      const stderr = Buffer.concat(errChunks).toString('utf8');
      if (code === 0) {
        finishOk({ stdout, stderr });
        return;
      }
      const detail = (stderr.trim() || stdout.trim()).slice(0, 300);
      finishErr(
        fail(
          'preview-render-failed',
          `${label} 失败（退出码 ${code ?? 'null'}${signal ? `，信号 ${signal}` : ''}）${detail ? `：${detail}` : ''}`,
        ),
      );
    });
  });
}

async function makeTempDir(prefix: string): Promise<string> {
  try {
    return await mkdtemp(path.join(os.tmpdir(), prefix));
  } catch (err) {
    throw fail(
      'preview-render-failed',
      `无法创建预览临时目录：${err instanceof Error ? err.message : String(err)}`,
    );
  }
}

async function assertReadablePdf(pdf: string): Promise<void> {
  if (typeof pdf !== 'string' || pdf.trim() === '') {
    throw fail('invalid-pdf', 'PDF 路径必须是非空字符串');
  }
  let info: Awaited<ReturnType<typeof stat>>;
  try {
    info = await stat(pdf);
  } catch {
    throw fail('invalid-pdf', `无法读取 PDF 文件：${pdf}`);
  }
  if (!info.isFile()) throw fail('invalid-pdf', `PDF 路径不是常规文件：${pdf}`);
  if (info.size < 5) throw fail('invalid-pdf', `PDF 文件为空或不完整：${pdf}`);
  const fh = await open(pdf, 'r');
  try {
    const buf = Buffer.alloc(5);
    const { bytesRead } = await fh.read(buf, 0, 5, 0);
    if (bytesRead < 5 || buf.toString('latin1') !== '%PDF-') {
      throw fail('invalid-pdf', `不是合法 PDF 文件（缺少 %PDF- 头）：${pdf}`);
    }
  } finally {
    await fh.close();
  }
}

async function assertGeneratedPdf(file: string, label: string): Promise<void> {
  let info: Awaited<ReturnType<typeof stat>>;
  try {
    info = await stat(file);
  } catch {
    throw fail('preview-render-failed', `${label} 未生成输出文件：${file}`);
  }
  if (!info.isFile() || info.size === 0) {
    throw fail('preview-render-failed', `${label} 输出为空或不是常规文件：${file}`);
  }
  const fh = await open(file, 'r');
  try {
    const buf = Buffer.alloc(5);
    const { bytesRead } = await fh.read(buf, 0, 5, 0);
    if (bytesRead < 5 || buf.toString('latin1') !== '%PDF-') {
      throw fail('preview-render-failed', `${label} 输出不是合法 PDF 文件：${file}`);
    }
  } finally {
    await fh.close();
  }
}

export async function librePdf(t: Task, out: string, deps: RenderDeps = {}): Promise<void> {
  if (typeof out !== 'string' || out.trim() === '') {
    throw fail('invalid-argument', 'librePdf 需要非空输出路径');
  }
  const tool = await resolveTool('soffice', deps);
  const profileDir = await makeTempDir('dsh-officecli-lo-profile-');
  let outDir = '';
  try {
    outDir = await makeTempDir('dsh-officecli-lo-out-');
    const args = [
      `-env:UserInstallation=${pathToFileURL(profileDir).href}`,
      '--headless',
      '--nologo',
      '--nofirststartwizard',
      '--norestore',
      '--convert-to',
      'pdf',
      '--outdir',
      outDir,
      t.workFile,
    ];
    await runProcess(tool, args, deps, 'LibreOffice 导出 PDF');
    const stem = path.basename(t.workFile, path.extname(t.workFile));
    const expected = path.join(outDir, `${stem}.pdf`);
    await assertGeneratedPdf(expected, 'LibreOffice 导出 PDF');
    await publishFile(expected, out);
  } finally {
    await rm(profileDir, { recursive: true, force: true }).catch(() => undefined);
    if (outDir) await rm(outDir, { recursive: true, force: true }).catch(() => undefined);
  }
}

export async function pageCount(pdf: string, deps: RenderDeps = {}): Promise<number> {
  await assertReadablePdf(pdf);
  const tool = await resolveTool('pdfinfo', deps);
  const res = await runProcess(tool, [pdf], deps, 'pdfinfo 读取页数', 30_000);
  const match = /^Pages:\s+(\d+)\s*$/m.exec(res.stdout);
  if (!match) {
    throw fail('invalid-pdf', `无法从 pdfinfo 输出解析总页数：${pdf}`);
  }
  const pages = Number(match[1]);
  if (!Number.isSafeInteger(pages) || pages < 1) {
    throw fail('invalid-pdf', `PDF 没有任何页面：${pdf}`);
  }
  return pages;
}

async function removeOwnRasterFiles(dir: string, base: string): Promise<void> {
  try {
    const names = await readdir(dir);
    for (const name of names) {
      if (name === base || name.startsWith(base)) {
        await rm(path.join(dir, name), { force: true }).catch(() => undefined);
      }
    }
  } catch {
    // ignore cleanup failures
  }
}

export async function raster(
  pdf: string,
  page: number,
  dpi: number,
  out: string,
  deps: RenderDeps = {},
): Promise<void> {
  if (typeof out !== 'string' || out.trim() === '') {
    throw fail('invalid-argument', 'raster 需要非空输出路径');
  }
  if (typeof page !== 'number' || !Number.isSafeInteger(page) || page < 1) {
    throw fail('invalid-argument', `page 必须是正整数：${JSON.stringify(page)}`);
  }
  if (
    typeof dpi !== 'number' ||
    !Number.isFinite(dpi) ||
    dpi < MIN_PREVIEW_DPI ||
    dpi > MAX_PREVIEW_DPI
  ) {
    throw fail(
      'invalid-argument',
      `dpi 必须是 ${MIN_PREVIEW_DPI}–${MAX_PREVIEW_DPI} 之间的数字：${JSON.stringify(dpi)}`,
    );
  }
  await assertReadablePdf(pdf);
  const tool = await resolveTool('pdftoppm', deps);
  const absOut = path.resolve(out);
  const dir = path.dirname(absOut);
  await mkdir(dir, { recursive: true });
  const base = `.raster-${process.pid}-${randomBytes(6).toString('hex')}`;
  const prefix = path.join(dir, base);
  const expected = `${prefix}.png`;
  try {
    const args = [
      '-f',
      String(page),
      '-l',
      String(page),
      '-singlefile',
      '-png',
      '-r',
      String(dpi),
      pdf,
      prefix,
    ];
    await runProcess(tool, args, deps, `pdftoppm 栅格化第 ${page} 页`);
    await assertPngFile(expected, 'PDF 栅格化输出');
    await rm(absOut, { force: true });
    await rename(expected, absOut);
  } finally {
    await removeOwnRasterFiles(dir, base);
  }
}

function labelWidth(page: number): number {
  const text = String(page);
  return text.length * 5 * GRID_LABEL_SCALE + Math.max(0, text.length - 1) * GRID_LABEL_SCALE;
}

function fillRect(
  png: PNG,
  x: number,
  y: number,
  w: number,
  h: number,
  rgba: readonly [number, number, number, number],
): void {
  const x0 = Math.max(0, x);
  const y0 = Math.max(0, y);
  const x1 = Math.min(png.width, x + w);
  const y1 = Math.min(png.height, y + h);
  for (let py = y0; py < y1; py += 1) {
    for (let px = x0; px < x1; px += 1) {
      const i = (py * png.width + px) * 4;
      png.data[i] = rgba[0];
      png.data[i + 1] = rgba[1];
      png.data[i + 2] = rgba[2];
      png.data[i + 3] = rgba[3];
    }
  }
}

function drawPageLabel(png: PNG, page: number, x0: number, y0: number): void {
  let cursor = x0;
  for (const ch of String(page)) {
    const rows = DIGIT_FONT[ch] ?? [];
    for (let ry = 0; ry < rows.length; ry += 1) {
      const row = rows[ry] ?? '';
      for (let rx = 0; rx < row.length; rx += 1) {
        if (row[rx] !== '1') continue;
        fillRect(
          png,
          cursor + rx * GRID_LABEL_SCALE,
          y0 + ry * GRID_LABEL_SCALE,
          GRID_LABEL_SCALE,
          GRID_LABEL_SCALE,
          [0, 0, 0, 255],
        );
      }
    }
    cursor += 5 * GRID_LABEL_SCALE + GRID_LABEL_SCALE;
  }
}

interface GridCell {
  page: number;
  width: number;
  height: number;
  pixels: Uint8Array;
  labelWidth: number;
}

async function decodeGridCell(file: string, page: number): Promise<GridCell> {
  const label = `联系表第 ${page} 页图片`;
  let info: Awaited<ReturnType<typeof stat>>;
  try {
    info = await stat(file);
  } catch {
    throw fail('preview-render-failed', `${label} 不存在：${file}`);
  }
  if (!info.isFile()) throw fail('preview-render-failed', `${label} 不是常规文件：${file}`);
  if (info.size <= 0) throw fail('invalid-png', `${label} 是空文件：${file}`);
  if (info.size > 64 * 1024 * 1024) throw fail('invalid-png', `${label} 超过体积上限：${file}`);
  const buffer = await readFile(file);
  const header = parsePngHeader(buffer, label);
  let decoded: PNG;
  try {
    decoded = PNG.sync.read(buffer);
  } catch (err) {
    throw fail(
      'invalid-png',
      `${label} PNG 解码失败：${err instanceof Error ? err.message : String(err)}`,
    );
  }
  if (decoded.width !== header.width || decoded.height !== header.height) {
    throw fail('invalid-png', `${label} PNG 尺寸与 IHDR 不一致`);
  }
  const scale = Math.min(
    1,
    GRID_MAX_CELL_WIDTH / header.width,
    GRID_MAX_CELL_HEIGHT / header.height,
  );
  const width = Math.max(1, Math.round(header.width * scale));
  const height = Math.max(1, Math.round(header.height * scale));
  const pixels = new Uint8Array(width * height * 4);
  const src = decoded.data;
  for (let y = 0; y < height; y += 1) {
    const sy = Math.min(header.height - 1, Math.floor((y * header.height) / height));
    for (let x = 0; x < width; x += 1) {
      const sx = Math.min(header.width - 1, Math.floor((x * header.width) / width));
      const s = (sy * header.width + sx) * 4;
      const d = (y * width + x) * 4;
      pixels[d] = src[s] ?? 0;
      pixels[d + 1] = src[s + 1] ?? 0;
      pixels[d + 2] = src[s + 2] ?? 0;
      pixels[d + 3] = src[s + 3] ?? 255;
    }
  }
  return { page, width, height, pixels, labelWidth: labelWidth(page) };
}

export async function grid(images: PageImage[], out: string): Promise<void> {
  if (!Array.isArray(images) || images.length === 0) {
    throw fail('invalid-argument', '联系表至少需要 1 页图片');
  }
  if (images.length > MAX_GRID_PAGES_PER_CALL) {
    throw fail(
      'preview-page-limit',
      `联系表单次最多 ${MAX_GRID_PAGES_PER_CALL} 页（当前 ${images.length} 页），请分批生成`,
      '请缩小页段或分批请求联系表',
    );
  }
  if (typeof out !== 'string' || out.trim() === '') {
    throw fail('invalid-argument', 'grid 需要非空输出路径');
  }
  const seen = new Set<number>();
  const cells: GridCell[] = [];
  for (let idx = 0; idx < images.length; idx += 1) {
    const item = images[idx];
    if (!item || typeof item !== 'object') {
      throw fail('invalid-argument', `images[${idx}] 必须是对象`);
    }
    const { page, path: file } = item;
    if (typeof page !== 'number' || !Number.isSafeInteger(page) || page < 1) {
      throw fail('invalid-argument', `images[${idx}].page 必须是正整数：${JSON.stringify(page)}`);
    }
    if (seen.has(page)) throw fail('invalid-argument', `联系表页码重复：${page}`);
    seen.add(page);
    if (typeof file !== 'string' || file.trim() === '') {
      throw fail('invalid-argument', `images[${idx}].path 必须是非空路径`);
    }
    cells.push(await decodeGridCell(file, page));
  }

  const n = cells.length;
  const cols = Math.ceil(Math.sqrt(n));
  const rows = Math.ceil(n / cols);
  const pad = 6;
  const gap = 8;
  const innerX = 4;
  const maxThumbW = cells.reduce((m, c) => Math.max(m, c.width), 0);
  const maxThumbH = cells.reduce((m, c) => Math.max(m, c.height), 0);
  const maxLabelW = cells.reduce((m, c) => Math.max(m, c.labelWidth), 0);
  const cellW = Math.max(maxThumbW, maxLabelW) + innerX * 2;
  const cellH = GRID_LABEL_AREA + maxThumbH + 6;
  const width = pad * 2 + cols * cellW + (cols - 1) * gap;
  const height = pad * 2 + rows * cellH + (rows - 1) * gap;
  const pixels = width * height;
  if (!Number.isSafeInteger(pixels) || pixels > MAX_GRID_PIXELS) {
    throw fail(
      'preview-too-large',
      `联系表输出像素超过上限（${width}×${height} > ${MAX_GRID_PIXELS}）`,
      '请减少联系表页数或分批生成',
    );
  }

  const canvas = new PNG({ width, height });
  for (let i = 0; i < canvas.data.length; i += 4) {
    canvas.data[i] = 238;
    canvas.data[i + 1] = 240;
    canvas.data[i + 2] = 244;
    canvas.data[i + 3] = 255;
  }

  for (let idx = 0; idx < n; idx += 1) {
    const cell = cells[idx];
    if (!cell) continue;
    const col = idx % cols;
    const row = Math.floor(idx / cols);
    const cellX = pad + col * (cellW + gap);
    const cellY = pad + row * (cellH + gap);
    fillRect(canvas, cellX, cellY, cellW, cellH, [255, 255, 255, 255]);
    drawPageLabel(canvas, cell.page, cellX + innerX, cellY + 4);
    const imgX = cellX + Math.floor((cellW - cell.width) / 2);
    const imgY = cellY + GRID_LABEL_AREA + Math.floor((maxThumbH - cell.height) / 2);
    for (let y = 0; y < cell.height; y += 1) {
      for (let x = 0; x < cell.width; x += 1) {
        const s = (y * cell.width + x) * 4;
        const d = ((imgY + y) * width + imgX + x) * 4;
        canvas.data[d] = cell.pixels[s] ?? 0;
        canvas.data[d + 1] = cell.pixels[s + 1] ?? 0;
        canvas.data[d + 2] = cell.pixels[s + 2] ?? 0;
        canvas.data[d + 3] = cell.pixels[s + 3] ?? 255;
      }
    }
  }

  const bytes = PNG.sync.write(canvas);
  const check = parsePngHeader(bytes, '联系表输出');
  if (check.width !== width || check.height !== height) {
    throw fail('invalid-png', '联系表输出尺寸校验失败');
  }
  await writeFileAtomic(out, bytes);
}
