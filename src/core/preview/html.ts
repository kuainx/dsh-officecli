/**
 * HTML 截图渲染器（设计稿 §7.1、§7.3）：
 * - 只从任务受管工作副本渲染，每次一页或一个 range，显式 `--render html`，禁用 Word COM。
 * - 输出先落到同目录私有临时文件并校验真实 PNG 头、尺寸与像素上限，再原子替换目标文件。
 * - docx range 中的 `@paraId` 按索引映射为序号路径（`/body/p[N]`），未知 paraId 明确拒绝。
 */
import { randomBytes } from 'node:crypto';
import { copyFile, mkdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { abortError, fail } from '../errors.js';
import type { Task } from '../tasks.js';
import { readDocxParaIds } from '../docx/index.js';
import type { PreviewRequest } from './request.js';

const PNG_SIGNATURE = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const MAX_PNG_BYTES = 64 * 1024 * 1024;
const MAX_PNG_DIMENSION = 20_000;
const MAX_PNG_PIXELS = 40_000_000;

export interface PngSize {
  width: number;
  height: number;
}

/** 校验 PNG 签名与 IHDR 头；拒绝零尺寸、过大尺寸、超像素与截断文件。 */
export function parsePngHeader(buffer: Buffer, label: string): PngSize {
  if (!Buffer.isBuffer(buffer) || buffer.length < 33) {
    throw fail('invalid-png', `${label} 不是合法 PNG（文件过短）`);
  }
  if (!buffer.subarray(0, 8).equals(PNG_SIGNATURE)) {
    throw fail('invalid-png', `${label} 的 PNG 签名不匹配`);
  }
  const ihdrLength = buffer.readUInt32BE(8);
  const chunkType = buffer.toString('latin1', 12, 16);
  if (ihdrLength !== 13 || chunkType !== 'IHDR') {
    throw fail('invalid-png', `${label} 缺少合法 IHDR 块`);
  }
  const width = buffer.readUInt32BE(16);
  const height = buffer.readUInt32BE(20);
  if (width < 1 || height < 1 || width > MAX_PNG_DIMENSION || height > MAX_PNG_DIMENSION) {
    throw fail('invalid-png', `${label} 的 PNG 尺寸不合法：${width}×${height}`);
  }
  if (width * height > MAX_PNG_PIXELS) {
    throw fail('invalid-png', `${label} 的 PNG 像素数超过上限（${width}×${height}）`);
  }
  return { width, height };
}

export async function assertPngFile(file: string, label: string): Promise<PngSize> {
  let info: Awaited<ReturnType<typeof stat>>;
  try {
    info = await stat(file);
  } catch {
    throw fail('preview-render-failed', `${label} 未生成 PNG 产物：${file}`);
  }
  if (!info.isFile()) throw fail('preview-render-failed', `${label} 未生成常规 PNG 文件：${file}`);
  if (info.size <= 0) throw fail('invalid-png', `${label} 是空 PNG 文件：${file}`);
  if (info.size > MAX_PNG_BYTES) throw fail('invalid-png', `${label} 体积超过安全上限：${file}`);
  const buffer = await readFile(file);
  return parsePngHeader(buffer, label);
}

/** 先复制到目标目录临时文件，再替换目标，避免半成品占据最终路径。 */
export async function publishFile(src: string, out: string): Promise<void> {
  const absOut = path.resolve(out);
  const dir = path.dirname(absOut);
  await mkdir(dir, { recursive: true });
  const tmp = path.join(dir, `.publish-${process.pid}-${randomBytes(6).toString('hex')}.tmp`);
  try {
    await copyFile(src, tmp);
    await rm(absOut, { force: true });
    await rename(tmp, absOut);
  } catch (err) {
    await rm(tmp, { force: true }).catch(() => undefined);
    throw fail(
      'preview-render-failed',
      `无法写入预览产物：${absOut}（${err instanceof Error ? err.message : String(err)}）`,
    );
  }
}

export async function writeFileAtomic(out: string, data: Buffer | string): Promise<void> {
  const absOut = path.resolve(out);
  const dir = path.dirname(absOut);
  await mkdir(dir, { recursive: true });
  const tmp = path.join(dir, `.write-${process.pid}-${randomBytes(6).toString('hex')}.tmp`);
  try {
    await writeFile(tmp, data, { flag: 'wx' });
    await rm(absOut, { force: true });
    await rename(tmp, absOut);
  } catch (err) {
    await rm(tmp, { force: true }).catch(() => undefined);
    throw fail(
      'preview-render-failed',
      `无法原子写入预览产物：${absOut}（${err instanceof Error ? err.message : String(err)}）`,
    );
  }
}

function taskFormat(t: Task): string {
  const raw = typeof t.source?.format === 'string' ? t.source.format : '';
  return raw.trim().toLowerCase().replace(/^\./, '');
}

async function resolveHtmlRange(t: Task, range: string): Promise<string> {
  if (taskFormat(t) !== 'docx' || !range.includes('[@paraId=')) return range;
  const match = /^(.*\/)p\[@paraId=([^\]]+)\](.*)$/i.exec(range);
  const paraIds = await readDocxParaIds(t.workFile);
  if (!match) {
    throw fail('path-not-found', `range 中 @paraId 路径格式无法映射：${range}`);
  }
  const key = (match[2] ?? '').trim().toLowerCase();
  const mapped = paraIds[key];
  if (!mapped) {
    throw fail(
      'path-not-found',
      `range 中 @paraId 无法映射到段落序号：${range}`,
      '请先读取真实段落路径，或改用 /body/p[N] 序号路径',
    );
  }
  return `${mapped}${match[3] ?? ''}`;
}

export async function htmlShot(
  t: Task,
  req: PreviewRequest,
  out: string,
  signal?: AbortSignal,
): Promise<void> {
  if (signal?.aborted) throw abortError('预览渲染已取消');
  if (typeof out !== 'string' || out.trim() === '') {
    throw fail('invalid-argument', 'htmlShot 需要非空输出路径');
  }
  let shotArgs: string[];
  if (req.mode === 'range') {
    const rawRange = typeof req.range === 'string' ? req.range.trim() : '';
    if (rawRange === '') throw fail('invalid-argument', 'mode:"range" 需要非空 range 路径');
    const range = await resolveHtmlRange(t, rawRange);
    if (signal?.aborted) throw abortError('预览渲染已取消');
    if (range.startsWith('-')) throw fail('invalid-argument', `非法 range 路径：${rawRange}`);
    shotArgs = ['screenshot', '--render', 'html', '--range', range];
  } else {
    if (!Array.isArray(req.pages) || req.pages.length !== 1) {
      throw fail('invalid-argument', 'HTML 截图每次只接受单页或一个 range');
    }
    const page = req.pages[0];
    if (typeof page !== 'number' || !Number.isSafeInteger(page) || page < 1) {
      throw fail('invalid-argument', `非法页码：${JSON.stringify(page)}`);
    }
    shotArgs = ['screenshot', '--render', 'html', '--page', String(page)];
  }
  if (signal?.aborted) throw abortError('预览渲染已取消');

  const absOut = path.resolve(out);
  const dir = path.dirname(absOut);
  await mkdir(dir, { recursive: true });
  const tmpOut = path.join(dir, `.shot-${process.pid}-${randomBytes(6).toString('hex')}.png`);
  try {
    const args = [...shotArgs, '-o', tmpOut];
    const res = await t.cli.runCommand(t.workFile, 'view', args, signal);
    if (signal?.aborted) throw abortError('预览渲染已取消');
    if (res.exitCode !== 0) {
      const detail = res.warnings?.[0]?.message ? `：${res.warnings[0].message}` : '';
      throw fail('preview-render-failed', `HTML 截图失败（退出码 ${res.exitCode}）${detail}`);
    }
    await assertPngFile(tmpOut, 'HTML 截图输出');
    if (signal?.aborted) throw abortError('预览渲染已取消');
    await rm(absOut, { force: true });
    await rename(tmpOut, absOut);
  } finally {
    await rm(tmpOut, { force: true }).catch(() => undefined);
  }
}
