/**
 * HTML 截图渲染器（设计稿 §7.1、§7.3）：
 * - 只从任务受管工作副本渲染，每次一页或一个 range，显式 `--render html`，禁用 Word COM。
 * - 输出先落到同目录私有临时文件并校验真实 PNG 头、尺寸与像素上限，再原子替换目标文件。
 * - docx range 中的 `@paraId` 按索引映射为序号路径（`/body/p[N]`），未知 paraId 明确拒绝。
 */
import { randomBytes } from 'node:crypto';
import { copyFile, mkdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { crc32, inflateSync } from 'node:zlib';
import { PNG } from 'pngjs';
import { abortError, fail } from '../errors.js';
import { sha256Bytes } from '../hash.js';
import { normalizeFormat } from '../paths.js';
import type { Task } from '../tasks.js';
import { readDocxParaIds } from '../docx/index.js';
import type { PreviewRequest } from './request.js';

const PNG_SIGNATURE = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
export const MAX_PNG_BYTES = 64 * 1024 * 1024;
const MAX_PNG_DIMENSION = 20_000;
const MAX_PNG_PIXELS = 40_000_000;
const MAX_VERIFIED_PNG = 64;

/** 已完整校验并解码过的 PNG 摘要 -> 尺寸；避免同一内容在缓存/工具/联系表间反复解码。 */
const verifiedPngDigests = new Map<string, PngSize>();

export interface PngSize {
  width: number;
  height: number;
}

function invalidPng(label: string, detail: string): Error {
  return fail('invalid-png', `${label} ${detail}`);
}

/** 仅校验 PNG 签名、IHDR 头与尺寸/体积上限；不扫描后续块也不解码。 */
export function inspectPngHeader(buffer: Buffer, label: string): PngSize {
  if (!Buffer.isBuffer(buffer) || buffer.length < 33) {
    throw invalidPng(label, '不是合法 PNG（文件过短）');
  }
  if (buffer.length > MAX_PNG_BYTES) {
    throw invalidPng(label, `体积超过安全上限（${buffer.length} 字节）`);
  }
  if (!buffer.subarray(0, 8).equals(PNG_SIGNATURE)) {
    throw invalidPng(label, '的 PNG 签名不匹配');
  }
  const ihdrLength = buffer.readUInt32BE(8);
  const chunkType = buffer.toString('latin1', 12, 16);
  if (ihdrLength !== 13 || chunkType !== 'IHDR') {
    throw invalidPng(label, '缺少合法 IHDR 块');
  }
  const width = buffer.readUInt32BE(16);
  const height = buffer.readUInt32BE(20);
  if (width < 1 || height < 1 || width > MAX_PNG_DIMENSION || height > MAX_PNG_DIMENSION) {
    throw invalidPng(label, `的 PNG 尺寸不合法：${width}×${height}`);
  }
  if (width * height > MAX_PNG_PIXELS) {
    throw invalidPng(label, `的 PNG 像素数超过上限（${width}×${height}）`);
  }
  // pngjs 的交错（Adam7）分支使用无解压上限的 zlib.inflateSync，预览场景统一拒绝交错编码。
  if (buffer.readUInt8(28) !== 0) {
    throw invalidPng(label, '使用不受支持的交错（Adam7）PNG 编码');
  }
  return { width, height };
}

/** pngjs 读够预期像素就可能停止解压，需另验 zlib 流尾、校验和与精确行长度。 */
function verifyPngStream(buffer: Buffer, label: string, size: PngSize): number {
  const depth = buffer.readUInt8(24);
  const color = buffer.readUInt8(25);
  const channels = [1, 0, 3, 1, 2, 0, 4][color];
  if (
    !channels ||
    ![1, 2, 4, 8, 16].includes(depth) ||
    (channels > 1 && depth < 8) ||
    (color === 3 && depth === 16) ||
    buffer[26] !== 0 ||
    buffer[27] !== 0
  ) {
    throw invalidPng(label, '的 PNG 颜色、位深或压缩参数非法');
  }
  const expected = (1 + Math.ceil((size.width * channels * depth) / 8)) * size.height;
  if (expected > 160 * 1024 * 1024) throw invalidPng(label, '的 PNG 解压体积超限');
  const data: Buffer[] = [];
  let offset = 8,
    count = 0,
    paletteSize = 0;
  let dataEnded = false;
  while (offset + 12 <= buffer.length) {
    if (++count > 16384) throw invalidPng(label, '的 PNG 块数量超限');
    const length = buffer.readUInt32BE(offset);
    const type = buffer.toString('latin1', offset + 4, offset + 8);
    if (!/^[A-Za-z]{4}$/.test(type)) {
      throw invalidPng(label, `含非法 PNG 块类型：${JSON.stringify(type)}`);
    }
    const next = offset + 12 + length;
    if (next > buffer.length) throw invalidPng(label, '的 PNG 数据块被截断');
    if (crc32(buffer.subarray(offset + 4, next - 4)) !== buffer.readUInt32BE(next - 4)) {
      throw invalidPng(label, `的 PNG ${type} 块校验失败`);
    }
    if (type === 'IHDR' && offset !== 8) throw invalidPng(label, '含重复 IHDR 块');
    if (data.length && type !== 'IDAT') dataEnded = true;
    if (type === 'PLTE') {
      if (
        paletteSize ||
        data.length ||
        color === 0 ||
        color === 4 ||
        !length ||
        length % 3 ||
        length > 768 ||
        (color === 3 && length / 3 > 2 ** depth)
      ) {
        throw invalidPng(label, '的 PNG 调色板非法');
      }
      paletteSize = length / 3;
    } else if (type === 'IDAT') {
      if (dataEnded || (color === 3 && !paletteSize))
        throw invalidPng(label, '的 PNG 数据块顺序非法');
      data.push(buffer.subarray(offset + 8, next - 4));
    } else if (type === 'IEND') {
      if (length !== 0) throw invalidPng(label, '的 IEND 块长度非法');
      const input = Buffer.concat(data);
      // Node 的 info:true 返回引擎及结果，@types/node 22 只声明了默认的 Buffer 返回值。
      const result = inflateSync(input, { info: true, maxOutputLength: expected }) as unknown as {
        buffer: Buffer;
        engine: { bytesWritten: number };
      };
      if (result.engine.bytesWritten !== input.length || result.buffer.length !== expected) {
        throw invalidPng(label, '的 PNG 压缩流长度或扫描行大小不符');
      }
      return next;
    }
    offset = next;
  }
  throw invalidPng(label, '缺少 IEND 结束块（文件不完整）');
}

function rememberVerifiedPng(digest: string, size: PngSize): void {
  verifiedPngDigests.delete(digest);
  verifiedPngDigests.set(digest, size);
  while (verifiedPngDigests.size > MAX_VERIFIED_PNG) {
    const oldest = verifiedPngDigests.keys().next().value;
    if (oldest === undefined) break;
    verifiedPngDigests.delete(oldest);
  }
}

function decodePngBytes(buffer: Buffer, label: string, size: PngSize): PNG {
  let decoded: PNG;
  try {
    const end = verifyPngStream(buffer, label, size);
    decoded = PNG.sync.read(buffer.subarray(0, end));
  } catch (err) {
    throw invalidPng(
      label,
      `的 PNG 解码失败（文件损坏或不完整）：${err instanceof Error ? err.message : String(err)}`,
    );
  }
  if (decoded.width !== size.width || decoded.height !== size.height) {
    throw invalidPng(label, '的 PNG 尺寸与 IHDR 不一致');
  }
  if (!decoded.data || decoded.data.length !== size.width * size.height * 4) {
    throw invalidPng(label, '的 PNG 解码像素数据不完整');
  }
  return decoded;
}

/**
 * 完整校验 PNG：签名、IHDR、块结构与 IEND，并用 pngjs 实际解码；拒绝仅 IHDR、
 * 缺少 IEND 或损坏不能解码的图片。已校验过的相同内容按摘要复用结论，避免反复解码。
 */
export function parsePngHeader(buffer: Buffer, label: string, expectedSha256?: string): PngSize {
  const size = inspectPngHeader(buffer, label);
  // 摘要始终由缓冲区现算；expectedSha256 只用于比对，绝不用作已验缓存键。
  const digest = sha256Bytes(buffer);
  if (expectedSha256 !== undefined && digest !== expectedSha256.toLowerCase()) {
    throw invalidPng(label, '的内容摘要与缓存元数据不符');
  }
  const known = verifiedPngDigests.get(digest);
  if (known && known.width === size.width && known.height === size.height) return size;
  decodePngBytes(buffer, label, size);
  rememberVerifiedPng(digest, size);
  return size;
}

/** 完整校验并解码 PNG，供联系表等需要像素数据的调用方一次完成，避免重复解码。 */
export function decodePngBuffer(buffer: Buffer, label: string): PNG {
  const size = inspectPngHeader(buffer, label);
  const digest = sha256Bytes(buffer);
  const decoded = decodePngBytes(buffer, label, size);
  rememberVerifiedPng(digest, size);
  return decoded;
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

async function resolveHtmlRange(t: Task, range: string): Promise<string> {
  if (normalizeFormat(t.source?.format) !== 'docx' || !range.includes('[@paraId=')) return range;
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
