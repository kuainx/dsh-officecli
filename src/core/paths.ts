/** 文档路径身份校验（设计稿 §5.1）：绝对路径、常规文件、支持格式、realpath 一致与内容哈希。 */
import { createHash } from 'node:crypto';
import { createReadStream } from 'node:fs';
import { realpath, stat } from 'node:fs/promises';
import path from 'node:path';
import { fail } from './errors.js';

export type DocFormat = 'docx' | 'xlsx' | 'pptx';

export interface Source {
  path: string;
  dir: string;
  name: string;
  format: DocFormat;
  size: number;
  sha256: string;
}

const FORMATS: ReadonlySet<string> = new Set(['docx', 'xlsx', 'pptx']);

export function samePath(a: string, b: string): boolean {
  return process.platform === 'win32' ? a.toLowerCase() === b.toLowerCase() : a === b;
}

export async function sha256File(file: string): Promise<string> {
  const hash = createHash('sha256');
  for await (const chunk of createReadStream(file)) hash.update(chunk as Buffer);
  return hash.digest('hex');
}

export async function resolveDocument(input: string, cwd: string): Promise<Source> {
  if (typeof input !== 'string' || input.trim() === '' || input.includes('\0')) {
    throw fail('invalid-path', '文档路径必须是非空字符串且不含 NUL 字符');
  }
  const abs = path.resolve(cwd, input);
  let info: Awaited<ReturnType<typeof stat>>;
  try {
    info = await stat(abs);
  } catch (err) {
    const code = (err as NodeJS.ErrnoException)?.code;
    if (code === 'ENOENT' || code === 'ENOTDIR') throw fail('not-found', `找不到文件：${abs}`);
    if (code === 'EACCES' || code === 'EPERM')
      throw fail('permission-denied', `没有权限访问文件：${abs}`);
    throw fail('path-invalid', `无法读取文件信息：${abs}`);
  }
  if (!info.isFile()) throw fail('not-a-file', `不是常规文件：${abs}`);
  const ext = path.extname(abs).toLowerCase();
  const format = ext.startsWith('.') ? ext.slice(1) : ext;
  if (!FORMATS.has(format)) {
    throw fail('unsupported-format', `仅支持 .docx / .xlsx / .pptx 文档：${abs}`);
  }
  let real: string;
  try {
    real = await realpath(abs);
  } catch {
    throw fail('path-redirected', `无法确认文档真实路径：${abs}`);
  }
  if (!samePath(real, abs)) {
    throw fail('path-redirected', `路径经符号链接/目录联接指向别处，拒绝处理：${abs} -> ${real}`);
  }
  const sha256 = await sha256File(abs);
  return {
    path: abs,
    dir: path.dirname(abs),
    name: path.basename(abs),
    format: format as DocFormat,
    size: info.size,
    sha256,
  };
}
