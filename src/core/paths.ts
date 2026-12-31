/** 文档路径身份校验（设计稿 §5.1）：绝对路径、常规文件、支持格式、realpath 一致与内容哈希。 */
import { lstat, realpath, stat } from 'node:fs/promises';
import path from 'node:path';
import { fail } from './errors.js';
import { sha256File as hashFile } from './hash.js';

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

/** 归一化文档格式标记：去空白、转小写并去掉前导点；非字符串按空处理。 */
export function normalizeFormat(raw: unknown): string {
  return typeof raw === 'string' ? raw.trim().toLowerCase().replace(/^\./, '') : '';
}

/** 判断 file 是否位于 root 内（含 root 本身）；按 relative 的路径段边界拒绝同前缀兄弟路径。 */
export function isWithinRoot(file: string, root: string): boolean {
  const norm = (value: string): string => {
    const abs = path.resolve(value);
    return process.platform === 'win32' ? abs.toLowerCase() : abs;
  };
  const rel = path.relative(norm(root), norm(file));
  return rel === '' || (!path.isAbsolute(rel) && !/^\.\.(?:[\\/]|$)/.test(rel));
}

/** 复核真实路径与规范化路径一致，拒绝经符号链接或祖先目录联接重定向。 */
export async function assertRealPath(target: string, label: string): Promise<void> {
  const abs = path.resolve(target);
  let real: string;
  try {
    real = await realpath(abs);
  } catch {
    throw fail('path-redirected', `无法确认${label}真实路径：${abs}`);
  }
  if (!samePath(real, abs)) {
    throw fail(
      'path-redirected',
      `${label}经符号链接/目录联接指向别处，拒绝处理：${abs} -> ${real}`,
    );
  }
}

/** 复核编辑任务工作目录及草稿真实路径，且草稿是常规文件而非链接。 */
export async function assertTaskPaths(workspace: string, workFile: string): Promise<void> {
  await assertRealPath(workspace, '工作目录');
  let info: Awaited<ReturnType<typeof lstat>>;
  try {
    info = await lstat(workFile);
  } catch {
    throw fail('path-redirected', `无法确认工作目录草稿：${workFile}`);
  }
  if (info.isSymbolicLink() || !info.isFile()) {
    throw fail('path-redirected', `工作目录草稿不是常规文件或经链接重定向，拒绝处理：${workFile}`);
  }
  await assertRealPath(workFile, '工作目录草稿');
}

/** 兼容旧单参数签名：可作为回调直接传入，避免第二个参数被误当作取消信号。 */
export function sha256File(file: string): Promise<string> {
  return hashFile(file);
}

/** 校验查询参数并规范为绝对路径；供调用方在读取源内容前授权。 */
export function normalizeDocumentPath(input: string, cwd: string): string {
  if (typeof input !== 'string' || input.trim() === '' || input.includes('\0')) {
    throw fail('invalid-path', '文档路径必须是非空字符串且不含 NUL 字符');
  }
  return path.resolve(cwd, input);
}

export async function resolveDocument(input: string, cwd: string): Promise<Source> {
  const abs = normalizeDocumentPath(input, cwd);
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
