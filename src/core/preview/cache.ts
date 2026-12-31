/**
 * 预览产物缓存（设计稿 §7.2）：
 * - PDF 为一级、PNG/grid/range 为二级；键覆盖文档哈希、格式、后端、版本、DPI、页集与范围。
 * - 仅原子发布校验通过的完整产物；读取缓存时核对存在性、元数据与文件内容身份。
 * - 同键并发共享一次生成，阶段目录只清理本次创建的目录。
 */
import { lstat, mkdtemp, readFile, rm } from 'node:fs/promises';
import path from 'node:path';
import { fail } from '../errors.js';
import { sha256Bytes } from '../hash.js';
import { MAX_PNG_BYTES, parsePngHeader, publishFile, writeFileAtomic } from './html.js';
import type { Renderer } from './request.js';

// ------------------------------ 缓存 ------------------------------

export interface CacheMeta {
  kind: 'pdf' | 'page' | 'grid' | 'range';
  material: string;
  draftHash: string;
  format: string;
  backend: Renderer;
  version: string;
  dpi: number | null;
  pages: number[];
  range: string | null;
  filename: string;
  bytes: number;
  sha256: string;
  totalPages: number | null;
  width: number | null;
  height: number | null;
}

export type CacheExpectation = Pick<
  CacheMeta,
  'kind' | 'material' | 'draftHash' | 'format' | 'backend' | 'version' | 'dpi' | 'pages' | 'range'
>;

export interface ArtifactPaths {
  finalPath: string;
  metaPath: string;
}

export interface StageExtra {
  totalPages: number | null;
  width: number | null;
  height: number | null;
}

const inflight = new Map<string, Promise<unknown>>();

export function shared<T>(key: string, fn: () => Promise<T>): Promise<T> {
  const existing = inflight.get(key);
  if (existing) return existing as Promise<T>;
  const holder: { promise?: Promise<T> } = {};
  const promise = fn().finally(() => {
    if (inflight.get(key) === holder.promise) inflight.delete(key);
  });
  holder.promise = promise;
  inflight.set(key, promise);
  return promise;
}

export function artifactPaths(
  cacheDir: string,
  kind: CacheMeta['kind'],
  material: string,
  ext: 'pdf' | 'png',
): ArtifactPaths {
  const key = sha256Bytes(material).slice(0, 32);
  const base = `${kind}-${key}`;
  return {
    finalPath: path.join(cacheDir, `${base}.${ext}`),
    metaPath: path.join(cacheDir, `${base}.json`),
  };
}

export async function readCachedArtifact(
  paths: ArtifactPaths,
  expected: CacheExpectation,
  ext: 'pdf' | 'png',
): Promise<CacheMeta | null> {
  try {
    const metaInfo = await lstat(paths.metaPath);
    if (metaInfo.isSymbolicLink() || !metaInfo.isFile()) return null;
    if (metaInfo.size <= 0 || metaInfo.size > 1024 * 1024) return null;
    let parsed: unknown;
    try {
      parsed = JSON.parse(await readFile(paths.metaPath, 'utf8'));
    } catch {
      return null;
    }
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return null;
    const meta = parsed as Partial<CacheMeta>;
    if (
      meta.kind !== expected.kind ||
      meta.material !== expected.material ||
      meta.draftHash !== expected.draftHash ||
      meta.format !== expected.format ||
      meta.backend !== expected.backend ||
      meta.version !== expected.version ||
      meta.dpi !== expected.dpi ||
      meta.range !== expected.range
    ) {
      return null;
    }
    if (!Array.isArray(meta.pages) || meta.pages.length !== expected.pages.length) return null;
    for (let i = 0; i < expected.pages.length; i += 1) {
      if (meta.pages[i] !== expected.pages[i]) return null;
    }
    if (meta.filename !== path.basename(paths.finalPath)) return null;
    if (typeof meta.bytes !== 'number' || !Number.isSafeInteger(meta.bytes) || meta.bytes <= 0) {
      return null;
    }
    if (typeof meta.sha256 !== 'string' || !/^[0-9a-f]{64}$/.test(meta.sha256)) return null;
    const artifactInfo = await lstat(paths.finalPath);
    if (artifactInfo.isSymbolicLink() || !artifactInfo.isFile()) return null;
    if (artifactInfo.size !== meta.bytes) return null;
    if (ext === 'png' && artifactInfo.size > MAX_PNG_BYTES) return null;
    const buf = await readFile(paths.finalPath);
    if (buf.length !== meta.bytes) return null;
    if (ext === 'png') {
      if (
        typeof meta.width !== 'number' ||
        typeof meta.height !== 'number' ||
        !Number.isSafeInteger(meta.width) ||
        !Number.isSafeInteger(meta.height)
      ) {
        return null;
      }
      // parsePngHeader 对同一缓冲区只计算一次摘要并与元数据比对，不再先整包哈希。
      const header = parsePngHeader(buf, '缓存 PNG', meta.sha256);
      if (header.width !== meta.width || header.height !== meta.height) return null;
    } else {
      if (sha256Bytes(buf) !== meta.sha256) return null;
      if (buf.toString('latin1', 0, 5) !== '%PDF-') return null;
      if (
        typeof meta.totalPages !== 'number' ||
        !Number.isSafeInteger(meta.totalPages) ||
        meta.totalPages < 1
      ) {
        return null;
      }
    }
    return meta as CacheMeta;
  } catch {
    return null;
  }
}

export async function publishArtifact(
  stagedFile: string,
  paths: ArtifactPaths,
  expected: CacheExpectation,
  extra: StageExtra,
): Promise<CacheMeta> {
  const buf = await readFile(stagedFile);
  if (buf.length === 0) throw fail('preview-render-failed', '渲染产物为空，拒绝发布缓存');
  const sha256 = sha256Bytes(buf);
  const meta: CacheMeta = {
    ...expected,
    ...extra,
    filename: path.basename(paths.finalPath),
    bytes: buf.length,
    sha256,
  };
  await publishFile(stagedFile, paths.finalPath);
  await writeFileAtomic(paths.metaPath, JSON.stringify(meta));
  return meta;
}

export async function withStageDir<T>(
  cacheDir: string,
  fn: (dir: string) => Promise<T>,
): Promise<T> {
  const dir = await mkdtemp(path.join(cacheDir, '.stage-'));
  try {
    return await fn(dir);
  } finally {
    await rm(dir, { recursive: true, force: true }).catch(() => undefined);
  }
}
