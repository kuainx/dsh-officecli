/**
 * 预览调度器（设计稿 §7.1–§7.3 / T18）：
 * - 先 flush 并复制一致快照，再经 cache.ts 按文档哈希 + 后端版本读写二级缓存。
 * - 自动模式按候选顺序降级并记录 degradedFrom/reason；显式后端失败不降级。
 * - 后端探测与 Word 熔断在 probe.ts；本模块只做调度、降级与结果组装。
 */
import type { spawn as nodeSpawn } from 'node:child_process';
import { copyFile, mkdir, mkdtemp, rm } from 'node:fs/promises';
import path from 'node:path';
import { abortError, fail, isAbortError } from '../errors.js';
import { sha256File } from '../hash.js';
import { normalizeFormat } from '../paths.js';
import type { PreviewMode, Req } from '../requests.js';
import type { Task } from '../tasks.js';
import {
  artifactPaths,
  publishArtifact,
  readCachedArtifact,
  shared,
  withStageDir,
  type CacheExpectation,
} from './cache.js';
import { assertPngFile, htmlShot } from './html.js';
import {
  grid,
  librePdf,
  pageCount,
  raster,
  type PageImage,
  type PreviewToolPaths,
  type RenderDeps,
} from './pdf.js';
import {
  FIDELITY,
  WORD_CIRCUIT_REASON,
  probe,
  tripWordCircuit,
  wordCircuitRemaining,
  type BackendStatus,
  type Fidelity,
  type ProbeDeps,
} from './probe.js';
import {
  assertPagesWithin,
  candidates,
  normalizePreview,
  type Backend,
  type PreviewRequest,
  type Renderer,
} from './request.js';
import { hasWordCleanupRisk, WORD_CLEANUP_HINT, wordPdf } from './word.js';

export { probe, WORD_COOLDOWN_MS } from './probe.js';
export type { BackendStatus, Fidelity, ProbeDeps, ProbeHtmlCheck, ProbeToolName } from './probe.js';

const HTML_TOTAL_PAGES_REASON = 'HTML 后端仅逐页截图，无法获知文档物理总页数（totalPages 为 null）';

function errorMessage(err: unknown): string {
  if (err instanceof Error) return err.message;
  return String(err);
}

function errorCode(err: unknown): string | undefined {
  if (err && typeof err === 'object') {
    const code = (err as { code?: unknown }).code;
    if (typeof code === 'string' && code !== '') return code;
  }
  return undefined;
}

function errorHint(err: unknown): string | undefined {
  if (err && typeof err === 'object') {
    const hint = (err as { hint?: unknown }).hint;
    if (typeof hint === 'string' && hint !== '') return hint;
  }
  return undefined;
}

function throwIfAborted(signal?: AbortSignal): void {
  if (signal?.aborted) throw abortError('预览渲染已取消');
}

function cancellationError(err: unknown): Error {
  if (err instanceof Error && (isAbortError(err) || hasWordCleanupRisk(err))) return err;
  return abortError('预览渲染已取消');
}

export interface PreviewImage {
  kind: 'page' | 'grid' | 'range';
  path: string;
  page?: number;
  pages?: number[];
  range?: string;
  width: number;
  height: number;
}

export interface PreviewResult {
  backend: Renderer;
  fidelity: Fidelity;
  totalPages: number | null;
  totalPagesReason?: string;
  renderedPages: number[];
  dpi: number | null;
  mode: PreviewMode;
  range?: string;
  images: PreviewImage[];
  degradedFrom?: Renderer;
  reason?: string;
}

export interface PreviewDeps {
  env?: NodeJS.ProcessEnv;
  spawn?: typeof nodeSpawn;
  now?: () => number;
  platform?: NodeJS.Platform;
  timeoutMs?: number;
  pythonPath?: string;
  scriptPath?: string;
  toolPath?: PreviewToolPaths;
  officeCliPath?: string;
  versions?: Partial<Record<Renderer, string>>;
  cacheDir?: string;
  wordTimeoutMs?: number;
  processTimeoutMs?: number;
  signal?: AbortSignal;
  locateTool?: ProbeDeps['locateTool'];
  probeHtml?: ProbeDeps['probeHtml'];
}

function probeDepsFromPreview(t: Task, deps: PreviewDeps): ProbeDeps {
  return {
    env: deps.env,
    spawn: deps.spawn,
    now: deps.now,
    platform: deps.platform,
    timeoutMs: deps.timeoutMs,
    pythonPath: deps.pythonPath,
    toolPath: deps.toolPath,
    officeCliPath:
      deps.officeCliPath ??
      (typeof t.binary?.path === 'string' && t.binary.path.trim() !== ''
        ? t.binary.path
        : undefined),
    locateTool: deps.locateTool,
    probeHtml: deps.probeHtml,
  };
}

function availableBackends(statuses: BackendStatus[]): Renderer[] {
  return statuses.filter((item) => item.available).map((item) => item.backend);
}

interface ArtifactSize {
  path: string;
  width: number;
  height: number;
}

function makeRenderDeps(deps: PreviewDeps): RenderDeps {
  return {
    spawn: deps.spawn,
    env: deps.env,
    toolPath: deps.toolPath,
    timeoutMs: deps.processTimeoutMs,
    signal: deps.signal,
  };
}

function rendererVersion(t: Task, backend: Renderer, deps: PreviewDeps): string {
  const custom = deps.versions?.[backend];
  if (typeof custom === 'string' && custom.trim() !== '') return custom.trim();
  if (backend === 'html') {
    const version =
      typeof t.binary?.version === 'string' && t.binary.version.trim() !== ''
        ? t.binary.version.trim()
        : 'unknown';
    return `officecli@${version}`;
  }
  if (backend === 'word-com') return 'script@1';
  return 'libreoffice@1';
}

// ------------------------------ 渲染执行 ------------------------------

interface Snapshot {
  task: Task;
  hash: string;
  dir: string;
}

async function createSnapshot(t: Task, cacheDir: string, signal?: AbortSignal): Promise<Snapshot> {
  await mkdir(cacheDir, { recursive: true });
  const dir = await mkdtemp(path.join(cacheDir, '.snapshot-'));
  try {
    const base = path.basename(t.workFile);
    if (!base) throw new Error('工作副本缺少文件名');
    const file = path.join(dir, base);
    await copyFile(t.workFile, file);
    const hash = await sha256File(file, signal);
    return { task: { ...t, workFile: file }, hash, dir };
  } catch (err) {
    await rm(dir, { recursive: true, force: true }).catch(() => undefined);
    if (signal?.aborted || isAbortError(err)) throw cancellationError(err);
    throw fail('preview-render-failed', `无法创建一致预览快照：${errorMessage(err)}`);
  }
}

function pageRequest(norm: PreviewRequest, page: number): PreviewRequest {
  return {
    mode: 'pages',
    pages: [page],
    pageSpec: String(page),
    range: null,
    dpi: norm.dpi,
    backend: norm.backend,
  };
}

interface PdfPageBase {
  draftHash: string;
  format: string;
  backend: Renderer;
  version: string;
  pdfPath: string;
  dpi: number;
}

async function ensurePdf(
  snap: Snapshot,
  format: string,
  backend: Renderer,
  version: string,
  cacheDir: string,
  deps: PreviewDeps,
): Promise<{ path: string; totalPages: number }> {
  throwIfAborted(deps.signal);
  const material = [snap.hash, format, backend, version].join('|');
  const paths = artifactPaths(cacheDir, 'pdf', material, 'pdf');
  const expected: CacheExpectation = {
    kind: 'pdf',
    material,
    draftHash: snap.hash,
    format,
    backend,
    version,
    dpi: null,
    pages: [],
    range: null,
  };
  const hit = await readCachedArtifact(paths, expected, 'pdf');
  if (hit && typeof hit.totalPages === 'number') {
    return { path: paths.finalPath, totalPages: hit.totalPages };
  }
  return shared(`pdf:${paths.finalPath}`, async () => {
    const again = await readCachedArtifact(paths, expected, 'pdf');
    if (again && typeof again.totalPages === 'number') {
      return { path: paths.finalPath, totalPages: again.totalPages };
    }
    return withStageDir(cacheDir, async (stageDir) => {
      const staged = path.join(stageDir, 'export.pdf');
      const renderDeps = makeRenderDeps(deps);
      if (backend === 'word-com') {
        await wordPdf(snap.task, staged, deps.signal, {
          spawn: deps.spawn,
          pythonPath: deps.pythonPath,
          scriptPath: deps.scriptPath,
          env: deps.env,
          timeoutMs: deps.wordTimeoutMs,
        });
      } else if (backend === 'libreoffice') {
        await librePdf(snap.task, staged, renderDeps);
      } else {
        throw fail('invalid-argument', `不支持的 PDF 预览后端：${backend}`);
      }
      const totalPages = await pageCount(staged, renderDeps);
      throwIfAborted(deps.signal);
      await publishArtifact(staged, paths, expected, { totalPages, width: null, height: null });
      return { path: paths.finalPath, totalPages };
    });
  });
}

async function ensurePdfPage(
  base: PdfPageBase,
  page: number,
  cacheDir: string,
  deps: PreviewDeps,
): Promise<ArtifactSize> {
  throwIfAborted(deps.signal);
  const material = [
    base.draftHash,
    base.format,
    base.backend,
    base.version,
    `dpi:${base.dpi}`,
    `page:${page}`,
  ].join('|');
  const paths = artifactPaths(cacheDir, 'page', material, 'png');
  const expected: CacheExpectation = {
    kind: 'page',
    material,
    draftHash: base.draftHash,
    format: base.format,
    backend: base.backend,
    version: base.version,
    dpi: base.dpi,
    pages: [page],
    range: null,
  };
  const hit = await readCachedArtifact(paths, expected, 'png');
  if (hit && typeof hit.width === 'number' && typeof hit.height === 'number') {
    return { path: paths.finalPath, width: hit.width, height: hit.height };
  }
  return shared(`page:${paths.finalPath}`, async () => {
    const again = await readCachedArtifact(paths, expected, 'png');
    if (again && typeof again.width === 'number' && typeof again.height === 'number') {
      return { path: paths.finalPath, width: again.width, height: again.height };
    }
    return withStageDir(cacheDir, async (stageDir) => {
      const staged = path.join(stageDir, 'page.png');
      await raster(base.pdfPath, page, base.dpi, staged, makeRenderDeps(deps));
      throwIfAborted(deps.signal);
      const size = await assertPngFile(staged, '页面栅格输出');
      throwIfAborted(deps.signal);
      await publishArtifact(staged, paths, expected, {
        totalPages: null,
        width: size.width,
        height: size.height,
      });
      return { path: paths.finalPath, width: size.width, height: size.height };
    });
  });
}

async function ensurePdfGrid(
  base: Omit<PdfPageBase, 'pdfPath'>,
  pages: number[],
  pdfPath: string,
  cacheDir: string,
  deps: PreviewDeps,
): Promise<ArtifactSize> {
  throwIfAborted(deps.signal);
  const material = [
    base.draftHash,
    base.format,
    base.backend,
    base.version,
    `dpi:${base.dpi}`,
    `grid:${pages.join(',')}`,
  ].join('|');
  const paths = artifactPaths(cacheDir, 'grid', material, 'png');
  const expected: CacheExpectation = {
    kind: 'grid',
    material,
    draftHash: base.draftHash,
    format: base.format,
    backend: base.backend,
    version: base.version,
    dpi: base.dpi,
    pages: [...pages],
    range: null,
  };
  const hit = await readCachedArtifact(paths, expected, 'png');
  if (hit && typeof hit.width === 'number' && typeof hit.height === 'number') {
    return { path: paths.finalPath, width: hit.width, height: hit.height };
  }
  return shared(`grid:${paths.finalPath}`, async () => {
    const again = await readCachedArtifact(paths, expected, 'png');
    if (again && typeof again.width === 'number' && typeof again.height === 'number') {
      return { path: paths.finalPath, width: again.width, height: again.height };
    }
    const images: PageImage[] = [];
    for (const page of pages) {
      throwIfAborted(deps.signal);
      const art = await ensurePdfPage({ ...base, pdfPath }, page, cacheDir, deps);
      throwIfAborted(deps.signal);
      images.push({ page, path: art.path });
    }
    return withStageDir(cacheDir, async (stageDir) => {
      const staged = path.join(stageDir, 'grid.png');
      const size = await grid(images, staged);
      throwIfAborted(deps.signal);
      await publishArtifact(staged, paths, expected, {
        totalPages: null,
        width: size.width,
        height: size.height,
      });
      return { path: paths.finalPath, width: size.width, height: size.height };
    });
  });
}

async function ensureHtmlPage(
  snap: Snapshot,
  norm: PreviewRequest,
  page: number,
  format: string,
  version: string,
  cacheDir: string,
  signal?: AbortSignal,
): Promise<ArtifactSize> {
  throwIfAborted(signal);
  const material = [snap.hash, format, 'html', version, `page:${page}`].join('|');
  const paths = artifactPaths(cacheDir, 'page', material, 'png');
  const expected: CacheExpectation = {
    kind: 'page',
    material,
    draftHash: snap.hash,
    format,
    backend: 'html',
    version,
    dpi: null,
    pages: [page],
    range: null,
  };
  const hit = await readCachedArtifact(paths, expected, 'png');
  if (hit && typeof hit.width === 'number' && typeof hit.height === 'number') {
    return { path: paths.finalPath, width: hit.width, height: hit.height };
  }
  return shared(`page:${paths.finalPath}`, async () => {
    const again = await readCachedArtifact(paths, expected, 'png');
    if (again && typeof again.width === 'number' && typeof again.height === 'number') {
      return { path: paths.finalPath, width: again.width, height: again.height };
    }
    return withStageDir(cacheDir, async (stageDir) => {
      const staged = path.join(stageDir, 'page.png');
      await htmlShot(snap.task, pageRequest(norm, page), staged, signal);
      throwIfAborted(signal);
      const size = await assertPngFile(staged, 'HTML 截图输出');
      throwIfAborted(signal);
      await publishArtifact(staged, paths, expected, {
        totalPages: null,
        width: size.width,
        height: size.height,
      });
      return { path: paths.finalPath, width: size.width, height: size.height };
    });
  });
}

async function ensureHtmlGrid(
  snap: Snapshot,
  norm: PreviewRequest,
  pages: number[],
  format: string,
  version: string,
  cacheDir: string,
  signal?: AbortSignal,
): Promise<ArtifactSize> {
  throwIfAborted(signal);
  const material = [snap.hash, format, 'html', version, `grid:${pages.join(',')}`].join('|');
  const paths = artifactPaths(cacheDir, 'grid', material, 'png');
  const expected: CacheExpectation = {
    kind: 'grid',
    material,
    draftHash: snap.hash,
    format,
    backend: 'html',
    version,
    dpi: null,
    pages: [...pages],
    range: null,
  };
  const hit = await readCachedArtifact(paths, expected, 'png');
  if (hit && typeof hit.width === 'number' && typeof hit.height === 'number') {
    return { path: paths.finalPath, width: hit.width, height: hit.height };
  }
  return shared(`grid:${paths.finalPath}`, async () => {
    const again = await readCachedArtifact(paths, expected, 'png');
    if (again && typeof again.width === 'number' && typeof again.height === 'number') {
      return { path: paths.finalPath, width: again.width, height: again.height };
    }
    const images: PageImage[] = [];
    for (const page of pages) {
      throwIfAborted(signal);
      const art = await ensureHtmlPage(snap, norm, page, format, version, cacheDir, signal);
      throwIfAborted(signal);
      images.push({ page, path: art.path });
    }
    throwIfAborted(signal);
    return withStageDir(cacheDir, async (stageDir) => {
      const staged = path.join(stageDir, 'grid.png');
      const size = await grid(images, staged);
      throwIfAborted(signal);
      await publishArtifact(staged, paths, expected, {
        totalPages: null,
        width: size.width,
        height: size.height,
      });
      return { path: paths.finalPath, width: size.width, height: size.height };
    });
  });
}

async function ensureRangeHtml(
  snap: Snapshot,
  norm: PreviewRequest,
  range: string,
  format: string,
  version: string,
  cacheDir: string,
  signal?: AbortSignal,
): Promise<ArtifactSize> {
  throwIfAborted(signal);
  const material = [snap.hash, format, 'html', version, `range:${range}`].join('|');
  const paths = artifactPaths(cacheDir, 'range', material, 'png');
  const expected: CacheExpectation = {
    kind: 'range',
    material,
    draftHash: snap.hash,
    format,
    backend: 'html',
    version,
    dpi: null,
    pages: [],
    range,
  };
  const hit = await readCachedArtifact(paths, expected, 'png');
  if (hit && typeof hit.width === 'number' && typeof hit.height === 'number') {
    return { path: paths.finalPath, width: hit.width, height: hit.height };
  }
  return shared(`range:${paths.finalPath}`, async () => {
    const again = await readCachedArtifact(paths, expected, 'png');
    if (again && typeof again.width === 'number' && typeof again.height === 'number') {
      return { path: paths.finalPath, width: again.width, height: again.height };
    }
    return withStageDir(cacheDir, async (stageDir) => {
      const staged = path.join(stageDir, 'range.png');
      await htmlShot(snap.task, norm, staged, signal);
      throwIfAborted(signal);
      const size = await assertPngFile(staged, 'HTML 范围截图输出');
      throwIfAborted(signal);
      await publishArtifact(staged, paths, expected, {
        totalPages: null,
        width: size.width,
        height: size.height,
      });
      return { path: paths.finalPath, width: size.width, height: size.height };
    });
  });
}

async function renderWithBackend(
  snap: Snapshot,
  norm: PreviewRequest,
  format: string,
  backend: Renderer,
  cacheDir: string,
  deps: PreviewDeps,
): Promise<PreviewResult> {
  throwIfAborted(deps.signal);
  const version = rendererVersion(snap.task, backend, deps);
  if (backend === 'html') {
    if (norm.mode === 'range') {
      const range = typeof norm.range === 'string' ? norm.range.trim() : '';
      if (range === '') throw fail('invalid-argument', 'mode:"range" 需要非空 range 路径');
      const art = await ensureRangeHtml(snap, norm, range, format, version, cacheDir, deps.signal);
      throwIfAborted(deps.signal);
      return {
        backend: 'html',
        fidelity: 'approximate-html',
        totalPages: null,
        totalPagesReason: HTML_TOTAL_PAGES_REASON,
        renderedPages: [],
        dpi: null,
        mode: 'range',
        range,
        images: [{ kind: 'range', range, path: art.path, width: art.width, height: art.height }],
      };
    }
    if (norm.mode === 'grid') {
      const gridArt = await ensureHtmlGrid(
        snap,
        norm,
        norm.pages,
        format,
        version,
        cacheDir,
        deps.signal,
      );
      throwIfAborted(deps.signal);
      return {
        backend: 'html',
        fidelity: 'approximate-html',
        totalPages: null,
        totalPagesReason: HTML_TOTAL_PAGES_REASON,
        renderedPages: [...norm.pages],
        dpi: null,
        mode: 'grid',
        images: [
          {
            kind: 'grid',
            pages: [...norm.pages],
            path: gridArt.path,
            width: gridArt.width,
            height: gridArt.height,
          },
        ],
      };
    }
    const images: PreviewImage[] = [];
    for (const page of norm.pages) {
      throwIfAborted(deps.signal);
      const art = await ensureHtmlPage(snap, norm, page, format, version, cacheDir, deps.signal);
      throwIfAborted(deps.signal);
      images.push({ kind: 'page', page, path: art.path, width: art.width, height: art.height });
    }
    throwIfAborted(deps.signal);
    return {
      backend: 'html',
      fidelity: 'approximate-html',
      totalPages: null,
      totalPagesReason: HTML_TOTAL_PAGES_REASON,
      renderedPages: [...norm.pages],
      dpi: null,
      mode: 'pages',
      images,
    };
  }

  const pdf = await ensurePdf(snap, format, backend, version, cacheDir, deps);
  throwIfAborted(deps.signal);
  assertPagesWithin(norm.pages, pdf.totalPages);
  const base: Omit<PdfPageBase, 'pdfPath'> = {
    draftHash: snap.hash,
    format,
    backend,
    version,
    dpi: norm.dpi,
  };
  if (norm.mode === 'grid') {
    throwIfAborted(deps.signal);
    const gridArt = await ensurePdfGrid(base, norm.pages, pdf.path, cacheDir, deps);
    throwIfAborted(deps.signal);
    return {
      backend,
      fidelity: FIDELITY[backend],
      totalPages: pdf.totalPages,
      renderedPages: [...norm.pages],
      dpi: norm.dpi,
      mode: 'grid',
      images: [
        {
          kind: 'grid',
          pages: [...norm.pages],
          path: gridArt.path,
          width: gridArt.width,
          height: gridArt.height,
        },
      ],
    };
  }
  if (norm.mode === 'range') {
    throw fail('invalid-argument', `预览后端 ${backend} 不支持 range 模式`);
  }
  const images: PreviewImage[] = [];
  for (const page of norm.pages) {
    throwIfAborted(deps.signal);
    const art = await ensurePdfPage({ ...base, pdfPath: pdf.path }, page, cacheDir, deps);
    throwIfAborted(deps.signal);
    images.push({ kind: 'page', page, path: art.path, width: art.width, height: art.height });
  }
  throwIfAborted(deps.signal);
  return {
    backend,
    fidelity: FIDELITY[backend],
    totalPages: pdf.totalPages,
    renderedPages: [...norm.pages],
    dpi: norm.dpi,
    mode: 'pages',
    images,
  };
}

const NON_FALLBACK_CODES: ReadonlySet<string> = new Set([
  'invalid-argument',
  'preview-page-limit',
  'preview-page-out-of-range',
  'preview-too-large',
  'path-not-found',
  'unsupported-scope',
  'tool-denied',
  'invalid-mode',
  'task-not-found',
  'task-closed',
  'aborted',
]);

function isFallbackCandidateError(err: unknown): boolean {
  const code = errorCode(err);
  return code !== undefined && !NON_FALLBACK_CODES.has(code);
}

function handleBackendFailure(
  backend: Renderer,
  err: unknown,
  signal: AbortSignal | undefined,
  clock: () => number,
): string {
  const risk = backend === 'word-com' && hasWordCleanupRisk(err);
  if (risk) {
    tripWordCircuit(clock());
    // MCP 不发送已取消请求的响应，标准错误只记录通用告警，不泄露文档信息。
    try {
      console.warn(`[officecli] word-cleanup-risk：${WORD_CLEANUP_HINT}`);
    } catch {
      /* 不覆盖原错误 */
    }
  }
  if (signal?.aborted) throw cancellationError(err);
  if (!isFallbackCandidateError(err)) throw err;
  if (backend === 'word-com' && !risk) tripWordCircuit(clock());
  return risk ? `${errorMessage(err)}；${WORD_CLEANUP_HINT}` : errorMessage(err);
}

interface Failure {
  backend: Renderer;
  reason: string;
}

export async function preview(
  t: Task,
  req: Req<'preview'>,
  preference: Backend,
  deps: PreviewDeps = {},
): Promise<PreviewResult> {
  throwIfAborted(deps.signal);
  const norm = normalizePreview(req);
  const format = normalizeFormat(t.source?.format);
  const order = candidates(format, norm, preference);
  const clock = deps.now ?? Date.now;
  const cacheDir = deps.cacheDir
    ? path.resolve(deps.cacheDir)
    : path.join(t.internal, 'preview-cache');

  await t.cli.flushBeforeExternalRead();
  throwIfAborted(deps.signal);
  const snap = await createSnapshot(t, cacheDir, deps.signal);
  try {
    throwIfAborted(deps.signal);
    if (norm.backend !== 'auto') {
      const result = await runExplicit(snap, norm, format, norm.backend, cacheDir, deps, clock);
      throwIfAborted(deps.signal);
      return result;
    }
    const prefNote: Failure | null =
      preference !== 'auto' && !order.includes(preference as Renderer)
        ? {
            backend: preference as Renderer,
            reason: `预览偏好 ${preference} 不适用于 ${format}${norm.mode === 'range' ? ' 的 range 模式' : ''}，已按可用优先级回退`,
          }
        : null;
    const failures: Failure[] = [];
    if (prefNote) failures.push(prefNote);
    for (const backend of order) {
      throwIfAborted(deps.signal);
      if (backend === 'word-com') {
        const remaining = wordCircuitRemaining(clock());
        if (remaining > 0) {
          failures.push({
            backend: 'word-com',
            reason: `熔断冷却中（剩余 ${remaining}ms）：${WORD_CIRCUIT_REASON}`,
          });
          continue;
        }
      }
      try {
        const result = await renderWithBackend(snap, norm, format, backend, cacheDir, deps);
        throwIfAborted(deps.signal);
        if (failures.length === 0) return result;
        const first = failures[0]!;
        return {
          ...result,
          degradedFrom: first.backend,
          reason: failures.map((item) => `${item.backend}: ${item.reason}`).join('；'),
        };
      } catch (err) {
        failures.push({ backend, reason: handleBackendFailure(backend, err, deps.signal, clock) });
      }
    }
    throw fail(
      'preview-backend-unavailable',
      `所有候选预览后端均失败：${failures.map((item) => `${item.backend}: ${item.reason}`).join('；')}`,
      '请检查本机预览依赖（Word COM 或 LibreOffice 与 Poppler），并运行预览检测后重试',
    );
  } finally {
    await rm(snap.dir, { recursive: true, force: true }).catch(() => undefined);
  }
}

async function runExplicit(
  snap: Snapshot,
  norm: PreviewRequest,
  format: string,
  backend: Renderer,
  cacheDir: string,
  deps: PreviewDeps,
  clock: () => number,
): Promise<PreviewResult> {
  throwIfAborted(deps.signal);
  const probeDeps = probeDepsFromPreview(snap.task, deps);
  if (backend === 'word-com') {
    const remaining = wordCircuitRemaining(clock());
    if (remaining > 0) {
      const statuses = await probe(false, probeDeps);
      const available = availableBackends(statuses);
      throw fail(
        'preview-backend-unavailable',
        `预览后端 word-com 正在熔断冷却（剩余 ${remaining}ms）：${WORD_CIRCUIT_REASON}；当前可用后端：${available.join(', ') || '无'}`,
        '请等待冷却结束、运行预览检测重置，或改用 backend:"auto" 自动降级',
      );
    }
  }
  if (backend === 'word-com' || backend === 'libreoffice') {
    const statuses = await probe(false, probeDeps);
    const status = statuses.find((item) => item.backend === backend);
    if (!status?.available) {
      const available = availableBackends(statuses);
      throw fail(
        'preview-backend-unavailable',
        `预览后端 ${backend} 当前不可用：${status?.reason ?? '未知原因'}；当前可用后端：${available.join(', ') || '无'}`,
        `可改用 backend:"auto" 自动降级，或显式选择可用后端：${available.join(', ') || '无'}`,
      );
    }
  }
  try {
    const result = await renderWithBackend(snap, norm, format, backend, cacheDir, deps);
    throwIfAborted(deps.signal);
    return result;
  } catch (err) {
    handleBackendFailure(backend, err, deps.signal, clock);
    const statuses = await probe(false, probeDeps);
    const available = availableBackends(statuses);
    const code = errorCode(err) ?? 'preview-render-failed';
    const hint =
      errorHint(err) ??
      `可改用 backend:"auto" 自动降级，或显式选择可用后端：${available.join(', ') || '无'}`;
    throw fail(
      code,
      `${errorMessage(err)}（显式指定预览后端 ${backend} 失败，不自动降级；当前可用后端：${available.join(', ') || '无'}）`,
      hint,
    );
  }
}
