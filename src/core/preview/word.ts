/**
 * Word COM 隔离导出包装（设计稿 §7.2 / T17）：
 * - 仅调用随包脚本 `scripts/docx_preview.py`，参数只有工作副本、独占输出临时路径与硬超时。
 * - 脚本以独立 Python 监护进程回收已确认归属的 Work PID；Node 自身绝不按进程名结束 Word。
 * - 输出先落到同目录临时文件并校验 `%PDF-` 头，再原子替换最终路径。
 */
import { spawn as nodeSpawn } from 'node:child_process';
import type { ChildProcess } from 'node:child_process';
import { randomBytes } from 'node:crypto';
import { mkdir, open, rename, rm, stat } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { abortError, fail } from '../errors.js';
import type { Task } from '../tasks.js';
import { findPreviewTool } from './pdf.js';

export const DEFAULT_WORD_TIMEOUT_MS = 30_000;
const DEFAULT_SCRIPT_PATH = fileURLToPath(
  new URL('../../../../scripts/docx_preview.py', import.meta.url),
);
const MAX_OUTPUT_BYTES = 4 * 1024 * 1024;

export interface WordRenderDeps {
  spawn?: typeof nodeSpawn;
  pythonPath?: string;
  scriptPath?: string;
  env?: NodeJS.ProcessEnv;
  timeoutMs?: number;
  cancelGraceMs?: number;
}

function hasCleanupRiskHint(cleanupRisk: boolean): string | undefined {
  return cleanupRisk
    ? '无法确认本次 Word 实例清理状态；请人工检查是否有残留 WINWORD.EXE 进程'
    : undefined;
}

async function assertPdfFile(file: string, label: string): Promise<number> {
  let info: Awaited<ReturnType<typeof stat>>;
  try {
    info = await stat(file);
  } catch {
    throw fail('preview-render-failed', `${label} 未生成 PDF 文件：${file}`);
  }
  if (!info.isFile() || info.size === 0) {
    throw fail('preview-render-failed', `${label} 输出为空或不是常规文件`);
  }
  const fh = await open(file, 'r');
  try {
    const buf = Buffer.alloc(5);
    const { bytesRead } = await fh.read(buf, 0, 5, 0);
    if (bytesRead < 5 || buf.toString('latin1') !== '%PDF-') {
      throw fail('invalid-pdf', `${label} 输出不是合法 PDF（缺少 %PDF- 头）`);
    }
  } finally {
    await fh.close();
  }
  return info.size;
}

export async function wordPdf(
  t: Task,
  out: string,
  signal?: AbortSignal,
  deps: WordRenderDeps = {},
): Promise<void> {
  if (typeof out !== 'string' || out.trim() === '') {
    throw fail('invalid-argument', 'wordPdf 需要非空输出路径');
  }
  if (typeof t?.workFile !== 'string' || t.workFile.trim() === '') {
    throw fail('invalid-argument', 'wordPdf 需要受管工作副本路径');
  }
  const timeoutMs = deps.timeoutMs ?? DEFAULT_WORD_TIMEOUT_MS;
  if (typeof timeoutMs !== 'number' || !Number.isSafeInteger(timeoutMs) || timeoutMs <= 0) {
    throw fail('invalid-argument', `Word 导出超时必须为正整数毫秒：${JSON.stringify(timeoutMs)}`);
  }
  const cancelGraceMs = deps.cancelGraceMs ?? 5_000;
  if (typeof cancelGraceMs !== 'number' || !Number.isFinite(cancelGraceMs) || cancelGraceMs <= 0) {
    throw fail('invalid-argument', `cancelGraceMs 必须是正数：${JSON.stringify(cancelGraceMs)}`);
  }
  if (signal?.aborted) throw abortError('Word 预览已取消');

  const env = deps.env ?? process.env;
  let pythonPath = deps.pythonPath;
  if (typeof pythonPath !== 'string' || pythonPath.trim() === '') {
    const found = await findPreviewTool('python', env);
    if (!found) {
      throw fail(
        'preview-tool-missing',
        '未找到 python 可执行文件，无法调用 Word COM 导出脚本',
        '请安装 Python 3 与 pywin32 并加入 PATH',
      );
    }
    pythonPath = found;
  }
  const scriptPath = deps.scriptPath ?? DEFAULT_SCRIPT_PATH;
  const absOut = path.resolve(out);
  const dir = path.dirname(absOut);
  await mkdir(dir, { recursive: true });
  const tmpOut = path.join(dir, `.word-${process.pid}-${randomBytes(6).toString('hex')}.pdf`);

  const spawnImpl = deps.spawn ?? nodeSpawn;
  const args = [scriptPath, t.workFile, '--out', tmpOut, '--timeout-ms', String(timeoutMs)];

  await new Promise<void>((resolve, reject) => {
    let settled = false;
    let child: ChildProcess | undefined;
    let cancelTimer: ReturnType<typeof setTimeout> | undefined;
    let outBytes = 0;
    let errBytes = 0;
    const outChunks: Buffer[] = [];
    const errChunks: Buffer[] = [];
    let abortRequested = false;

    const cleanupLocal = () => {
      if (cancelTimer) clearTimeout(cancelTimer);
      signal?.removeEventListener('abort', onAbort);
    };
    const removeTmp = async () => {
      await rm(tmpOut, { force: true }).catch(() => undefined);
    };
    const finishOk = () => {
      if (settled) return;
      settled = true;
      cleanupLocal();
      resolve();
    };
    const finishErr = (err: Error) => {
      if (settled) return;
      settled = true;
      cleanupLocal();
      void removeTmp().then(() => reject(err));
    };
    const onAbort = () => {
      if (settled || abortRequested) return;
      abortRequested = true;
      try {
        child?.stdin?.write('cancel\n');
      } catch {
        // ignore
      }
      cancelTimer = setTimeout(() => {
        if (settled) return;
        try {
          child?.kill();
        } catch {
          // ignore
        }
        finishErr(
          fail(
            'word-cleanup-risk',
            '取消时 Word 监护进程未及时退出，已终止监护进程；无法确认 Word 实例清理状态',
            '请人工检查是否有残留 WINWORD.EXE 进程，确认后再重试',
          ),
        );
      }, cancelGraceMs);
    };

    try {
      child = spawnImpl(pythonPath, args, {
        shell: false,
        windowsHide: true,
        stdio: ['pipe', 'pipe', 'pipe'],
        env,
      });
    } catch (err) {
      finishErr(
        fail(
          'preview-render-failed',
          `无法启动 Word 导出脚本：${err instanceof Error ? err.message : String(err)}`,
        ),
      );
      return;
    }
    signal?.addEventListener('abort', onAbort, { once: true });
    if (signal?.aborted) onAbort();

    child.stdout?.on('data', (chunk: Buffer | string) => {
      if (settled) return;
      const b = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
      outBytes += b.length;
      if (outBytes > MAX_OUTPUT_BYTES) {
        try {
          child?.kill();
        } catch {
          // ignore
        }
        finishErr(fail('preview-render-failed', 'Word 导出脚本标准输出超过安全上限'));
        return;
      }
      outChunks.push(b);
    });
    child.stderr?.on('data', (chunk: Buffer | string) => {
      if (settled) return;
      const b = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
      errBytes += b.length;
      if (errBytes > MAX_OUTPUT_BYTES) {
        try {
          child?.kill();
        } catch {
          // ignore
        }
        finishErr(fail('preview-render-failed', 'Word 导出脚本错误输出超过安全上限'));
        return;
      }
      errChunks.push(b);
    });
    child.on('error', (err: NodeJS.ErrnoException) => {
      const code = err.code === 'ENOENT' ? 'preview-tool-missing' : 'preview-render-failed';
      finishErr(fail(code, `无法启动 Word 导出脚本：${err.message}`));
    });
    child.on('close', (code, sig) => {
      if (settled) return;
      const stdout = Buffer.concat(outChunks).toString('utf8').trim();
      const stderr = Buffer.concat(errChunks).toString('utf8').trim();
      let parsed: unknown = null;
      if (stdout !== '') {
        try {
          parsed = JSON.parse(stdout);
        } catch {
          parsed = null;
        }
      }
      const result =
        parsed && typeof parsed === 'object' && !Array.isArray(parsed)
          ? (parsed as Record<string, unknown>)
          : null;
      if (code === 0) {
        if (!result || result.ok !== true) {
          finishErr(
            fail(
              'preview-render-failed',
              'Word 导出脚本返回了无效的结果 JSON',
              '请检查 scripts/docx_preview.py 输出',
            ),
          );
          return;
        }
        void (async () => {
          try {
            await assertPdfFile(tmpOut, 'Word 导出');
            await rm(absOut, { force: true });
            await rename(tmpOut, absOut);
            finishOk();
          } catch (err) {
            finishErr(err instanceof Error ? err : fail('preview-render-failed', String(err)));
          }
        })();
        return;
      }
      if (result && result.ok === false) {
        const codeText =
          typeof result.code === 'string' && result.code.trim() !== ''
            ? result.code
            : 'word-preview-failed';
        const message =
          typeof result.error === 'string' && result.error.trim() !== ''
            ? result.error
            : `Word 导出失败（退出码 ${code ?? 'null'}）`;
        const cleanupRisk = result.cleanupRisk === true;
        const hint = hasCleanupRiskHint(cleanupRisk);
        if (codeText === 'aborted') {
          finishErr(abortError(message, hint));
          return;
        }
        finishErr(fail(codeText, message, hint));
        return;
      }
      const detail = (stderr || stdout).slice(0, 300);
      finishErr(
        fail(
          'word-preview-failed',
          `Word 导出脚本失败（退出码 ${code ?? 'null'}${sig ? `，信号 ${sig}` : ''}）${detail ? `：${detail}` : ''}`,
        ),
      );
    });
  });
}
