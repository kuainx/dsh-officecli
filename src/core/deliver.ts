/** 安全另存交付（设计稿 §5.3）：仅源目录或真实子目录，COPYFILE_EXCL 独占，同名自动 (2)…(99)。 */
import { copyFile, mkdir, realpath, stat } from 'node:fs/promises';
import { constants as fsConstants } from 'node:fs';
import path from 'node:path';
import { fail, throwIfAborted } from './errors.js';
import { LEDGER_NAME, readTaskLedger, type Delivery } from './ledger.js';
import { recordDelivery, verifyPublication } from './publication.js';
import { validateDraft } from './mutation.js';
import { sha256File } from './hash.js';
import { isWithinRoot, samePath } from './paths.js';
import type { Context, Task } from './tasks.js';
import type { Req } from './requests.js';

const RESERVED_NAME = /^(con|prn|aux|nul|com[1-9]|lpt[1-9])(\..*)?$/i;

function validateFileName(name: string, format: string): void {
  if (typeof name !== 'string' || name.length === 0 || name.length > 200) {
    throw fail('invalid-file-name', 'fileName 必须是非空且不超过 200 字符');
  }
  // oxlint-disable-next-line no-control-regex -- 拒绝文件名中的控制字符与非法路径分隔符
  if (/[<>:"/\\|?*\u0000-\u001f]/.test(name) || name.includes('/') || name.includes('\\')) {
    throw fail(
      'invalid-file-name',
      `fileName 不得包含路径分隔符或非法字符：${JSON.stringify(name)}`,
    );
  }
  if (name === '.' || name === '..' || /[ .]$/.test(name)) {
    throw fail(
      'invalid-file-name',
      `fileName 不能以点或空格结尾，也不能是 . / ..：${JSON.stringify(name)}`,
    );
  }
  if (RESERVED_NAME.test(name))
    throw fail('invalid-file-name', `fileName 是 Windows 保留设备名：${name}`);
  const ext = path.extname(name).toLowerCase();
  if (ext !== `.${format}`) {
    throw fail('invalid-file-name', `fileName 扩展名必须与源文档一致（.${format}）：${name}`);
  }
  const stem = name.slice(0, -ext.length);
  if (stem.trim() === '') throw fail('invalid-file-name', 'fileName 主体不能为空');
}

export async function deliver(ctx: Context, t: Task, req: Req<'deliver'>): Promise<Delivery> {
  const signal = ctx.signal;
  throwIfAborted(signal, '交付已取消');
  const workspaceDir = t.workspaceDir;
  if (t.mode !== 'edit' || !workspaceDir) throw fail('tool-denied', '只有编辑任务可以交付');
  // 发布前先读取并核验台账身份：台账缺失、损坏或身份不符时，在创建任何输出前拒绝。
  await readTaskLedger(t);
  throwIfAborted(signal, '交付已取消');
  // 先校验草稿；校验失败不产生任何输出文件。
  const draftHash = await sha256File(t.workFile, signal);
  throwIfAborted(signal, '交付已取消');
  const validationWarnings = await validateDraft(t, signal);
  throwIfAborted(signal, '交付已取消');
  if ((await sha256File(t.workFile, signal)) !== draftHash) {
    throw fail('draft-changed', '校验期间草稿发生变化，未交付文件');
  }
  throwIfAborted(signal, '交付已取消');
  const draftStat = await stat(t.workFile);
  throwIfAborted(signal, '交付已取消');
  const ledgerPath = path.join(workspaceDir, LEDGER_NAME);

  const sourceDir = path.resolve(t.source.dir);
  let targetDir = sourceDir;
  if (req.dir !== undefined) {
    if (typeof req.dir !== 'string' || req.dir.trim() === '' || req.dir.includes('\0')) {
      throw fail('invalid-deliver-dir', 'dir 必须是非空字符串且不含 NUL');
    }
    targetDir = path.resolve(sourceDir, req.dir);
    if (!isWithinRoot(targetDir, sourceDir)) {
      throw fail('deliver-outside', `只允许交付到源文件所在目录或其子目录：${req.dir}`);
    }
    const rel = path.relative(sourceDir, targetDir);
    if (rel.split(/[\\/]+/).some((seg) => /^dsh-/i.test(seg))) {
      throw fail('deliver-into-workspace', '禁止把交付文件写入任务工作目录（dsh-*）内');
    }
  }

  const fileName = req.fileName ?? t.source.name;
  validateFileName(fileName, t.source.format);
  const ext = path.extname(fileName);
  const stem = fileName.slice(0, -ext.length);

  for (let n = 1; n <= 99; n += 1) {
    throwIfAborted(signal, '交付已取消');
    const candidate = path.join(targetDir, n === 1 ? fileName : `${stem} (${n})${ext}`);
    await ctx.authorize(candidate, 'write');
    throwIfAborted(signal, '交付已取消');
    if (n === 1) {
      const dirs: string[] = [];
      let dir = sourceDir;
      for (const seg of path.relative(sourceDir, targetDir).split(path.sep).filter(Boolean)) {
        dir = path.join(dir, seg);
        dirs.push(dir);
      }
      for (const d of dirs) {
        await ctx.authorize(d, 'write');
        throwIfAborted(signal, '交付已取消');
      }
      // 授权可能等待用户交互，创建目录前重新核对台账。
      await readTaskLedger(t);
      throwIfAborted(signal, '交付已取消');
      const realSourceDir = await realpath(sourceDir);
      throwIfAborted(signal, '交付已取消');
      if (!samePath(realSourceDir, sourceDir)) {
        throw fail('deliver-outside', `源目录真实路径与预期不符：${sourceDir}`);
      }
      for (const d of dirs) {
        throwIfAborted(signal, '交付已取消');
        try {
          await mkdir(d);
        } catch (err) {
          if ((err as NodeJS.ErrnoException)?.code !== 'EEXIST') throw err;
        }
        throwIfAborted(signal, '交付已取消');
        const realDir = await realpath(d);
        throwIfAborted(signal, '交付已取消');
        if (!samePath(realDir, d)) {
          throw fail('deliver-outside', `目录真实路径与预期不符：${d}`);
        }
      }
    } else {
      await readTaskLedger(t);
      throwIfAborted(signal, '交付已取消');
    }
    const realTargetDir = await realpath(targetDir);
    throwIfAborted(signal, '交付已取消');
    if (!samePath(realTargetDir, targetDir)) {
      throw fail('deliver-outside', `目标目录经真实路径解析后越界：${targetDir}`);
    }
    try {
      await copyFile(t.workFile, candidate, fsConstants.COPYFILE_EXCL);
    } catch (err) {
      if ((err as NodeJS.ErrnoException)?.code === 'EEXIST') continue;
      throw fail(
        'deliver-failed',
        `复制交付文件失败：${candidate}（${err instanceof Error ? err.message : String(err)}）`,
      );
    }
    // 独占复制成功即进入不可逆提交：之后必须完成校验与台账记账，不能再因取消中断。
    const createdAt = new Date().toISOString();
    const base = {
      path: candidate,
      size: draftStat.size,
      sha256: draftHash,
      validationWarnings: [...validationWarnings],
      createdAt,
    };
    const recovery = { deliveredPath: candidate, ledgerPath };
    await verifyPublication(base, recovery);
    return recordDelivery(t, base, recovery);
  }
  throw fail(
    'name-exhausted',
    `同名文件已达到 (99) 上限，请更换 fileName 或先清理旧文件：${fileName}`,
  );
}
