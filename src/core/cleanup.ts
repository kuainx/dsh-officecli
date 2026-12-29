/**
 * 任务关闭与安全清理（设计稿 §5.3）。
 * 三道闸门：① 台账证明目录由本插件创建；② 最新草稿已有工作目录外哈希一致的交付，或显式 discard；
 * ③ 目录内无未登记文件、无符号链接/目录联接。任一不满足即保留并给出原因。
 */
import { lstat, readdir, realpath, rm } from 'node:fs/promises';
import path from 'node:path';
import { readLedger, LEDGER_NAME, type Ledger } from './ledger.js';
import { assertTaskPaths, sha256File } from './paths.js';
import type { CloseOptions, CloseResult, Context, Task } from './tasks.js';

const READ_TEMP_RE = /^dsh-officecli-read-[0-9a-f]{8}(?:-\d+)?$/;

function samePath(a: string, b: string): boolean {
  const x = path.resolve(a);
  const y = path.resolve(b);
  return process.platform === 'win32' ? x.toLowerCase() === y.toLowerCase() : x === y;
}

function inside(child: string, parent: string): boolean {
  const rel = path.relative(parent, child);
  return rel !== '' && !rel.startsWith('..') && !path.isAbsolute(rel);
}

async function lstatOrNull(p: string) {
  try {
    return await lstat(p);
  } catch {
    return null;
  }
}

interface GateResult {
  ok: boolean;
  reason: string;
}

async function verifyGate3(workspace: string, t: Task, ledger: Ledger): Promise<GateResult> {
  const registeredCheckpoints = new Set<string>();
  const checkpointsDir = path.join(workspace, 'checkpoints');
  for (const cp of ledger.checkpoints) {
    if (path.dirname(path.resolve(cp.path)) !== path.resolve(checkpointsDir)) {
      return { ok: false, reason: `台账检查点路径越界：${cp.path}` };
    }
    registeredCheckpoints.add(path.basename(cp.path));
  }
  const sourceName = path.basename(t.source.name);
  const expectedDraft = path.resolve(workspace, 'draft', sourceName);

  const walk = async (dir: string, relDir: string): Promise<GateResult> => {
    let names: string[];
    try {
      names = await readdir(dir);
    } catch (err) {
      return {
        ok: false,
        reason: `无法读取工作目录内容：${err instanceof Error ? err.message : String(err)}`,
      };
    }
    for (const name of names.sort()) {
      const abs = path.join(dir, name);
      const rel = relDir ? `${relDir}/${name}` : name;
      const info = await lstatOrNull(abs);
      if (!info) return { ok: false, reason: `无法检查目录项：${rel}` };
      if (info.isSymbolicLink())
        return { ok: false, reason: `工作目录含符号链接/目录联接，拒绝递归删除：${rel}` };
      if (relDir === '') {
        if (name === LEDGER_NAME) {
          if (!info.isFile()) return { ok: false, reason: '台账不是常规文件' };
          continue;
        }
        if (name === 'draft') {
          if (!info.isDirectory()) return { ok: false, reason: 'draft 不是目录' };
          // draft 仅允许唯一工作副本
          let draftNames: string[];
          try {
            draftNames = await readdir(abs);
          } catch {
            return { ok: false, reason: '无法读取 draft 目录' };
          }
          for (const dn of draftNames) {
            const dp = path.join(abs, dn);
            const di = await lstatOrNull(dp);
            if (!di || di.isSymbolicLink() || !di.isFile()) {
              return { ok: false, reason: `draft 中存在链接或非法项：${dn}` };
            }
            if (path.resolve(dp) !== expectedDraft) {
              return { ok: false, reason: `draft 中存在未登记文件：${dn}` };
            }
          }
          if (draftNames.length !== 1)
            return { ok: false, reason: 'draft 中工作副本缺失或数量异常' };
          continue;
        }
        if (name === 'checkpoints') {
          if (!info.isDirectory()) return { ok: false, reason: 'checkpoints 不是目录' };
          let cpNames: string[];
          try {
            cpNames = await readdir(abs);
          } catch {
            return { ok: false, reason: '无法读取 checkpoints 目录' };
          }
          for (const cn of cpNames) {
            const ci = await lstatOrNull(path.join(abs, cn));
            if (!ci || ci.isSymbolicLink() || !ci.isFile())
              return { ok: false, reason: `检查点目录存在链接或非法项：${cn}` };
            if (!registeredCheckpoints.has(cn))
              return { ok: false, reason: `checkpoints 中存在未登记文件：${cn}` };
          }
          continue;
        }
        if (name === '.internal') {
          if (!info.isDirectory()) return { ok: false, reason: '.internal 不是目录' };
          const inner = await walkInternal(abs, '.internal');
          if (!inner.ok) return inner;
          continue;
        }
        return { ok: false, reason: `工作目录存在未登记文件：${rel}` };
      }
      return { ok: false, reason: `存在未登记路径：${rel}` };
    }
    return { ok: true, reason: '' };
  };

  const walkInternal = async (dir: string, relDir: string): Promise<GateResult> => {
    let names: string[];
    try {
      names = await readdir(dir);
    } catch {
      return { ok: false, reason: `无法读取 ${relDir}` };
    }
    for (const name of names.sort()) {
      const abs = path.join(dir, name);
      const rel = `${relDir}/${name}`;
      const info = await lstatOrNull(abs);
      if (!info) return { ok: false, reason: `无法检查 ${rel}` };
      if (info.isSymbolicLink()) return { ok: false, reason: `内部暂存区含链接：${rel}` };
      if (name === 'write-lock.json')
        return { ok: false, reason: '存在回滚失败写锁标记，保留工作目录待人工恢复' };
      if (name === 'preview-cache' || name === 'media') {
        if (!info.isDirectory()) return { ok: false, reason: `${name} 不是目录` };
        const sub = await walkManaged(abs, rel);
        if (!sub.ok) return sub;
        continue;
      }
      if (/^last-good\.[^.]+$/.test(name) && info.isFile()) continue;
      if (/^media-[0-9a-f]+.*$/.test(name) && info.isFile()) continue;
      return { ok: false, reason: `内部暂存区存在未登记文件：${rel}` };
    }
    return { ok: true, reason: '' };
  };

  const walkManaged = async (dir: string, relDir: string): Promise<GateResult> => {
    const names = await readdir(dir).catch(() => null);
    if (names === null) return { ok: false, reason: `无法读取 ${relDir}` };
    for (const name of names) {
      const abs = path.join(dir, name);
      const info = await lstatOrNull(abs);
      if (!info || info.isSymbolicLink())
        return { ok: false, reason: `${relDir} 含链接或无法检查项：${name}` };
      if (info.isDirectory()) {
        const sub = await walkManaged(abs, `${relDir}/${name}`);
        if (!sub.ok) return sub;
      } else if (!info.isFile()) {
        return { ok: false, reason: `${relDir}/${name} 不是常规文件` };
      }
    }
    return { ok: true, reason: '' };
  };

  return walk(workspace, '');
}

async function gate1(
  workspace: string,
  t: Task,
): Promise<{ ok: boolean; reason: string; ledger?: Ledger }> {
  const wsInfo = await lstatOrNull(workspace);
  if (!wsInfo) return { ok: false, reason: '工作目录已不存在' };
  if (wsInfo.isSymbolicLink() || !wsInfo.isDirectory())
    return { ok: false, reason: '工作目录被替换为链接或非常规目录' };
  if (!path.basename(workspace).startsWith('dsh-'))
    return { ok: false, reason: '目录名不符合本插件工作目录前缀' };
  const ledgerInfo = await lstatOrNull(path.join(workspace, LEDGER_NAME));
  if (!ledgerInfo || ledgerInfo.isSymbolicLink() || !ledgerInfo.isFile())
    return { ok: false, reason: '缺少任务台账或其不是常规文件' };
  let ledger: Ledger;
  try {
    ledger = await readLedger(workspace);
  } catch (err) {
    return { ok: false, reason: err instanceof Error ? err.message : '台账无效' };
  }
  if (
    ledger.taskId !== t.taskId ||
    ledger.sessionId !== t.sessionId ||
    ledger.mode !== 'edit' ||
    !samePath(ledger.workspaceDir, workspace) ||
    !samePath(ledger.workFile, t.workFile)
  ) {
    return { ok: false, reason: '台账身份与当前任务/目录不一致（可能被污染）' };
  }
  return { ok: true, reason: '', ledger };
}

async function gate2(
  ctx: Context,
  workspace: string,
  t: Task,
  ledger: Ledger,
  options: CloseOptions,
): Promise<{ ok: boolean; reason: string }> {
  if (options.discard === true) return { ok: true, reason: '调用方显式 discard=true' };
  let draftHash: string;
  try {
    draftHash = await sha256File(t.workFile);
  } catch {
    return { ok: false, reason: '无法读取当前草稿，无法证明可安全删除' };
  }
  const realWorkspace = await realpath(workspace).catch(() => path.resolve(workspace));
  for (const delivery of ledger.deliveries) {
    if (typeof delivery.path !== 'string' || typeof delivery.sha256 !== 'string') continue;
    if (delivery.sha256.toLowerCase() !== draftHash.toLowerCase()) continue;
    const absDelivery = path.resolve(delivery.path);
    if (
      samePath(absDelivery, workspace) ||
      inside(absDelivery, workspace) ||
      inside(absDelivery, realWorkspace)
    )
      continue;
    const realDelivery = await realpath(absDelivery).catch(() => null);
    if (!realDelivery) continue;
    if (samePath(realDelivery, workspace) || inside(realDelivery, realWorkspace)) continue;
    const actual = await sha256File(absDelivery).catch(() => null);
    if (actual && actual.toLowerCase() === draftHash.toLowerCase())
      return { ok: true, reason: '最新草稿已有落盘且哈希一致的交付' };
  }
  return {
    ok: false,
    reason: '最新草稿没有工作目录外的有效交付，或交付文件已丢失/被改动；拒绝删除唯一新稿',
  };
}

export async function closeTask(
  ctx: Context,
  t: Task,
  options: CloseOptions = {},
): Promise<CloseResult> {
  try {
    await t.cli.disposeTask();
  } catch {
    // 释放失败不阻止关闭流程，但下面清理仍按安全闸门执行。
  }

  if (t.mode === 'read') {
    const tempDir = path.dirname(t.workFile);
    if (!READ_TEMP_RE.test(path.basename(tempDir))) {
      return {
        taskId: t.taskId,
        retained: true,
        reason: `只读临时目录名不符合预期，拒绝清理：${tempDir}`,
        workspaceDir: null,
      };
    }
    try {
      await rm(tempDir, { recursive: true, force: true });
      return {
        taskId: t.taskId,
        retained: false,
        reason: '只读临时副本已清理',
        workspaceDir: null,
      };
    } catch (err) {
      return {
        taskId: t.taskId,
        retained: true,
        reason: `只读临时副本清理失败：${err instanceof Error ? err.message : String(err)}`,
        workspaceDir: null,
      };
    }
  }

  const workspace = t.workspaceDir;
  if (!workspace)
    return { taskId: t.taskId, retained: true, reason: '编辑任务缺少工作目录', workspaceDir: null };

  try {
    await ctx.authorize(workspace, 'write');
  } catch (err) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: `工作目录写授权拒绝，保留不清理：${err instanceof Error ? err.message : String(err)}`,
      workspaceDir: workspace,
    };
  }

  try {
    await assertTaskPaths(workspace, t.workFile);
  } catch (err) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: `工作目录真实路径或草稿复核失败，保留不清理：${err instanceof Error ? err.message : String(err)}`,
      workspaceDir: workspace,
    };
  }

  let settings = { cleanupMode: 'auto' as 'off' | 'auto' | 'on' };
  try {
    settings = (await ctx.runtime.status()).settings;
  } catch {
    // 运行时状态不可读时按最保守的 auto 处理（仍需所有闸门通过）。
  }
  const mode = settings.cleanupMode;

  const g1 = await gate1(workspace, t);
  if (!g1.ok || !g1.ledger)
    return { taskId: t.taskId, retained: true, reason: g1.reason, workspaceDir: workspace };

  if (mode === 'off')
    return {
      taskId: t.taskId,
      retained: true,
      reason: 'cleanupMode=off：始终保留工作目录',
      workspaceDir: workspace,
    };
  if (mode === 'auto' && options.keepWorkspace === true) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: '调用方请求 keepWorkspace（auto 模式）',
      workspaceDir: workspace,
    };
  }
  const g2 = await gate2(ctx, workspace, t, g1.ledger, options);
  if (!g2.ok)
    return { taskId: t.taskId, retained: true, reason: g2.reason, workspaceDir: workspace };

  const g3 = await verifyGate3(workspace, t, g1.ledger);
  if (!g3.ok)
    return { taskId: t.taskId, retained: true, reason: g3.reason, workspaceDir: workspace };

  // 清理前复核根目录仍非链接，且只递归删除已核验的工作目录。
  const finalInfo = await lstatOrNull(workspace);
  if (!finalInfo || finalInfo.isSymbolicLink() || !finalInfo.isDirectory()) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: '清理前复核发现工作目录被替换为链接/非目录',
      workspaceDir: workspace,
    };
  }
  try {
    await assertTaskPaths(workspace, t.workFile);
  } catch (err) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: `清理前工作目录真实路径或草稿复核失败，保留不清理：${err instanceof Error ? err.message : String(err)}`,
      workspaceDir: workspace,
    };
  }
  try {
    await rm(workspace, { recursive: true, force: false });
    return {
      taskId: t.taskId,
      retained: false,
      reason: '已通过三道安全闸门并清理工作目录',
      workspaceDir: workspace,
    };
  } catch (err) {
    return {
      taskId: t.taskId,
      retained: true,
      reason: `清理失败，已保留工作目录：${err instanceof Error ? err.message : String(err)}`,
      workspaceDir: workspace,
    };
  }
}
