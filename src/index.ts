/**
 * DSH 插件主入口（设计稿 §3.1 / §3.2 / T21）：
 *
 * - 按 `agent/created` 与 `agent/disposed` 绑定会话生命周期与实时 cwd；同一 Agent 只注册一次，
 *   同一会话的最后一个 Agent 离开后才回收任务，插件卸载释放监听器、工具与所有会话任务。
 * - `tools/pre-execute` 拦截 `officecli_replace`，计算源与候选哈希后返回 `{ kind: "ask" }`
 *   触发宿主原生审批，并登记绑定本次执行的一次性审批票据。
 * - 预览图片经宿主 `AttachmentStore` 转存，`output.render` 同步投影为原生图片附件块。
 */
import path from 'node:path';
import type { Context } from '@deepseek-ai/cordis';
import z from '@deepseek-ai/schemastery';
import { dshHome, getService, plainConfig } from '@hyzyn/dsh-kit';
import type { PreviewToolPaths } from './core/preview/pdf.js';
import type { PreviewDeps, ProbeDeps } from './core/preview/render.js';
import { fail } from './core/errors.js';
import { readTaskLedger } from './core/ledger.js';
import { recoverCommits } from './core/replace.js';
import { createRuntime, type Runtime } from './core/runtime.js';
import { assertRealPath, isWithinRoot, sha256File } from './core/paths.js';
import { createTasks, type Context as CallContext, type Tasks } from './core/tasks.js';
import { createTools, type ToolSpec } from './core/tools.js';
import { registerControl, type ControlOptions } from './dsh/control.js';
import {
  createReplaceApprovals,
  registerTools,
  type AgentPort,
  type HostAttachmentStore,
  type ReplaceApprovals,
} from './dsh/tools.js';

export const name = 'officecli';

/** 顶层不注入任何服务：宿主缺少 tools/attachments/approval 时仍能按需降级并给出诊断。 */
export const inject: string[] = [];

export const Config = z.object({
  runtimeVersion: z
    .string()
    .default('')
    .description('要使用的 officecli 私有运行时版本（留空表示尚未安装）')
    .volatile(),
  cleanupMode: z
    .union([z.const('off'), z.const('auto'), z.const('on')])
    .default('auto')
    .description('工作目录清理模式：off（不删除）/ auto（安全闸门）/ on（总是删除）')
    .volatile(),
  previewBackend: z
    .union([z.const('auto'), z.const('word-com'), z.const('libreoffice'), z.const('html')])
    .default('auto')
    .description('预览后端偏好：auto / word-com / libreoffice / html')
    .volatile(),
  binarySource: z
    .string()
    .default('')
    .description('运行时下载源：留空为默认（官方镜像优先 + GitHub 兜底）')
    .volatile(),
  officecliPath: z
    .string()
    .default('')
    .description('本机 officecli 可执行文件路径覆盖（仅本次进程只读，不写入 settings.json）')
    .volatile(),
  pythonPath: z
    .string()
    .default('')
    .description('Word COM 导出用 Python 可执行文件路径覆盖（仅本次进程只读）')
    .volatile(),
  pdftoppmPath: z
    .string()
    .default('')
    .description('Poppler pdftoppm 可执行文件路径覆盖（仅本次进程只读）')
    .volatile(),
  sofficePath: z
    .string()
    .default('')
    .description('LibreOffice soffice 可执行文件路径覆盖（仅本次进程只读）')
    .volatile(),
});

export type CleanupMode = 'off' | 'auto' | 'on';
export type PreviewBackendPreference = 'auto' | 'word-com' | 'libreoffice' | 'html';

export interface ConfigData {
  runtimeVersion: string;
  cleanupMode: CleanupMode;
  previewBackend: PreviewBackendPreference;
  binarySource: string;
  officecliPath: string;
  pythonPath: string;
  pdftoppmPath: string;
  sofficePath: string;
}

const DEFAULT_CONFIG: ConfigData = {
  runtimeVersion: '',
  cleanupMode: 'auto',
  previewBackend: 'auto',
  binarySource: '',
  officecliPath: '',
  pythonPath: '',
  pdftoppmPath: '',
  sofficePath: '',
};

/** 插件测试/嵌入可注入核心运行时与任务表；正常宿主调用只传前两个参数。 */
export interface ApplyDeps {
  home?: string;
  runtime?: Runtime;
  tasks?: Tasks;
  preview?: PreviewDeps;
  env?: NodeJS.ProcessEnv;
  platform?: NodeJS.Platform;
  now?: () => Date;
  authorize?: CallContext['authorize'];
  makeExecutor?: CallContext['makeExecutor'];
  recycle?: CallContext['recycle'];
  lockActive?: CallContext['lockActive'];
  onReplaceStage?: CallContext['onReplaceStage'];
}

export { registerTools, createReplaceApprovals, registerControl };
export type { AgentPort, ReplaceApprovals, ControlOptions };

type HostListener = (...args: unknown[]) => unknown;

interface HostContext {
  on?(event: string, handler: HostListener): unknown;
  effect?(fn: () => (() => unknown) | void, label?: string): unknown;
  get?(service: string): unknown;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function isObjectLike(value: unknown): value is object {
  return typeof value === 'object' && value !== null;
}

function nonEmpty(value: unknown): string | undefined {
  return typeof value === 'string' && value.trim() !== '' ? value : undefined;
}

/** 还原经 schemastery 解析的配置（含 volatile 引用）并补齐默认值；非法值回退默认。 */
export function resolveConfig(raw: unknown): ConfigData {
  let plain: unknown = raw;
  try {
    plain = plainConfig(raw as never);
  } catch {
    plain = raw;
  }
  const obj = isRecord(plain) ? plain : {};
  const cleanupMode: CleanupMode =
    obj.cleanupMode === 'off' || obj.cleanupMode === 'auto' || obj.cleanupMode === 'on'
      ? obj.cleanupMode
      : DEFAULT_CONFIG.cleanupMode;
  const previewBackend: PreviewBackendPreference =
    obj.previewBackend === 'auto' ||
    obj.previewBackend === 'word-com' ||
    obj.previewBackend === 'libreoffice' ||
    obj.previewBackend === 'html'
      ? obj.previewBackend
      : DEFAULT_CONFIG.previewBackend;
  return {
    runtimeVersion: typeof obj.runtimeVersion === 'string' ? obj.runtimeVersion : '',
    cleanupMode,
    previewBackend,
    binarySource: typeof obj.binarySource === 'string' ? obj.binarySource : '',
    officecliPath: typeof obj.officecliPath === 'string' ? obj.officecliPath : '',
    pythonPath: typeof obj.pythonPath === 'string' ? obj.pythonPath : '',
    pdftoppmPath: typeof obj.pdftoppmPath === 'string' ? obj.pdftoppmPath : '',
    sofficePath: typeof obj.sofficePath === 'string' ? obj.sofficePath : '',
  };
}

function withExplicitBinary(base: Runtime, explicit: string): Runtime {
  return {
    ...base,
    resolve: async (entry, explicitPath) => base.resolve(entry, explicitPath ?? explicit),
  };
}

function buildPreviewDeps(
  config: ConfigData,
  env: NodeJS.ProcessEnv,
  platform: NodeJS.Platform,
): PreviewDeps {
  const deps: PreviewDeps = { env, platform };
  const pythonPath = nonEmpty(config.pythonPath) ?? nonEmpty(env.OFFICECLI_PYTHON);
  if (pythonPath !== undefined) deps.pythonPath = pythonPath;
  const officecliPath = nonEmpty(config.officecliPath) ?? nonEmpty(env.OFFICECLI_BIN);
  if (officecliPath !== undefined) deps.officeCliPath = officecliPath;
  const soffice = nonEmpty(config.sofficePath) ?? nonEmpty(env.OFFICECLI_SOFFICE);
  const pdftoppm = nonEmpty(config.pdftoppmPath) ?? nonEmpty(env.OFFICECLI_PDFTOPPM);
  const toolPath: PreviewToolPaths = {};
  if (soffice !== undefined) toolPath.soffice = soffice;
  if (pdftoppm !== undefined) toolPath.pdftoppm = pdftoppm;
  if (toolPath.soffice !== undefined || toolPath.pdftoppm !== undefined) deps.toolPath = toolPath;
  return deps;
}

function probeDepsFromPreview(
  preview: PreviewDeps,
  env: NodeJS.ProcessEnv,
  platform: NodeJS.Platform,
): ProbeDeps {
  const deps: ProbeDeps = { env, platform };
  if (preview.pythonPath !== undefined) deps.pythonPath = preview.pythonPath;
  if (preview.officeCliPath !== undefined) deps.officeCliPath = preview.officeCliPath;
  if (preview.toolPath !== undefined) deps.toolPath = preview.toolPath;
  return deps;
}

function hostService(ctxLike: unknown, service: string): unknown {
  if (ctxLike === undefined || ctxLike === null) return undefined;
  try {
    return getService(ctxLike as Context, service);
  } catch {
    return undefined;
  }
}

function sessionIdOf(agentValue: unknown): string | undefined {
  if (!isRecord(agentValue)) return undefined;
  const session = agentValue.session;
  if (isRecord(session) && typeof session.id === 'string' && session.id !== '') return session.id;
  return typeof agentValue.id === 'string' && agentValue.id !== '' ? agentValue.id : undefined;
}

function cwdOf(agentValue: unknown, host?: HostContext): string {
  if (isRecord(agentValue)) {
    const session = agentValue.session;
    if (isRecord(session)) {
      const workingDirectory =
        hostService(agentCtxOf(agentValue), 'workingDirectory') ??
        (host !== undefined ? hostService(host, 'workingDirectory') : undefined);
      if (isRecord(workingDirectory) && typeof workingDirectory.get === 'function') {
        try {
          const current = (workingDirectory.get as (session: unknown) => unknown)(session);
          if (typeof current === 'string' && current.trim() !== '') return current;
        } catch {
          // 回退会话头目录
        }
      }
      const header = session.header;
      if (isRecord(header) && typeof header.cwd === 'string' && header.cwd !== '')
        return header.cwd;
    }
  }
  return process.cwd();
}

function agentCtxOf(agentValue: unknown): unknown {
  if (!isRecord(agentValue)) return undefined;
  const scoped = agentValue.ctx;
  return isObjectLike(scoped) ? scoped : undefined;
}

function agentAuthorizeOf(host: HostContext, agentValue: unknown): CallContext['authorize'] {
  return async (filePath, action) => {
    function deny(reason: string): never {
      const label = action === 'read' ? '读取' : action === 'replace' ? '替换' : '写入';
      throw fail('permission-denied', `${reason}，拒绝${label}文件：${filePath}`);
    }
    const sandboxPolicy =
      hostService(agentCtxOf(agentValue), 'sandboxPolicy') ?? hostService(host, 'sandboxPolicy');
    if (!isRecord(sandboxPolicy) || typeof sandboxPolicy.resolve !== 'function') {
      deny('没有可用的沙箱策略');
    }
    const session =
      isRecord(agentValue) && isRecord(agentValue.session) ? agentValue.session : undefined;
    if (session === undefined) {
      deny('会话缺少标识');
    }
    let policy: unknown;
    try {
      policy = await (sandboxPolicy.resolve as (request: { session: unknown }) => unknown)({
        session,
      });
    } catch (err) {
      deny(`无法解析沙箱策略${err instanceof Error ? `：${err.message}` : ''}`);
    }
    if (!isRecord(policy)) deny('沙箱策略无效');
    const mode = policy.mode;
    if (mode !== 'read-only' && mode !== 'workspace-write' && mode !== 'danger-full-access') {
      deny(`未知的沙箱模式“${String(mode)}”`);
    }
    if (action === 'read') return;
    if (mode === 'danger-full-access') return;
    if (mode === 'read-only') deny('当前为 read-only 模式');
    if (
      policy.additionalWritableRoots !== undefined &&
      !Array.isArray(policy.additionalWritableRoots)
    )
      deny('additionalWritableRoots 不合法');
    const rawRoots = [
      ...(typeof policy.workspaceRoot === 'string' ? [policy.workspaceRoot] : []),
      ...(Array.isArray(policy.additionalWritableRoots) ? policy.additionalWritableRoots : []),
    ];
    const roots: string[] = [];
    for (const root of rawRoots) {
      if (
        typeof root !== 'string' ||
        root.trim() === '' ||
        !path.isAbsolute(root) ||
        root.includes('\0')
      )
        deny('工作根目录不合法');
      roots.push(root);
    }
    if (roots.length === 0) deny('workspace-write 模式缺少工作根目录');
    if (!roots.some((root) => isWithinRoot(filePath, root)))
      deny('文件不在 workspace-write 可写根内');
  };
}

function providerModelOf(agentValue: unknown): { provider?: string; model?: string } {
  if (!isRecord(agentValue)) return {};
  const options = isRecord(agentValue.options) ? agentValue.options : {};
  let provider =
    typeof options.provider === 'string' && options.provider !== '' ? options.provider : undefined;
  let model = typeof options.model === 'string' && options.model !== '' ? options.model : undefined;
  const session = isRecord(agentValue.session) ? agentValue.session : undefined;
  if (session !== undefined) {
    if (typeof session.requestContext === 'function') {
      try {
        const latest = session.requestContext();
        if (isRecord(latest)) {
          if (typeof latest.provider === 'string' && latest.provider !== '')
            provider = latest.provider;
          if (typeof latest.model === 'string' && latest.model !== '') model = latest.model;
        }
      } catch {
        // 尚无请求上下文时继续回退选项
      }
    }
    if (
      (provider === undefined || model === undefined) &&
      typeof session.requestHeader === 'function'
    ) {
      try {
        const header = session.requestHeader();
        if (isRecord(header) && isRecord(header.config)) {
          if (provider === undefined && typeof header.config.provider === 'string') {
            provider = header.config.provider;
          }
          if (model === undefined && typeof header.config.model === 'string')
            model = header.config.model;
        }
      } catch {
        // 尚无请求头时回退选项
      }
    }
  }
  return {
    ...(provider !== undefined ? { provider } : {}),
    ...(model !== undefined ? { model } : {}),
  };
}

export function apply(
  ctx: Context,
  config?: ConfigData | Record<string, unknown>,
  overrides: ApplyDeps = {},
): void {
  const host = ctx as unknown as HostContext;
  const log = (message: string, error?: unknown): void => {
    const detail =
      error === undefined ? '' : `：${error instanceof Error ? error.message : String(error)}`;
    console.warn(`[officecli] ${message}${detail}`);
  };

  const resolvedConfig = resolveConfig(config);
  const env = overrides.env ?? process.env;
  const platform = overrides.platform ?? process.platform;
  const home = overrides.home ?? path.join(dshHome(), 'officecli');
  const baseRuntime =
    overrides.runtime ??
    createRuntime(home, {
      env,
      platform,
      arch: process.arch,
      ...(overrides.now !== undefined ? { now: overrides.now } : {}),
    });
  const explicitOffice = nonEmpty(resolvedConfig.officecliPath) ?? nonEmpty(env.OFFICECLI_BIN);
  const runtime =
    explicitOffice !== undefined ? withExplicitBinary(baseRuntime, explicitOffice) : baseRuntime;
  const tasks = overrides.tasks ?? createTasks();
  const preview = overrides.preview ?? buildPreviewDeps(resolvedConfig, env, platform);
  const specs: ToolSpec[] = createTools(tasks, { preview });
  const approvals: ReplaceApprovals = createReplaceApprovals();

  const makeBaseContext = (sessionId: string, cwd: string, agentValue?: unknown): CallContext => ({
    sessionId,
    cwd,
    entry: 'dsh',
    home,
    runtime,
    authorize: overrides.authorize ?? agentAuthorizeOf(host, agentValue),
    ...(platform !== undefined ? { platform } : {}),
    ...(overrides.now !== undefined ? { now: overrides.now } : {}),
    ...(overrides.makeExecutor !== undefined ? { makeExecutor: overrides.makeExecutor } : {}),
    ...(overrides.recycle !== undefined ? { recycle: overrides.recycle } : {}),
    ...(overrides.lockActive !== undefined ? { lockActive: overrides.lockActive } : {}),
    ...(overrides.onReplaceStage !== undefined ? { onReplaceStage: overrides.onReplaceStage } : {}),
  });

  // 启动恢复：会话启动前没有宿主沙箱授权，不得用 process.cwd 冒充授权；仅显式可信注入时才恢复。
  if (overrides.authorize !== undefined) {
    const recovery = recoverCommits(makeBaseContext('officecli-startup', process.cwd()));
    void recovery
      .then((reports) => {
        for (const report of reports) log(`替换事务恢复：${report}`);
      })
      .catch((error: unknown) => {
        log('启动恢复未完成替换事务检查', error);
      });
  } else {
    log('尚无会话与写入授权，跳过启动替换事务恢复');
  }

  async function interceptPreExecute(
    execValue: unknown,
    next: () => Promise<unknown>,
  ): Promise<unknown> {
    const exec = isRecord(execValue) ? execValue : {};
    if (exec.name !== 'officecli_replace') return await next();
    const args = isRecord(exec.arguments) ? exec.arguments : undefined;
    if (args === undefined || args.confirm !== true) return await next();
    const taskId = typeof args.task === 'string' ? args.task : '';
    const execAgent = isObjectLike(exec.agent) ? exec.agent : undefined;
    const sessionId = sessionIdOf(execAgent);
    const callId = typeof exec.callId === 'string' ? exec.callId : '';
    if (taskId === '' || sessionId === undefined || callId === '' || execAgent === undefined) {
      return await next();
    }
    const task = tasks.getTask(sessionId, taskId);
    if (task === undefined || task.closed || task.closing || task.mode !== 'edit') {
      return await next();
    }
    const authorizer = overrides.authorize ?? agentAuthorizeOf(host, execAgent);
    try {
      await authorizer(task.source.path, 'replace');
      await assertRealPath(task.source.path, '源文件');
      await assertRealPath(task.workFile, '工作目录草稿');
    } catch (error) {
      return { kind: 'deny', reason: error instanceof Error ? error.message : String(error) };
    }
    try {
      await readTaskLedger(task);
    } catch (error) {
      return {
        kind: 'deny',
        reason: `无法核验任务台账，已拒绝替换：${error instanceof Error ? error.message : String(error)}`,
      };
    }
    let sourceHash: string;
    let candidateHash: string;
    try {
      sourceHash = await sha256File(task.source.path);
      candidateHash = await sha256File(task.workFile);
    } catch {
      return await next();
    }
    if (sourceHash.toLowerCase() !== task.source.sha256.toLowerCase()) {
      return await next();
    }
    const rest = await next();
    if (isRecord(rest) && rest.kind === 'deny') return rest;
    approvals.record({
      sessionId,
      callId,
      taskId,
      sourceHash,
      candidateHash,
      agent: execAgent,
    });
    return {
      kind: 'ask',
      reason: [
        `OfficeCLI 将把原文件移入回收站并用当前草稿替换它：${task.source.path}`,
        `源：${sourceHash.slice(0, 8)}`,
        `候选：${candidateHash.slice(0, 8)}`,
        '本次批准仅绑定当前这一次执行；若草稿或原件随后变化，执行将自动拒绝。确认继续？',
      ].join('\n'),
    };
  }

  const attached = new Map<object, { sessionId: string; disposeTools: () => void }>();
  const sessionUsers = new Map<string, number>();

  async function closeSession(sessionId: string, agentValue?: unknown): Promise<void> {
    const closeCtx = makeBaseContext(sessionId, cwdOf(agentValue, host), agentValue);
    try {
      await tasks.closeSession(closeCtx);
    } catch (error) {
      log(`关闭会话 ${sessionId} 的任务失败`, error);
    }
  }

  function attachAgent(agentValue: unknown): void {
    if (!isObjectLike(agentValue)) return;
    const agentLike = agentValue;
    if (attached.has(agentLike)) return;
    const sessionId = sessionIdOf(agentLike);
    if (sessionId === undefined) {
      log('agent 缺少会话标识，跳过 OfficeCLI 工具注册');
      return;
    }

    const toolsService = hostService(agentCtxOf(agentLike), 'tools') ?? hostService(host, 'tools');
    let disposeTools: () => void = () => undefined;
    if (!isRecord(toolsService) || typeof toolsService.register !== 'function') {
      log(`宿主未提供 tools 服务，跳过会话 ${sessionId} 的 OfficeCLI 工具注册`);
    } else {
      const toolRegistry = toolsService as {
        register: (definition: unknown) => unknown;
      };
      const port: AgentPort = {
        sessionId,
        cwd: () => cwdOf(agentLike, host),
        register(definition) {
          const dispose = toolRegistry.register(definition);
          return typeof dispose === 'function' ? (dispose as () => void) : () => undefined;
        },
        attachments: () => {
          const scoped = hostService(agentCtxOf(agentLike), 'attachments');
          const value = scoped !== undefined ? scoped : hostService(host, 'attachments');
          return value as HostAttachmentStore | undefined;
        },
        inputModalities: async (signal?: AbortSignal) => {
          const route = providerModelOf(agentLike);
          if (route.provider === undefined || route.model === undefined) return undefined;
          const llm = hostService(agentCtxOf(agentLike), 'llm') ?? hostService(host, 'llm');
          if (!isRecord(llm) || typeof llm.resolveModelInfo !== 'function') return undefined;
          try {
            const resolver = llm as {
              resolveModelInfo(
                provider: string,
                model: string,
                callSignal?: AbortSignal,
              ): Promise<unknown>;
            };
            const info = await resolver.resolveModelInfo(route.provider, route.model, signal);
            if (!isRecord(info) || !Array.isArray(info.inputModalities)) return undefined;
            return info.inputModalities.filter((item): item is string => typeof item === 'string');
          } catch {
            return undefined;
          }
        },
        approvals,
        home,
        runtime,
        authorize: overrides.authorize ?? agentAuthorizeOf(host, agentLike),
        ...(platform !== undefined ? { platform } : {}),
        ...(overrides.now !== undefined ? { now: overrides.now } : {}),
        ...(overrides.makeExecutor !== undefined ? { makeExecutor: overrides.makeExecutor } : {}),
        ...(overrides.recycle !== undefined ? { recycle: overrides.recycle } : {}),
        ...(overrides.lockActive !== undefined ? { lockActive: overrides.lockActive } : {}),
        ...(overrides.onReplaceStage !== undefined
          ? { onReplaceStage: overrides.onReplaceStage }
          : {}),
      };
      try {
        disposeTools = registerTools(port, specs);
      } catch (error) {
        log(`为会话 ${sessionId} 注册 OfficeCLI 工具失败`, error);
      }
    }

    attached.set(agentLike, { sessionId, disposeTools });
    sessionUsers.set(sessionId, (sessionUsers.get(sessionId) ?? 0) + 1);
  }

  async function detachAgent(agentValue: unknown): Promise<void> {
    if (!isObjectLike(agentValue)) return;
    const record = attached.get(agentValue);
    if (record === undefined) return;
    attached.delete(agentValue);
    try {
      record.disposeTools();
    } catch (error) {
      log('注销 OfficeCLI 工具失败', error);
    }
    const remaining = (sessionUsers.get(record.sessionId) ?? 1) - 1;
    if (remaining > 0) {
      sessionUsers.set(record.sessionId, remaining);
      return;
    }
    sessionUsers.delete(record.sessionId);
    approvals.clearSession(record.sessionId);
    await closeSession(record.sessionId, agentValue);
  }

  const disposers: (() => void)[] = [];
  const onPre = host.on?.('tools/pre-execute', interceptPreExecute as HostListener);
  if (typeof onPre === 'function') disposers.push(onPre as () => void);

  const onCreated = host.on?.('agent/created', ((payload: unknown) => {
    const agentValue = isRecord(payload) ? payload.agent : undefined;
    if (agentValue === undefined) return;
    try {
      attachAgent(agentValue);
    } catch (error) {
      log('处理 agent/created 失败', error);
    }
  }) as HostListener);
  if (typeof onCreated === 'function') disposers.push(onCreated as () => void);

  const onDisposed = host.on?.('agent/disposed', ((payload: unknown) => {
    const agentValue = isRecord(payload) ? payload.agent : undefined;
    if (agentValue === undefined) return Promise.resolve();
    return detachAgent(agentValue).catch((error: unknown) => {
      log('处理 agent/disposed 失败', error);
    });
  }) as HostListener);
  if (typeof onDisposed === 'function') disposers.push(onDisposed as () => void);

  // 配置卡片控制面：两条精确路由与 /officecli 命令，与工具层共用同一 Runtime。
  try {
    const disposeControl = registerControl(ctx, runtime, {
      env,
      platform,
      probeDeps: probeDepsFromPreview(preview, env, platform),
      log,
    });
    if (typeof disposeControl === 'function') disposers.push(disposeControl);
  } catch (error) {
    log('初始化 OfficeCLI 控制面失败', error);
  }

  const shutdown = async (): Promise<void> => {
    for (const dispose of disposers.splice(0)) {
      try {
        dispose();
      } catch (error) {
        log('释放 OfficeCLI 监听器失败', error);
      }
    }
    await Promise.all(
      [...attached.keys()].map((agentValue) =>
        detachAgent(agentValue).catch((error: unknown) => {
          log('卸载时释放 OfficeCLI 会话失败', error);
        }),
      ),
    );
    approvals.clear();
  };
  host.effect?.(() => shutdown, 'officecli.lifecycle');
}
