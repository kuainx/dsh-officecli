/**
 * DSH 配置卡片控制面（设计稿 §9.1 / §9.2 / T22）：
 *
 * - 在宿主 webServer 上注册两条精确路由：GET /api/officecli/status 与
 *   POST /api/officecli/action；第一道关卡统一走 @hyzyn/dsh-kit 的 admitRoute。
 * - 注册 /officecli 斜杠命令，映射 状态/安装/检查更新/更新/回退/检测预览。
 * - 卡片与命令共用同一个 Runtime 与 control()；settings.json 由 Runtime 持久化，
 *   宿主 settingsEntryScope 仅尽力同步（缺失或失败都不影响重启读回）。
 * - 设置写入串行化，避免两个并发 patch 的读-改-写互相覆盖。
 */
import type { Context } from '@deepseek-ai/cordis';
import {
  admitRoute,
  getService,
  readJsonBody,
  settingsEntryScope,
  writeJson,
  type ReqLike,
  type ResLike,
} from '@hyzyn/dsh-kit';
import { control, type ControlAction, type ControlDeps } from '../core/control.js';
import type { ProbeDeps } from '../core/preview/render.js';
import type { ControlResult, Runtime } from '../core/runtime.js';

export const STATUS_PATH = '/api/officecli/status';
export const ACTION_PATH = '/api/officecli/action';

export interface ControlRoute {
  kind: 'exact';
  method: 'GET' | 'POST';
  path: string;
  handler(request: unknown, response: unknown): Promise<void>;
}

export interface ControlWebServer {
  register(route: ControlRoute): unknown;
}

interface CommandInvocation {
  rawInput?: string;
  signal?: AbortSignal;
}

type CommandResult = { kind: 'success' | 'error'; text: string };

interface CommandDefinition {
  name: string;
  description: string;
  handler: (invocation: CommandInvocation) => Promise<CommandResult> | CommandResult;
}

interface CommandsLike {
  register(definition: CommandDefinition): unknown;
}

interface HostLike {
  get?(service: string): unknown;
  inject?(deps: string[], callback: (scoped: HostLike) => void): unknown;
  effect?(fn: () => (() => void) | void, label?: string): unknown;
}

export interface ControlOptions {
  probe?: ControlDeps['probe'];
  probeDeps?: ProbeDeps;
  env?: NodeJS.ProcessEnv;
  platform?: NodeJS.Platform;
  log?: (message: string, error?: unknown) => void;
}

interface ApiResult {
  status: number;
  body: Record<string, unknown>;
}

const USAGE =
  '用法：/officecli 状态 | 安装 [版本] | 检查更新 | 更新 [版本] | 回退 <版本> | 检测预览';

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function isObjectLike(value: unknown): value is object {
  return typeof value === 'object' && value !== null;
}

function once(fn: () => void): () => void {
  let called = false;
  return () => {
    if (called) return;
    called = true;
    fn();
  };
}

function hostService(ctxLike: unknown, service: string): unknown {
  if (ctxLike === null || ctxLike === undefined) return undefined;
  try {
    return getService(ctxLike as Context, service);
  } catch {
    return undefined;
  }
}

function defaultLog(message: string, error?: unknown): void {
  const detail =
    error === undefined ? '' : `：${error instanceof Error ? error.message : String(error)}`;
  console.warn(`[officecli] ${message}${detail}`);
}

/**
 * 把配置卡片的两条精确路由、/officecli 命令挂到宿主上；返回统一卸载函数。
 *
 * 真实 Cordis 宿主通过 `ctx.inject(['webServer'|'commands'], ...)` 等待服务就绪；
 * 测试/旧宿主没有 inject 时回退为直接读取当前服务。
 */
export function registerControl(
  ctx: Context,
  rt: Runtime,
  options: ControlOptions = {},
): () => void {
  const host = ctx as unknown as HostLike;
  const env = options.env ?? process.env;
  const platform = options.platform ?? process.platform;
  const log = options.log ?? defaultLog;
  const baseProbeDeps: ProbeDeps = options.probeDeps ?? { env, platform };
  const controlDeps: ControlDeps = {
    probeDeps: {
      ...baseProbeDeps,
      // 探测必须跟随运行时当前生效的受管二进制，否则安装/更新后卡片仍误报“缺少 officecli”。
      locateOfficeCli: async () => {
        const explicit = baseProbeDeps.officeCliPath;
        if (typeof explicit === 'string' && explicit.trim() !== '') return explicit;
        try {
          return (await rt.resolve('dsh')).path;
        } catch {
          return null;
        }
      },
    },
    ...(options.probe !== undefined ? { probe: options.probe } : {}),
  };

  let latestVersion: string | null = null;
  let mutationTail: Promise<void> = Promise.resolve();
  let scopeTail: Promise<void> = Promise.resolve();
  const tracked: Array<() => void> = [];
  let disposed = false;

  function track(undo: () => void): void {
    if (disposed) {
      try {
        undo();
      } catch {
        // 已卸载
      }
      return;
    }
    tracked.push(undo);
  }

  function attachScopedEffect(scoped: HostLike, dispose: () => void, label: string): void {
    if (typeof scoped.effect !== 'function') return;
    try {
      scoped.effect(() => dispose, label);
    } catch {
      // context 已失活时由返回给调用方的 disposer 清理
    }
  }

  /** 宿主设置项同步：失败只记日志，本地 settings.json 已由 Runtime 落盘。 */
  function syncHostSettings(patch: Record<string, unknown>): Promise<void> {
    if (Object.keys(patch).length === 0) return Promise.resolve();
    const run = scopeTail.then(async () => {
      try {
        const scope = settingsEntryScope(ctx, 'officecli');
        if (scope === undefined) return;
        await scope.update(patch);
      } catch (error) {
        log('同步宿主设置项失败（本地 settings.json 已保存）', error);
      }
    });
    scopeTail = run.then(
      () => undefined,
      () => undefined,
    );
    return run;
  }

  async function executeAction(raw: unknown): Promise<ControlResult> {
    const runOnce = async (): Promise<ControlResult> => {
      const result = await control(rt, raw as ControlAction, controlDeps);
      if (!result.ok) return result;
      const data = isRecord(result.data) ? result.data : {};
      const actionName = isRecord(raw) && typeof raw.action === 'string' ? raw.action : '';
      if (actionName === 'settings') {
        const rawPatch = isRecord(raw) && isRecord(raw.patch) ? raw.patch : {};
        const sync: Record<string, unknown> = {};
        if (rawPatch.cleanupMode !== undefined) sync.cleanupMode = rawPatch.cleanupMode;
        if (rawPatch.previewBackend !== undefined) sync.previewBackend = rawPatch.previewBackend;
        if (rawPatch.binarySource !== undefined) sync.binarySource = rawPatch.binarySource;
        await syncHostSettings(sync);
        return result;
      }
      if (actionName === 'check') {
        if (typeof data.latest === 'string') latestVersion = data.latest;
        return result;
      }
      if (actionName === 'update' && typeof data.latest === 'string') {
        latestVersion = data.latest;
      }
      if (
        (actionName === 'install' || actionName === 'rollback' || actionName === 'update') &&
        (actionName !== 'update' || data.updated === true) &&
        isRecord(data.status) &&
        isRecord(data.status.settings) &&
        typeof data.status.settings.runtimeVersion === 'string'
      ) {
        await syncHostSettings({ runtimeVersion: data.status.settings.runtimeVersion });
      }
      return result;
    };

    const actionName = isRecord(raw) && typeof raw.action === 'string' ? raw.action : '';
    // pause/resume/cancel 必须绕过写操作串行队列：它们用于中断/挂起前面尚未完成的
    // install/update 请求，若排队等待会永远等不到前一个动作结束。
    const mutating =
      actionName === 'settings' ||
      actionName === 'install' ||
      actionName === 'update' ||
      actionName === 'rollback';
    if (!mutating) return await runOnce();
    const queued = mutationTail.then(runOnce);
    mutationTail = queued.then(
      () => undefined,
      () => undefined,
    );
    return await queued;
  }

  function failureStatus(result: ControlResult): number {
    const data = isRecord(result.data) ? result.data : {};
    const code = typeof data.code === 'string' ? data.code : '';
    if (code.startsWith('invalid-')) return 400;
    if (code === 'no-active-install' || code === 'not-paused' || code === 'not-pausable') {
      return 409;
    }
    if (code === 'not-installed' || code === 'not-found' || code === 'runtime-missing') return 404;
    return 500;
  }

  function successBody(result: ControlResult): Record<string, unknown> {
    return {
      ok: true,
      text: result.text,
      ...(result.data !== undefined ? { data: result.data } : {}),
    };
  }

  function failureBody(result: ControlResult): Record<string, unknown> {
    return {
      ok: false,
      error: result.text,
      text: result.text,
      ...(result.data !== undefined ? { data: result.data } : {}),
    };
  }

  async function statusResult(): Promise<ApiResult> {
    const result = await executeAction({ action: 'status' });
    if (!result.ok) return { status: failureStatus(result), body: failureBody(result) };
    const data = isRecord(result.data)
      ? { ...result.data, latest: latestVersion }
      : { latest: latestVersion };
    return { status: 200, body: { ok: true, text: result.text, data } };
  }

  async function actionResult(request: unknown): Promise<ApiResult> {
    const body = await readJsonBody(request as ReqLike & AsyncIterable<Uint8Array>);
    if (body === undefined) {
      const message = '请求体不是合法 JSON。请发送 {"action":"check"} 这样的对象。';
      return { status: 400, body: { ok: false, error: message, text: message } };
    }
    const result = await executeAction(body);
    if (result.ok) return { status: 200, body: successBody(result) };
    return { status: failureStatus(result), body: failureBody(result) };
  }

  async function guarded(
    routeContext: HostLike,
    request: unknown,
    response: unknown,
    expectedMethod: 'GET' | 'POST',
    run: () => Promise<ApiResult>,
  ): Promise<void> {
    try {
      const rejection = admitRoute(routeContext as unknown as Context, request as ReqLike);
      if (rejection !== undefined) {
        writeJson(response as ResLike, rejection.status, { ok: false, error: rejection.error });
        return;
      }
      const method = isRecord(request) && typeof request.method === 'string' ? request.method : '';
      if (method !== expectedMethod) {
        writeJson(response as ResLike, 405, {
          ok: false,
          error: `这个地址只接受 ${expectedMethod} 请求。`,
        });
        return;
      }
      const result = await run();
      writeJson(response as ResLike, result.status, result.body);
    } catch (error) {
      log(`处理 OfficeCLI 控制路由 ${expectedMethod} 请求失败`, error);
      try {
        writeJson(response as ResLike, 500, {
          ok: false,
          error: error instanceof Error ? error.message : String(error),
        });
      } catch {
        // 响应已结束
      }
    }
  }

  function createRoutes(routeContext: HostLike): ControlRoute[] {
    return [
      {
        kind: 'exact',
        method: 'GET',
        path: STATUS_PATH,
        handler: async (request, response) => {
          await guarded(routeContext, request, response, 'GET', statusResult);
        },
      },
      {
        kind: 'exact',
        method: 'POST',
        path: ACTION_PATH,
        handler: async (request, response) => {
          await guarded(routeContext, request, response, 'POST', () => actionResult(request));
        },
      },
    ];
  }

  async function handleCommand(invocation: CommandInvocation): Promise<CommandResult> {
    const rawInput = typeof invocation?.rawInput === 'string' ? invocation.rawInput : '';
    const words = rawInput
      .trim()
      .split(/\s+/)
      .filter((word) => word !== '');
    const verb = words[0] ?? '状态';
    const arg = words[1];
    const result = (text: string): CommandResult => ({ kind: 'error', text });
    let action: ControlAction;
    switch (verb) {
      case '状态':
      case 'status': {
        if (words.length > 1) return result(`状态命令不接受参数。${USAGE}`);
        action = { action: 'status' };
        break;
      }
      case '检查更新':
      case 'check': {
        if (words.length > 1) return result(`检查更新命令不接受参数。${USAGE}`);
        action = { action: 'check' };
        break;
      }
      case '检测预览':
      case 'probe': {
        if (words.length > 1) return result(`检测预览命令不接受参数。${USAGE}`);
        action = { action: 'probe' };
        break;
      }
      case '安装':
      case 'install': {
        if (words.length > 2) return result(`安装命令最多接受一个版本号。${USAGE}`);
        action = arg !== undefined ? { action: 'install', version: arg } : { action: 'install' };
        break;
      }
      case '更新':
      case 'update': {
        if (words.length > 2) return result(`更新命令最多接受一个版本号。${USAGE}`);
        action = arg !== undefined ? { action: 'update', version: arg } : { action: 'update' };
        break;
      }
      case '回退':
      case 'rollback': {
        if (arg === undefined) return result(`回退需要指定版本号。${USAGE}`);
        if (words.length > 2) return result(`回退命令只接受一个版本号。${USAGE}`);
        action = { action: 'rollback', version: arg };
        break;
      }
      default:
        return result(`不认识的子命令：${verb}\n${USAGE}`);
    }
    try {
      const outcome = await executeAction(action);
      return outcome.ok
        ? { kind: 'success', text: outcome.text }
        : { kind: 'error', text: outcome.text };
    } catch (error) {
      return result(
        `OfficeCLI 运维命令失败：${error instanceof Error ? error.message : String(error)}`,
      );
    }
  }

  function mountRoutes(scopedLike: unknown): void {
    const scoped = isObjectLike(scopedLike) ? (scopedLike as HostLike) : host;
    const web = hostService(scoped, 'webServer') ?? hostService(host, 'webServer');
    if (!isObjectLike(web) || typeof (web as ControlWebServer).register !== 'function') {
      log('宿主缺少 webServer 服务，OfficeCLI 配置卡片路由不可用');
      return;
    }
    const server = web as ControlWebServer;
    const disposes: Array<() => void> = [];
    try {
      for (const route of createRoutes(scoped)) {
        const undo = server.register(route);
        if (typeof undo === 'function') disposes.push(undo as () => void);
      }
    } catch (error) {
      log('注册 OfficeCLI 配置卡片路由失败', error);
      for (const undo of disposes.splice(0).reverse()) {
        try {
          undo();
        } catch {
          // 回滚失败不覆盖原错误
        }
      }
      return;
    }
    const undoAll = once(() => {
      for (const undo of disposes.splice(0).reverse()) {
        try {
          undo();
        } catch (error) {
          log('注销 OfficeCLI 配置卡片路由失败', error);
        }
      }
    });
    attachScopedEffect(scoped, undoAll, 'officecli.routes');
    track(undoAll);
  }

  function mountCommands(scopedLike: unknown): void {
    const scoped = isObjectLike(scopedLike) ? (scopedLike as HostLike) : host;
    const commands = hostService(scoped, 'commands') ?? hostService(host, 'commands');
    if (!isObjectLike(commands) || typeof (commands as CommandsLike).register !== 'function') {
      log('宿主缺少 commands 服务，/officecli 斜杠命令不可用');
      return;
    }
    let undo: unknown;
    try {
      undo = (commands as CommandsLike).register({
        name: 'officecli',
        description: 'OfficeCLI：查看运行时状态、安装/更新/回退与检测预览后端',
        handler: handleCommand,
      });
    } catch (error) {
      log('注册 /officecli 斜杠命令失败', error);
      return;
    }
    if (typeof undo !== 'function') return;
    const undoOnce = once(() => {
      try {
        (undo as () => void)();
      } catch (error) {
        log('注销 /officecli 斜杠命令失败', error);
      }
    });
    attachScopedEffect(scoped, undoOnce, 'officecli.command');
    track(undoOnce);
  }

  const injectFn = host.inject;
  if (typeof injectFn === 'function') {
    try {
      injectFn.call(host, ['webServer'], (scoped: HostLike) => {
        if (disposed) return;
        mountRoutes(scoped);
      });
    } catch (error) {
      log('等待 webServer 服务失败，尝试直接注册配置卡片路由', error);
      mountRoutes(host);
    }
    try {
      injectFn.call(host, ['commands'], (scoped: HostLike) => {
        if (disposed) return;
        mountCommands(scoped);
      });
    } catch (error) {
      log('等待 commands 服务失败，尝试直接注册 /officecli 命令', error);
      mountCommands(host);
    }
  } else {
    mountRoutes(host);
    mountCommands(host);
  }

  return () => {
    if (disposed) return;
    disposed = true;
    for (const undo of tracked.splice(0).reverse()) {
      try {
        undo();
      } catch (error) {
        log('卸载 OfficeCLI 控制面失败', error);
      }
    }
  };
}
