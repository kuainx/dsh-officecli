/**
 * 独立 MCP stdio 服务端（设计稿 §4.1 / T20）。
 *
 * - 复用 T19 共享工具契约与校验器，直接使用官方 MCP SDK 低层 tools/list 与 tools/call 保留原始 Schema。
 * - stdout 只输出 MCP JSON-RPC 协议帧；诊断信息写 stderr，绝不混入协议流。
 * - 每个连接是一个独立会话：启动先恢复未完成替换事务，结束或 EOF 时关闭会话任务。
 * - 预览图片按页顺序返回 RFC 4648 base64 `image/png` 内容块。
 */
import path from 'node:path';
import type { Readable, Writable } from 'node:stream';
import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import type { Transport } from '@modelcontextprotocol/sdk/shared/transport.js';
import {
  CallToolRequestSchema,
  ErrorCode,
  ListToolsRequestSchema,
  McpError,
  type CallToolResult,
  type ListToolsResult,
} from '@modelcontextprotocol/sdk/types.js';
import { OfficeCliError, fail } from '../core/errors.js';
import { isWithinRoot } from '../core/paths.js';
import { recoverCommits } from '../core/replace.js';
import type { Context, Tasks } from '../core/tasks.js';
import { createTools, type ToolDeps } from '../core/tools.js';

export const SERVER_NAME = 'dsh-officecli';
export const SERVER_VERSION = '0.1.0';

export interface ServeOptions extends ToolDeps {
  stdin?: Readable;
  stdout?: Writable;
  /** 测试可注入 InMemoryTransport 等传输；注入后不监听 stdin。 */
  transport?: Transport;
}

export type ServeContext = Omit<Context, 'authorize' | 'allowReplace'> & {
  authorize?: Context['authorize'];
  allowReplace?: boolean;
};

function toolErrorText(err: unknown): string {
  if (err instanceof OfficeCliError) {
    const hint = err.hint ? `；建议：${err.hint}` : '';
    return `${err.message}（${err.code}）${hint}`;
  }
  return `工具执行失败：${err instanceof Error ? err.message : String(err)}`;
}

function maybeError(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

export async function serve(
  ctx: ServeContext,
  tasks: Tasks,
  options: ServeOptions = {},
): Promise<void> {
  const { stdin, stdout, transport: injectedTransport, ...toolDeps } = options;
  const input = stdin ?? process.stdin;
  const output = stdout ?? process.stdout;
  const specs = createTools(tasks, toolDeps);
  const byName: ReadonlyMap<string, (typeof specs)[number]> = new Map(
    specs.map((spec) => [spec.name, spec]),
  );
  const cwd = path.resolve(ctx.cwd);
  const sourceAuthorize = ctx.authorize;
  const safeCtx: Context = {
    ...ctx,
    cwd,
    allowReplace: ctx.allowReplace === true,
    authorize: async (filePath, action) => {
      if (!isWithinRoot(filePath, cwd)) {
        throw fail('permission-denied', `没有权限访问工作根外文件：${filePath}`);
      }
      await sourceAuthorize?.(filePath, action);
    },
  };

  // 启动即恢复上次未完成的原件替换事务；恢复报告只写 stderr，不污染协议 stdout。
  if (safeCtx.allowReplace === true) {
    try {
      const reports = await recoverCommits(safeCtx);
      for (const report of reports) process.stderr.write(`[officecli] ${report}\n`);
    } catch (err) {
      process.stderr.write(`[officecli] 启动恢复检查失败：${maybeError(err)}\n`);
    }
  }

  const server = new Server(
    { name: SERVER_NAME, version: SERVER_VERSION },
    { capabilities: { tools: {} } },
  );

  server.setRequestHandler(ListToolsRequestSchema, async (): Promise<ListToolsResult> => ({
    tools: specs.map((spec) => ({
      name: spec.name,
      description: spec.description,
      inputSchema: spec.inputSchema as unknown as ListToolsResult['tools'][number]['inputSchema'],
    })),
  }));

  let active = 0;
  let ended = false;
  let settled = false;
  let resolveDone!: () => void;
  const done = new Promise<void>((resolve) => {
    resolveDone = resolve;
  });
  const finish = (): void => {
    if (settled) return;
    settled = true;
    resolveDone();
  };
  const checkFinish = (): void => {
    if (ended && active === 0) setImmediate(finish);
  };
  const onEnd = (): void => {
    ended = true;
    checkFinish();
  };

  if (!injectedTransport) {
    input.once('end', onEnd);
    input.once('close', onEnd);
  }
  server.onclose = onEnd;

  server.setRequestHandler(
    CallToolRequestSchema,
    async (request, extra): Promise<CallToolResult> => {
      active += 1;
      try {
        const spec = byName.get(request.params.name);
        if (!spec) {
          throw new McpError(ErrorCode.InvalidParams, `未知工具：${request.params.name}`);
        }
        const args = request.params.arguments ?? {};
        // SDK 为每个请求分配独立 signal；取消只影响当前请求，不能串到其他请求或会话清理。
        const signal = safeCtx.signal
          ? AbortSignal.any([safeCtx.signal, extra.signal])
          : extra.signal;
        const requestCtx: Context = { ...safeCtx, signal };
        try {
          const result = await spec.execute(requestCtx, args);
          const content: CallToolResult['content'] = [
            { type: 'text', text: JSON.stringify(result.data) },
          ];
          for (const image of result.images ?? []) {
            content.push({
              type: 'image',
              data: image.data.toString('base64'),
              mimeType: image.mimeType,
            });
          }
          return { content };
        } catch (err) {
          if (err instanceof McpError) throw err;
          return { content: [{ type: 'text', text: toolErrorText(err) }], isError: true };
        }
      } finally {
        active -= 1;
        checkFinish();
      }
    },
  );

  const transport = injectedTransport ?? new StdioServerTransport(input, output);
  try {
    await server.connect(transport);
    await done;
  } finally {
    if (!injectedTransport) {
      input.off('end', onEnd);
      input.off('close', onEnd);
    }
    try {
      await server.close();
    } catch {
      // 关闭传输失败不阻止会话清理。
    }
    await tasks.closeSession(safeCtx);
  }
}
