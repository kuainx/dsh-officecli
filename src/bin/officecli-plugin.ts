#!/usr/bin/env node
/**
 * 独立 CLI 入口（设计稿 §9.2 / T20）：同一份核心的 `mcp` 与 `runtime` 运维命令。
 *
 * - 不加载 Cordis、DSH 宿主或客户端模块，仅依赖 core 与独立 MCP 服务端。
 * - 路径覆盖优先级：命令行参数 > 环境变量（§9.2 四组可执行路径）；不写入 settings.json。
 * - runtime 命令复用 control(rt, action)：安装/更新版本可选、回退必须提供版本。
 */
import { randomBytes } from 'node:crypto';
import { realpathSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { control, type ControlAction } from '../core/control.js';
import type { PreviewToolPaths } from '../core/preview/pdf.js';
import type { PreviewDeps, ProbeDeps } from '../core/preview/render.js';
import { createRuntime, defaultDataHome, type Runtime } from '../core/runtime.js';
import { createTasks, type Context } from '../core/tasks.js';
import { serve } from '../mcp/server.js';

export const USAGE = `用法：
  dsh-officecli mcp [--allow-replace] [路径选项]
  dsh-officecli runtime <status|install [version]|check|update [version]|rollback <version>|probe> [路径选项]

路径选项（命令行优先于同名环境变量）：
  --officecli-bin <path>   环境变量 OFFICECLI_BIN
  --python-bin <path>      环境变量 OFFICECLI_PYTHON
  --pdftoppm-bin <path>    环境变量 OFFICECLI_PDFTOPPM
  --soffice-bin <path>     环境变量 OFFICECLI_SOFFICE

其他：
  --allow-replace         仅 mcp：允许原件替换（或环境变量 OFFICECLI_ALLOW_REPLACE=1）
`;

type RuntimeSub = 'status' | 'install' | 'check' | 'update' | 'rollback' | 'probe';

interface CliPaths {
  officecliPath?: string;
  pythonPath?: string;
  pdftoppmPath?: string;
  sofficePath?: string;
}

interface ParsedCli {
  command: 'mcp' | 'runtime';
  sub?: RuntimeSub;
  version?: string;
  paths: CliPaths;
  allowReplace: boolean;
  help: boolean;
}

class UsageError extends Error {}

const PATH_FLAGS: Readonly<Record<string, keyof CliPaths>> = {
  '--officecli-bin': 'officecliPath',
  '--python-bin': 'pythonPath',
  '--pdftoppm-bin': 'pdftoppmPath',
  '--soffice-bin': 'sofficePath',
};

const PATH_ENV: Readonly<Record<keyof CliPaths, string>> = {
  officecliPath: 'OFFICECLI_BIN',
  pythonPath: 'OFFICECLI_PYTHON',
  pdftoppmPath: 'OFFICECLI_PDFTOPPM',
  sofficePath: 'OFFICECLI_SOFFICE',
};

const RUNTIME_SUBS: readonly string[] = [
  'status',
  'install',
  'check',
  'update',
  'rollback',
  'probe',
];

function nonEmpty(value: unknown): string | undefined {
  return typeof value === 'string' && value.trim() !== '' ? value : undefined;
}

function resolvePaths(flagPaths: Partial<CliPaths>, env: NodeJS.ProcessEnv): CliPaths {
  const paths: CliPaths = {};
  for (const key of Object.keys(PATH_ENV) as Array<keyof CliPaths>) {
    const chosen = flagPaths[key] ?? nonEmpty(env[PATH_ENV[key]]);
    if (chosen !== undefined) paths[key] = chosen;
  }
  return paths;
}

function parseCli(argv: string[], env: NodeJS.ProcessEnv): ParsedCli {
  const positionals: string[] = [];
  const flagPaths: Partial<CliPaths> = {};
  let allowReplaceFlag = false;
  let help = false;

  for (let i = 0; i < argv.length; i += 1) {
    const token = argv[i] as string;
    if (token === '--help' || token === '-h') {
      help = true;
      continue;
    }
    if (token === '--allow-replace') {
      allowReplaceFlag = true;
      continue;
    }
    if (token.startsWith('--')) {
      const eq = token.indexOf('=');
      const name = eq >= 0 ? token.slice(0, eq) : token;
      const key = PATH_FLAGS[name];
      if (!key) throw new UsageError(`未知选项：${name}`);
      let value: string | undefined;
      if (eq >= 0) {
        value = token.slice(eq + 1);
      } else {
        const next = argv[i + 1];
        if (next === undefined || next.startsWith('--')) {
          throw new UsageError(`选项 ${name} 缺少路径值`);
        }
        value = next;
        i += 1;
      }
      if (nonEmpty(value) === undefined) throw new UsageError(`选项 ${name} 需要非空路径`);
      flagPaths[key] = value;
      continue;
    }
    positionals.push(token);
  }

  if (help) {
    return {
      command: positionals[0] === 'mcp' ? 'mcp' : 'runtime',
      paths: {},
      allowReplace: false,
      help: true,
    };
  }

  const command = positionals[0];
  if (command === undefined) throw new UsageError('缺少命令：请指定 mcp 或 runtime');
  const paths = resolvePaths(flagPaths, env);
  if (command === 'mcp') {
    if (positionals.length !== 1) throw new UsageError('mcp 命令不接受额外位置参数');
    return {
      command: 'mcp',
      paths,
      allowReplace: allowReplaceFlag || env.OFFICECLI_ALLOW_REPLACE === '1',
      help: false,
    };
  }
  if (command !== 'runtime') throw new UsageError(`未知命令：${command}`);
  if (allowReplaceFlag) throw new UsageError('--allow-replace 仅适用于 mcp 命令');

  const sub = positionals[1];
  if (sub === undefined)
    throw new UsageError('runtime 需要子命令：status、install、check、update、rollback 或 probe');
  if (!RUNTIME_SUBS.includes(sub)) throw new UsageError(`未知 runtime 子命令：${sub}`);
  if (positionals.length > 3) throw new UsageError('runtime 位置参数过多');
  const version = positionals[2];
  if (sub === 'rollback') {
    if (nonEmpty(version) === undefined) throw new UsageError('runtime rollback 必须提供版本号');
  } else if (sub === 'install' || sub === 'update') {
    if (version !== undefined && nonEmpty(version) === undefined) {
      throw new UsageError(`runtime ${sub} 的版本号不能为空`);
    }
  } else if (version !== undefined) {
    throw new UsageError(`runtime ${sub} 不接受版本参数`);
  }
  return {
    command: 'runtime',
    sub: sub as RuntimeSub,
    ...(version !== undefined ? { version } : {}),
    paths,
    allowReplace: false,
    help: false,
  };
}

function withExplicitBinary(rt: Runtime, officecliPath?: string): Runtime {
  if (!officecliPath) return rt;
  return {
    ...rt,
    resolve: async (entry, explicit) => rt.resolve(entry, explicit ?? officecliPath),
  };
}

function toolPathFrom(paths: CliPaths): PreviewToolPaths | undefined {
  const toolPath: PreviewToolPaths = {};
  if (paths.sofficePath) toolPath.soffice = paths.sofficePath;
  if (paths.pdftoppmPath) toolPath.pdftoppm = paths.pdftoppmPath;
  if (!toolPath.soffice && !toolPath.pdftoppm) return undefined;
  return toolPath;
}

function buildPreviewDeps(paths: CliPaths, env: NodeJS.ProcessEnv): PreviewDeps {
  const deps: PreviewDeps = { env, platform: process.platform };
  if (paths.pythonPath) deps.pythonPath = paths.pythonPath;
  if (paths.officecliPath) deps.officeCliPath = paths.officecliPath;
  const toolPath = toolPathFrom(paths);
  if (toolPath) deps.toolPath = toolPath;
  return deps;
}

function buildProbeDeps(
  paths: CliPaths,
  env: NodeJS.ProcessEnv,
  fallbackOfficeCli?: string,
): ProbeDeps {
  const deps: ProbeDeps = { env, platform: process.platform };
  if (paths.pythonPath) deps.pythonPath = paths.pythonPath;
  const office = paths.officecliPath ?? fallbackOfficeCli;
  if (office) deps.officeCliPath = office;
  const toolPath = toolPathFrom(paths);
  if (toolPath) deps.toolPath = toolPath;
  return deps;
}

function describePaths(paths: CliPaths): string {
  const parts: string[] = [];
  if (paths.officecliPath) parts.push(`officecli=${paths.officecliPath}`);
  if (paths.pythonPath) parts.push(`python=${paths.pythonPath}`);
  if (paths.pdftoppmPath) parts.push(`pdftoppm=${paths.pdftoppmPath}`);
  if (paths.sofficePath) parts.push(`soffice=${paths.sofficePath}`);
  return parts.join('；');
}

function maybeError(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

async function runMcp(cli: ParsedCli, env: NodeJS.ProcessEnv): Promise<number> {
  const home = await defaultDataHome(env);
  const base = createRuntime(home, { env, platform: process.platform, arch: process.arch });
  const runtime = withExplicitBinary(base, cli.paths.officecliPath);
  const tasks = createTasks();
  const sessionId = `mcp-${randomBytes(8).toString('hex')}`;
  const ctx: Context = {
    sessionId,
    cwd: process.cwd(),
    entry: 'mcp',
    home,
    runtime,
    authorize: async () => {},
    approveReplace: async () => cli.allowReplace,
    allowReplace: cli.allowReplace,
    platform: process.platform,
    now: () => new Date(),
  };
  try {
    await serve(ctx, tasks, { preview: buildPreviewDeps(cli.paths, env) });
    return 0;
  } catch (err) {
    process.stderr.write(`MCP 服务异常：${maybeError(err)}\n`);
    return 1;
  }
}

async function runRuntime(cli: ParsedCli, env: NodeJS.ProcessEnv): Promise<number> {
  const home = await defaultDataHome(env);
  const base = createRuntime(home, { env, platform: process.platform, arch: process.arch });
  const runtime = withExplicitBinary(base, cli.paths.officecliPath);

  let action: ControlAction;
  switch (cli.sub) {
    case 'status':
      action = { action: 'status' };
      break;
    case 'install':
      action =
        cli.version === undefined
          ? { action: 'install' }
          : { action: 'install', version: cli.version };
      break;
    case 'check':
      action = { action: 'check' };
      break;
    case 'update':
      action =
        cli.version === undefined
          ? { action: 'update' }
          : { action: 'update', version: cli.version };
      break;
    case 'rollback':
      action = { action: 'rollback', version: cli.version as string };
      break;
    case 'probe':
      action = { action: 'probe' };
      break;
    default:
      throw new UsageError('未知 runtime 子命令');
  }

  let effectivePath: string | undefined;
  if (!cli.paths.officecliPath) {
    try {
      effectivePath = (await base.status()).effective?.path;
    } catch {
      effectivePath = undefined;
    }
  }
  const probeDeps = buildProbeDeps(cli.paths, env, effectivePath);
  const result = await control(runtime, action, { probeDeps });
  const summary = describePaths(cli.paths);
  const text = summary
    ? `${result.text}\n显式路径覆盖（只读启动参数/环境变量）：${summary}`
    : result.text;
  if (result.ok) {
    process.stdout.write(`${text}\n`);
    return 0;
  }
  process.stderr.write(`${text}\n`);
  return 1;
}

export async function main(argv: string[], env: NodeJS.ProcessEnv): Promise<number> {
  let cli: ParsedCli;
  try {
    cli = parseCli(argv, env);
  } catch (err) {
    if (err instanceof UsageError) {
      process.stderr.write(`${err.message}\n\n${USAGE}`);
      return 2;
    }
    process.stderr.write(`参数解析失败：${maybeError(err)}\n`);
    return 2;
  }
  if (cli.help) {
    process.stdout.write(USAGE);
    return 0;
  }
  if (cli.command === 'mcp') return await runMcp(cli, env);
  return await runRuntime(cli, env);
}

function isDirectRun(): boolean {
  const entry = process.argv[1];
  if (!entry) return false;
  try {
    const invoked = realpathSync(entry);
    const self = realpathSync(fileURLToPath(import.meta.url));
    return process.platform === 'win32'
      ? invoked.toLowerCase() === self.toLowerCase()
      : invoked === self;
  } catch {
    return false;
  }
}

if (isDirectRun()) {
  main(process.argv.slice(2), process.env).then(
    (code) => {
      process.exitCode = code;
    },
    (err: unknown) => {
      process.stderr.write(`dsh-officecli 执行失败：${maybeError(err)}\n`);
      process.exitCode = 1;
    },
  );
}
