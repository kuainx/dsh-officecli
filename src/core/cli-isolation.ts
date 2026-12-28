/**
 * HTML 截图专用进程树隔离：
 * - 仅 `view <file> screenshot --render html` 启用；其他命令保持直接 spawn。
 * - Windows 走系统 Windows PowerShell 静态守护脚本：脚本先把自身放入匿名
 *   KILL_ON_JOB_CLOSE Job，再启动目标进程，后代自动继承 Job；无法建立边界时退出 125 并解释。
 * - POSIX 用仅本次创建的独立进程组（detached）承载命令，终止时只对该组发信号。
 * - 用户参数只经 base64 JSON 环境变量按数据传给守护脚本，不拼进脚本或命令字符串。
 */
import type { SpawnOptions } from 'node:child_process';
import { existsSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { fail } from './errors.js';

export type IsolationKind = 'direct' | 'windows-job' | 'posix-group';

export interface PreparedSpawn {
  command: string;
  args: string[];
  options: SpawnOptions;
  isolation: IsolationKind;
}

export const HTML_ISOLATION_FAILURE_CODE = 125;
export const HTML_ISOLATION_FAILURE_MARKER = 'OFFICECLI_HTML_ISOLATION_FAILED';
export const HTML_ISOLATION_PAYLOAD_ENV = 'OFFICECLI_HTML_GUARD_PAYLOAD';

const HTML_GUARD_SCRIPT = fileURLToPath(
  new URL('../../../scripts/html_screenshot_guard.ps1', import.meta.url),
);

export function isHtmlScreenshotCommand(verb: string, args: readonly string[]): boolean {
  if (verb !== 'view' || !Array.isArray(args) || args[0] !== 'screenshot') return false;
  for (let i = 1; i < args.length - 1; i += 1) {
    if (args[i] === '--render' && args[i + 1] === 'html') return true;
  }
  return false;
}

export function prepareCommandSpawn(
  command: string,
  args: string[],
  options: SpawnOptions,
  isolate: boolean,
  platform: NodeJS.Platform = process.platform,
): PreparedSpawn {
  if (!isolate) {
    return { command, args: [...args], options, isolation: 'direct' };
  }
  if (platform === 'win32') {
    const env = options.env ?? process.env;
    const systemRoot =
      env.SystemRoot || env.windir || process.env.SystemRoot || process.env.windir || 'C:\\Windows';
    const powershell = path.join(
      systemRoot,
      'System32',
      'WindowsPowerShell',
      'v1.0',
      'powershell.exe',
    );
    if (!existsSync(powershell)) {
      throw fail(
        'cli-isolation-failed',
        `无法建立 HTML 截图进程树隔离：未找到系统 Windows PowerShell（${powershell}）`,
        '请确认当前 Windows 安装完整，或改用非 HTML 预览后端',
      );
    }
    if (!existsSync(HTML_GUARD_SCRIPT)) {
      throw fail(
        'cli-isolation-failed',
        `无法建立 HTML 截图进程树隔离：缺少守护脚本（${HTML_GUARD_SCRIPT}）`,
        '请重新安装插件包以恢复 scripts/html_screenshot_guard.ps1',
      );
    }
    const payload = Buffer.from(JSON.stringify({ exe: command, args }), 'utf8').toString('base64');
    return {
      command: powershell,
      args: [
        '-NoLogo',
        '-NoProfile',
        '-NonInteractive',
        '-ExecutionPolicy',
        'Bypass',
        '-File',
        HTML_GUARD_SCRIPT,
      ],
      options: {
        ...options,
        shell: false,
        windowsHide: true,
        env: { ...env, [HTML_ISOLATION_PAYLOAD_ENV]: payload },
      },
      isolation: 'windows-job',
    };
  }
  return {
    command,
    args: [...args],
    options: { ...options, detached: true },
    isolation: 'posix-group',
  };
}
