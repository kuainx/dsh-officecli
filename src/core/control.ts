/**
 * 用户运维控制面（设计稿 §9.2 / T19）：只给宿主卡片与运维 CLI 调用，不暴露为 Agent 工具。
 *
 * - status/install/check/update/rollback/probe/settings 共用运行时与配置持久化。
 * - update 未指定版本时按数字段比较版本，绝不自动降级。
 * - settings 只允许清理模式、预览偏好、下载源；可执行路径来自宿主/启动参数，不能经此注入。
 * - 所有业务失败转为可纠正中文诊断（ok:false），不抛出给界面层。
 */
import { OfficeCliError, fail } from './errors.js';
import { probe as defaultProbe, type BackendStatus, type ProbeDeps } from './preview/render.js';
import type {
  CleanupMode,
  ControlResult,
  InstallProgress,
  PreviewBackend,
  Runtime,
  RuntimeStatus,
  Settings,
} from './runtime.js';

export interface SettingsPatch {
  cleanupMode?: CleanupMode;
  previewBackend?: PreviewBackend;
  binarySource?: string;
}

export type ControlAction =
  | { action: 'status' }
  | { action: 'install'; version?: string }
  | { action: 'pause' }
  | { action: 'resume' }
  | { action: 'cancel' }
  | { action: 'check' }
  | { action: 'update'; version?: string }
  | { action: 'rollback'; version: string }
  | { action: 'probe' }
  | { action: 'settings'; patch: SettingsPatch };

export interface ControlDeps {
  probe?: (reset?: boolean, deps?: ProbeDeps) => Promise<BackendStatus[]>;
  probeDeps?: ProbeDeps;
}

const SETTINGS_PATCH_KEYS = ['cleanupMode', 'previewBackend', 'binarySource'] as const;
const CLEANUP_MODES = ['off', 'auto', 'on'] as const;
const PREVIEW_BACKENDS = ['auto', 'word-com', 'libreoffice', 'html'] as const;

const FIDELITY_LABEL: Record<BackendStatus['fidelity'], string> = {
  native: '原生 Word COM',
  libreoffice: 'LibreOffice',
  'approximate-html': 'HTML 近似',
};

function isPlainObject(value: unknown): value is Record<string, unknown> {
  return Boolean(value) && typeof value === 'object' && !Array.isArray(value);
}

function rejectExtraFields(
  label: string,
  obj: Record<string, unknown>,
  allowed: readonly string[],
): void {
  for (const key of Object.keys(obj)) {
    if (!allowed.includes(key)) throw fail('invalid-action', `${label} 不接受字段：${key}`);
  }
}

function optionalVersion(label: string, value: unknown, required: boolean): string | undefined {
  if (value === undefined) {
    if (required) throw fail('invalid-action', `${label} 必须提供 version`);
    return undefined;
  }
  if (typeof value !== 'string' || value.trim() === '') {
    throw fail('invalid-action', `${label} 的 version 必须是非空字符串`);
  }
  return value;
}

function parseSettingsPatch(value: unknown): SettingsPatch {
  if (!isPlainObject(value)) throw fail('invalid-setting', 'settings.patch 必须是对象');
  for (const key of Object.keys(value)) {
    if (!(SETTINGS_PATCH_KEYS as readonly string[]).includes(key)) {
      throw fail(
        'invalid-setting',
        `不允许通过设置修改字段：${key}（仅支持清理模式、预览偏好、下载源）`,
      );
    }
  }
  const patch: SettingsPatch = {};
  if (value.cleanupMode !== undefined) {
    if (
      typeof value.cleanupMode !== 'string' ||
      !(CLEANUP_MODES as readonly string[]).includes(value.cleanupMode)
    ) {
      throw fail('invalid-setting', 'cleanupMode 只能是 off、auto 或 on');
    }
    patch.cleanupMode = value.cleanupMode as CleanupMode;
  }
  if (value.previewBackend !== undefined) {
    if (
      typeof value.previewBackend !== 'string' ||
      !(PREVIEW_BACKENDS as readonly string[]).includes(value.previewBackend)
    ) {
      throw fail('invalid-setting', 'previewBackend 只能是 auto、word-com、libreoffice 或 html');
    }
    patch.previewBackend = value.previewBackend as PreviewBackend;
  }
  if (value.binarySource !== undefined) {
    if (typeof value.binarySource !== 'string') {
      throw fail('invalid-setting', 'binarySource 必须是字符串（空字符串表示默认下载源）');
    }
    patch.binarySource = value.binarySource;
  }
  return patch;
}

function parseAction(action: unknown): ControlAction {
  if (!isPlainObject(action)) throw fail('invalid-action', '运维动作必须是对象');
  const name = action.action;
  if (typeof name !== 'string') throw fail('invalid-action', '运维动作缺少 action 字段');
  switch (name) {
    case 'status':
    case 'check':
    case 'probe':
    case 'pause':
    case 'resume':
    case 'cancel': {
      rejectExtraFields(`动作 ${name}`, action, ['action']);
      return { action: name };
    }
    case 'install':
    case 'update': {
      rejectExtraFields(`动作 ${name}`, action, ['action', 'version']);
      const version = optionalVersion(`动作 ${name}`, action.version, false);
      return version === undefined ? { action: name } : { action: name, version };
    }
    case 'rollback': {
      rejectExtraFields('动作 rollback', action, ['action', 'version']);
      const version = optionalVersion('动作 rollback', action.version, true) as string;
      return { action: 'rollback', version };
    }
    case 'settings': {
      rejectExtraFields('动作 settings', action, ['action', 'patch']);
      return { action: 'settings', patch: parseSettingsPatch(action.patch) };
    }
    default:
      throw fail('invalid-action', `未知运维动作：${JSON.stringify(name)}`);
  }
}

function compareNumericVersion(a: string, b: string): number | null {
  const parse = (value: string): number[] | null => {
    const core = value.split(/[+-]/)[0] ?? '';
    const parts = core.split('.');
    if (parts.length === 0) return null;
    for (const part of parts) {
      if (!/^\d+$/.test(part)) return null;
    }
    return parts.map((part) => Number(part));
  };
  const pa = parse(a);
  const pb = parse(b);
  if (!pa || !pb) return null;
  const length = Math.max(pa.length, pb.length);
  for (let i = 0; i < length; i += 1) {
    const diff = (pa[i] ?? 0) - (pb[i] ?? 0);
    if (diff !== 0) return diff > 0 ? 1 : -1;
  }
  return 0;
}

function formatBackends(backends: readonly BackendStatus[]): string {
  const lines = ['预览后端：'];
  for (const item of backends) {
    const label = FIDELITY_LABEL[item.fidelity] ?? item.fidelity;
    let line = `- ${item.backend}（${label}）：${item.available ? '可用' : '不可用'}，${item.detail}`;
    if (item.reason) line += `；${item.reason}`;
    if (item.cooldownRemainingMs !== undefined && item.cooldownRemainingMs > 0) {
      line += `；熔断冷却剩余 ${item.cooldownRemainingMs}ms`;
    }
    lines.push(line);
  }
  return lines.join('\n');
}

function formatByteSize(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  const units = ['B', 'KB', 'MB', 'GB', 'TB'];
  let value = bytes;
  let index = 0;
  while (value >= 1024 && index < units.length - 1) {
    value /= 1024;
    index += 1;
  }
  return `${index === 0 ? Math.round(value) : value.toFixed(1)} ${units[index]}`;
}

function progressSizeParts(progress: InstallProgress): { size: string; percent: number | null } {
  const downloaded =
    typeof progress.downloaded === 'number' && Number.isFinite(progress.downloaded)
      ? Math.max(0, progress.downloaded)
      : 0;
  const total =
    typeof progress.total === 'number' && Number.isFinite(progress.total) && progress.total > 0
      ? progress.total
      : null;
  if (total === null)
    return { size: downloaded > 0 ? `已下载 ${formatByteSize(downloaded)}` : '', percent: null };
  const percent = Math.min(100, Math.max(0, Math.floor((downloaded / total) * 100)));
  return { size: `${formatByteSize(downloaded)} / ${formatByteSize(total)}`, percent };
}

function formatRuntimeStatus(status: RuntimeStatus): string {
  const lines: string[] = [];
  if (status.effective) {
    lines.push(
      `OfficeCLI 运行时：已就绪 ${status.effective.version}（${status.effective.asset}，${status.effective.path}）`,
    );
  } else {
    lines.push('OfficeCLI 运行时：尚未就绪');
  }
  if (status.guide) lines.push(status.guide);
  lines.push(
    `已安装版本：${status.installed.length > 0 ? status.installed.map((item) => item.version).join('、') : '无'}`,
  );
  lines.push(`下载源：${status.source || '默认（官方镜像优先，GitHub 兜底）'}`);
  if (status.progress?.active) {
    const progress = status.progress;
    const { size, percent } = progressSizeParts(progress);
    const percentText = percent === null ? '' : `（${percent}%）`;
    const speedText =
      typeof progress.bytesPerSecond === 'number' && progress.bytesPerSecond > 0
        ? formatByteSize(progress.bytesPerSecond) + '/s'
        : '';
    if (progress.paused) {
      lines.push(
        size === ''
          ? `已暂停安装：${progress.version}（已保留已下载进度，可继续或取消）`
          : `已暂停安装：${progress.version}（${size}，已保留已下载进度，可继续或取消）`,
      );
    } else if (progress.pausable) {
      const parts = [`${size}${percentText}`, speedText].filter((item) => item !== '');
      lines.push(
        parts.length > 0
          ? `正在下载：${progress.version}（${parts.join('，')}）`
          : `正在下载：${progress.version}…`,
      );
    } else {
      lines.push(
        size === ''
          ? `正在校验并启用：${progress.version}…`
          : `正在校验并启用：${progress.version}（${size}）`,
      );
    }
  }
  if (status.lastCheck) lines.push(`最近检查更新：${status.lastCheck}`);
  lines.push(
    `清理模式：${status.settings.cleanupMode}；预览偏好：${status.settings.previewBackend}`,
  );
  return lines.join('\n');
}

async function runProbe(deps: ControlDeps, reset: boolean): Promise<BackendStatus[]> {
  const probeFn = deps.probe ?? defaultProbe;
  return await probeFn(reset, deps.probeDeps ?? {});
}

async function runControl(
  rt: Runtime,
  action: ControlAction,
  deps: ControlDeps,
): Promise<ControlResult> {
  switch (action.action) {
    case 'status': {
      const status = await rt.status();
      const backends = await runProbe(deps, false);
      return {
        ok: true,
        text: `${formatRuntimeStatus(status)}\n${formatBackends(backends)}`,
        data: { status, backends },
      };
    }
    case 'probe': {
      const backends = await runProbe(deps, true);
      return { ok: true, text: formatBackends(backends), data: { backends } };
    }
    case 'install': {
      const binary = await rt.install(action.version);
      const status = await rt.status();
      return {
        ok: true,
        text: `OfficeCLI ${binary.version} 已安装并生效。\n${formatRuntimeStatus(status)}`,
        data: { version: binary.version, status },
      };
    }
    case 'pause': {
      const result = await rt.pauseInstall();
      const status = await rt.status();
      return {
        ok: true,
        text: result.changed
          ? `已暂停 OfficeCLI ${result.version} 下载，已保留已下载进度；点「继续」可断点续传。`
          : `OfficeCLI ${result.version} 下载已处于暂停状态。`,
        data: { version: result.version, changed: result.changed, status },
      };
    }
    case 'resume': {
      const result = await rt.resumeInstall();
      const status = await rt.status();
      return {
        ok: true,
        text: `已继续下载 OfficeCLI ${result.version}。`,
        data: { version: result.version, status },
      };
    }
    case 'cancel': {
      const result = await rt.cancelInstall();
      const status = await rt.status();
      return {
        ok: true,
        text: result.completed
          ? `OfficeCLI ${result.version} 安装已完成，取消请求未生效。`
          : `已取消 OfficeCLI ${result.version} 安装，未启用新版本，临时下载文件已清理。`,
        data: { version: result.version, completed: result.completed, status },
      };
    }
    case 'check': {
      const latest = await rt.check();
      const status = await rt.status();
      const current = status.effective?.version ?? null;
      let text = `最新版本：${latest}；当前版本：${current ?? '未就绪'}`;
      if (current) {
        const cmp = compareNumericVersion(latest, current);
        if (cmp !== null && cmp > 0) text += '；可执行更新';
        else if (cmp !== null && cmp === 0) text += '；已是最新版本';
        else if (cmp !== null) text += '；当前版本高于远端最新版，不自动降级';
      } else if (status.settings.runtimeVersion) {
        text += `；配置版本 ${status.settings.runtimeVersion} 不可用，请检查安装或回退到可用版本`;
      } else {
        text += '；尚未安装受管运行时，可执行安装';
      }
      return { ok: true, text, data: { latest, current, status } };
    }
    case 'update': {
      if (action.version !== undefined) {
        const binary = await rt.install(action.version);
        const status = await rt.status();
        return {
          ok: true,
          text: `已按指定版本更新至 OfficeCLI ${binary.version}。\n${formatRuntimeStatus(status)}`,
          data: { updated: true, version: binary.version, status },
        };
      }
      const latest = await rt.check();
      const before = await rt.status();
      const current = before.effective?.version ?? null;
      if (current === null) {
        // 失效配置不是当前版本，但仍须防止隐式降级或覆盖同版损坏文件。
        const configured = before.settings.runtimeVersion;
        if (configured && compareNumericVersion(latest, configured) !== 1) {
          throw fail(
            'runtime-unavailable',
            `配置版本 ${configured} 不可用，远端版本 ${latest} 未确认更高，未执行更新。请检查安装或回退到可用版本。`,
          );
        }
        const binary = await rt.install(latest);
        const status = await rt.status();
        return {
          ok: true,
          text: `已安装最新版本 OfficeCLI ${binary.version}。\n${formatRuntimeStatus(status)}`,
          data: { updated: true, version: binary.version, latest, status },
        };
      }
      const cmp = compareNumericVersion(latest, current);
      if (cmp === null) {
        throw fail(
          'invalid-version',
          `无法按数字段比较当前版本 ${current} 与最新版本 ${latest}，未执行更新`,
        );
      }
      if (cmp <= 0) {
        const reason =
          cmp === 0
            ? `当前版本 ${current} 已是最新版本，无需更新`
            : `当前版本 ${current} 不低于远端最新版本 ${latest}，为避免自动降级未执行更新`;
        return {
          ok: true,
          text: `${reason}。\n${formatRuntimeStatus(before)}`,
          data: { updated: false, current, latest, status: before },
        };
      }
      const binary = await rt.install(latest);
      const status = await rt.status();
      return {
        ok: true,
        text: `已更新至 OfficeCLI ${binary.version}（原版本 ${current}）。\n${formatRuntimeStatus(status)}`,
        data: { updated: true, version: binary.version, latest, current, status },
      };
    }
    case 'rollback': {
      const binary = await rt.rollback(action.version);
      const status = await rt.status();
      return {
        ok: true,
        text: `已回退至 OfficeCLI ${binary.version}。\n${formatRuntimeStatus(status)}`,
        data: { version: binary.version, status },
      };
    }
    case 'settings': {
      const settings: Settings = await rt.configure(action.patch);
      const status = await rt.status();
      return {
        ok: true,
        text: `设置已保存：清理模式 ${settings.cleanupMode}；预览偏好 ${settings.previewBackend}；下载源 ${
          settings.binarySource || '默认（官方镜像优先，GitHub 兜底）'
        }。`,
        data: { settings, status },
      };
    }
  }
  throw fail('invalid-action', '未知运维动作');
}

/** 用户运维入口：所有已知错误转为可纠正中文诊断（ok:false），不向界面抛出。 */
export async function control(
  rt: Runtime,
  action: ControlAction,
  deps: ControlDeps = {},
): Promise<ControlResult> {
  try {
    const parsed = parseAction(action);
    return await runControl(rt, parsed, deps);
  } catch (err) {
    if (err instanceof OfficeCliError) {
      if (err.code === 'aborted') {
        return { ok: false, text: '安装已取消，未启用新版本。', data: { code: 'aborted' } };
      }
      const suffix = err.hint ? `（${err.hint}）` : '';
      return {
        ok: false,
        text: `${err.message}${suffix}`,
        data: { code: err.code, ...(err.hint ? { hint: err.hint } : {}) },
      };
    }
    return {
      ok: false,
      text: `运维操作失败：${err instanceof Error ? err.message : String(err)}`,
      data: { code: 'control-failed' },
    };
  }
}
