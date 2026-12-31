/**
 * OfficeCLI 运行时设置（设计稿 §9.2）：只读写 settings.json，不联网、不枚举版本目录。
 * 安装/激活/回退通过传入的 settingsPath 复用本模块的读取、原子写入与补丁字段校验。
 */
import { mkdir, readFile, rename, unlink, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { normalizeSource } from './download.js';
import { fail } from './errors.js';

export const SETTINGS_KEYS = [
  'runtimeVersion',
  'cleanupMode',
  'previewBackend',
  'binarySource',
] as const;

export type CleanupMode = 'off' | 'auto' | 'on';
export type PreviewBackend = 'auto' | 'word-com' | 'libreoffice' | 'html';

export interface Settings {
  runtimeVersion: string;
  cleanupMode: CleanupMode;
  previewBackend: PreviewBackend;
  binarySource: string;
}

const DEFAULT_SETTINGS: Settings = {
  runtimeVersion: '',
  cleanupMode: 'auto',
  previewBackend: 'auto',
  binarySource: '',
};

/** 只读取 settings.json 并按已知字段回退默认值；文件缺失或损坏不抛出。 */
export async function readSettingsFile(settingsPath: string): Promise<Settings> {
  try {
    const raw = JSON.parse(await readFile(settingsPath, 'utf8')) as Partial<Settings>;
    return {
      runtimeVersion: typeof raw.runtimeVersion === 'string' ? raw.runtimeVersion : '',
      cleanupMode:
        raw.cleanupMode === 'off' || raw.cleanupMode === 'on' || raw.cleanupMode === 'auto'
          ? raw.cleanupMode
          : 'auto',
      previewBackend:
        raw.previewBackend === 'word-com' ||
        raw.previewBackend === 'libreoffice' ||
        raw.previewBackend === 'html' ||
        raw.previewBackend === 'auto'
          ? raw.previewBackend
          : 'auto',
      binarySource: typeof raw.binarySource === 'string' ? raw.binarySource : '',
    };
  } catch {
    return { ...DEFAULT_SETTINGS };
  }
}

/** 先写同目录临时文件再原子改名；失败只清本次临时文件。 */
export async function writeJsonAtomic(file: string, value: unknown): Promise<void> {
  await mkdir(path.dirname(file), { recursive: true });
  const tmp = `${file}.tmp.${process.pid}.${Math.random().toString(16).slice(2)}`;
  try {
    await writeFile(tmp, `${JSON.stringify(value, null, 2)}\n`, 'utf8');
    await rename(tmp, file);
  } catch (err) {
    await unlink(tmp).catch(() => undefined);
    throw err;
  }
}

export async function writeSettingsFile(settingsPath: string, next: Settings): Promise<void> {
  // 只持久化四个已知字段，避免把宿主 volatile 覆盖项写入 settings.json。
  const clean: Settings = {
    runtimeVersion: next.runtimeVersion,
    cleanupMode: next.cleanupMode,
    previewBackend: next.previewBackend,
    binarySource: next.binarySource,
  };
  await writeJsonAtomic(settingsPath, clean);
}

/**
 * 配置入口：先拒绝未知字段（不读盘），再读取当前设置、校验补丁字段并原子写回。
 * 字段校验失败的顺序与原实现一致（cleanupMode → previewBackend → binarySource → runtimeVersion）。
 */
export async function configureSettings(
  settingsPath: string,
  patch: Partial<Settings>,
): Promise<Settings> {
  for (const key of Object.keys(patch)) {
    if (!(SETTINGS_KEYS as readonly string[]).includes(key)) {
      throw fail('invalid-setting', `不允许通过配置接口修改字段：${key}`);
    }
  }
  const current = await readSettingsFile(settingsPath);
  const next: Settings = { ...current };
  if (patch.cleanupMode !== undefined) {
    if (!['off', 'auto', 'on'].includes(patch.cleanupMode))
      throw fail('invalid-setting', 'cleanupMode 只能是 off/auto/on');
    next.cleanupMode = patch.cleanupMode;
  }
  if (patch.previewBackend !== undefined) {
    if (!['auto', 'word-com', 'libreoffice', 'html'].includes(patch.previewBackend)) {
      throw fail('invalid-setting', 'previewBackend 只能是 auto/word-com/libreoffice/html');
    }
    next.previewBackend = patch.previewBackend;
  }
  if (patch.binarySource !== undefined) {
    if (typeof patch.binarySource !== 'string')
      throw fail('invalid-setting', 'binarySource 必须是字符串');
    next.binarySource = patch.binarySource === '' ? '' : normalizeSource(patch.binarySource);
  }
  if (patch.runtimeVersion !== undefined) {
    if (typeof patch.runtimeVersion !== 'string')
      throw fail('invalid-setting', 'runtimeVersion 必须是字符串');
    next.runtimeVersion = patch.runtimeVersion;
  }
  await writeSettingsFile(settingsPath, next);
  return next;
}
