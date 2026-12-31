// T05+ 共用测试夹具：可控授权、假执行器与临时文档。
import { mkdir, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { createHash } from 'node:crypto';

export async function writeFakeDoc(dir, name, content) {
  await mkdir(dir, { recursive: true });
  const file = path.join(dir, name);
  await writeFile(file, content);
  return file;
}

export function createFakeCli() {
  const cli = {
    commands: [],
    batches: [],
    disposed: 0,
    flushed: 0,
    handler: async () => ({ exitCode: 0, data: { valid: true }, warnings: [], items: [] }),
    async runCommand(file, verb, args = [], signal) {
      cli.commands.push({ file, verb, args, signal });
      return cli.handler({ kind: 'command', file, verb, args, signal });
    },
    async runBatch(file, items, signal) {
      cli.batches.push({ file, items, signal });
      return cli.handler({ kind: 'batch', file, items, signal });
    },
    async flushBeforeExternalRead() {
      cli.flushed += 1;
    },
    async disposeTask() {
      cli.disposed += 1;
    },
  };
  return cli;
}

export function createFakeRuntime(settings = {}, binaryPath = 'C:/fake/officecli.exe') {
  const state = {
    settings: {
      runtimeVersion: '1.0.166',
      cleanupMode: 'auto',
      previewBackend: 'auto',
      binarySource: '',
      ...settings,
    },
    resolved: [],
    statusCalls: 0,
    settingsCalls: 0,
  };
  const runtime = {
    home: 'C:/fake-home/officecli',
    state,
    async resolve(entry, explicit) {
      state.resolved.push({ entry, explicit });
      return { path: binaryPath, version: '1.0.166', asset: 'officecli-win-x64.exe' };
    },
    async readSettings() {
      state.settingsCalls += 1;
      return state.settings;
    },
    async status() {
      state.statusCalls += 1;
      return {
        settings: state.settings,
        installed: [],
        effective: { path: binaryPath, version: '1.0.166', asset: 'officecli-win-x64.exe' },
        source: '',
        progress: null,
        lastCheck: null,
        guide: '',
      };
    },
    async configure(patch) {
      Object.assign(state.settings, patch);
      return state.settings;
    },
  };
  return runtime;
}

export function createFakeTaskContext(overrides = {}) {
  const home = overrides.home ?? path.join(process.cwd(), '.tmp-fake-home');
  const runtime = overrides.runtime ?? createFakeRuntime({}, overrides.binaryPath);
  const cli = overrides.cli ?? createFakeCli();
  const authorizeCalls = [];
  const ctx = {
    sessionId: overrides.sessionId ?? 'sess-1',
    cwd: overrides.cwd ?? process.cwd(),
    entry: overrides.entry ?? 'dsh',
    home,
    runtime,
    signal: overrides.signal,
    authorize:
      overrides.authorize ??
      (async (p, action) => {
        authorizeCalls.push({ path: p, action });
      }),
    approveReplace: overrides.approveReplace,
    allowReplace: overrides.allowReplace,
    makeExecutor: () => cli,
    now: overrides.now,
    platform: overrides.platform,
    recycle: overrides.recycle,
    onReplaceStage: overrides.onReplaceStage,
    lockActive: overrides.lockActive,
  };
  return Object.assign(ctx, {
    _cli: cli,
    _runtime: runtime,
    _authorizeCalls: authorizeCalls,
    ...overrides.extra,
  });
}

export function sha256Text(text) {
  return createHash('sha256').update(text).digest('hex');
}
