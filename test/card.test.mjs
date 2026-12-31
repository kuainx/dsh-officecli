// T22：DSH 配置卡片、控制路由、斜杠命令与客户端槽位。
import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { existsSync, readFileSync } from 'node:fs';
import { mkdtemp, mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import vm from 'node:vm';
import { createRuntime } from '../lib/src/core/runtime.js';
import { registerControl } from '../lib/src/index.js';

const STATUS_PATH = '/api/officecli/status';
const ACTION_PATH = '/api/officecli/action';
const PE = (() => {
  const b = Buffer.alloc(2048, 0x5a);
  b[0] = 0x4d;
  b[1] = 0x5a;
  b.writeUInt32LE(0x80, 0x3c);
  b[0x80] = 0x50;
  b[0x81] = 0x45;
  b.writeUInt16LE(0x8664, 0x84);
  return b;
})();
const sha = (buf) => createHash('sha256').update(buf).digest('hex');

const BACKENDS = [
  {
    backend: 'word-com',
    available: true,
    fidelity: 'native',
    detail: '可用（Word + Python 3.13 + pywin32 + pdftoppm）',
  },
  {
    backend: 'libreoffice',
    available: false,
    fidelity: 'libreoffice',
    detail: '未检测到 soffice',
    reason: '缺少 soffice',
  },
  {
    backend: 'html',
    available: true,
    fidelity: 'approximate-html',
    detail: '可用（officecli 1.0.166，显式 --render html）',
  },
];

function createDownloader(state) {
  return {
    async latest(source) {
      state.latestCalls.push(source);
      return state.latest;
    },
    async download(source, version, asset, dir, signal) {
      state.downloads.push({ source, version, asset, signal });
      if (state.downloadGate) await state.downloadGate;
      if (signal?.aborted) throw Object.assign(new Error('aborted'), { name: 'AbortError' });
      await mkdir(dir, { recursive: true });
      const tempPath = path.join(dir, `.part.test.${state.downloads.length}`);
      await writeFile(tempPath, PE);
      return {
        tempPath,
        source: source || 'https://d.officecli.ai',
        asset,
        sha256: sha(PE),
        size: PE.length,
      };
    },
  };
}

function runtimeDeps(downloader) {
  return {
    downloader,
    platform: 'win32',
    arch: 'x64',
    env: {},
    now: () => new Date('2026-12-26T12:00:00.000Z'),
    runVersion: async (bin, version) => ({ ok: true, output: `officecli ${version ?? ''}` }),
  };
}

function createControlContext(options = {}) {
  const routes = [];
  const commands = [];
  const updates = [];
  const effects = [];
  const injected = [];
  const services = {};
  const settingsValue = {
    runtimeVersion: '',
    cleanupMode: 'auto',
    previewBackend: 'auto',
    binarySource: '',
  };
  if (options.webServer !== false) {
    services.webServer = {
      register(route) {
        routes.push(route);
        let active = true;
        return () => {
          if (!active) return;
          active = false;
          const index = routes.indexOf(route);
          if (index >= 0) routes.splice(index, 1);
        };
      },
    };
  }
  if (options.commands !== false) {
    services.commands = {
      register(definition) {
        commands.push(definition);
        let active = true;
        return () => {
          if (!active) return;
          active = false;
          const index = commands.indexOf(definition);
          if (index >= 0) commands.splice(index, 1);
        };
      },
    };
  }
  if (options.settings === true) {
    services.settings = {
      describe() {
        return [{ ns: 'officecli', value: { ...settingsValue } }];
      },
      async update(ns, patch) {
        updates.push({ ns, patch: { ...patch } });
        if (options.settingsUpdateError) throw new Error(options.settingsUpdateError);
        Object.assign(settingsValue, patch);
      },
    };
  }
  const ctx = {
    get(name) {
      return services[name];
    },
    on() {
      return () => {};
    },
    effect(fn, label) {
      const dispose = fn();
      if (typeof dispose === 'function') effects.push({ label, disposer: dispose });
      return dispose;
    },
    inject(deps, fn) {
      injected.push([...deps]);
      const scoped = {
        get(name) {
          return services[name];
        },
        effect(fn2, label) {
          const dispose = fn2();
          if (typeof dispose === 'function') effects.push({ label, disposer: dispose });
          return dispose;
        },
      };
      if (deps.every((name) => services[name] !== undefined)) fn(scoped);
      return { async dispose() {} };
    },
  };
  return {
    ctx,
    services,
    routes,
    commands,
    updates,
    effects,
    injected,
    settingsValue,
    async unload() {
      while (effects.length > 0) {
        const item = effects.pop();
        try {
          await item.disposer();
        } catch {
          // 由用例断言清理结果
        }
      }
    },
  };
}

async function makeCardHarness(options = {}) {
  const root = await mkdtemp(path.join(os.tmpdir(), 'dsh-card-'));
  const home = path.join(root, 'officecli');
  const state = {
    latest: options.latest ?? '1.0.167',
    downloads: [],
    latestCalls: [],
    probeCalls: [],
    logs: [],
    downloadGate: undefined,
  };
  const downloader = createDownloader(state);
  const baseRuntime = createRuntime(home, runtimeDeps(downloader));
  const calls = { status: 0, install: 0, check: 0, rollback: 0, configure: 0, resolve: 0 };
  const runtime = {
    ...baseRuntime,
    async status() {
      calls.status += 1;
      return baseRuntime.status();
    },
    async install(version, signal) {
      calls.install += 1;
      return baseRuntime.install(version, signal);
    },
    async check() {
      calls.check += 1;
      return baseRuntime.check();
    },
    async rollback(version) {
      calls.rollback += 1;
      return baseRuntime.rollback(version);
    },
    async configure(patch) {
      calls.configure += 1;
      return baseRuntime.configure(patch);
    },
    async resolve(entry, explicit) {
      calls.resolve += 1;
      return baseRuntime.resolve(entry, explicit);
    },
  };
  const backends = options.backends ?? BACKENDS;
  async function probe(reset = false) {
    state.probeCalls.push(reset);
    return backends.map((item) => ({ ...item }));
  }
  const host = createControlContext(options);
  const controlOptions = {
    probe,
    probeDeps: {},
    env: {},
    platform: 'win32',
    log: (message, error) => {
      const detail =
        error === undefined ? '' : `: ${error instanceof Error ? error.message : String(error)}`;
      state.logs.push(`${message}${detail}`);
    },
  };
  const dispose = registerControl(host.ctx, runtime, controlOptions);
  return {
    root,
    home,
    state,
    runtime,
    baseRuntime,
    calls,
    backends,
    probe,
    host,
    dispose,
    controlOptions,
  };
}

async function cleanupHarness(harness) {
  try {
    harness.dispose();
  } catch {
    // 已卸载
  }
  await rm(harness.root, { recursive: true, force: true });
}

function makeRequest(options = {}) {
  const headers = { host: options.hostHeader ?? '127.0.0.1:4321', ...options.headers };
  return {
    method: options.method ?? 'GET',
    url: '/',
    headers,
    socket: { remoteAddress: options.remoteAddress ?? '127.0.0.1' },
    async *[Symbol.asyncIterator]() {
      if (options.raw !== undefined) yield Buffer.from(options.raw, 'utf8');
      else if (options.body !== undefined) yield Buffer.from(JSON.stringify(options.body), 'utf8');
    },
  };
}

function makeResponse() {
  return {
    status: 0,
    headers: {},
    bodyText: '',
    writeHead(status, headers) {
      this.status = status;
      this.headers = headers ?? {};
    },
    end(body) {
      this.bodyText = body === undefined ? '' : String(body);
    },
  };
}

async function callRoute(host, pathname, request) {
  const route = host.routes.find((item) => item.path === pathname);
  assert.ok(route, `缺少路由 ${pathname}`);
  const response = makeResponse();
  await route.handler(request, response);
  let json = null;
  try {
    json = response.bodyText === '' ? null : JSON.parse(response.bodyText);
  } catch {
    json = null;
  }
  return {
    status: response.status,
    json,
    raw: response.bodyText,
    headers: response.headers,
    route,
  };
}

async function getStatus(host) {
  return await callRoute(host, STATUS_PATH, makeRequest({ method: 'GET' }));
}

async function postAction(host, body) {
  return await callRoute(host, ACTION_PATH, makeRequest({ method: 'POST', body }));
}

async function runCommand(host, rawInput) {
  assert.ok(host.commands.length > 0, '缺少 /officecli 命令');
  return await host.commands[0].handler({ rawInput, signal: new AbortController().signal });
}

async function readTextIfExists(file) {
  try {
    return await readFile(file, 'utf8');
  } catch {
    return null;
  }
}

function totalBusinessCalls(harness) {
  return (
    harness.calls.status +
    harness.calls.install +
    harness.calls.check +
    harness.calls.rollback +
    harness.calls.configure +
    harness.calls.resolve +
    harness.state.probeCalls.length +
    harness.state.downloads.length +
    harness.state.latestCalls.length
  );
}

function createFakeDocument() {
  const styles = [];
  return {
    styles,
    head: {
      appendChild(node) {
        styles.push(node);
      },
    },
    getElementById(id) {
      return styles.find((node) => node.id === id) ?? null;
    },
    createElement(tag) {
      return { tagName: tag.toUpperCase(), id: '', textContent: '' };
    },
  };
}

function createMiniReact() {
  let hooks = [];
  let hookIndex = 0;
  let pendingEffects = [];
  let component = null;
  let lastTree = null;
  let dirty = false;

  function createElement(type, props, ...children) {
    const merged = { ...props };
    if (children.length === 1) merged.children = children[0];
    else if (children.length > 1) merged.children = children;
    return { type, props: merged };
  }

  function expand(node) {
    if (node === null || node === undefined || typeof node === 'boolean') return null;
    if (Array.isArray(node)) return node.map(expand);
    if (typeof node !== 'object') return node;
    if (typeof node.type === 'function') {
      return expand(node.type(node.props ?? {}));
    }
    const { children, ...rest } = node.props ?? {};
    let expandedChildren;
    if (Array.isArray(children)) expandedChildren = children.map(expand);
    else if (children !== undefined) expandedChildren = expand(children);
    return {
      ...node,
      props: { ...rest, ...(expandedChildren !== undefined ? { children: expandedChildren } : {}) },
    };
  }

  const React = {
    createElement,
    useState(initial) {
      const index = hookIndex;
      hookIndex += 1;
      if (!(index in hooks)) {
        hooks[index] = { value: typeof initial === 'function' ? initial() : initial };
      }
      const slot = hooks[index];
      const setState = (next) => {
        const value = typeof next === 'function' ? next(slot.value) : next;
        if (Object.is(slot.value, value)) return;
        slot.value = value;
        dirty = true;
      };
      return [slot.value, setState];
    },
    useRef(initial) {
      const index = hookIndex;
      hookIndex += 1;
      if (!(index in hooks)) hooks[index] = { current: initial };
      return hooks[index];
    },
    useCallback(fn, deps) {
      const index = hookIndex;
      hookIndex += 1;
      const previous = hooks[index];
      if (
        previous &&
        previous.deps &&
        deps &&
        previous.deps.length === deps.length &&
        deps.every((item, i) => Object.is(item, previous.deps[i]))
      ) {
        return previous.fn;
      }
      hooks[index] = { fn, deps };
      return fn;
    },
    useEffect(fn, deps) {
      const index = hookIndex;
      hookIndex += 1;
      const previous = hooks[index];
      const changed =
        !previous ||
        !deps ||
        !previous.deps ||
        deps.length !== previous.deps.length ||
        deps.some((item, i) => !Object.is(item, previous.deps[i]));
      if (changed) {
        pendingEffects.push({ index, fn });
        hooks[index] = { deps, cleanup: previous && previous.cleanup };
      }
    },
  };

  function renderTree() {
    if (!component) throw new Error('组件尚未挂载');
    hookIndex = 0;
    pendingEffects = [];
    const tree = component();
    const effects = pendingEffects;
    pendingEffects = [];
    for (const effect of effects) {
      const slot = hooks[effect.index];
      if (slot && typeof slot.cleanup === 'function') {
        try {
          slot.cleanup();
        } catch {
          // 忽略清理异常
        }
        slot.cleanup = undefined;
      }
      const cleanup = effect.fn();
      if (typeof cleanup === 'function' && slot) slot.cleanup = cleanup;
    }
    lastTree = expand(tree);
    dirty = false;
    return lastTree;
  }

  async function flush(rounds = 4) {
    for (let i = 0; i < rounds; i += 1) {
      await new Promise((resolve) => setImmediate(resolve));
      if (dirty) renderTree();
    }
    if (dirty) renderTree();
    return lastTree;
  }

  function unmount() {
    for (const slot of hooks) {
      if (slot && typeof slot.cleanup === 'function') {
        try {
          slot.cleanup();
        } catch {
          // 忽略清理异常
        }
        slot.cleanup = undefined;
      }
    }
    hooks = [];
    dirty = false;
  }

  return {
    React,
    mount(nextComponent) {
      component = nextComponent;
      hooks = [];
      dirty = false;
      return renderTree();
    },
    flush,
    unmount,
    getTree() {
      return lastTree;
    },
  };
}

function loadClientModule(options = {}) {
  const source = readFileSync(new URL('../client/client.js', import.meta.url), 'utf8');
  const registrations = [];
  const document = options.document ?? createFakeDocument();
  const timers = [];
  const setTimeoutImpl =
    options.setTimeout ??
    ((fn, ms) => {
      timers.push({ fn, ms, cleared: false });
      return timers.length;
    });
  const clearTimeoutImpl =
    options.clearTimeout ??
    ((id) => {
      const timer = timers[id - 1];
      if (timer) timer.cleared = true;
    });
  const fetchImpl =
    options.fetch ??
    (async () => ({
      ok: true,
      status: 200,
      json: async () => ({ ok: true, data: { status: null, backends: [] } }),
    }));
  const window = {
    __ModuleLoader__: {
      load(registration) {
        registrations.push(registration);
      },
    },
  };
  const context = vm.createContext({
    window,
    document,
    console,
    fetch: fetchImpl,
    setTimeout: setTimeoutImpl,
    clearTimeout: clearTimeoutImpl,
  });
  vm.runInContext(source, context, { filename: 'client/client.js' });
  assert.equal(registrations.length, 1, 'client.js 必须通过 __ModuleLoader__ 注册一次');
  return {
    registration: registrations[0],
    document,
    timers,
    createExports(requireFn) {
      assert.equal(typeof registrations[0].factory, 'function');
      return registrations[0].factory(requireFn);
    },
  };
}

function makeRequire(options = {}) {
  const react = options.react ?? createMiniReact();
  const calls = [];
  function requireFn(name) {
    calls.push(name);
    if (name === 'react') return react.React ?? react;
    if (name === '@deepseek-ai/dsh-client-ui-primitives') {
      if (options.withoutPrimitives === true) throw new Error('not installed');
      const primitives = options.primitives ?? {
        Button(props) {
          const ReactImpl = react.React ?? react;
          return ReactImpl.createElement(
            'button',
            { ...props, 'data-official': 'true' },
            props.children,
          );
        },
      };
      return primitives;
    }
    throw new Error(`unexpected require: ${name}`);
  }
  requireFn.calls = calls;
  return requireFn;
}

function textOf(node) {
  if (node === null || node === undefined) return '';
  if (typeof node === 'string' || typeof node === 'number') return String(node);
  if (Array.isArray(node)) return node.map(textOf).join('');
  if (typeof node === 'object') return textOf(node.props && node.props.children);
  return '';
}

function walk(node, visit) {
  if (node === null || node === undefined) return;
  if (Array.isArray(node)) {
    for (const item of node) walk(item, visit);
    return;
  }
  if (typeof node !== 'object') return;
  visit(node);
  if (node.props && node.props.children !== undefined) walk(node.props.children, visit);
}

function findByType(tree, type) {
  const found = [];
  walk(tree, (node) => {
    if (node.type === type) found.push(node);
  });
  return found;
}

function findButton(tree, label) {
  return findByType(tree, 'button').find((button) => textOf(button).includes(label));
}

function findResult(tree) {
  let found = null;
  walk(tree, (node) => {
    if (node.props && node.props.className === 'oc_result') found = node;
  });
  return found;
}

function withTimeout(promise, ms, label) {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error(`等待超时：${label}`)), ms);
    promise.then(
      (value) => {
        clearTimeout(timer);
        resolve(value);
      },
      (error) => {
        clearTimeout(timer);
        reject(error);
      },
    );
  });
}

async function waitUntil(predicate, label, timeoutMs = 2000) {
  const started = Date.now();
  for (;;) {
    if (await predicate()) return;
    if (Date.now() - started > timeoutMs) throw new Error(`等待超时：${label}`);
    await new Promise((resolve) => setTimeout(resolve, 5));
  }
}

function findFieldSelect(tree, labelText) {
  const labels = findByType(tree, 'label');
  for (const label of labels) {
    const children = label.props.children;
    const list = Array.isArray(children) ? children : [children];
    const title = list.find(
      (child) =>
        child && typeof child === 'object' && child.props && child.props.className === 'oc_label',
    );
    if (title && textOf(title) === labelText) {
      return list.find((child) => child && typeof child === 'object' && child.type === 'select');
    }
  }
  return undefined;
}

function jsonResponse(body, status = 200) {
  return {
    ok: status >= 200 && status < 300,
    status,
    json: async () => body,
  };
}

function manifest(version) {
  return {
    version,
    asset: 'officecli-win-x64.exe',
    source: 'https://d.officecli.ai',
    sha256: 'a'.repeat(64),
    size: PE.length,
    installedAt: '2026-12-26T11:00:00.000Z',
    path: `C:/fake/runtime/${version}/officecli.exe`,
  };
}

function binary(version) {
  return {
    path: `C:/fake/runtime/${version}/officecli.exe`,
    version,
    asset: 'officecli-win-x64.exe',
  };
}

function statusSnapshot(overrides = {}) {
  const settings = {
    runtimeVersion: '1.0.166',
    cleanupMode: 'auto',
    previewBackend: 'auto',
    binarySource: '',
    ...overrides.settings,
  };
  return {
    ok: true,
    text: 'OfficeCLI 运行时状态',
    data: {
      status: {
        settings,
        installed: overrides.installed ?? [manifest('1.0.166')],
        effective: overrides.effective !== undefined ? overrides.effective : binary('1.0.166'),
        source: overrides.source ?? (settings.binarySource || '默认（官方镜像优先，GitHub 兜底）'),
        progress: overrides.progress ?? null,
        lastCheck: overrides.lastCheck ?? '2026-12-26T12:00:00.000Z',
        guide: overrides.guide ?? '已就绪：OfficeCLI 1.0.166（officecli-win-x64.exe）。',
      },
      backends: overrides.backends ?? BACKENDS,
      latest: overrides.latest ?? '1.0.167',
    },
  };
}

async function createClientHarness(options = {}) {
  const document = createFakeDocument();
  const react = createMiniReact();
  let snapshotBody = options.snapshot ?? statusSnapshot();
  const requests = [];
  const pending = [];
  const fetchImpl = async (url, init = {}) => {
    requests.push({
      url,
      method: init.method ?? 'GET',
      body: typeof init.body === 'string' ? JSON.parse(init.body) : null,
    });
    if (url === ACTION_PATH) {
      return await new Promise((resolve) => {
        pending.push({
          init,
          resolve: (body, status = 200) => resolve(jsonResponse(body, status)),
        });
      });
    }
    return jsonResponse(await snapshotBody);
  };
  const requireFn = makeRequire({ react, withoutPrimitives: options.withoutPrimitives });
  const client = loadClientModule({ document, fetch: fetchImpl });
  const exports = client.createExports(requireFn);
  const slots = [];
  const ctx = {
    slots: {
      inject(name, callback) {
        return callback();
      },
      register(slot, component) {
        slots.push({ slot, component });
        return () => {};
      },
    },
  };
  exports.apply(ctx);
  assert.equal(slots.length, 1, '客户端必须注册配置卡片槽位');
  const Card = slots[0].component;
  react.mount(Card);
  await react.flush();
  return {
    ...client,
    exports,
    react,
    slots,
    requests,
    pending,
    actionRequests() {
      return requests.filter((item) => item.url === ACTION_PATH);
    },
    statusRequests() {
      return requests.filter((item) => item.url === STATUS_PATH && item.method === 'GET');
    },
    setSnapshot(next) {
      snapshotBody = next;
    },
    resolveAction(body = { ok: true, text: '完成。' }, status = 200) {
      const item = pending.shift();
      assert.ok(item, '没有等待中的动作响应');
      item.resolve(body, status);
    },
    resolveActionAt(index, body = { ok: true, text: '完成。' }, status = 200) {
      const [item] = pending.splice(index, 1);
      assert.ok(item, '没有指定索引的等待中的动作响应');
      item.resolve(body, status);
    },
    async flush() {
      return await react.flush();
    },
    get tree() {
      return react.getTree();
    },
  };
}

test('卡片和命令共用运维状态', async () => {
  const harness = await makeCardHarness({ settings: true });
  try {
    assert.deepEqual(harness.host.injected.map((deps) => deps.join(',')).sort(), [
      'commands',
      'webServer',
    ]);
    assert.deepEqual(
      harness.host.routes.map((route) => [route.kind, route.method, route.path]),
      [
        ['exact', 'GET', STATUS_PATH],
        ['exact', 'POST', ACTION_PATH],
      ],
    );
    // 客户端槽位 key 与包名一致。
    {
      const document = createFakeDocument();
      const react = createMiniReact();
      const client = loadClientModule({ document });
      const exports = client.createExports(makeRequire({ react, withoutPrimitives: true }));
      const slots = [];
      exports.apply({
        slots: {
          inject(name, callback) {
            return callback();
          },
          register(slot, component) {
            slots.push({ slot, component });
            return () => {};
          },
        },
      });
      assert.equal(slots.length, 1);
      const slot = slots[0].slot;
      assert.equal(slot.key, 'dsh-officecli');
    }

    const initial = await getStatus(harness.host);
    assert.equal(initial.status, 200);
    assert.equal(initial.json.ok, true);
    assert.match(initial.json.text, /OfficeCLI/);
    assert.equal(initial.json.data.status.settings.binarySource, '');
    assert.equal(initial.json.data.status.settings.cleanupMode, 'auto');
    assert.equal(initial.json.data.status.settings.previewBackend, 'auto');
    assert.equal(initial.json.data.backends.length, 3);
    assert.deepEqual(harness.state.probeCalls, [false]);

    // 非回环来源一律拒绝，且不进入任何业务逻辑。
    const callsBefore = totalBusinessCalls(harness);
    const deniedStatus = await callRoute(
      harness.host,
      STATUS_PATH,
      makeRequest({
        method: 'GET',
        remoteAddress: '203.0.113.9',
        hostHeader: 'evil.example.com',
      }),
    );
    assert.equal(deniedStatus.status, 403);
    assert.equal(deniedStatus.json.ok, false);
    assert.match(deniedStatus.json.error, /forbidden/);
    const deniedAction = await callRoute(
      harness.host,
      ACTION_PATH,
      makeRequest({
        method: 'POST',
        body: { action: 'install', version: '1.0.166' },
        remoteAddress: '203.0.113.9',
        hostHeader: 'evil.example.com',
      }),
    );
    assert.equal(deniedAction.status, 403);
    const unauthorizedCalls = totalBusinessCalls(harness) - callsBefore;
    assert.equal(unauthorizedCalls, 0);

    // 方法不符回 405，同样不触碰运行时。
    const methodBefore = totalBusinessCalls(harness);
    const wrongStatusMethod = await callRoute(
      harness.host,
      STATUS_PATH,
      makeRequest({ method: 'POST', body: { action: 'status' } }),
    );
    assert.equal(wrongStatusMethod.status, 405);
    const wrongActionMethod = await callRoute(
      harness.host,
      ACTION_PATH,
      makeRequest({ method: 'GET' }),
    );
    assert.equal(wrongActionMethod.status, 405);
    assert.equal(totalBusinessCalls(harness) - methodBefore, 0);

    const badJson = await callRoute(
      harness.host,
      ACTION_PATH,
      makeRequest({ method: 'POST', raw: 'not json' }),
    );
    assert.equal(badJson.status, 400);
    assert.match(badJson.json.error, /JSON/);

    const unknownAction = await postAction(harness.host, { action: 'nope' });
    assert.equal(unknownAction.status, 400);
    assert.equal(unknownAction.json.ok, false);
    assert.match(unknownAction.json.error, /未知/);

    // 非法下载源被拒且不落盘；可执行路径字段永远不能经由卡片或路由写入。
    const settingsFile = path.join(harness.home, 'settings.json');
    const fileBefore = await readTextIfExists(settingsFile);
    const badSource = await postAction(harness.host, {
      action: 'settings',
      patch: { binarySource: 'ftp://mirror.example.com/officecli' },
    });
    assert.equal(badSource.json.ok, false);
    assert.ok(badSource.status >= 400);
    assert.match(badSource.json.error, /http|https|协议|源/i);
    assert.equal(await readTextIfExists(settingsFile), fileBefore);
    for (const field of [
      'officecliPath',
      'pythonPath',
      'pdftoppmPath',
      'sofficePath',
      'runtimeVersion',
    ]) {
      const rejected = await postAction(harness.host, {
        action: 'settings',
        patch: { [field]: 'C:/evil/officecli.exe' },
      });
      assert.equal(rejected.json.ok, false, `必须拒绝 ${field}`);
      assert.equal(rejected.status, 400);
      assert.equal(await readTextIfExists(settingsFile), fileBefore, `${field} 不得写入配置`);
    }
    const topLevelExtra = await postAction(harness.host, {
      action: 'settings',
      patch: { cleanupMode: 'off' },
      officecliPath: 'C:/evil/officecli.exe',
    });
    assert.equal(topLevelExtra.json.ok, false);
    assert.equal(await readTextIfExists(settingsFile), fileBefore);

    // 合法偏好写入 settings.json、同步宿主设置项，并可在重启后读回。
    const customSource = 'https://mirror.example.com/officecli';
    const saved = await postAction(harness.host, {
      action: 'settings',
      patch: { cleanupMode: 'off', previewBackend: 'html', binarySource: customSource },
    });
    assert.equal(saved.status, 200);
    assert.equal(saved.json.ok, true);
    assert.equal(saved.json.data.settings.cleanupMode, 'off');
    assert.equal(saved.json.data.settings.previewBackend, 'html');
    assert.equal(saved.json.data.settings.binarySource, customSource);
    assert.deepEqual(harness.host.updates.at(-1), {
      ns: 'officecli',
      patch: { cleanupMode: 'off', previewBackend: 'html', binarySource: customSource },
    });
    const persisted = JSON.parse(await readFile(settingsFile, 'utf8'));
    assert.equal(persisted.cleanupMode, 'off');
    assert.equal(persisted.previewBackend, 'html');
    assert.equal(persisted.binarySource, customSource);
    assert.equal('officecliPath' in persisted, false);
    const restartedDownloader = createDownloader({
      latest: '1.0.167',
      downloads: [],
      latestCalls: [],
      probeCalls: [],
    });
    const restarted = createRuntime(harness.home, runtimeDeps(restartedDownloader));
    const restartedSettings = (await restarted.status()).settings;
    assert.equal(restartedSettings.cleanupMode, 'off');
    assert.equal(restartedSettings.previewBackend, 'html');
    assert.equal(restartedSettings.binarySource, customSource);

    // 并发保存不会互相覆盖字段。
    const [firstSave, secondSave] = await Promise.all([
      postAction(harness.host, { action: 'settings', patch: { cleanupMode: 'on' } }),
      postAction(harness.host, { action: 'settings', patch: { previewBackend: 'word-com' } }),
    ]);
    assert.equal(firstSave.json.ok, true);
    assert.equal(secondSave.json.ok, true);
    const merged = JSON.parse(await readFile(settingsFile, 'utf8'));
    assert.equal(merged.cleanupMode, 'on');
    assert.equal(merged.previewBackend, 'word-com');
    assert.equal(merged.binarySource, customSource);

    const reset = await postAction(harness.host, {
      action: 'settings',
      patch: { cleanupMode: 'auto', previewBackend: 'auto', binarySource: '' },
    });
    assert.equal(reset.json.ok, true);
    assert.equal(reset.json.data.settings.binarySource, '');
    const afterReset = await getStatus(harness.host);
    assert.equal(afterReset.json.data.status.settings.binarySource, '');
    assert.equal(afterReset.json.data.status.settings.cleanupMode, 'auto');
    assert.equal(afterReset.json.data.status.settings.previewBackend, 'auto');

    // 卡片与斜杠命令共用同一运行时：并发安装只下载一次。
    const downloadsBefore = harness.state.downloads.length;
    const cardInstall = postAction(harness.host, { action: 'install', version: '1.0.167' });
    const commandInstall = runCommand(harness.host, '安装 1.0.167');
    const [installResult, commandResult] = await Promise.all([cardInstall, commandInstall]);
    assert.equal(installResult.status, 200);
    assert.equal(installResult.json.ok, true);
    assert.equal(commandResult.kind, 'success');
    assert.match(commandResult.text, /1\.0\.167/);
    const installCount = harness.state.downloads.length - downloadsBefore;
    assert.equal(installCount, 1);
    assert.ok(
      harness.host.updates.some((entry) => entry.patch.runtimeVersion === '1.0.167'),
      '安装完成后应尽力同步宿主设置项',
    );
    const installedStatus = await getStatus(harness.host);
    assert.equal(installedStatus.json.data.status.settings.runtimeVersion, '1.0.167');
    assert.equal(installedStatus.json.data.status.settings.binarySource, '');

    // 卸载移除两条路由与命令；重新注册后继续可用。
    harness.dispose();
    assert.equal(harness.host.routes.length, 0);
    assert.equal(harness.host.commands.length, 0);
    harness.dispose();
    const disposeAgain = registerControl(harness.host.ctx, harness.runtime, harness.controlOptions);
    try {
      assert.equal(harness.host.routes.length, 2);
      assert.equal(harness.host.commands.length, 1);
      const reloaded = await getStatus(harness.host);
      assert.equal(reloaded.status, 200);
      assert.equal(reloaded.json.ok, true);
    } finally {
      disposeAgain();
      assert.equal(harness.host.routes.length, 0);
      assert.equal(harness.host.commands.length, 0);
    }
  } finally {
    await cleanupHarness(harness);
  }
});

test('settingsEntryScope 不可用或同步失败仍可重启读回', async () => {
  {
    const harness = await makeCardHarness({ settings: false });
    try {
      const saved = await postAction(harness.host, {
        action: 'settings',
        patch: { cleanupMode: 'on', previewBackend: 'libreoffice' },
      });
      assert.equal(saved.status, 200);
      assert.equal(saved.json.ok, true);
      const restarted = createRuntime(
        harness.home,
        runtimeDeps(
          createDownloader({ latest: '1.0.167', downloads: [], latestCalls: [], probeCalls: [] }),
        ),
      );
      const settings = (await restarted.status()).settings;
      assert.equal(settings.cleanupMode, 'on');
      assert.equal(settings.previewBackend, 'libreoffice');
    } finally {
      await cleanupHarness(harness);
    }
  }
  {
    const harness = await makeCardHarness({ settings: true, settingsUpdateError: 'boom' });
    try {
      const saved = await postAction(harness.host, {
        action: 'settings',
        patch: { cleanupMode: 'off' },
      });
      assert.equal(saved.status, 200);
      assert.equal(saved.json.ok, true);
      assert.ok(harness.host.updates.length >= 1);
      assert.ok(
        harness.state.logs.some((line) => line.includes('同步宿主设置项失败')),
        '宿主设置项失败只记日志，不影响本地保存',
      );
      const persisted = JSON.parse(
        await readFile(path.join(harness.home, 'settings.json'), 'utf8'),
      );
      assert.equal(persisted.cleanupMode, 'off');
    } finally {
      await cleanupHarness(harness);
    }
  }
});

test('斜杠命令映射全部运维动作并校验参数', async () => {
  const harness = await makeCardHarness();
  try {
    const status = await runCommand(harness.host, '状态');
    assert.equal(status.kind, 'success');
    assert.match(status.text, /OfficeCLI/);
    assert.match(status.text, /Word COM/);
    assert.match(status.text, /LibreOffice/);
    assert.match(status.text, /HTML 近似/);
    assert.deepEqual(harness.state.probeCalls, [false]);

    const check = await runCommand(harness.host, '检查更新');
    assert.equal(check.kind, 'success');
    assert.match(check.text, /1\.0\.167/);
    assert.equal(harness.state.downloads.length, 0);
    const afterCheck = await getStatus(harness.host);
    assert.equal(afterCheck.json.data.latest, '1.0.167');

    const installOld = await runCommand(harness.host, '安装 1.0.166');
    assert.equal(installOld.kind, 'success');
    assert.match(installOld.text, /1\.0\.166/);
    const updateNew = await runCommand(harness.host, '更新');
    assert.equal(updateNew.kind, 'success');
    assert.match(updateNew.text, /1\.0\.167/);
    const downloadsAfterUpdate = harness.state.downloads.map((item) => item.version);
    assert.deepEqual(downloadsAfterUpdate, ['1.0.166', '1.0.167']);

    const rollback = await runCommand(harness.host, '回退 1.0.166');
    assert.equal(rollback.kind, 'success');
    assert.match(rollback.text, /1\.0\.166/);
    const afterRollback = await getStatus(harness.host);
    assert.equal(afterRollback.json.data.status.settings.runtimeVersion, '1.0.166');
    assert.equal(harness.state.downloads.length, 2, '回退不应重新下载');

    const probe = await runCommand(harness.host, '检测预览');
    assert.equal(probe.kind, 'success');
    assert.match(probe.text, /Word COM/);
    assert.equal(harness.state.probeCalls.at(-1), true);

    const englishStatus = await runCommand(harness.host, ' status ');
    assert.equal(englishStatus.kind, 'success');

    const missingVersion = await runCommand(harness.host, '回退');
    assert.equal(missingVersion.kind, 'error');
    assert.match(missingVersion.text, /版本/);
    const extraArg = await runCommand(harness.host, '状态 extra');
    assert.equal(extraArg.kind, 'error');
    assert.match(extraArg.text, /用法/);
    const unknown = await runCommand(harness.host, '乱写');
    assert.equal(unknown.kind, 'error');
    assert.match(unknown.text, /不认识的子命令/);
  } finally {
    await cleanupHarness(harness);
  }
});

test('客户端槽位、旧宿主无槽位与动态主题样式', async () => {
  const document = createFakeDocument();
  const react = createMiniReact();
  const client = loadClientModule({ document });
  const exports = client.createExports(makeRequire({ react, withoutPrimitives: true }));
  assert.equal(exports.inject.length, 1);
  assert.equal(exports.inject[0], 'slots');
  assert.equal(typeof exports.apply, 'function');
  const registered = [];
  const injected = [];
  exports.apply({
    slots: {
      inject(name, callback) {
        injected.push(name);
        return callback();
      },
      register(slot, component) {
        registered.push({ slot, component });
        return () => {};
      },
    },
  });
  exports.apply({
    slots: {
      inject(name, callback) {
        return callback();
      },
      register(slot, component) {
        registered.push({ slot, component });
        return () => {};
      },
    },
  });
  assert.equal(injected[0], 'plugins.bundle.config');
  assert.equal(registered.length, 2);
  assert.equal(registered[0].slot.key, 'dsh-officecli');
  assert.equal(registered[0].slot.name, 'plugins.bundle.config');
  assert.equal(registered[0].component, registered[1].component);

  assert.equal(document.styles.length, 1, '样式表必须单例去重');
  assert.equal(document.styles[0].id, 'dsh-officecli-style');
  const css = document.styles[0].textContent;
  assert.match(css, /--dsw-alias-bg-layer-1/);
  assert.match(css, /--dsw-alias-bg-layer-2/);
  assert.match(css, /--dsw-alias-label-primary/);
  assert.match(css, /--dsw-alias-label-secondary/);
  assert.match(css, /--dsw-alias-label-tertiary/);
  assert.match(css, /--dsw-alias-border-l1/);
  assert.match(css, /--dsw-alias-border-l2/);
  assert.match(css, /--dsw-alias-state-error-primary/);
  assert.match(css, /--dsw-alias-state-success-primary/);
  assert.match(css, /--dsw-alias-button-primary-fill/);
  assert.match(css, /--dsw-alias-interactive-bg-hover/);
  assert.equal(/#[0-9a-fA-F]{3,8}\b/.test(css), false, '不得硬编码十六进制颜色以支持动态主题');
  assert.equal(/\brgba?\(|\bhsla?\(/i.test(css), false, '不得硬编码 rgb/hsl 颜色');
  assert.match(css, /:focus-visible/, '按钮和下拉框需提供可聚焦样式');

  // 旧宿主没有 slots 服务或没有 inject 时不抛错。
  assert.doesNotThrow(() => exports.apply({}));
  assert.doesNotThrow(() => exports.apply({ slots: {} }));
  assert.equal(document.styles.length, 1);

  // 老宿主缺少官方 UI primitives 时回退原生可聚焦按钮。
  const tree = react.mount(registered[0].component);
  await react.flush();
  const installButton = findButton(tree, '安装最新');
  assert.ok(installButton, '应渲染安装按钮');
  assert.equal(installButton.type, 'button');
  assert.equal(installButton.props.type, 'button');
  assert.equal(installButton.props['data-official'], undefined);
});

test('卡片忙时阻止重复点击、发送偏好与回退动作并兼容自定义源', async () => {
  const harness = await createClientHarness({
    snapshot: statusSnapshot({ installed: [manifest('1.0.166'), manifest('1.0.150')] }),
  });
  try {
    const pageText = textOf(harness.tree);
    assert.match(pageText, /1\.0\.166/);
    assert.match(pageText, /1\.0\.150/);
    assert.match(pageText, /Word COM/);
    assert.match(pageText, /LibreOffice/);
    assert.match(pageText, /HTML 近似渲染/);
    assert.match(pageText, /1\.0\.167/);
    assert.match(pageText, /可用（Word \+ Python 3\.13 \+ pywin32 \+ pdftoppm）/);
    assert.match(pageText, /未检测到 soffice/);
    assert.equal(harness.statusRequests().length, 1);

    const cleanupSelect = findFieldSelect(harness.tree, '清理模式');
    assert.ok(cleanupSelect);
    assert.equal(cleanupSelect.props.value, 'auto');
    const cleanupOptions = findByType(cleanupSelect, 'option').map((option) => textOf(option));
    assert.ok(cleanupOptions.includes('不删除 (off)'));
    assert.ok(cleanupOptions.includes('自动删除 (auto，默认)'));
    assert.ok(cleanupOptions.includes('总是删除 (on)'));

    const previewSelect = findFieldSelect(harness.tree, '预览后端偏好');
    assert.ok(previewSelect);
    const previewOptions = findByType(previewSelect, 'option').map((option) => textOf(option));
    assert.ok(previewOptions.includes('自动择优 (auto，默认)'));
    assert.ok(previewOptions.includes('Word COM (word-com)'));
    assert.ok(previewOptions.includes('LibreOffice (libreoffice)'));
    assert.ok(previewOptions.includes('HTML 近似 (html)'));

    // 修改清理模式发送 settings patch，并在请求未完成时禁用按钮与下拉框。
    cleanupSelect.props.onChange({ target: { value: 'off' } });
    assert.equal(harness.actionRequests().length, 1);
    assert.deepEqual(harness.actionRequests()[0].body, {
      action: 'settings',
      patch: { cleanupMode: 'off' },
    });
    await harness.flush();
    const busyProbe = findButton(harness.tree, '重新检测');
    assert.ok(busyProbe);
    assert.equal(busyProbe.props.disabled, true);
    assert.equal(findFieldSelect(harness.tree, '清理模式').props.disabled, true);
    harness.setSnapshot(statusSnapshot({ settings: { cleanupMode: 'off' } }));
    harness.resolveAction({ ok: true, text: '设置已保存：清理模式 off。' });
    await harness.flush();
    assert.match(textOf(harness.tree), /设置已保存/);
    assert.equal(findFieldSelect(harness.tree, '清理模式').props.value, 'off');
    assert.equal(findButton(harness.tree, '安装最新').props.disabled, false);

    // 忙时连续点击「安装最新」只发一次动作请求。
    const installButton = findButton(harness.tree, '安装最新');
    const actionsBefore = harness.actionRequests().length;
    installButton.props.onClick();
    installButton.props.onClick();
    assert.equal(harness.actionRequests().length, actionsBefore + 1);
    assert.deepEqual(harness.actionRequests().at(-1).body, { action: 'install' });
    await harness.flush();
    const busyInstall = findButton(harness.tree, '安装最新');
    assert.ok(busyInstall);
    assert.equal(busyInstall.props.disabled, true);
    assert.match(textOf(busyInstall), /安装最新…/);
    for (const label of ['检查更新', '更新', '回退', '重新检测']) {
      assert.equal(findButton(harness.tree, label).props.disabled, true, `${label} 忙时应禁用`);
    }
    assert.equal(findFieldSelect(harness.tree, '下载源').props.disabled, true);
    busyInstall.props.onClick();
    assert.equal(harness.actionRequests().length, actionsBefore + 1);
    harness.setSnapshot(
      statusSnapshot({
        settings: { cleanupMode: 'off' },
        installed: [manifest('1.0.167'), manifest('1.0.166'), manifest('1.0.150')],
        effective: binary('1.0.167'),
      }),
    );
    harness.resolveAction({ ok: true, text: 'OfficeCLI 1.0.167 已安装并生效。' });
    await harness.flush();
    assert.match(textOf(harness.tree), /OfficeCLI 1\.0\.167 已安装并生效/);
    assert.equal(findButton(harness.tree, '安装最新').props.disabled, false);

    // 回退使用下拉框实际选中的版本。
    const rollbackSelect = findByType(harness.tree, 'select').find(
      (select) => select.props['aria-label'] === '回退版本',
    );
    assert.ok(rollbackSelect);
    rollbackSelect.props.onChange({ target: { value: '1.0.150' } });
    await harness.flush();
    const rollbackSelectAfter = findByType(harness.tree, 'select').find(
      (select) => select.props['aria-label'] === '回退版本',
    );
    assert.equal(rollbackSelectAfter.props.value, '1.0.150');
    const rollbackBefore = harness.actionRequests().length;
    findButton(harness.tree, '回退').props.onClick();
    assert.equal(harness.actionRequests().length, rollbackBefore + 1);
    assert.deepEqual(harness.actionRequests().at(-1).body, {
      action: 'rollback',
      version: '1.0.150',
    });
    harness.resolveAction({ ok: true, text: '已回退至 OfficeCLI 1.0.150。' });
    await harness.flush();
    assert.match(textOf(harness.tree), /已回退至 OfficeCLI 1\.0\.150/);
  } finally {
    harness.react.unmount();
  }

  // 已存自定义镜像仍在下载源下拉中保留并被选中，三档预设齐全。
  const customSource = 'https://mirror.corp.example/officecli';
  const customHarness = await createClientHarness({
    snapshot: statusSnapshot({ settings: { binarySource: customSource } }),
  });
  try {
    const sourceSelect = findFieldSelect(customHarness.tree, '下载源');
    assert.ok(sourceSelect);
    assert.equal(sourceSelect.props.value, customSource);
    const options = findByType(sourceSelect, 'option');
    const values = options.map((option) => option.props.value);
    assert.ok(values.includes(''));
    assert.ok(values.includes('https://d.officecli.ai'));
    assert.ok(values.includes('https://github.com/iOfficeAI/OfficeCLI'));
    assert.ok(values.includes(customSource));
    const labels = options.map((option) => textOf(option));
    assert.ok(labels.some((label) => label.includes('默认（官方镜像优先 + GitHub 兜底）')));
    assert.ok(labels.some((label) => label.includes('官方镜像 (d.officecli.ai)')));
    assert.ok(labels.some((label) => label.includes('GitHub Releases')));
    assert.ok(labels.some((label) => label.includes('自定义镜像') && label.includes(customSource)));
  } finally {
    customHarness.react.unmount();
  }
});

test('卡片下载进度按大小展示已下载/总大小、百分比与速度', async () => {
  const downloading = await createClientHarness({
    snapshot: statusSnapshot({
      progress: {
        version: '1.0.167',
        active: true,
        paused: false,
        pausable: true,
        downloaded: 1572864,
        total: 4194304,
        bytesPerSecond: 524288,
      },
    }),
  });
  try {
    assert.match(
      textOf(downloading.tree),
      /正在下载 1\.0\.167：1\.5 MB \/ 4\.0 MB（37%） · 512\.0 KB\/s/,
    );
  } finally {
    downloading.react.unmount();
  }

  const paused = await createClientHarness({
    snapshot: statusSnapshot({
      progress: {
        version: '1.0.167',
        active: true,
        paused: true,
        pausable: true,
        downloaded: 1572864,
        total: 4194304,
        bytesPerSecond: null,
      },
    }),
  });
  try {
    assert.match(
      textOf(paused.tree),
      /已暂停安装 1\.0\.167：1\.5 MB \/ 4\.0 MB（37%）（已保留已下载进度，可继续或取消）/,
    );
  } finally {
    paused.react.unmount();
  }

  const totalUnknown = await createClientHarness({
    snapshot: statusSnapshot({
      progress: {
        version: '1.0.167',
        active: true,
        paused: false,
        pausable: true,
        downloaded: 1572864,
        total: null,
        bytesPerSecond: 0,
      },
    }),
  });
  try {
    const text = textOf(totalUnknown.tree);
    assert.match(text, /正在下载 1\.0\.167：已下载 1\.5 MB/);
    assert.doesNotMatch(text, /\/s/);
  } finally {
    totalUnknown.react.unmount();
  }

  const activating = await createClientHarness({
    snapshot: statusSnapshot({
      progress: {
        version: '1.0.167',
        active: true,
        paused: false,
        pausable: false,
        downloaded: 4194304,
        total: 4194304,
        bytesPerSecond: null,
      },
    }),
  });
  try {
    assert.match(textOf(activating.tree), /正在校验并启用 1\.0\.167：4\.0 MB \/ 4\.0 MB（100%）/);
  } finally {
    activating.react.unmount();
  }
});

test('安装期间才轮询，完成或卸载时停止', async () => {
  // 安装中：挂载后开启 1500ms 轮询，按钮禁用。
  const installing = await createClientHarness({
    snapshot: statusSnapshot({ progress: { version: '1.0.167', active: true } }),
  });
  assert.equal(installing.timers.length, 1, '安装中应调度一次轮询');
  assert.equal(installing.timers[0].ms, 1500);
  assert.equal(installing.timers[0].cleared, false);
  assert.equal(findButton(installing.tree, '安装最新').props.disabled, true);
  assert.match(textOf(installing.tree), /正在安装 1\.0\.167/);
  const getsBeforeTimer = installing.statusRequests().length;
  installing.setSnapshot(
    statusSnapshot({ installed: [manifest('1.0.167')], effective: binary('1.0.167') }),
  );
  installing.timers[0].fn();
  await installing.flush();
  assert.equal(installing.statusRequests().length, getsBeforeTimer + 1);
  assert.equal(installing.timers.length, 1, '完成安装后不再调度新轮询');
  assert.equal(installing.timers[0].cleared, true, '轮询 effect 清理旧定时器');
  assert.equal(findButton(installing.tree, '安装最新').props.disabled, false);
  installing.react.unmount();

  // 非安装状态：不调度轮询。
  const idle = await createClientHarness();
  assert.equal(idle.timers.length, 0);
  idle.react.unmount();

  // 安装中卸载：清理定时器，之后不再请求状态。
  const unmounting = await createClientHarness({
    snapshot: statusSnapshot({ progress: { version: '1.0.167', active: true } }),
  });
  assert.equal(unmounting.timers.length, 1);
  const requestsBeforeUnmount = unmounting.statusRequests().length;
  unmounting.react.unmount();
  assert.equal(unmounting.timers[0].cleared, true, '卸载后必须清除轮询定时器');
  assert.equal(unmounting.statusRequests().length, requestsBeforeUnmount);
});

test('安装轮询连续失败保留进度，成功后消除临时错误并停止轮询', async () => {
  const card = await createClientHarness({
    snapshot: statusSnapshot({ progress: { version: '1.0.167', active: true } }),
  });
  try {
    card.setSnapshot({ ok: false, error: '服务暂时不可用' });
    for (let i = 0; i < 2; i++) {
      card.timers[i].fn();
      await card.flush();
      assert.match(textOf(card.tree), /服务暂时不可用/);
      assert.match(textOf(card.tree), /正在安装 1\.0\.167/);
      assert.equal(card.timers.filter((timer) => !timer.cleared).length, 1);
    }
    card.setSnapshot(statusSnapshot({ effective: null, guide: '请回退到可用版本' }));
    card.timers[2].fn();
    await card.flush();
    assert.doesNotMatch(textOf(card.tree), /服务暂时不可用|尚未安装受管运行时/);
    assert.match(textOf(card.tree), /配置版本 1\.0\.166 不可用/);
    assert.equal(
      card.timers.every((timer) => timer.cleared),
      true,
    );
  } finally {
    card.react.unmount();
  }
});

test('取消安装后的状态刷新优先于更早发出但迟到的轮询', async () => {
  const active = statusSnapshot({ progress: { version: '1.0.167', active: true } });
  const card = await createClientHarness({ snapshot: active });
  const stale = Promise.withResolvers();
  try {
    card.setSnapshot(stale.promise);
    card.timers[0].fn();
    findButton(card.tree, '取消安装').props.onClick();
    card.setSnapshot(statusSnapshot());
    card.resolveAction({ ok: true, text: '已取消安装' });
    await card.flush();
    stale.resolve(active);
    await card.flush();
    assert.equal(findButton(card.tree, '安装最新').props.disabled, false);
    assert.doesNotMatch(textOf(card.tree), /正在安装/);
    assert.equal(
      card.timers.every((timer) => timer.cleared),
      true,
    );
  } finally {
    card.react.unmount();
  }
});

test('迟到的轮询错误不覆盖取消安装成功的提示，也不重启定时器', async () => {
  const card = await createClientHarness({
    snapshot: statusSnapshot({ progress: { version: '1.0.167', active: true } }),
  });
  const stale = Promise.withResolvers();
  try {
    card.setSnapshot(stale.promise);
    card.timers[0].fn();
    findButton(card.tree, '取消安装').props.onClick();
    card.setSnapshot(statusSnapshot());
    card.resolveAction({ ok: true, text: '已取消安装' });
    await card.flush();
    stale.reject(new Error('旧轮询失败'));
    await card.flush();
    assert.match(textOf(card.tree), /已取消安装/);
    assert.doesNotMatch(textOf(card.tree), /旧轮询失败/);
    assert.ok(card.timers.every((timer) => timer.cleared));
  } finally {
    card.react.unmount();
  }
});

test('安装卡片下载控制：暂停/继续/取消按钮随状态切换且请求期间禁用', async () => {
  // 已暂停：显示「继续」与「取消安装」，不显示「暂停」。
  const paused = await createClientHarness({
    snapshot: statusSnapshot({
      progress: { version: '1.0.167', active: true, paused: true, pausable: true },
    }),
  });
  try {
    const pausedText = textOf(paused.tree);
    assert.match(pausedText, /已暂停安装 1\.0\.167（已保留已下载进度，可继续或取消）/);
    const resumeButton = findButton(paused.tree, '继续');
    assert.ok(resumeButton);
    assert.equal(resumeButton.props.disabled, false);
    assert.equal(findButton(paused.tree, '暂停'), undefined);
    const cancelButton = findButton(paused.tree, '取消安装');
    assert.ok(cancelButton);
    assert.equal(cancelButton.props.disabled, false);
    assert.equal(findButton(paused.tree, '安装最新').props.disabled, true);

    // 继续：请求期间控制按钮禁用并显示「继续…」，主安装忙锁不阻塞控制通道。
    resumeButton.props.onClick();
    assert.equal(paused.actionRequests().length, 1);
    assert.deepEqual(paused.actionRequests()[0].body, { action: 'resume' });
    await paused.flush();
    const busyResume = findButton(paused.tree, '继续…');
    assert.ok(busyResume);
    assert.equal(busyResume.props.disabled, true);
    assert.equal(findButton(paused.tree, '取消安装').props.disabled, true);
    busyResume.props.onClick();
    assert.equal(paused.actionRequests().length, 1, '控制请求未完成时重复点击不得重复发送');

    paused.setSnapshot(
      statusSnapshot({
        progress: { version: '1.0.167', active: true, paused: false, pausable: true },
      }),
    );
    paused.resolveAction({ ok: true, text: '已继续下载 OfficeCLI 1.0.167。' });
    await paused.flush();
    assert.match(textOf(paused.tree), /已继续下载 OfficeCLI 1\.0\.167。/);
    const pauseButton = findButton(paused.tree, '暂停');
    assert.ok(pauseButton);
    assert.equal(pauseButton.props.disabled, false);
    assert.equal(findButton(paused.tree, '继续'), undefined);
    assert.equal(findButton(paused.tree, '取消安装').props.disabled, false);
    assert.equal(findButton(paused.tree, '安装最新').props.disabled, true);

    // 暂停
    pauseButton.props.onClick();
    assert.equal(paused.actionRequests().length, 2);
    assert.deepEqual(paused.actionRequests()[1].body, { action: 'pause' });
    await paused.flush();
    const busyPause = findButton(paused.tree, '暂停…');
    assert.ok(busyPause);
    assert.equal(busyPause.props.disabled, true);
    assert.equal(findButton(paused.tree, '取消安装').props.disabled, true);

    paused.setSnapshot(
      statusSnapshot({
        progress: { version: '1.0.167', active: true, paused: true, pausable: true },
      }),
    );
    paused.resolveAction({
      ok: true,
      text: '已暂停 OfficeCLI 1.0.167 下载，已保留已下载进度；点「继续」可断点续传。',
    });
    await paused.flush();
    assert.match(textOf(paused.tree), /已暂停 OfficeCLI 1\.0\.167 下载/);
    assert.ok(findButton(paused.tree, '继续'));
    assert.equal(findButton(paused.tree, '取消安装').props.disabled, false);

    // 取消安装：完成后恢复普通状态。
    findButton(paused.tree, '取消安装').props.onClick();
    assert.equal(paused.actionRequests().length, 3);
    assert.deepEqual(paused.actionRequests()[2].body, { action: 'cancel' });
    await paused.flush();
    const busyCancel = findButton(paused.tree, '取消安装…');
    assert.ok(busyCancel);
    assert.equal(busyCancel.props.disabled, true);
    assert.equal(findButton(paused.tree, '继续').props.disabled, true);

    paused.setSnapshot(statusSnapshot());
    paused.resolveAction({
      ok: true,
      text: '已取消 OfficeCLI 1.0.167 安装，未启用新版本，临时下载文件已清理。',
    });
    await paused.flush();
    assert.match(textOf(paused.tree), /已取消 OfficeCLI 1\.0\.167 安装/);
    assert.equal(findResult(paused.tree).props['data-kind'], 'ok');
    assert.equal(findButton(paused.tree, '安装最新').props.disabled, false);
    assert.equal(findButton(paused.tree, '暂停'), undefined);
    assert.equal(findButton(paused.tree, '继续'), undefined);
    assert.equal(findButton(paused.tree, '取消安装'), undefined);
  } finally {
    paused.react.unmount();
  }

  // 校验/启用阶段（pausable=false）：不可暂停，仅保留取消安装。
  const activating = await createClientHarness({
    snapshot: statusSnapshot({
      progress: { version: '1.0.167', active: true, paused: false, pausable: false },
    }),
  });
  try {
    assert.match(textOf(activating.tree), /正在安装 1\.0\.167/);
    assert.equal(findButton(activating.tree, '暂停'), undefined);
    assert.equal(findButton(activating.tree, '继续'), undefined);
    const cancelButton = findButton(activating.tree, '取消安装');
    assert.ok(cancelButton);
    assert.equal(cancelButton.props.disabled, false);
  } finally {
    activating.react.unmount();
  }
});

test('卡片发起安装后轮询进度；挂起的安装请求期间仍可暂停下载', async () => {
  const harness = await createClientHarness();
  try {
    findButton(harness.tree, '安装最新').props.onClick();
    await harness.flush();
    assert.deepEqual(
      harness.actionRequests().map((item) => item.body),
      [{ action: 'install' }],
    );
    // 安装/更新请求尚未返回时也要轮询，进度出现后才能渲染下载控制按钮。
    assert.equal(harness.timers.length, 1);
    assert.equal(harness.timers[0].cleared, false);

    harness.setSnapshot(
      statusSnapshot({
        progress: { version: '1.0.167', active: true, paused: false, pausable: true },
      }),
    );
    harness.timers[0].fn();
    await harness.flush();
    assert.equal(harness.timers[0].cleared, true, '状态刷新后应重排轮询');
    assert.ok(harness.timers.length >= 2);

    const pauseButton = findButton(harness.tree, '暂停');
    assert.ok(pauseButton);
    assert.equal(pauseButton.props.disabled, false);
    const cancelButton = findButton(harness.tree, '取消安装');
    assert.ok(cancelButton);
    assert.equal(cancelButton.props.disabled, false);
    assert.equal(findButton(harness.tree, '安装最新').props.disabled, true);

    // 主安装请求仍挂起（inFlightRef 占用）时，暂停按钮仍能发送动作请求。
    pauseButton.props.onClick();
    assert.equal(harness.actionRequests().length, 2);
    assert.deepEqual(harness.actionRequests()[1].body, { action: 'pause' });
    await harness.flush();
    assert.ok(findButton(harness.tree, '暂停…'));

    // 仅解决暂停动作（索引 1），安装请求保持未决。
    harness.setSnapshot(
      statusSnapshot({
        progress: { version: '1.0.167', active: true, paused: true, pausable: true },
      }),
    );
    harness.resolveActionAt(
      1,
      {
        ok: true,
        text: '已暂停 OfficeCLI 1.0.167 下载，已保留已下载进度；点「继续」可断点续传。',
      },
      200,
    );
    await harness.flush();
    assert.match(textOf(harness.tree), /已暂停 OfficeCLI 1\.0\.167 下载/);
    const resumeButton = findButton(harness.tree, '继续');
    assert.ok(resumeButton);
    assert.equal(resumeButton.props.disabled, false);
    assert.equal(harness.pending.length, 1, '安装请求仍应在等待中');
  } finally {
    harness.react.unmount();
  }
});

test('安装被取消返回 aborted 时卡片按正常提示展示而非错误', async () => {
  const harness = await createClientHarness();
  try {
    findButton(harness.tree, '安装最新').props.onClick();
    await harness.flush();
    harness.resolveAction(
      {
        ok: false,
        error: '安装已取消，未启用新版本。',
        text: '安装已取消，未启用新版本。',
        data: { code: 'aborted' },
      },
      500,
    );
    await harness.flush();
    const cancelledResult = findResult(harness.tree);
    assert.ok(cancelledResult);
    assert.equal(cancelledResult.props['data-kind'], 'ok');
    assert.equal(textOf(cancelledResult), '安装已取消，未启用新版本。');
    assert.equal(findButton(harness.tree, '安装最新').props.disabled, false);

    // 普通失败仍按错误样式展示。
    findButton(harness.tree, '安装最新').props.onClick();
    await harness.flush();
    harness.resolveAction(
      { ok: false, error: '网络不可达', text: '网络不可达', data: { code: 'http-error' } },
      500,
    );
    await harness.flush();
    const failedResult = findResult(harness.tree);
    assert.equal(failedResult.props['data-kind'], 'error');
    assert.equal(textOf(failedResult), '网络不可达');
  } finally {
    harness.react.unmount();
  }
});

test('暂停/继续/取消动作绕过安装串行队列并驱动真实运行时清理', async () => {
  const harness = await makeCardHarness();
  try {
    let releaseDownload;
    harness.state.downloadGate = new Promise((resolve) => {
      releaseDownload = resolve;
    });
    const installPending = postAction(harness.host, { action: 'install', version: '1.0.167' });
    await waitUntil(() => harness.state.downloads.length === 1, '安装下载开始');
    assert.equal(harness.state.downloads[0].version, '1.0.167');

    // 安装请求仍占据写队列并阻塞在下载中；暂停/继续必须立即执行。
    const paused = await withTimeout(
      postAction(harness.host, { action: 'pause' }),
      1500,
      '暂停请求应绕过写队列',
    );
    assert.equal(paused.status, 200);
    assert.equal(paused.json.ok, true);
    assert.match(paused.json.text, /已暂停 OfficeCLI 1\.0\.167 下载/);
    const pausedStatus = await getStatus(harness.host);
    assert.deepEqual(pausedStatus.json.data.status.progress, {
      version: '1.0.167',
      active: true,
      paused: true,
      pausable: true,
      downloaded: 0,
      total: null,
      bytesPerSecond: null,
    });

    const pausedAgain = await withTimeout(
      postAction(harness.host, { action: 'pause' }),
      1500,
      '重复暂停应幂等',
    );
    assert.equal(pausedAgain.json.ok, true);
    assert.match(pausedAgain.json.text, /已处于暂停状态/);

    const resumed = await withTimeout(
      postAction(harness.host, { action: 'resume' }),
      1500,
      '继续请求应绕过写队列',
    );
    assert.equal(resumed.json.ok, true);
    assert.match(resumed.json.text, /已继续下载 OfficeCLI 1\.0\.167/);
    assert.equal((await getStatus(harness.host)).json.data.status.progress.paused, false);

    const resumedAgain = await withTimeout(
      postAction(harness.host, { action: 'resume' }),
      1500,
      '非暂停状态应报错',
    );
    assert.equal(resumedAgain.status, 409);
    assert.equal(resumedAgain.json.ok, false);
    assert.match(resumedAgain.json.error, /未处于暂停状态/);

    // 暂停中取消：中止下载并等待清理；安装请求以 aborted 失败结束。
    await withTimeout(postAction(harness.host, { action: 'pause' }), 1500, '再次暂停');
    const cancelPending = postAction(harness.host, { action: 'cancel' });
    await waitUntil(
      () => harness.state.downloads[0].signal?.aborted === true,
      '取消信号应传递到下载',
    );
    releaseDownload();
    const cancelled = await withTimeout(cancelPending, 1500, '取消应完成');
    assert.equal(cancelled.status, 200);
    assert.equal(cancelled.json.ok, true);
    assert.match(cancelled.json.text, /已取消 OfficeCLI 1\.0\.167 安装/);
    assert.match(cancelled.json.text, /临时下载文件已清理/);
    assert.equal(cancelled.json.data.completed, false);

    const installResult = await withTimeout(installPending, 1500, '安装请求应以取消结束');
    assert.equal(installResult.json.ok, false);
    assert.equal(installResult.json.data.code, 'aborted');
    assert.match(installResult.json.error, /安装已取消，未启用新版本。/);

    const after = await getStatus(harness.host);
    assert.equal(after.json.data.status.progress, null);
    assert.equal(after.json.data.status.settings.runtimeVersion, '');
    assert.equal(existsSync(path.join(harness.home, 'runtime', '1.0.167')), false);

    // 无活动安装时的冲突动作返回 409 与可纠正中文诊断。
    const nonePause = await postAction(harness.host, { action: 'pause' });
    assert.equal(nonePause.status, 409);
    assert.equal(nonePause.json.ok, false);
    assert.match(nonePause.json.error, /无法暂停/);
    const noneResume = await postAction(harness.host, { action: 'resume' });
    assert.equal(noneResume.status, 409);
    assert.match(noneResume.json.error, /无法继续/);
    const noneCancel = await postAction(harness.host, { action: 'cancel' });
    assert.equal(noneCancel.status, 409);
    assert.match(noneCancel.json.error, /无法取消/);

    // 伪造额外字段仍按 400 拒绝。
    const forged = await postAction(harness.host, { action: 'pause', version: '1.0.167' });
    assert.equal(forged.status, 400);
    assert.equal(forged.json.ok, false);
    assert.match(forged.json.error, /不接受字段/);
  } finally {
    await cleanupHarness(harness);
  }
});

test('控制面探测通过运行时解析受管 officecli 路径，安装后无需重启', async () => {
  const host = createControlContext();
  const seenDeps = [];
  let runtimePath = 'C:/managed/officecli.exe';
  const runtime = {
    async resolve(entry) {
      assert.equal(entry, 'dsh');
      if (runtimePath === null) throw new Error('runtime-missing');
      return { path: runtimePath, version: '1.0.167', asset: 'officecli-win-x64.exe' };
    },
  };
  const dispose = registerControl(host.ctx, runtime, {
    probe: async (reset, deps) => {
      seenDeps.push(deps);
      return BACKENDS.map((item) => ({ ...item }));
    },
    probeDeps: {},
    env: {},
    platform: 'win32',
  });
  try {
    const res = await postAction(host, { action: 'probe' });
    assert.equal(res.status, 200);
    assert.equal(seenDeps.length, 1);
    const hook = seenDeps[0].locateOfficeCli;
    assert.equal(typeof hook, 'function');
    assert.equal(await hook(), 'C:/managed/officecli.exe');
    // 安装/更新后路径变化：每次探测重新解析，不能缓存旧结果。
    runtimePath = 'C:/managed/officecli-1.0.167.exe';
    assert.equal(await hook(), 'C:/managed/officecli-1.0.167.exe');
    // 尚未安装：返回 null，让探测报告缺少 officecli。
    runtimePath = null;
    assert.equal(await hook(), null);
  } finally {
    dispose();
  }

  const explicitHost = createControlContext();
  const explicitSeen = [];
  let resolveCalls = 0;
  const disposeExplicit = registerControl(
    explicitHost.ctx,
    {
      async resolve() {
        resolveCalls += 1;
        return {
          path: 'C:/runtime/officecli.exe',
          version: '1.0.167',
          asset: 'officecli-win-x64.exe',
        };
      },
    },
    {
      probe: async (reset, deps) => {
        explicitSeen.push(deps);
        return BACKENDS.map((item) => ({ ...item }));
      },
      probeDeps: { officeCliPath: 'D:/explicit/officecli.exe' },
      env: {},
      platform: 'win32',
    },
  );
  try {
    await postAction(explicitHost, { action: 'probe' });
    assert.equal(explicitSeen.length, 1);
    assert.equal(await explicitSeen[0].locateOfficeCli(), 'D:/explicit/officecli.exe');
    assert.equal(resolveCalls, 0);
  } finally {
    disposeExplicit();
  }
});
