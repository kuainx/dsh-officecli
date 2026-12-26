// T21+ 共用 DSH 宿主夹具：事件瀑布、agent 生命周期、工具注册、附件存储与审批服务。

export function pngSizeOf(data) {
  const buf = Buffer.from(data);
  if (buf.length >= 24) {
    return { width: buf.readUInt32BE(16), height: buf.readUInt32BE(20) };
  }
  return { width: 1, height: 1 };
}

export function createAttachments(options = {}) {
  const state = {
    imageLimits: {
      maxImagesPerMessage: 8,
      maxImageBytes: 8 * 1024 * 1024,
      maxMessageImageBytes: 32 * 1024 * 1024,
      maxImagePixels: 100_000_000,
      mediaTypes: ['image/png', 'image/jpeg', 'image/webp', 'image/gif'],
      ...options.imageLimits,
    },
    calls: { saveImage: 0, saveImages: 0 },
    saved: [],
    counter: 0,
    fail: options.fail === true,
    failAt: options.failAt,
  };

  function refFor(input) {
    state.counter += 1;
    const dims = pngSizeOf(input.data);
    return {
      attachmentId: `p${state.counter}`,
      mediaType: 'image/png',
      bytes: input.data.byteLength,
      width: dims.width,
      height: dims.height,
    };
  }

  function record(input) {
    state.saved.push({
      data: Buffer.from(input.data),
      mediaType: input.mediaType,
      ...(input.name !== undefined ? { name: input.name } : {}),
    });
    return refFor(input);
  }

  const store = {
    state,
    imageLimits: state.imageLimits,
    async saveImage(input) {
      const callIndex = state.calls.saveImage;
      state.calls.saveImage += 1;
      if (state.fail || state.failAt === callIndex) {
        throw new Error('attachment storage rejected');
      }
      return { ...record(input) };
    },
  };

  if (options.legacyOnly !== true) {
    store.saveImages = async (inputs) => {
      state.calls.saveImages += 1;
      if (state.fail || state.failAt !== undefined) {
        throw new Error('attachment storage rejected');
      }
      const refs = [];
      for (const input of inputs) refs.push({ ...record(input) });
      return refs;
    };
  }

  return store;
}

export function createToolsService() {
  const definitions = new Map();
  const registrations = [];
  return {
    definitions,
    registrations,
    register(definition) {
      registrations.push(definition.name);
      definitions.set(definition.name, definition);
      let active = true;
      return () => {
        if (!active) return;
        active = false;
        if (definitions.get(definition.name) === definition) definitions.delete(definition.name);
      };
    },
  };
}

export function createApproval(options = {}) {
  const state = {
    outcome: options.outcome ?? 'allowed-once',
    outcomes: options.outcomes ? [...options.outcomes] : [],
    requests: [],
    handler: options.handler,
  };
  return {
    state,
    async request(req) {
      state.requests.push({
        agent: req.agent,
        toolName: req.toolName,
        callId: req.callId,
        reason: req.reason,
        signal: req.signal,
      });
      if (typeof state.handler === 'function') return await state.handler(req);
      if (state.outcomes.length > 0) return state.outcomes.shift();
      return state.outcome;
    },
  };
}

export function createHost(options = {}) {
  const listeners = new Map();
  const effects = [];
  const toolEvents = [];
  let callSeq = 0;
  let agentSeq = 0;

  const attachments =
    options.attachments === false
      ? undefined
      : (options.attachments ?? createAttachments(options.attachmentOptions));
  const approval =
    options.approval === false
      ? undefined
      : (options.approval ?? createApproval(options.approvalOptions));
  const modelModalities = options.modelModalities ?? {
    vision: ['text', 'image'],
    'text-only': ['text'],
  };
  const llm = {
    async resolveModelInfo(provider, model) {
      if (options.llmError) throw new Error(options.llmError);
      const inputModalities = modelModalities[model];
      return {
        provider,
        id: model,
        name: model,
        ...(inputModalities !== undefined ? { inputModalities } : {}),
      };
    },
  };

  const globalTools = options.globalTools;
  const services = {
    tools: globalTools,
    attachments,
    approval,
    llm: options.llm === false ? undefined : llm,
  };

  function on(event, handler) {
    let set = listeners.get(event);
    if (!set) {
      set = new Set();
      listeners.set(event, set);
    }
    set.add(handler);
    return () => {
      set.delete(handler);
      if (set.size === 0) listeners.delete(event);
    };
  }

  const ctx = {
    on,
    effect(fn, label) {
      const disposer = fn();
      if (typeof disposer === 'function') effects.push({ label, disposer });
      return disposer;
    },
    get(name) {
      return services[name];
    },
    async waterfall(event, arg, base) {
      const handlers = [...(listeners.get(event) ?? [])];
      let index = -1;
      const step = async (i) => {
        if (i <= index) throw new Error('next() 被重复调用');
        index = i;
        const handler = handlers[i];
        if (handler === undefined) return await base();
        return await handler(arg, () => step(i + 1));
      };
      return await step(0);
    },
    async emit(event, payload) {
      const handlers = [...(listeners.get(event) ?? [])];
      const results = [];
      for (const handler of handlers) results.push(await handler(payload));
      return results;
    },
  };

  const agents = [];
  const agentsBySession = new Map();

  async function createAgent(agentOptions = {}) {
    agentSeq += 1;
    const sessionId = agentOptions.sessionId ?? `session-${agentSeq}`;
    const tools = createToolsService();
    const agent = {
      id: sessionId,
      session: {
        id: sessionId,
        header: { cwd: agentOptions.cwd ?? process.cwd() },
      },
      options: {
        provider: agentOptions.provider ?? 'mock',
        model: agentOptions.model ?? 'vision',
      },
      ctx: {
        get(name) {
          if (name === 'tools') return tools;
          if (name === 'attachments') return attachments;
          if (name === 'approval') return approval;
          if (name === 'llm') return services.llm;
          return undefined;
        },
      },
      tools,
      _disposed: false,
    };
    agents.push(agent);
    agentsBySession.set(sessionId, agent);
    await ctx.emit('agent/created', { agent });
    return agent;
  }

  async function disposeAgent(agent) {
    if (agent._disposed) return;
    agent._disposed = true;
    await ctx.emit('agent/disposed', { agent });
  }

  async function preExecute(agent, name, args, call = {}) {
    callSeq += 1;
    const callId = call.callId ?? `call-${callSeq}`;
    const exec = {
      name,
      arguments: args,
      agent,
      callId,
      signal: call.signal ?? new AbortController().signal,
    };
    const raw = await ctx.waterfall('tools/pre-execute', exec, () =>
      Promise.resolve({ kind: 'allow' }),
    );
    let decision = raw;
    if (raw?.kind === 'ask') {
      if (!approval || typeof approval.request !== 'function') {
        decision = {
          kind: 'deny',
          reason: `tool "${name}" requires approval, but no approval channel is available`,
        };
      } else {
        const outcome = await approval.request({
          agent,
          toolName: name,
          callId,
          ...(raw.reason !== undefined ? { reason: raw.reason } : {}),
          signal: exec.signal,
        });
        if (outcome === 'allowed-once') decision = { kind: 'allow' };
        else if (outcome === 'rejected')
          decision = { kind: 'deny', reason: `the user rejected tool "${name}"` };
        else if (outcome === 'cancelled')
          decision = { kind: 'deny', reason: `approval for tool "${name}" was cancelled` };
        else
          decision = {
            kind: 'deny',
            reason: `tool "${name}" requires approval, but no approval channel is available`,
          };
      }
    }
    return { exec, rawDecision: raw, decision };
  }

  async function runTool(agent, name, args, opts = {}) {
    const definition = agent.tools.definitions.get(name);
    if (!definition) return { isError: true, text: `未知工具：${name}`, code: 'unknown-tool' };
    let exec;
    let decision;
    if (opts.skipPreExecute === true) {
      callSeq += 1;
      exec = {
        name,
        arguments: args,
        agent,
        callId: opts.callId ?? `call-${callSeq}`,
        signal: new AbortController().signal,
      };
      decision = { kind: 'allow' };
    } else {
      const callOpts = opts.callId !== undefined ? { callId: opts.callId } : undefined;
      const pre = await preExecute(agent, name, args, callOpts);
      exec = pre.exec;
      decision = pre.decision;
    }
    if (decision?.kind !== 'allow') {
      return {
        isError: true,
        denied: true,
        text: decision?.reason ?? '',
        code: 'denied',
        decision,
        exec,
      };
    }
    let value;
    try {
      value = await definition.execute(args, exec);
    } catch (err) {
      return {
        isError: true,
        error: err,
        text: err?.message ?? String(err),
        code: err?.code,
        exec,
      };
    }
    let blocks;
    try {
      blocks = definition.output.render(args, value);
    } catch (err) {
      return {
        isError: true,
        error: err,
        text: err?.message ?? String(err),
        code: err?.code,
        exec,
      };
    }
    const event = { type: 'tool/result', name, callId: exec.callId, value, content: blocks };
    toolEvents.push(event);
    return { isError: false, value, blocks, event, exec };
  }

  const host = {
    ctx,
    services,
    attachments,
    approval,
    llm,
    toolEvents,
    agents,
    agentsBySession,
    createAgent,
    disposeAgent,
    preExecute,
    runTool,
    listenerCount(event) {
      return listeners.get(event)?.size ?? 0;
    },
    listenerEvents() {
      return [...listeners.keys()];
    },
    async unload() {
      const pending = [];
      while (effects.length > 0) {
        const item = effects.pop();
        try {
          const result = item.disposer();
          if (result && typeof result.then === 'function') pending.push(result);
        } catch {
          // 记录由具体测试断言
        }
      }
      return await Promise.allSettled(pending);
    },
  };
  return host;
}
