/**
 * DSH 插件工具适配层（设计稿 §3.1 / §5.3 / §7.4 / T21）：
 *
 * - 将核心 `ToolSpec[]` 包装为 DSH `ToolDefinition` 结构（不导入任何 DSH 运行时包）。
 * - 预览结果在 `execute` 内校验模型视觉能力与宿主图片上限后写入 `AttachmentStore`，
 *   规范值只承载序列化元数据与 `ImageAttachmentRef`；`output.render` 纯同步地投影为
 *   文本元数据 + 图片内容块，base64 与本地路径绝不进入会话事件。
 * - 原件替换只信任宿主审批票据：`tools/pre-execute` 记录绑定到本次执行
 *   （会话、callId、agent）、源哈希与候选哈希的一次性票据，执行阶段复核并消费。
 */
import type { Json } from '../core/cli.js';
import { fail } from '../core/errors.js';
import { sha256File } from '../core/paths.js';
import type { ImageDescriptor, ToolResult, ToolSpec } from '../core/tools.js';
import type { Context as CallContext, Task } from '../core/tasks.js';
import type { Runtime } from '../core/runtime.js';

export type HostImageMediaType = 'image/png' | 'image/jpeg' | 'image/webp' | 'image/gif';

export interface HostImageAttachmentRef {
  attachmentId: string;
  mediaType: HostImageMediaType;
  bytes: number;
  width: number;
  height: number;
  name?: string;
}

export interface HostImageLimits {
  maxImageBytes?: number;
  maxImagesPerMessage?: number;
  maxMessageImageBytes?: number;
  maxImagePixels?: number;
  mediaTypes?: readonly HostImageMediaType[];
}

export interface HostSaveImageInput {
  data: Uint8Array;
  mediaType: 'image/png';
  name?: string;
}

/** 宿主 `AttachmentStore` 的最小结构视图（兼容旧版仅 `saveImage` 与新版批量 `saveImages`）。 */
export interface HostAttachmentStore {
  readonly imageLimits?: Partial<HostImageLimits>;
  saveImage?(input: HostSaveImageInput): Promise<HostImageAttachmentRef>;
  saveImages?(inputs: readonly HostSaveImageInput[]): Promise<HostImageAttachmentRef[]>;
}

export type DshContentBlock =
  | { type: 'text'; text: string }
  | { type: 'image'; attachment: HostImageAttachmentRef };

export interface DshToolRunContext {
  agent?: unknown;
  callId?: string;
  signal?: AbortSignal;
  [key: string]: unknown;
}

export interface DshToolDefinition {
  name: string;
  description: string;
  parameters: Record<string, unknown>;
  output: {
    schema: Record<string, unknown>;
    render(args: unknown, value: unknown): DshContentBlock[];
  };
  execute(args: unknown, exec?: DshToolRunContext): Promise<unknown>;
  timeoutMs?: number;
}

export const REPLACE_APPROVAL_TTL_MS = 5 * 60 * 1000;

export interface ReplaceApprovalBinding {
  sessionId: string;
  callId: string;
  taskId: string;
  sourceHash: string;
  candidateHash: string;
  agent?: object;
}

/** 宿主替换审批票据：一次性、过期失效，并与执行身份和源/候选哈希逐项绑定。 */
export interface ReplaceApprovals {
  record(binding: ReplaceApprovalBinding): void;
  claim(binding: ReplaceApprovalBinding): boolean;
  clearSession(sessionId: string): void;
  clear(): void;
}

export function createReplaceApprovals(now: () => number = Date.now): ReplaceApprovals {
  const tickets = new Map<string, { binding: ReplaceApprovalBinding; at: number }>();
  const keyOf = (sessionId: string, callId: string): string => `${sessionId}\u0000${callId}`;
  const sameHash = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();
  const matches = (ticket: ReplaceApprovalBinding, candidate: ReplaceApprovalBinding): boolean =>
    ticket.sessionId === candidate.sessionId &&
    ticket.callId === candidate.callId &&
    ticket.taskId === candidate.taskId &&
    sameHash(ticket.sourceHash, candidate.sourceHash) &&
    sameHash(ticket.candidateHash, candidate.candidateHash) &&
    ticket.agent === candidate.agent;

  return {
    record(binding) {
      tickets.set(keyOf(binding.sessionId, binding.callId), {
        binding: { ...binding },
        at: now(),
      });
    },
    claim(binding) {
      const key = keyOf(binding.sessionId, binding.callId);
      const ticket = tickets.get(key);
      if (ticket === undefined) return false;
      tickets.delete(key);
      if (now() - ticket.at > REPLACE_APPROVAL_TTL_MS) return false;
      return matches(ticket.binding, binding);
    },
    clearSession(sessionId) {
      const prefix = `${sessionId}\u0000`;
      for (const key of tickets.keys()) {
        if (key.startsWith(prefix)) tickets.delete(key);
      }
    },
    clear() {
      tickets.clear();
    },
  };
}

/** `registerTools` 所需的最小宿主视图：注册、附件、会话、审批票据与核心上下文环境。 */
export interface AgentPort {
  sessionId: string;
  cwd?: () => string;
  register(definition: DshToolDefinition): () => void;
  attachments?: HostAttachmentStore | (() => HostAttachmentStore | undefined);
  inputModalities?: (
    signal?: AbortSignal,
  ) => Promise<readonly string[] | undefined> | readonly string[] | undefined;
  approvals?: ReplaceApprovals;
  home: string;
  runtime: Runtime;
  authorize?: (path: string, action: 'read' | 'write' | 'replace') => Promise<void> | void;
  platform?: NodeJS.Platform;
  now?: () => Date;
  makeExecutor?: CallContext['makeExecutor'];
  recycle?: CallContext['recycle'];
  lockActive?: CallContext['lockActive'];
  onReplaceStage?: CallContext['onReplaceStage'];
}

export interface PreviewToolValue {
  metadata: Json;
  attachments: HostImageAttachmentRef[];
  notice?: string;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function stringifySafe(value: unknown): string {
  try {
    const text = JSON.stringify(value, null, 2);
    return text === undefined ? String(value) : text;
  } catch {
    return String(value);
  }
}

function normalizeRef(value: unknown): HostImageAttachmentRef | undefined {
  if (!isRecord(value)) return undefined;
  const { attachmentId, mediaType, bytes, width, height, name } = value;
  if (typeof attachmentId !== 'string' || attachmentId === '') return undefined;
  if (
    mediaType !== 'image/png' &&
    mediaType !== 'image/jpeg' &&
    mediaType !== 'image/webp' &&
    mediaType !== 'image/gif'
  ) {
    return undefined;
  }
  if (typeof bytes !== 'number' || !Number.isFinite(bytes) || bytes <= 0) return undefined;
  if (typeof width !== 'number' || !Number.isInteger(width) || width <= 0) return undefined;
  if (typeof height !== 'number' || !Number.isInteger(height) || height <= 0) return undefined;
  const ref: HostImageAttachmentRef = { attachmentId, mediaType, bytes, width, height };
  if (typeof name === 'string' && name !== '') ref.name = name;
  return ref;
}

function isPreviewValue(value: unknown): value is PreviewToolValue {
  return isRecord(value) && isRecord(value.metadata) && Array.isArray(value.attachments);
}

/** 同步纯函数投影：文本元数据（含降级诊断）+ 按请求顺序排列的原生图片附件块。 */
function renderToolValue(value: unknown): DshContentBlock[] {
  try {
    if (isPreviewValue(value)) {
      const metadataText = stringifySafe(value.metadata);
      const notice =
        typeof value.notice === 'string' && value.notice.trim() !== '' ? value.notice.trim() : '';
      const blocks: DshContentBlock[] = [
        { type: 'text', text: notice === '' ? metadataText : `${notice}\n\n${metadataText}` },
      ];
      for (const item of value.attachments) {
        const ref = normalizeRef(item);
        if (ref !== undefined) blocks.push({ type: 'image', attachment: ref });
      }
      return blocks;
    }
    return [{ type: 'text', text: typeof value === 'string' ? value : stringifySafe(value) }];
  } catch {
    return [{ type: 'text', text: 'OfficeCLI 工具结果渲染失败；请检查工具值是否为可序列化数据。' }];
  }
}

function attachmentErrorDetail(error: unknown): string {
  const raw = error instanceof Error ? error.message : String(error);
  return raw.replace(/\s+/g, ' ').trim().slice(0, 160);
}

async function resolveAttachments(agent: AgentPort): Promise<HostAttachmentStore | undefined> {
  if (agent.attachments === undefined) return undefined;
  if (typeof agent.attachments === 'function') {
    try {
      return agent.attachments();
    } catch {
      return undefined;
    }
  }
  return agent.attachments;
}

async function resolveModalities(
  agent: AgentPort,
  signal?: AbortSignal,
): Promise<readonly string[] | undefined> {
  if (agent.inputModalities === undefined) return undefined;
  try {
    const value = await agent.inputModalities(signal);
    return Array.isArray(value)
      ? value.filter((item): item is string => typeof item === 'string')
      : undefined;
  } catch {
    return undefined;
  }
}

function ensureWithinLimits(store: HostAttachmentStore, images: ImageDescriptor[]): void {
  const limits = store.imageLimits ?? {};
  const maxCount = limits.maxImagesPerMessage;
  if (
    typeof maxCount === 'number' &&
    Number.isFinite(maxCount) &&
    maxCount >= 0 &&
    images.length > maxCount
  ) {
    throw fail(
      'preview-too-large',
      `本次预览需要 ${images.length} 张图片，超过宿主单条消息上限 ${maxCount} 张；请减少页数分批请求（每次最多 ${maxCount} 页）或降低 dpi`,
    );
  }
  const maxBytes = limits.maxImageBytes;
  if (typeof maxBytes === 'number' && Number.isFinite(maxBytes) && maxBytes >= 0) {
    const index = images.findIndex((image) => image.data.length > maxBytes);
    if (index >= 0) {
      const image = images[index] as ImageDescriptor;
      const sizeKb = Math.ceil(image.data.length / 1024);
      throw fail(
        'preview-too-large',
        `第 ${index + 1} 张预览图片（约 ${sizeKb} KiB / ${image.data.length} 字节）超过宿主单张上限 ${maxBytes} 字节；请降低 dpi 或减少每页内容后重试`,
      );
    }
  }
  const maxTotal = limits.maxMessageImageBytes;
  if (typeof maxTotal === 'number' && Number.isFinite(maxTotal) && maxTotal >= 0) {
    const total = images.reduce((sum, image) => sum + image.data.length, 0);
    if (total > maxTotal) {
      throw fail(
        'preview-too-large',
        `本次预览图片总大小 ${total} 字节，超过宿主单条消息上限 ${maxTotal} 字节；请分批请求或降低 dpi`,
      );
    }
  }
}

async function savePreviewImages(
  store: HostAttachmentStore,
  images: ImageDescriptor[],
): Promise<HostImageAttachmentRef[]> {
  const inputs: HostSaveImageInput[] = images.map((image) => ({
    data: image.data,
    mediaType: 'image/png',
  }));
  let refs: unknown[];
  if (typeof store.saveImages === 'function') {
    refs = await store.saveImages(inputs);
    if (!Array.isArray(refs) || refs.length !== inputs.length) {
      throw new Error('附件存储返回的引用数量与图片数量不一致');
    }
  } else if (typeof store.saveImage === 'function') {
    const saved: unknown[] = [];
    for (const input of inputs) saved.push(await store.saveImage(input));
    refs = saved;
  } else {
    throw new Error('宿主附件存储不支持保存图片');
  }
  const cleaned: HostImageAttachmentRef[] = [];
  for (const ref of refs) {
    const normalized = normalizeRef(ref);
    if (normalized === undefined) throw new Error('附件存储返回了无效的图片引用');
    cleaned.push(normalized);
  }
  return cleaned;
}

async function handlePreview(
  agent: AgentPort,
  result: ToolResult,
  signal?: AbortSignal,
): Promise<PreviewToolValue> {
  const metadata = result.data;
  const images = result.images ?? [];
  if (images.length === 0) return { metadata, attachments: [] };

  const modalities = await resolveModalities(agent, signal);
  if (modalities === undefined || !modalities.includes('image')) {
    return {
      metadata,
      attachments: [],
      notice:
        '当前模型不支持图片输入，已降级为仅返回预览元数据（未附图片，不代表已查看页面内容）；如需查看页面请切换支持视觉的模型后重试。',
    };
  }

  const store = await resolveAttachments(agent);
  if (store === undefined) {
    return {
      metadata,
      attachments: [],
      notice: '宿主未提供附件存储，无法保存预览图片；已降级为仅返回预览元数据（未附图片）。',
    };
  }

  ensureWithinLimits(store, images);

  try {
    const refs = await savePreviewImages(store, images);
    return { metadata, attachments: refs };
  } catch (error) {
    const detail = attachmentErrorDetail(error);
    return {
      metadata,
      attachments: [],
      notice:
        detail === ''
          ? '宿主附件存储拒绝或无法保存预览图片；已降级为仅返回预览元数据（未附图片）。'
          : `宿主附件存储拒绝或无法保存预览图片（${detail}）；已降级为仅返回预览元数据（未附图片）。`,
    };
  }
}

export function registerTools(agent: AgentPort, specs: ToolSpec[]): () => void {
  const approvals = agent.approvals ?? createReplaceApprovals();
  const disposers: (() => void)[] = [];

  const makeCallContext = (exec: DshToolRunContext | undefined): CallContext => {
    const callId = typeof exec?.callId === 'string' ? exec.callId : '';
    const execAgent = exec?.agent;
    const approveReplace = async (task: Task, candidateHash: string): Promise<boolean> => {
      if (callId === '') return false;
      if (typeof candidateHash !== 'string' || candidateHash === '') return false;
      let sourceHash: string;
      try {
        sourceHash = await sha256File(task.source.path);
      } catch {
        return false;
      }
      return approvals.claim({
        sessionId: agent.sessionId,
        callId,
        taskId: task.taskId,
        sourceHash,
        candidateHash,
        ...(execAgent !== undefined ? { agent: execAgent as object } : {}),
      });
    };
    const cwd = agent.cwd !== undefined ? agent.cwd() : process.cwd();
    const context: CallContext = {
      sessionId: agent.sessionId,
      cwd,
      entry: 'dsh',
      home: agent.home,
      runtime: agent.runtime,
      authorize: async (filePath, action) => {
        await agent.authorize?.(filePath, action);
      },
      approveReplace,
      allowReplace: true,
      ...(exec?.signal !== undefined ? { signal: exec.signal } : {}),
      ...(agent.platform !== undefined ? { platform: agent.platform } : {}),
      ...(agent.now !== undefined ? { now: agent.now } : {}),
      ...(agent.makeExecutor !== undefined ? { makeExecutor: agent.makeExecutor } : {}),
      ...(agent.recycle !== undefined ? { recycle: agent.recycle } : {}),
      ...(agent.lockActive !== undefined ? { lockActive: agent.lockActive } : {}),
      ...(agent.onReplaceStage !== undefined ? { onReplaceStage: agent.onReplaceStage } : {}),
    };
    return context;
  };

  try {
    for (const spec of specs) {
      const definition: DshToolDefinition = {
        name: spec.name,
        description: spec.description,
        parameters: spec.inputSchema as unknown as Record<string, unknown>,
        output: {
          schema: { type: 'object', additionalProperties: true },
          render: (_args, value) => renderToolValue(value),
        },
        async execute(args, exec) {
          const context = makeCallContext(exec);
          const result = await spec.execute(context, args);
          if (spec.name === 'officecli_preview') {
            return await handlePreview(agent, result, exec?.signal);
          }
          return result.data;
        },
      };
      disposers.push(agent.register(definition));
    }
  } catch (error) {
    for (const dispose of disposers) {
      try {
        dispose();
      } catch {
        // 回滚失败不覆盖原始注册错误
      }
    }
    throw error;
  }

  let disposed = false;
  return () => {
    if (disposed) return;
    disposed = true;
    for (const dispose of disposers.splice(0)) {
      try {
        dispose();
      } catch {
        // 卸载阶段尽力释放全部工具
      }
    }
  };
}
