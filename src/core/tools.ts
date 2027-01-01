/**
 * 共享 Agent 工具（设计稿 §8 / T19）：DSH 插件与独立 MCP 共用同一套契约与校验器。
 *
 * - 仅暴露 TEN 个文档工具；运维动作由 control.ts 单独提供，绝非 Agent 工具。
 * - 所有入参经 requests.parseRequest 严格校验（拒收额外字段、不做隐式转换）。
 * - 预览在任务队列内校验图片大小并读入内存字节，路径不离开核心、原始字节不进入 JSON 事件数据。
 */
import { lstat, readFile } from 'node:fs/promises';
import type { Json } from './cli.js';
import { checkpoint } from './checkpoint.js';
import { fail } from './errors.js';
import { deliver } from './deliver.js';
import { edit, exec } from './edit.js';
import { execNeedsWrite } from './policy.js';
import {
  parseRequest,
  REQUEST_SCHEMAS,
  TOOL_NAMES,
  type InputSchema,
  type RequestKind,
  type ToolName,
} from './requests.js';
import { overview, read } from './read.js';
import { replace } from './replace.js';
import type { Context, Tasks } from './tasks.js';
import { parsePngHeader } from './preview/html.js';
import {
  preview as renderPreview,
  type PreviewDeps,
  type PreviewImage,
  type PreviewResult,
} from './preview/render.js';
import { readRuntimeSettings, type PreviewBackend } from './runtime.js';

export const MAX_TOOL_IMAGE_BYTES = 8 * 1024 * 1024;
export const MAX_TOOL_TOTAL_IMAGE_BYTES = 32 * 1024 * 1024;
export const MAX_TOOL_PREVIEW_IMAGES = 8;

/** 预览图片的内存描述：只含页/范围、尺寸与内存字节，不含文件路径。 */
export interface ImageDescriptor {
  kind: PreviewImage['kind'];
  page?: number;
  pages?: number[];
  range?: string;
  width: number;
  height: number;
  mimeType: 'image/png';
  data: Buffer;
}

export interface ToolResult {
  data: Json;
  images?: ImageDescriptor[];
}

export interface ToolSpec {
  name: ToolName;
  description: string;
  inputSchema: InputSchema;
  execute(ctx: Context, args: unknown): Promise<ToolResult>;
}

export interface ToolDeps {
  preview?: PreviewDeps;
}

const DESCRIPTIONS: Record<RequestKind, string> = {
  open: '打开 .docx/.xlsx/.pptx 文档并创建当前会话任务；read 使用临时副本，edit 在源文件同级创建受管工作目录。返回任务 ID、格式、模式、工作目录、源哈希与文档概览。',
  list: '列出当前会话已打开的任务、模式、工作目录、检查点数与草稿是否已变更。',
  read: '读取任务文档（outline/content/node/equations/query/styles）。DOCX scope:"styles" 分页结构化样式目录：styleId 精确定位、styleType/styleName 过滤，返回 id/name/type/basedOn/next/link/isDefault/customStyle/qFormat/inUse(direct/default/indirect)/resolution/warnings 与按需段落/字符格式继承；不补内建、不暴露 XML，includeFormatting:false 省略 docDefaults 与样式格式定义。DOCX formatDetail 可选 basic/direct/effective/full：direct 给显式直接格式，effective 给 docDefaults/段落样式/字符样式/直接格式继承后的有效格式与 resolution/warnings（按主文档 theme/settings 解析主题颜色、明暗变换、主题字体及下划线/底纹，含字符间距、缩放、大小写、隐藏；未解析主题或显式空白引用/映射以 theme-not-resolved:<field>:<reason> 诊断且不把 fallback 当有效值，caps/smallCaps 冲突告警 caps-smallcaps-conflict），full 再附 direct、characterStyle 与逐字段 sources（主题值保留 theme 来源元数据）。paragraphDetail 独立可选 direct/effective/full，对 DOCX content/node/query 段落按 docDefaults→默认或显式段落样式 basedOn 链→直接 w:pPr 合并对齐、首行/悬挂与字符缩进、段前后/行距/自动间距、分页与孤行控制、大纲级别(9 为正文)、编号、边框底纹与制表位(合并并应用 clear)，effective/full 给 resolution/warnings，full 再给 direct 与逐字段 sources。标题识别按直接 outlineLvl(9 关闭)>继承 outlineLvl(9 关闭)>样式名/ID 链启发式，数字 ID 与自定义继承均正确，并同步 outline/content/node/query/compact 的 headingLevel。includeFormatting:false 绝对优先（省略格式且跳过详细模式校验）。先广读再精读：DOCX content/node 用 view:"compact" 取 path、text、headingLevel、styleHints/objectHints 与表格结构（默认含继承后的样式提示，includeFormatting:false 跳过），再按路径用 structured 精读原文与公式。compact 占位符（如 [eq:…]）不是原文，preview 仅短预览且不可写回，不输出 OMML；与 formatDetail:"direct"/"effective"/"full"、paragraphDetail、includeOmml:true 冲突；ambiguousPath:true 表示路径重复，歧义 node 拒绝。细节见 README。',
  edit: '对编辑任务执行原子批处理：公式 add_equation/set_equation/remove_equation 与通用 DOM add/set/remove/move/swap；任一步失败整批回滚。',
  preview: '按页渲染预览，返回 PNG 图片及元数据（后端、保真度、总页数、降级信息）。',
  exec: '受控 CLI 兜底：只读任务仅放行只读动词，编辑任务额外放行写动词；硬拦截运维动词与外部路径标志。',
  checkpoint: '创建/列出/恢复编辑任务的检查点；创建绝不覆盖旧检查点，恢复前自动保护当前草稿。',
  deliver:
    '在源文件所在目录或其子目录独占另存新文件（同名自动加 (2)…(99)），返回路径、字节数、哈希与校验摘要。',
  replace: '将已校验草稿通过 Windows 回收站事务替换原件；需显式 confirm 与宿主审批，默认入口禁用。',
  close: '关闭任务：只读任务清理临时副本；编辑任务按清理模式与安全闸门决定清理或保留工作目录。',
};

function asJson(value: unknown): Json {
  return value as unknown as Json;
}

function previewMetadata(result: PreviewResult): Json {
  const images: Json = result.images.map((image) => {
    const entry: Record<string, Json> = {
      kind: image.kind,
      width: image.width,
      height: image.height,
    };
    if (image.page !== undefined) entry.page = image.page;
    if (image.pages !== undefined) entry.pages = [...image.pages];
    if (image.range !== undefined) entry.range = image.range;
    return entry as Json;
  });
  const out: Record<string, Json> = {
    backend: result.backend,
    fidelity: result.fidelity,
    totalPages: result.totalPages,
    renderedPages: [...result.renderedPages],
    dpi: result.dpi,
    mode: result.mode,
    images,
  };
  if (result.totalPagesReason !== undefined) out.totalPagesReason = result.totalPagesReason;
  if (result.range !== undefined) out.range = result.range;
  if (result.degradedFrom !== undefined) out.degradedFrom = result.degradedFrom;
  if (result.reason !== undefined) out.reason = result.reason;
  return out;
}

async function loadPreviewImages(images: PreviewImage[]): Promise<ImageDescriptor[]> {
  if (images.length > MAX_TOOL_PREVIEW_IMAGES) {
    throw fail(
      'preview-too-large',
      `单次预览图片数量 ${images.length} 超过上限 ${MAX_TOOL_PREVIEW_IMAGES}；请减少页数或分批请求`,
    );
  }
  let totalBytes = 0;
  const out: ImageDescriptor[] = [];
  for (const image of images) {
    let info: Awaited<ReturnType<typeof lstat>>;
    try {
      info = await lstat(image.path);
    } catch {
      throw fail('preview-render-failed', '预览图片文件缺失，无法读入结果');
    }
    if (info.isSymbolicLink() || !info.isFile()) {
      throw fail('preview-render-failed', '预览图片不是常规文件，拒绝读取');
    }
    if (info.size > MAX_TOOL_IMAGE_BYTES) {
      throw fail(
        'preview-too-large',
        `预览图片超过单张上限（${MAX_TOOL_IMAGE_BYTES} 字节，实际 ${info.size} 字节）；请降低 dpi 或减少页数`,
      );
    }
    totalBytes += info.size;
    if (totalBytes > MAX_TOOL_TOTAL_IMAGE_BYTES) {
      throw fail(
        'preview-too-large',
        `预览图片总大小超过上限（${MAX_TOOL_TOTAL_IMAGE_BYTES} 字节）；请降低 dpi 或分批请求`,
      );
    }
    let data: Buffer;
    try {
      data = await readFile(image.path);
    } catch {
      throw fail('preview-render-failed', '读取预览图片失败');
    }
    if (data.length > MAX_TOOL_IMAGE_BYTES) {
      throw fail(
        'preview-too-large',
        `预览图片超过单张上限（${MAX_TOOL_IMAGE_BYTES} 字节）；请降低 dpi 或减少页数`,
      );
    }
    const size = parsePngHeader(data, '预览图片');
    if (size.width !== image.width || size.height !== image.height) {
      throw fail('preview-render-failed', '预览图片尺寸与渲染描述不一致，拒绝返回可疑结果');
    }
    const descriptor: ImageDescriptor = {
      kind: image.kind,
      width: image.width,
      height: image.height,
      mimeType: 'image/png',
      data,
    };
    if (image.page !== undefined) descriptor.page = image.page;
    if (image.pages !== undefined) descriptor.pages = [...image.pages];
    if (image.range !== undefined) descriptor.range = image.range;
    out.push(descriptor);
  }
  return out;
}

type Runner = (ctx: Context, args: unknown) => Promise<ToolResult>;

function makeRunners(tasks: Tasks, deps: ToolDeps): Record<RequestKind, Runner> {
  const previewDeps = deps.preview;

  return {
    open: async (ctx, args) => {
      const req = parseRequest('open', args);
      let summary: Json;
      const task = await tasks.open(ctx, req.path, req.mode, async (opened) => {
        summary = asJson(await overview(opened, ctx.signal));
      });
      return {
        data: {
          taskId: task.taskId,
          format: task.source.format,
          mode: task.mode,
          workspaceDir: task.workspaceDir,
          sourceSha256: task.source.sha256,
          overview: summary!,
        },
      };
    },

    list: async (ctx, args) => {
      parseRequest('list', args);
      return { data: { tasks: asJson(tasks.list(ctx.sessionId)) } };
    },

    read: async (ctx, args) => {
      const req = parseRequest('read', args);
      const result = await tasks.use(ctx, req.task, false, (task) => read(task, req, ctx.signal));
      return { data: asJson(result) };
    },

    edit: async (ctx, args) => {
      const req = parseRequest('edit', args);
      const result = await tasks.use(ctx, req.task, true, (task) =>
        edit(ctx, task, req.operations),
      );
      return { data: asJson(result) };
    },

    preview: async (ctx, args) => {
      const req = parseRequest('preview', args);
      return await tasks.use(ctx, req.task, 'cache', async (task) => {
        let preference: PreviewBackend = 'auto';
        try {
          preference = (await readRuntimeSettings(ctx.runtime)).previewBackend;
        } catch {
          preference = 'auto';
        }
        const resolvedDeps: PreviewDeps = { ...previewDeps };
        if (resolvedDeps.platform === undefined && ctx.platform !== undefined) {
          resolvedDeps.platform = ctx.platform;
        }
        if (ctx.signal) {
          resolvedDeps.signal = resolvedDeps.signal
            ? AbortSignal.any([ctx.signal, resolvedDeps.signal])
            : ctx.signal;
        }
        const result = await renderPreview(task, req, preference, resolvedDeps);
        const images = await loadPreviewImages(result.images);
        return { data: previewMetadata(result), images };
      });
    },

    exec: async (ctx, args) => {
      const req = parseRequest('exec', args);
      // 权限判定（模式、动词白名单、路径/标志）在 planExec 内先于任何 CLI 执行完成。
      const result = await tasks.use(ctx, req.task, execNeedsWrite(req), (task) =>
        exec(ctx, task, req),
      );
      return { data: asJson(result) };
    },

    checkpoint: async (ctx, args) => {
      const req = parseRequest('checkpoint', args);
      const list = await tasks.use(ctx, req.task, true, (task) =>
        checkpoint(task, req, ctx.signal),
      );
      return { data: { checkpoints: asJson(list) } };
    },

    deliver: async (ctx, args) => {
      const req = parseRequest('deliver', args);
      const delivery = await tasks.use(ctx, req.task, true, (task) => deliver(ctx, task, req));
      return { data: asJson(delivery) };
    },

    replace: async (ctx, args) => {
      const req = parseRequest('replace', args);
      if (ctx.allowReplace !== true) {
        throw fail(
          'tool-denied',
          '当前入口未启用原件替换（外部 MCP 需启动参数 --allow-replace 或环境变量 OFFICECLI_ALLOW_REPLACE=1；DSH 需宿主审批授权）',
          '请改用 officecli_deliver 安全另存，或由用户在宿主要求下启用替换',
        );
      }
      const delivery = await tasks.use(ctx, req.task, true, (task) =>
        replace(ctx, task, req.confirm),
      );
      return { data: asJson(delivery) };
    },

    close: async (ctx, args) => {
      const req = parseRequest('close', args);
      const result = await tasks.close(ctx, req.task, {
        ...(ctx.signal ? { signal: ctx.signal } : {}),
        ...(req.discard !== undefined ? { discard: req.discard } : {}),
        ...(req.keepWorkspace !== undefined ? { keepWorkspace: req.keepWorkspace } : {}),
      });
      return { data: asJson(result) };
    },
  };
}

export function createTools(tasks: Tasks, deps: ToolDeps = {}): ToolSpec[] {
  const runners = makeRunners(tasks, deps);
  const kinds = TOOL_NAMES.map((name) => name.replace(/^officecli_/, '') as RequestKind);
  return kinds.map((kind) => {
    const name = `officecli_${kind}` as ToolName;
    return {
      name,
      description: DESCRIPTIONS[kind],
      inputSchema: REQUEST_SCHEMAS[kind],
      execute: async (ctx: Context, args: unknown) => await runners[kind](ctx, args),
    };
  });
}
