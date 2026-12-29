/**
 * 工具入参策略与权限收敛（设计稿 §5、§8）。
 *
 * - planExec 只信任动词白名单并按动词重组 argv；任何外部路径/输出/保存/输入标志、
 *   嵌套 batch、URL、NUL、重定向媒体与用户自填文档参数一律在启动 CLI 前拒绝。
 * - 批处理子项逐项套用同一套规则，只读任务不得提交任何 batchItems。
 * - raw-set 只允许受控部件、唯一绝对 XPath 与无 DTD/实体的 XML；公式祖先保护由 T14 写入层复核。
 * - src= 媒体只能来自授权可读的本地相对路径，复制到任务受管暂存后再交给 CLI。
 */
import { copyFile, mkdir, realpath, stat } from 'node:fs/promises';
import { constants as fsConstants } from 'node:fs';
import { createHash } from 'node:crypto';
import path from 'node:path';
import type { BatchItem, Json } from './cli.js';
import { fail } from './errors.js';
import type { Context, Task } from './tasks.js';
import type { GenericDomOperation, Operation, Req } from './requests.js';
import { normalizeLiteralXpath } from './docx/index.js';

export type Intent =
  | { kind: 'cli-read'; verb: string; args: string[] }
  | { kind: 'cli-write'; verb: string; args: string[] }
  | { kind: 'batch'; items: BatchItem[] }
  | {
      kind: 'raw';
      part: string;
      xpath: string;
      action: 'replace' | 'insertbefore' | 'insertafter' | 'remove' | 'setattr';
      xml?: string;
      attr?: string;
    }
  | { kind: 'formula'; op: Operation };

const READ_VERBS: ReadonlySet<string> = new Set([
  'get',
  'query',
  'view',
  'validate',
  'raw',
  'help',
]);
const WRITE_VERBS: ReadonlySet<string> = new Set([
  'add',
  'set',
  'remove',
  'move',
  'swap',
  'batch',
  'raw-set',
]);
const ALL_VERBS: ReadonlySet<string> = new Set([...READ_VERBS, ...WRITE_VERBS]);
const BATCH_WRITE_COMMANDS: ReadonlySet<string> = new Set(['add', 'set', 'remove', 'move', 'swap']);
const FORBIDDEN_VERBS: ReadonlySet<string> = new Set([
  'open',
  'close',
  'save',
  'watch',
  'create',
  'merge',
  'install',
  'update',
  'plugins',
  'mcp',
  'exec',
  'shell',
  'run',
]);
const FORBIDDEN_FLAGS: ReadonlySet<string> = new Set([
  '-o',
  '--out',
  '--output',
  '--save',
  '--input',
  '--fixture',
  '--data',
  '--commands',
  '--best-effort',
  '--root',
  '--allow-replace',
  '--allow-write',
  '--write',
  '--overwrite',
  '--force',
  '-f',
  '--config',
  '--plugin',
]);
const SAFE_FLAGS: ReadonlySet<string> = new Set([
  '--json',
  '--prop',
  '--type',
  '--at',
  '--index',
  '--before',
  '--after',
  '--xpath',
  '--action',
  '--xml',
  '--part',
  '--page',
  '--pages',
  '--range',
  '--grid',
  '--render',
  '--depth',
  '--limit',
  '--format',
  '--selector',
  '--to',
  '--style',
  '--level',
  '--include',
  '--exclude',
  '--all',
  '--no-save',
  '--anchored-to',
  '--author',
  '--initials',
  '--done',
  '--mode',
  '--path',
  '--name',
  '--width',
  '--height',
  '--alt',
  '--sheet',
  '--cell',
  '--row',
  '--col',
  '--from',
  '--size',
  '--bold',
  '--italic',
  '--color',
  '--fill',
  '--align',
  '--font',
]);
const SAFE_RAW_PARTS = /^\/(?:document|header\[\d+\]|footer\[\d+\]|footnotes|endnotes)$/;
const RAW_ACTIONS = new Set(['replace', 'insertbefore', 'insertafter', 'remove', 'setattr']);
const DEVICE_NAMES = /^(con|prn|aux|nul|com[1-9]|lpt[1-9])(\..*)?$/i;
const DOC_EXT = /\.(docx|xlsx|pptx)$/i;

function assertSafeString(value: unknown, label: string, max = 64 * 1024): asserts value is string {
  if (typeof value !== 'string') throw fail('tool-denied', `${label} 必须是字符串`);
  if (value.length > max) throw fail('tool-denied', `${label} 超过长度上限`);
  // oxlint-disable-next-line no-control-regex -- 拒绝字符串中的控制字符或 NUL
  if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(value))
    throw fail('tool-denied', `${label} 含控制字符或 NUL`);
}

function validateDomPath(value: unknown, label: string): string {
  assertSafeString(value, label, 2000);
  const s = value.trim();
  if (!s.startsWith('/') || s.includes('..') || s.includes('\0') || s.length < 2) {
    throw fail(
      'tool-denied',
      `${label} 必须是受控的 OOXML 逻辑/字面路径（以 / 开头）：${JSON.stringify(value)}`,
    );
  }
  if (/^\/\/|\\|\*|\||\s/.test(s))
    throw fail('tool-denied', `${label} 不允许通配、轴或空白：${JSON.stringify(value)}`);
  return s;
}

function checkUserArg(arg: unknown, task: Task): string {
  if (typeof arg !== 'string') throw fail('tool-denied', 'CLI 参数必须是字符串');
  assertSafeString(arg, 'CLI 参数', 128 * 1024);
  if (/^(?:[a-z][a-z0-9+.-]*:\/\/)/i.test(arg))
    throw fail('tool-denied', `不允许向 CLI 传入 URL：${arg.slice(0, 120)}`);
  if (/^(?:[A-Za-z]:[\\/]|\\\\)/.test(arg))
    throw fail('tool-denied', `不允许向 CLI 传入本机绝对路径：${arg.slice(0, 120)}`);
  if (/^\/(?:etc|tmp|home|Users|root|proc|sys|dev)(?:\/|$)/i.test(arg)) {
    throw fail('tool-denied', `不允许向 CLI 传入宿主机路径：${arg.slice(0, 120)}`);
  }
  if (DOC_EXT.test(arg))
    throw fail('tool-denied', '工具已绑定当前工作副本，禁止自行传入文档路径参数');
  if (arg === task.source.path || arg === task.workFile)
    throw fail('tool-denied', '不允许自行指定文档路径参数');
  return arg;
}

function stageableMediaPath(raw: string): string {
  if (DOC_EXT.test(raw))
    throw fail('tool-denied', 'src= 仅允许图片等媒体文件，不得引用 Office 文档');
  if (/^(?:[a-z][a-z0-9+.-]*:)/i.test(raw))
    throw fail('tool-denied', `src= 不允许 URL 或盘符协议：${raw}`);
  if (raw.startsWith('/') || raw.startsWith('\\') || raw.includes('\0'))
    throw fail('tool-denied', `src= 只允许工作目录内的相对媒体路径：${raw}`);
  const norm = raw.replace(/\\/g, '/');
  if (norm.split('/').includes('..'))
    throw fail('tool-denied', `src= 不允许包含 .. 路径穿越：${raw}`);
  return norm;
}

async function stageMedia(ctx: Context, task: Task, raw: string): Promise<string> {
  const norm = stageableMediaPath(raw);
  const abs = path.resolve(ctx.cwd, norm);
  let real: string;
  try {
    real = await realpath(abs);
  } catch {
    throw fail('media-not-found', `媒体文件不存在或不可读：${norm}`);
  }
  if (process.platform === 'win32' ? real.toLowerCase() !== abs.toLowerCase() : real !== abs) {
    throw fail('path-redirected', `媒体路径经链接重定向，拒绝处理：${norm}`);
  }
  const info = await stat(abs);
  if (!info.isFile()) throw fail('not-a-file', `媒体路径不是文件：${norm}`);
  await ctx.authorize(real, 'read');
  const ext = path.extname(real).toLowerCase();
  if (!/^\.(png|jpe?g|gif|bmp|webp|emf|wmf|svg)$/.test(ext)) {
    throw fail('tool-denied', `不支持的媒体扩展名：${ext || '(无)'}`);
  }
  const data = await import('node:fs/promises').then((m) => m.readFile(real));
  const hash = createHash('sha256').update(data).digest('hex').slice(0, 16);
  const stagedDir = path.join(task.internal, 'media');
  await mkdir(stagedDir, { recursive: true });
  const staged = path.join(stagedDir, `${hash}${ext}`);
  await copyFile(real, staged, fsConstants.COPYFILE_EXCL).catch(async (err) => {
    if ((err as NodeJS.ErrnoException)?.code !== 'EEXIST') throw err;
  });
  return staged;
}

function validateFlag(token: string, next: string | undefined): void {
  const [flag, inline] = token.includes('=')
    ? [token.slice(0, token.indexOf('=')), token.slice(token.indexOf('=') + 1)]
    : [token, undefined];
  if (
    FORBIDDEN_FLAGS.has(flag) ||
    /^--?(?:out|output|save|input|fixture|data|commands|best-effort|root)(?:=|$)/i.test(token)
  ) {
    throw fail('tool-denied', `禁止使用外部路径/输出/保存/输入标志：${flag}`);
  }
  if (flag.startsWith('-') && !SAFE_FLAGS.has(flag)) {
    throw fail('tool-denied', `不允许的 CLI 选项：${flag}`);
  }
  if (flag === '--render') {
    const value = inline ?? next;
    if (value !== 'html')
      throw fail('tool-denied', '仅允许 --render html；禁止触发 native/auto Word COM 路径');
  }
}

async function sanitizeArgs(
  ctx: Context,
  task: Task,
  verb: string,
  rawArgs: unknown,
): Promise<string[]> {
  if (rawArgs === undefined) return [];
  if (!Array.isArray(rawArgs)) throw fail('tool-denied', 'args 必须是字符串数组');
  const out: string[] = [];
  for (let i = 0; i < rawArgs.length; i += 1) {
    const raw = rawArgs[i];
    if (typeof raw !== 'string') throw fail('tool-denied', `args[${i}] 必须是字符串`);
    assertSafeString(raw, `args[${i}]`, 128 * 1024);
    if (raw.startsWith('-')) {
      validateFlag(
        raw,
        typeof rawArgs[i + 1] === 'string' ? (rawArgs[i + 1] as string) : undefined,
      );
      out.push(raw);
      continue;
    }
    const srcMatch = /^src=(.*)$/s.exec(raw);
    if (srcMatch) {
      const staged = await stageMedia(ctx, task, srcMatch[1] as string);
      out.push(`src=${staged}`);
      continue;
    }
    if (/^--?[A-Za-z]/.test(raw)) throw fail('tool-denied', `非法选项格式：${raw}`);
    out.push(checkUserArg(raw, task));
  }
  // 额外检查：view/query 等任何参数中隐藏的 --save=... 等（已按 token 检查，这里覆盖引号内拼接尝试）
  if (verb === 'raw' || verb === 'get' || verb === 'query') {
    for (const a of out) {
      if (/^--?(?:out|output|save|input|fixture|data|commands)(?:=|$)/i.test(a))
        throw fail('tool-denied', '禁止外部路径/输出标志');
    }
  }
  return out;
}

function sanitizeProps(ctx: Context, task: Task, props: unknown): Record<string, Json> {
  if (props === undefined) return {};
  if (!props || typeof props !== 'object' || Array.isArray(props))
    throw fail('tool-denied', 'props 必须是对象');
  const out: Record<string, Json> = {};
  for (const [key, value] of Object.entries(props as Record<string, unknown>)) {
    if (key === '__proto__' || key === 'constructor' || key === 'prototype')
      throw fail('tool-denied', '非法 props 键');
    if (typeof value === 'string') {
      assertSafeString(value, `props.${key}`, 256 * 1024);
      if (key === 'src' || key === 'image' || key === 'path' || key === 'file') {
        // 媒体字段在批处理里也需授权并复制暂存；其余路径类属性一律拒绝。
        if (key !== 'src') throw fail('tool-denied', `props.${key} 不允许指定外部路径`);
        out[key] = 'DEFERRED_SRC';
      } else {
        if (/^(?:[a-z][a-z0-9+.-]*:\/\/)/i.test(value))
          throw fail('tool-denied', `props.${key} 不允许 URL`);
        out[key] = value;
      }
    } else if (typeof value === 'number' || typeof value === 'boolean' || value === null) {
      out[key] = value;
    } else if (Array.isArray(value)) {
      out[key] = value.map((v, idx) => {
        if (
          typeof v !== 'string' &&
          typeof v !== 'number' &&
          typeof v !== 'boolean' &&
          v !== null
        ) {
          throw fail('tool-denied', `props.${key}[${idx}] 类型不支持`);
        }
        if (typeof v === 'string') assertSafeString(v, `props.${key}[${idx}]`, 128 * 1024);
        return v as Json;
      });
    } else {
      throw fail('tool-denied', `props.${key} 类型不支持`);
    }
  }
  return out;
}

async function sanitizeBatchItem(
  ctx: Context,
  task: Task,
  raw: unknown,
  index: number,
  allowRead = false,
): Promise<BatchItem> {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw))
    throw fail('tool-denied', `batchItems[${index}] 必须是对象`);
  const item = raw as Record<string, unknown>;
  const allowedKeys = new Set([
    'command',
    'path',
    'parent',
    'type',
    'props',
    'before',
    'after',
    'index',
    'to',
    'path2',
    'xml',
    'part',
    'xpath',
    'action',
  ]);
  for (const key of Object.keys(item)) {
    if (!allowedKeys.has(key))
      throw fail('tool-denied', `batchItems[${index}] 含不允许字段：${key}`);
  }
  const command = item.command;
  if (typeof command !== 'string' || command !== command.toLowerCase()) {
    throw fail('tool-denied', `batchItems[${index}].command 必须是小写字符串`);
  }
  if (command === 'batch' || FORBIDDEN_VERBS.has(command))
    throw fail('tool-denied', `批处理中不允许命令：${command}`);
  if (allowRead ? !READ_VERBS.has(command) : !BATCH_WRITE_COMMANDS.has(command)) {
    throw fail('tool-denied', `批处理中不允许命令：${command}`);
  }
  const out: BatchItem = { command };
  if (
    'index' in item &&
    typeof item.index === 'number' &&
    Number.isInteger(item.index) &&
    item.index >= 0
  )
    out.index = item.index;
  for (const field of ['path', 'parent', 'before', 'after', 'to', 'path2']) {
    if (field in item && item[field] !== undefined)
      out[field] = validateDomPath(item[field], `batchItems[${index}].${field}`);
  }
  if ('type' in item && item.type !== undefined) {
    if (typeof item.type !== 'string' || !/^[a-z][a-z0-9-]*$/i.test(item.type))
      throw fail('tool-denied', `batchItems[${index}].type 非法`);
    out.type = item.type;
  }
  if ('xml' in item && item.xml !== undefined) {
    if (
      typeof item.xml !== 'string' ||
      item.xml.length > 2 * 1024 * 1024 ||
      /<!DOCTYPE|<!ENTITY/i.test(item.xml)
    ) {
      throw fail('tool-denied', `batchItems[${index}].xml 不合法或含 DTD/实体`);
    }
    out.xml = item.xml;
  }
  if ('props' in item && item.props !== undefined) {
    const props = sanitizeProps(ctx, task, item.props);
    if (props.src === 'DEFERRED_SRC') {
      const rawSrc = (item.props as Record<string, unknown>).src as string;
      props.src = await stageMedia(ctx, task, rawSrc);
    }
    out.props = props;
  }
  if (Object.keys(out).length === 1)
    throw fail('tool-denied', `batchItems[${index}] 缺少目标路径或字段`);
  return out;
}

function parseRawSet(verb: string, args: string[]): Intent {
  if (args.length < 1) throw fail('tool-denied', 'raw-set 需要受控部件名（如 /document）');
  const part = args[0] as string;
  if (!SAFE_RAW_PARTS.test(part))
    throw fail('tool-denied', `raw-set 不允许的部件：${JSON.stringify(part)}`);
  let xpath = '';
  let action = '';
  let xml: string | undefined;
  let attr: string | undefined;
  const rest = args.slice(1);
  for (let i = 0; i < rest.length; i += 1) {
    const token = rest[i] as string;
    let key = token;
    let value: string | undefined;
    if (token.includes('=')) {
      key = token.slice(0, token.indexOf('='));
      value = token.slice(token.indexOf('=') + 1);
    } else {
      value = rest[i + 1];
      i += 1;
    }
    if (value === undefined) throw fail('tool-denied', `raw-set 选项缺少值：${key}`);
    if (key === '--xpath') {
      if (normalizeLiteralXpath(value) === null) {
        throw fail(
          'tool-denied',
          `raw-set 只接受标准字面 XPath（唯一绝对、无谓词/拼接，重复层须显式 [N]）：${JSON.stringify(value)}`,
        );
      }
      xpath = value;
    } else if (key === '--action') action = value;
    else if (key === '--xml') xml = value;
    else if (key === '--attr') attr = value;
    else throw fail('tool-denied', `raw-set 不允许选项：${key}`);
  }
  if (!xpath) throw fail('tool-denied', 'raw-set 必须提供 --xpath');
  if (!RAW_ACTIONS.has(action))
    throw fail('tool-denied', `raw-set 不允许动作：${JSON.stringify(action)}`);
  if (action !== 'remove' && action !== 'setattr' && (!xml || xml.length > 4 * 1024 * 1024)) {
    throw fail('tool-denied', 'raw-set replace/insert 必须提供受检 XML');
  }
  if (xml && (/<!DOCTYPE|<!ENTITY/i.test(xml) || !/^\s*</.test(xml)))
    throw fail('tool-denied', 'raw-set XML 非法或含 DTD/实体');
  return {
    kind: 'raw',
    part,
    xpath,
    action: action as 'replace' | 'insertbefore' | 'insertafter' | 'remove' | 'setattr',
    ...(xml !== undefined ? { xml } : {}),
    ...(attr !== undefined ? { attr } : {}),
  };
}

export async function planExec(ctx: Context, t: Task, req: Req<'exec'>): Promise<Intent[]> {
  const verb = req.verb;
  if (typeof verb !== 'string' || verb !== verb.toLowerCase() || verb !== verb.trim()) {
    throw fail('tool-denied', `CLI 动词必须是小写精确名称：${JSON.stringify(verb)}`);
  }
  if (FORBIDDEN_VERBS.has(verb) || !ALL_VERBS.has(verb)) {
    throw fail('tool-denied', `禁止或未知的 CLI 动词：${verb}`);
  }
  const isWrite = WRITE_VERBS.has(verb);
  if (isWrite && t.mode !== 'edit') throw fail('tool-denied', `只读任务禁止写动词：${verb}`);

  if (req.batchItems !== undefined) {
    if (verb !== 'batch') throw fail('tool-denied', 'batchItems 只能与 verb="batch" 搭配');
    if (t.mode !== 'edit') throw fail('tool-denied', '只读任务禁止批处理写入');
    if (!Array.isArray(req.batchItems) || req.batchItems.length === 0)
      throw fail('tool-denied', 'batchItems 必须是非空数组');
    if (req.batchItems.length > 500) throw fail('tool-denied', '单次批处理项数过多（上限 500）');
    const items: BatchItem[] = [];
    for (let i = 0; i < req.batchItems.length; i += 1) {
      items.push(await sanitizeBatchItem(ctx, t, req.batchItems[i], i));
    }
    return [{ kind: 'batch', items }];
  }
  if (verb === 'batch') throw fail('tool-denied', 'batch 必须通过 batchItems 提供操作数组');
  const args = await sanitizeArgs(ctx, t, verb, req.args ?? []);
  if (verb === 'raw-set') return [parseRawSet(verb, args)];
  return [{ kind: isWrite ? 'cli-write' : 'cli-read', verb, args }];
}

/** 该 exec 请求是否要求工作目录写授权（最终白名单仍由 planExec 校验）。 */
export function execNeedsWrite(req: Req<'exec'>): boolean {
  return req.batchItems !== undefined || WRITE_VERBS.has(req.verb);
}

function genericToBatch(op: GenericDomOperation): BatchItem {
  const item: BatchItem = { command: op.op };
  if (op.path !== undefined) item.path = op.path;
  if (op.parent !== undefined) item.parent = op.parent;
  if (op.type !== undefined) item.type = op.type;
  if (op.props !== undefined) item.props = op.props;
  if (op.before !== undefined) item.before = op.before;
  if (op.after !== undefined) item.after = op.after;
  if (op.index !== undefined) item.index = op.index;
  if (op.to !== undefined) item.to = op.to;
  if (op.path2 !== undefined) item.path2 = op.path2;
  return item;
}

export async function planEdit(ctx: Context, t: Task, ops: Operation[]): Promise<Intent[]> {
  if (t.mode !== 'edit') throw fail('tool-denied', '只读任务禁止编辑');
  if (!Array.isArray(ops) || ops.length === 0)
    throw fail('tool-denied', 'operations 必须是非空数组');
  if (ops.length > 500) throw fail('tool-denied', 'operations 数量超过上限 500');
  const intents: Intent[] = [];
  for (let i = 0; i < ops.length; i += 1) {
    const op = ops[i] as unknown;
    if (!op || typeof op !== 'object' || Array.isArray(op))
      throw fail('tool-denied', `operations[${i}] 必须是对象`);
    const obj = op as Record<string, unknown>;
    const name = obj.op;
    if (typeof name !== 'string') throw fail('tool-denied', `operations[${i}].op 必须是字符串`);
    if (name === 'add_equation' || name === 'set_equation' || name === 'remove_equation') {
      // 结构细节由写入层校验；这里先验证路径形状与字段白名单，避免外部路径进入公式层。
      const allowed =
        name === 'add_equation'
          ? new Set([
              'op',
              'parent',
              'latex',
              'omml',
              'mode',
              'before',
              'after',
              'align',
              'mathFont',
              'fontSizePt',
            ])
          : name === 'set_equation'
            ? new Set([
                'op',
                'path',
                'latex',
                'omml',
                'mode',
                'align',
                'mathFont',
                'fontSizePt',
                'allowLossyOverwrite',
              ])
            : new Set(['op', 'path']);
      for (const key of Object.keys(obj)) {
        if (!allowed.has(key)) throw fail('tool-denied', `operations[${i}] 含不允许字段：${key}`);
      }
      if (name === 'add_equation') validateDomPath(obj.parent, `operations[${i}].parent`);
      else validateDomPath(obj.path, `operations[${i}].path`);
      for (const f of ['before', 'after'])
        if (obj[f] !== undefined) validateDomPath(obj[f], `operations[${i}].${f}`);
      for (const f of ['latex', 'omml', 'mathFont']) {
        if (obj[f] !== undefined)
          assertSafeString(obj[f], `operations[${i}].${f}`, 2 * 1024 * 1024);
      }
      if (
        obj.fontSizePt !== undefined &&
        (typeof obj.fontSizePt !== 'number' || !Number.isFinite(obj.fontSizePt))
      ) {
        throw fail('invalid-argument', `operations[${i}].fontSizePt 必须是有限数字`);
      }
      intents.push({ kind: 'formula', op: obj as unknown as Operation });
      continue;
    }
    if (!['add', 'set', 'remove', 'move', 'swap'].includes(name)) {
      throw fail('tool-denied', `未知编辑操作：${name}`);
    }
    const allowed = new Set([
      'op',
      'path',
      'parent',
      'type',
      'props',
      'before',
      'after',
      'index',
      'to',
      'path2',
    ]);
    for (const key of Object.keys(obj))
      if (!allowed.has(key)) throw fail('tool-denied', `operations[${i}] 含不允许字段：${key}`);
    const item = genericToBatch(obj as unknown as GenericDomOperation);
    const sanitized = await sanitizeBatchItem(ctx, t, item, i);
    // 通用 op:"set" 改公式 props.formula：自动路由进 set_equation 的有损门禁与基线补齐。
    if (name === 'set' && sanitized.props) {
      const props = sanitized.props as Record<string, unknown>;
      if ('formula' in props) {
        const latex = props.formula;
        if (typeof latex !== 'string' || latex.trim() === '') {
          throw fail('invalid-argument', `operations[${i}].props.formula 必须是非空 LaTeX 字符串`);
        }
        const routed: Record<string, unknown> = {
          op: 'set_equation',
          path: sanitized.path as string,
          latex,
        };
        if (typeof props.mathFont === 'string') routed.mathFont = props.mathFont;
        if (typeof props.fontSizePt === 'number') routed.fontSizePt = props.fontSizePt;
        if (typeof props.mode === 'string') routed.mode = props.mode;
        if (typeof props.align === 'string') routed.align = props.align;
        if (typeof props.allowLossyOverwrite === 'boolean') {
          routed.allowLossyOverwrite = props.allowLossyOverwrite;
        }
        intents.push({ kind: 'formula', op: routed as unknown as Operation });
        continue;
      }
    }
    intents.push({ kind: 'batch', items: [sanitized] });
  }
  return intents;
}

export { DEVICE_NAMES };
