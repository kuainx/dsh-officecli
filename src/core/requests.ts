/** §8 工具入参类型与 Operation 联合结构（DSH 与 MCP 共用，不依赖宿主）。 */
import type { BatchItem, Json } from './cli.js';
import { fail } from './errors.js';

export type ReadScope = 'outline' | 'content' | 'node' | 'equations' | 'query' | 'styles';
/**
 * DOCX 文本格式读取粒度：basic 保持旧字段；direct 额外输出显式直接字符格式；
 * effective 输出继承后的有效格式；full 在 effective 基础上再给出直接格式、字符样式与来源。
 */
export type FormatDetail = 'basic' | 'direct' | 'effective' | 'full';
/** 段落 w:pPr 继承读取粒度；独立于 run 的 formatDetail。 */
export type ParagraphDetail = 'direct' | 'effective' | 'full';
/** 读取视图：structured（默认，兼容旧输出）或 compact（仅 DOCX content/node 的紧凑概览）。 */
export type ReadView = 'structured' | 'compact';
export type PreviewMode = 'pages' | 'grid' | 'range';
export type PreviewBackendName = 'auto' | 'word-com' | 'libreoffice' | 'html';
export type EquationTargetMode = 'inline' | 'display';
export type EquationAlign = 'left' | 'center' | 'right' | 'centerGroup';

export interface AddEquationOperation {
  op: 'add_equation';
  parent: string;
  latex?: string;
  omml?: string;
  mode?: EquationTargetMode;
  before?: string;
  after?: string;
  align?: EquationAlign;
  mathFont?: string;
  fontSizePt?: number;
}

export interface SetEquationOperation {
  op: 'set_equation';
  path: string;
  latex?: string;
  omml?: string;
  mode?: EquationTargetMode;
  align?: EquationAlign;
  mathFont?: string;
  fontSizePt?: number;
  allowLossyOverwrite?: boolean;
}

export interface RemoveEquationOperation {
  op: 'remove_equation';
  path: string;
}

export interface GenericDomOperation {
  op: 'add' | 'set' | 'remove' | 'move' | 'swap';
  path?: string;
  parent?: string;
  type?: string;
  props?: Record<string, Json>;
  before?: string;
  after?: string;
  index?: number;
  to?: string;
  path2?: string;
}

export type Operation =
  | AddEquationOperation
  | SetEquationOperation
  | RemoveEquationOperation
  | GenericDomOperation;

export interface OpenReq {
  path: string;
  mode?: 'read' | 'edit';
}

export interface ListReq {}

export interface ReadReq {
  task: string;
  scope?: ReadScope;
  view?: ReadView;
  path?: string;
  selector?: string;
  start?: number;
  limit?: number;
  includeFormatting?: boolean;
  includeOmml?: boolean;
  formatDetail?: FormatDetail;
  paragraphDetail?: ParagraphDetail;
  /** scope:"styles"：样式 ID 精确定位/过滤。 */
  styleId?: string;
  /** scope:"styles"：样式类型过滤。 */
  styleType?: string;
  /** scope:"styles"：样式显示名大小写不敏感子串过滤。 */
  styleName?: string;
}

export interface EditReq {
  task: string;
  operations: Operation[];
}

export interface PreviewReq {
  task: string;
  pages?: string | number[];
  mode?: PreviewMode;
  range?: string;
  dpi?: number;
  backend?: PreviewBackendName;
}

export interface ExecReq {
  task: string;
  verb: string;
  args?: string[];
  batchItems?: BatchItem[];
}

export type StylesAction =
  | 'list'
  | 'get'
  | 'usage'
  | 'compare'
  | 'create'
  | 'update'
  | 'copy'
  | 'remove'
  | 'batch';

export interface StyleRunInput {
  fonts?: { ascii?: string; hAnsi?: string; eastAsia?: string; cs?: string };
  bold?: boolean;
  boldCs?: boolean;
  italic?: boolean;
  italicCs?: boolean;
  strike?: boolean;
  doubleStrike?: boolean;
  caps?: boolean;
  smallCaps?: boolean;
  hidden?: boolean;
  color?: string;
  sizePt?: number;
  highlight?: string;
  underline?: string | boolean;
  verticalAlign?: 'superscript' | 'subscript' | 'baseline';
  spacingPt?: number;
}

export interface StyleParagraphSpacingInput {
  beforePt?: number;
  afterPt?: number;
  lineMultiple?: number;
  beforeLines?: number;
  afterLines?: number;
}

export interface StyleParagraphInput {
  align?: 'left' | 'center' | 'right' | 'justify' | 'both' | 'start' | 'end' | 'distribute';
  outlineLevel?: number;
  keepNext?: boolean;
  keepLines?: boolean;
  pageBreakBefore?: boolean;
  widowControl?: boolean;
  spacing?: StyleParagraphSpacingInput;
}

export interface StyleCreateOperation {
  action: 'create';
  id: string;
  name: string;
  type: 'paragraph' | 'character';
  basedOn?: string;
  next?: string;
  qFormat?: boolean;
  run?: StyleRunInput;
  paragraph?: StyleParagraphInput;
}

export interface StyleUpdateOperation {
  action: 'update';
  id: string;
  name?: string;
  basedOn?: string;
  next?: string;
  qFormat?: boolean;
  run?: StyleRunInput;
  paragraph?: StyleParagraphInput;
}

export interface StyleCopyOperation {
  action: 'copy';
  id: string;
  newId: string;
  name: string;
}

export interface StyleRemoveOperation {
  action: 'remove';
  id: string;
}

export type StyleWriteOperation =
  | StyleCreateOperation
  | StyleUpdateOperation
  | StyleCopyOperation
  | StyleRemoveOperation;

export interface StylesReq {
  task: string;
  action?: StylesAction;
  /** list 类型过滤，或 create 的样式类型（仅 paragraph/character）。 */
  type?: string;
  /** list 显示名过滤，或 create/copy/update 的样式名称。 */
  name?: string;
  customOnly?: boolean;
  start?: number;
  limit?: number;
  id?: string;
  otherId?: string;
  detail?: 'direct' | 'effective' | 'full';
  newId?: string;
  basedOn?: string;
  next?: string;
  qFormat?: boolean;
  run?: StyleRunInput;
  paragraph?: StyleParagraphInput;
  operations?: StyleWriteOperation[];
}

export interface CheckpointReq {
  task: string;
  action?: 'create' | 'list' | 'restore';
  version?: number;
  note?: string;
}

export interface DeliverReq {
  task: string;
  dir?: string;
  fileName?: string;
}

export interface ReplaceReq {
  task: string;
  confirm: boolean;
}

export interface CloseReq {
  task: string;
  discard?: boolean;
  keepWorkspace?: boolean;
}

export interface ReqMap {
  open: OpenReq;
  list: ListReq;
  read: ReadReq;
  edit: EditReq;
  styles: StylesReq;
  preview: PreviewReq;
  exec: ExecReq;
  checkpoint: CheckpointReq;
  deliver: DeliverReq;
  replace: ReplaceReq;
  close: CloseReq;
}

export type Req<K extends keyof ReqMap> = ReqMap[K];
export type ToolName = `officecli_${keyof ReqMap}`;

export const TOOL_NAMES: readonly ToolName[] = [
  'officecli_open',
  'officecli_list',
  'officecli_read',
  'officecli_edit',
  'officecli_styles',
  'officecli_preview',
  'officecli_exec',
  'officecli_checkpoint',
  'officecli_deliver',
  'officecli_replace',
  'officecli_close',
];

export type RequestKind = keyof ReqMap;

/** MCP `tools/list` 与校验器共用的对象 Schema（拒收额外字段，不做隐式类型转换）。 */
export interface InputSchema {
  type: 'object';
  properties: Record<string, unknown>;
  required?: string[];
  additionalProperties: false;
  description?: string;
}

const sStr = (description: string): Record<string, unknown> => ({ type: 'string', description });
const sBool = (description: string): Record<string, unknown> => ({ type: 'boolean', description });
const sEnum = (values: readonly string[], description: string): Record<string, unknown> => ({
  type: 'string',
  enum: [...values],
  description,
});
const sPath = (description: string): Record<string, unknown> => ({ type: 'string', description });
const sTask = sStr('任务 ID（由 officecli_open 返回，仅当前会话可访问）');
const sInt = (description: string, minimum = 1): Record<string, unknown> => ({
  type: 'integer',
  minimum,
  description,
});
const sProps = (description: string): Record<string, unknown> => ({
  type: 'object',
  description,
  additionalProperties: true,
});

const READ_SCOPES = ['outline', 'content', 'node', 'equations', 'query', 'styles'] as const;
const FORMAT_DETAILS = ['basic', 'direct', 'effective', 'full'] as const;
const PARAGRAPH_DETAILS = ['direct', 'effective', 'full'] as const;
const STYLE_TYPES = ['paragraph', 'character', 'table', 'numbering'] as const;
const READ_VIEWS = ['structured', 'compact'] as const;
const PREVIEW_MODES = ['pages', 'grid', 'range'] as const;
const PREVIEW_BACKENDS = ['auto', 'word-com', 'libreoffice', 'html'] as const;
const EQUATION_MODES = ['inline', 'display'] as const;
const EQUATION_ALIGNS = ['left', 'center', 'right', 'centerGroup'] as const;
const STYLES_ACTIONS = [
  'list',
  'get',
  'usage',
  'compare',
  'create',
  'update',
  'copy',
  'remove',
  'batch',
] as const;
const STYLE_WRITE_ACTIONS = ['create', 'update', 'copy', 'remove'] as const;
const STYLE_DETAILS = ['direct', 'effective', 'full'] as const;
const STYLE_ALIGNS = [
  'left',
  'center',
  'right',
  'justify',
  'both',
  'start',
  'end',
  'distribute',
] as const;
const STYLE_VERTICAL_ALIGNS = ['superscript', 'subscript', 'baseline'] as const;

const STYLE_RUN_INPUT_SCHEMA: Record<string, unknown> = {
  type: 'object',
  description:
    '字符样式/run 直接格式：fonts(ascii/hAnsi/eastAsia/cs)、bold/italic/strike/doubleStrike/caps/smallCaps/hidden、color(#RRGGBB)、sizePt、highlight、underline、verticalAlign、spacingPt',
  properties: {
    fonts: {
      type: 'object',
      properties: {
        ascii: sStr('西文字体'),
        hAnsi: sStr('高 ANSI 字体'),
        eastAsia: sStr('东亚字体（如 黑体）'),
        cs: sStr('复杂文种字体'),
      },
      additionalProperties: false,
    },
    bold: sBool('是否加粗'),
    boldCs: sBool('复杂文种加粗'),
    italic: sBool('是否倾斜'),
    italicCs: sBool('复杂文种倾斜'),
    strike: sBool('删除线'),
    doubleStrike: sBool('双删除线'),
    caps: sBool('全部大写'),
    smallCaps: sBool('小型大写'),
    hidden: sBool('隐藏文字'),
    color: sStr('颜色：auto 或 #RRGGBB'),
    sizePt: { type: 'number', exclusiveMinimum: 0, maximum: 400, description: '字号（磅）' },
    highlight: sStr('突出显示颜色名'),
    underline: {
      oneOf: [{ type: 'boolean' }, { type: 'string' }],
      description: '下划线：布尔或线型名（single/double/none…）',
    },
    verticalAlign: sEnum(STYLE_VERTICAL_ALIGNS, '上标/下标/基线'),
    spacingPt: { type: 'number', description: '字符间距（磅）' },
  },
  additionalProperties: false,
};

const STYLE_PARAGRAPH_INPUT_SCHEMA: Record<string, unknown> = {
  type: 'object',
  description:
    '段落样式直接格式：align、outlineLevel(0-9，9 为正文)、keepNext/keepLines/pageBreakBefore/widowControl、spacing(beforePt/afterPt/lineMultiple/beforeLines/afterLines)',
  properties: {
    align: sEnum(STYLE_ALIGNS, '对齐方式'),
    outlineLevel: {
      type: 'integer',
      minimum: 0,
      maximum: 9,
      description: '大纲级别（0 为一级标题，9 为正文）',
    },
    keepNext: sBool('与下段同页'),
    keepLines: sBool('段中不分页'),
    pageBreakBefore: sBool('段前分页'),
    widowControl: sBool('孤行控制'),
    spacing: {
      type: 'object',
      properties: {
        beforePt: { type: 'number', minimum: 0, description: '段前间距（磅）' },
        afterPt: { type: 'number', minimum: 0, description: '段后间距（磅）' },
        lineMultiple: { type: 'number', exclusiveMinimum: 0, description: '行距倍数（如 1.5）' },
        beforeLines: { type: 'number', minimum: 0, description: '段前间距（百分之一行）' },
        afterLines: { type: 'number', minimum: 0, description: '段后间距（百分之一行）' },
      },
      additionalProperties: false,
    },
  },
  additionalProperties: false,
};

const STYLE_WRITE_OPERATION_SCHEMA: Record<string, unknown> = {
  oneOf: [
    {
      type: 'object',
      properties: {
        action: { enum: ['create', 'update'] },
        id: sStr('新建或更新的自定义样式 ID'),
        name: sStr('样式显示名'),
        type: sEnum(['paragraph', 'character'], 'create 必填，update 禁止'),
        basedOn: sStr('基于的同类型样式 ID'),
        next: sStr('下一段样式 ID（仅段落样式）'),
        qFormat: sBool('是否加入快速样式库'),
        run: STYLE_RUN_INPUT_SCHEMA,
        paragraph: STYLE_PARAGRAPH_INPUT_SCHEMA,
      },
      required: ['action', 'id'],
      // 只发送一份完整格式定义，同时保留创建与更新的字段约束。
      oneOf: [
        { properties: { action: { const: 'create' } }, required: ['name', 'type'] },
        { properties: { action: { const: 'update' } }, not: { required: ['type'] } },
      ],
      additionalProperties: false,
    },
    {
      type: 'object',
      properties: {
        action: { const: 'copy' },
        id: sStr('来源样式 ID'),
        newId: sStr('副本样式 ID（唯一、非内置）'),
        name: sStr('副本显示名'),
      },
      required: ['action', 'id', 'newId', 'name'],
      additionalProperties: false,
    },
    {
      type: 'object',
      properties: {
        action: { const: 'remove' },
        id: sStr('要删除的自定义样式 ID'),
      },
      required: ['action', 'id'],
      additionalProperties: false,
    },
  ],
};

const OPERATION_SCHEMA: Record<string, unknown> = {
  type: 'array',
  minItems: 1,
  maxItems: 500,
  description: '编辑操作数组（公式结构化操作或通用 DOM 增删改移）',
  items: {
    oneOf: [
      {
        type: 'object',
        properties: {
          op: { const: 'add_equation' },
          parent: sPath('父节点路径，如 /body 或 /body/p[2]'),
          latex: sStr('LaTeX 公式源码（与 omml 互斥必填）'),
          omml: sStr('OMML XML（与 latex 互斥必填）'),
          mode: sEnum(EQUATION_MODES, '行内或块级公式'),
          before: sPath('插入位置前锚点路径'),
          after: sPath('插入位置后锚点路径'),
          align: sEnum(EQUATION_ALIGNS, '公式对齐方式'),
          mathFont: sStr('数学字体'),
          fontSizePt: { type: 'number', description: '字号（磅）' },
        },
        required: ['op', 'parent'],
        anyOf: [{ required: ['latex'] }, { required: ['omml'] }],
        not: { required: ['latex', 'omml'] },
        additionalProperties: false,
      },
      {
        type: 'object',
        properties: {
          op: { const: 'set_equation' },
          path: sPath('目标公式路径'),
          latex: sStr('LaTeX 公式源码（与 omml 互斥）'),
          omml: sStr('OMML XML（与 latex 互斥）'),
          mode: sEnum(EQUATION_MODES, '行内或块级公式'),
          align: sEnum(EQUATION_ALIGNS, '公式对齐方式'),
          mathFont: sStr('数学字体'),
          fontSizePt: { type: 'number', description: '字号（磅）' },
          allowLossyOverwrite: sBool('允许有损覆盖公式内容'),
        },
        required: ['op', 'path'],
        not: { required: ['latex', 'omml'] },
        additionalProperties: false,
      },
      {
        type: 'object',
        properties: {
          op: { const: 'remove_equation' },
          path: sPath('目标公式路径'),
        },
        required: ['op', 'path'],
        additionalProperties: false,
      },
      ...[
        ['add', ['op', 'parent', 'type']],
        ['set', ['op', 'path', 'props']],
        ['remove', ['op', 'path']],
        ['move', ['op', 'path']],
        ['swap', ['op', 'path', 'path2']],
      ].map(([op, required]) => ({
        type: 'object',
        properties: {
          op: { const: op },
          path: sPath('目标节点路径'),
          parent: sPath('父节点路径'),
          type: sStr('新增节点类型'),
          props: sProps('节点属性键值对象'),
          before: sPath('前锚点路径'),
          after: sPath('后锚点路径'),
          index: sInt('插入序号（0 基）', 0),
          to: sPath('移动目标路径'),
          path2: sPath('交换目标节点路径'),
        },
        required,
        additionalProperties: false,
      })),
    ],
  },
};

export const REQUEST_SCHEMAS: Readonly<Record<RequestKind, InputSchema>> = {
  open: {
    type: 'object',
    properties: {
      path: sPath('文档路径（绝对路径或相对会话工作目录；仅支持 .docx/.xlsx/.pptx）'),
      mode: sEnum(
        ['read', 'edit'],
        '任务模式：read 使用临时副本，edit 在源目录创建受管工作目录，默认 read',
      ),
    },
    required: ['path'],
    additionalProperties: false,
  },
  list: {
    type: 'object',
    properties: {},
    additionalProperties: false,
    description: '列出当前会话已打开的任务、模式、工作目录、检查点数与草稿是否变更',
  },
  read: {
    type: 'object',
    properties: {
      task: sTask,
      scope: sEnum(READ_SCOPES, '读取范围，默认 outline'),
      view: sEnum(
        READ_VIEWS,
        '读取视图：structured（默认，兼容旧输出）或 compact（仅 DOCX content/node；每段只给 path、合并 text 与去重 styleHints/objectHints；默认投影直接与继承后的样式提示，includeFormatting:false 跳过；与 formatDetail:"direct"/"effective"/"full"、includeOmml:true 冲突；ambiguousPath:true 表示路径重复）。细节见 README。',
      ),
      path: sPath('scope:"node" 时的节点路径'),
      selector: sStr('scope:"query" 时的原生选择器'),
      start: sInt('分页起始序号（1 基，默认 1）'),
      limit: {
        type: 'integer',
        minimum: 1,
        maximum: 100,
        description: '每页数量（默认 30，上限 100）',
      },
      includeFormatting: sBool('是否保留文本格式（默认 true）'),
      includeOmml: sBool('是否附带原始 OMML（默认 false）'),
      formatDetail: sEnum(
        FORMAT_DETAILS,
        'DOCX 文本格式读取粒度：basic（默认，兼容旧输出）、direct（显式直接格式与字符样式引用）、effective（docDefaults/段落样式/字符样式/直接格式继承后的有效格式，按主文档 theme/settings 解析主题颜色、明暗变换、主题字体及底纹/下划线，附 resolution 与 warnings）、full（effective 之外再给出 direct、characterStyle 与逐字段 sources，主题值来源保留 theme 元数据）；均含字符间距/缩放/大小写/隐藏等高级字段。未解析主题（含显式空白引用/映射、settings 关系缺目标部件）以 theme-not-resolved:<field>:<reason> 诊断且不将 fallback 当有效值；caps 与 smallCaps 互斥冲突告警 caps-smallcaps-conflict；query 仅可靠支持可唯一定位的段落；includeFormatting:false 优先，不输出插件附加的普通文字 segment 格式字段，但保留原生 query 字段与段落属性',
      ),
      paragraphDetail: sEnum(
        PARAGRAPH_DETAILS,
        'DOCX 段落 w:pPr 继承粒度（独立 opt-in，仅 content/node/query 段落）：direct 给显式直接项；effective 给 docDefaults/默认或显式段落样式 basedOn 链/直接项合并后的有效段落格式与 resolution/warnings；full 再附 direct 与逐字段 sources。首行/悬挂、left/start、right/end 跨层互斥，制表位按位置合并并应用 clear。includeFormatting:false 优先省略 paragraphFormat；与 view:"compact" 冲突；非 DOCX 或 outline/equations/styles 不支持（includeFormatting:false 时不校验）。styleId/styleType/styleName 仅用于 scope:"styles"。',
      ),
      styleId: sStr('scope:"styles" 时按样式 ID 精确定位/过滤（未命中返回空列表，不报错）'),
      styleType: sEnum(
        STYLE_TYPES,
        'scope:"styles" 时按样式类型过滤：paragraph/character/table/numbering',
      ),
      styleName: sStr('scope:"styles" 时按显示名大小写不敏感子串过滤'),
    },
    required: ['task'],
    additionalProperties: false,
  },
  edit: {
    type: 'object',
    properties: {
      task: sTask,
      operations: OPERATION_SCHEMA,
    },
    required: ['task', 'operations'],
    additionalProperties: false,
  },
  styles: {
    type: 'object',
    properties: {
      task: sTask,
      action: sEnum(
        STYLES_ACTIONS,
        '样式操作：list（默认，轻量目录）/get/usage/compare/create/update/copy/remove/batch',
      ),
      type: sEnum(STYLE_TYPES, 'list 的类型过滤（create 仅 paragraph/character）'),
      name: sStr('list 的显示名子串过滤；create/copy/update 的样式显示名'),
      customOnly: sBool('list 仅返回自定义样式'),
      start: sInt('分页起始序号（1 基，默认 1）'),
      limit: {
        type: 'integer',
        minimum: 1,
        maximum: 100,
        description: '每页数量（默认 30，上限 100）',
      },
      id: sStr('样式 ID（除 list、batch 外必需；copy 时为来源）'),
      otherId: sStr('compare 对比的另一个样式 ID'),
      detail: sEnum(STYLE_DETAILS, 'get 返回粒度：direct/effective/full（默认 full）'),
      newId: sStr('copy 的新样式 ID'),
      basedOn: sStr('基于的同类型样式 ID'),
      next: sStr('下一段样式 ID（仅段落样式）'),
      qFormat: sBool('是否加入快速样式库'),
      run: STYLE_RUN_INPUT_SCHEMA,
      paragraph: STYLE_PARAGRAPH_INPUT_SCHEMA,
      operations: {
        type: 'array',
        minItems: 1,
        maxItems: 500,
        description: 'batch 样式写操作数组（不含 task，按顺序原子执行，失败整批回滚）',
        items: STYLE_WRITE_OPERATION_SCHEMA,
      },
    },
    required: ['task'],
    additionalProperties: false,
    description:
      'DOCX 样式管理（仅 .docx，只读任务可查询；写入需 edit 任务与写权限）。list 默认轻量过滤分页；get 用 id 与 detail 返回 style/docDefaults；usage 返回直接引用/派生样式/间接引用及分页引用位置（间接引用不代表外观一定变化）；compare 返回字段差异；create/update/copy/remove/batch 返回 results[{action,id,changedFields,impact}]，不指定内容与主题保留，只写自定义段落/字符样式。',
  },
  preview: {
    type: 'object',
    properties: {
      task: sTask,
      pages: {
        description: '页码：字符串（如 "1-3,5"）或正整数数组，默认 "1"',
        oneOf: [
          { type: 'string' },
          { type: 'array', items: { type: 'integer', minimum: 1 }, minItems: 1 },
        ],
      },
      mode: sEnum(PREVIEW_MODES, '预览模式：pages/grid/range，默认 pages'),
      range: sStr('mode:"range" 时的区域路径'),
      dpi: {
        type: 'number',
        minimum: 72,
        maximum: 200,
        description: '栅格化 DPI（72–200，默认 120）',
      },
      backend: sEnum(PREVIEW_BACKENDS, '预览后端偏好，默认 auto'),
    },
    required: ['task'],
    additionalProperties: false,
  },
  exec: {
    type: 'object',
    properties: {
      task: sTask,
      verb: sStr('受控 CLI 动词（小写精确名称）'),
      args: { type: 'array', items: { type: 'string' }, description: '动词参数列表' },
      batchItems: {
        type: 'array',
        minItems: 1,
        maxItems: 500,
        items: { type: 'object' },
        description: '仅 verb:"batch" 时提供的批处理项数组',
      },
    },
    required: ['task', 'verb'],
    additionalProperties: false,
  },
  checkpoint: {
    type: 'object',
    properties: {
      task: sTask,
      action: sEnum(['create', 'list', 'restore'], '检查点动作，默认 create'),
      version: sInt('restore 时的检查点版本号'),
      note: sStr('检查点备注'),
    },
    required: ['task'],
    additionalProperties: false,
  },
  deliver: {
    type: 'object',
    properties: {
      task: sTask,
      dir: sStr('源文件所在目录或其相对子目录'),
      fileName: sStr('交付文件名（扩展名须与源文档一致）'),
    },
    required: ['task'],
    additionalProperties: false,
  },
  replace: {
    type: 'object',
    properties: {
      task: sTask,
      confirm: sBool('显式布尔确认；仍需宿主审批，不能替代审批'),
    },
    required: ['task', 'confirm'],
    additionalProperties: false,
  },
  close: {
    type: 'object',
    properties: {
      task: sTask,
      discard: sBool('显式放弃未交付草稿以允许清理工作目录'),
      keepWorkspace: sBool('auto 清理模式下显式保留工作目录'),
    },
    required: ['task'],
    additionalProperties: false,
  },
};

type Obj = Record<string, unknown>;

function isPlainObject(value: unknown): value is Obj {
  return Boolean(value) && typeof value === 'object' && !Array.isArray(value);
}

function asObj(tool: string, value: unknown): Obj {
  if (!isPlainObject(value)) throw fail('invalid-argument', `${tool} 参数必须是 JSON 对象`);
  return value;
}

function rejectUnknown(tool: string, obj: Obj, allowed: readonly string[]): void {
  for (const key of Object.keys(obj)) {
    if (!allowed.includes(key)) throw fail('invalid-argument', `${tool} 不接受字段：${key}`);
  }
}

function optString(
  tool: string,
  obj: Obj,
  key: string,
  opts: { required?: boolean; nonEmpty?: boolean } = {},
): string | undefined {
  const value = obj[key];
  if (value === undefined) {
    if (opts.required) throw fail('invalid-argument', `${tool}.${key} 为必填字符串`);
    return undefined;
  }
  if (typeof value !== 'string') throw fail('invalid-argument', `${tool}.${key} 必须是字符串`);
  if (opts.nonEmpty && value.trim() === '')
    throw fail('invalid-argument', `${tool}.${key} 不能为空字符串`);
  return value;
}

function optBoolean(tool: string, obj: Obj, key: string, required = false): boolean | undefined {
  const value = obj[key];
  if (value === undefined) {
    if (required) throw fail('invalid-argument', `${tool}.${key} 为必填布尔值`);
    return undefined;
  }
  if (typeof value !== 'boolean')
    throw fail('invalid-argument', `${tool}.${key} 必须是布尔值（不接受字符串等隐式转换）`);
  return value;
}

function optNumber(
  tool: string,
  obj: Obj,
  key: string,
  opts: { required?: boolean; integer?: boolean; min?: number; max?: number } = {},
): number | undefined {
  const value = obj[key];
  if (value === undefined) {
    if (opts.required) throw fail('invalid-argument', `${tool}.${key} 为必填数字`);
    return undefined;
  }
  if (typeof value !== 'number' || !Number.isFinite(value)) {
    throw fail('invalid-argument', `${tool}.${key} 必须是有限数字`);
  }
  if (opts.integer && !Number.isInteger(value))
    throw fail('invalid-argument', `${tool}.${key} 必须是整数`);
  if (opts.min !== undefined && value < opts.min)
    throw fail('invalid-argument', `${tool}.${key} 不能小于 ${opts.min}`);
  if (opts.max !== undefined && value > opts.max)
    throw fail('invalid-argument', `${tool}.${key} 不能大于 ${opts.max}`);
  return value;
}

function optEnum<T extends string>(
  tool: string,
  obj: Obj,
  key: string,
  values: readonly T[],
  required = false,
): T | undefined {
  const value = obj[key];
  if (value === undefined) {
    if (required)
      throw fail('invalid-argument', `${tool}.${key} 为必填枚举值：${values.join('/')}`);
    return undefined;
  }
  if (typeof value !== 'string' || !values.includes(value as T)) {
    throw fail(
      'invalid-argument',
      `${tool}.${key} 只能是 ${values.join('、')}：${JSON.stringify(value)}`,
    );
  }
  return value as T;
}

function parseTaskField(tool: string, obj: Obj): string {
  return optString(tool, obj, 'task', { required: true, nonEmpty: true }) as string;
}

function parseOpenReq(tool: string, input: unknown): OpenReq {
  const obj = asObj(tool, input);
  rejectUnknown(tool, obj, ['path', 'mode']);
  const path = optString(tool, obj, 'path', { required: true, nonEmpty: true }) as string;
  const mode = optEnum(tool, obj, 'mode', ['read', 'edit'] as const);
  return mode === undefined ? { path } : { path, mode };
}

function parseListReq(tool: string, input: unknown): ListReq {
  const obj = asObj(tool, input);
  rejectUnknown(tool, obj, []);
  return {};
}

function parseReadReq(tool: string, input: unknown): ReadReq {
  const obj = asObj(tool, input);
  rejectUnknown(tool, obj, [
    'task',
    'scope',
    'view',
    'path',
    'selector',
    'start',
    'limit',
    'includeFormatting',
    'includeOmml',
    'formatDetail',
    'paragraphDetail',
    'styleId',
    'styleType',
    'styleName',
  ]);
  const req: ReadReq = { task: parseTaskField(tool, obj) };
  const scope = optEnum(tool, obj, 'scope', READ_SCOPES);
  if (scope !== undefined) req.scope = scope;
  const view = optEnum(tool, obj, 'view', READ_VIEWS);
  if (view !== undefined) req.view = view;
  const pathVal = optString(tool, obj, 'path', { nonEmpty: true });
  if (pathVal !== undefined) req.path = pathVal;
  const selector = optString(tool, obj, 'selector', { nonEmpty: true });
  if (selector !== undefined) req.selector = selector;
  const start = optNumber(tool, obj, 'start', { integer: true, min: 1 });
  if (start !== undefined) req.start = start;
  const limit = optNumber(tool, obj, 'limit', { integer: true, min: 1, max: 100 });
  if (limit !== undefined) req.limit = limit;
  const includeFormatting = optBoolean(tool, obj, 'includeFormatting');
  if (includeFormatting !== undefined) req.includeFormatting = includeFormatting;
  const includeOmml = optBoolean(tool, obj, 'includeOmml');
  if (includeOmml !== undefined) req.includeOmml = includeOmml;
  const formatDetail = optEnum(tool, obj, 'formatDetail', FORMAT_DETAILS);
  if (formatDetail !== undefined) req.formatDetail = formatDetail;
  const paragraphDetail = optEnum(tool, obj, 'paragraphDetail', PARAGRAPH_DETAILS);
  if (paragraphDetail !== undefined) req.paragraphDetail = paragraphDetail;
  const styleId = optString(tool, obj, 'styleId', { nonEmpty: true });
  if (styleId !== undefined) req.styleId = styleId;
  const styleType = optEnum(tool, obj, 'styleType', STYLE_TYPES);
  if (styleType !== undefined) req.styleType = styleType;
  const styleName = optString(tool, obj, 'styleName', { nonEmpty: true });
  if (styleName !== undefined) req.styleName = styleName;
  return req;
}

function parseEquationContent(
  tool: string,
  obj: Obj,
  mode: 'exactly-one' | 'at-most-one',
): { latex?: string; omml?: string } {
  const latex = optString(tool, obj, 'latex', { nonEmpty: true });
  const omml = optString(tool, obj, 'omml', { nonEmpty: true });
  if (mode === 'exactly-one') {
    if (latex === undefined && omml === undefined)
      throw fail('invalid-argument', `${tool} 必须提供 latex 或 omml 之一`);
    if (latex !== undefined && omml !== undefined)
      throw fail('invalid-argument', `${tool} 的 latex 与 omml 互斥，只能提供其一`);
  } else if (latex !== undefined && omml !== undefined) {
    throw fail('invalid-argument', `${tool} 的 latex 与 omml 互斥，只能提供其一`);
  }
  return {
    ...(latex !== undefined ? { latex } : {}),
    ...(omml !== undefined ? { omml } : {}),
  };
}

function parseOperation(label: string, value: unknown): Operation {
  const obj = asObj(label, value);
  const op = optString(label, obj, 'op', { required: true, nonEmpty: true }) as string;
  if (op === 'add_equation') {
    rejectUnknown(label, obj, [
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
    ]);
    const parent = optString(label, obj, 'parent', { required: true, nonEmpty: true }) as string;
    const content = parseEquationContent(label, obj, 'exactly-one');
    const out: AddEquationOperation = { op, parent, ...content };
    const mode = optEnum(label, obj, 'mode', EQUATION_MODES);
    if (mode !== undefined) out.mode = mode;
    const before = optString(label, obj, 'before', { nonEmpty: true });
    if (before !== undefined) out.before = before;
    const after = optString(label, obj, 'after', { nonEmpty: true });
    if (after !== undefined) out.after = after;
    const align = optEnum(label, obj, 'align', EQUATION_ALIGNS);
    if (align !== undefined) out.align = align;
    const mathFont = optString(label, obj, 'mathFont', { nonEmpty: true });
    if (mathFont !== undefined) out.mathFont = mathFont;
    const fontSizePt = optNumber(label, obj, 'fontSizePt');
    if (fontSizePt !== undefined) out.fontSizePt = fontSizePt;
    return out;
  }
  if (op === 'set_equation') {
    rejectUnknown(label, obj, [
      'op',
      'path',
      'latex',
      'omml',
      'mode',
      'align',
      'mathFont',
      'fontSizePt',
      'allowLossyOverwrite',
    ]);
    const target = optString(label, obj, 'path', { required: true, nonEmpty: true }) as string;
    const content = parseEquationContent(label, obj, 'at-most-one');
    const out: SetEquationOperation = { op, path: target, ...content };
    const mode = optEnum(label, obj, 'mode', EQUATION_MODES);
    if (mode !== undefined) out.mode = mode;
    const align = optEnum(label, obj, 'align', EQUATION_ALIGNS);
    if (align !== undefined) out.align = align;
    const mathFont = optString(label, obj, 'mathFont', { nonEmpty: true });
    if (mathFont !== undefined) out.mathFont = mathFont;
    const fontSizePt = optNumber(label, obj, 'fontSizePt');
    if (fontSizePt !== undefined) out.fontSizePt = fontSizePt;
    const allowLossyOverwrite = optBoolean(label, obj, 'allowLossyOverwrite');
    if (allowLossyOverwrite !== undefined) out.allowLossyOverwrite = allowLossyOverwrite;
    return out;
  }
  if (op === 'remove_equation') {
    rejectUnknown(label, obj, ['op', 'path']);
    const target = optString(label, obj, 'path', { required: true, nonEmpty: true }) as string;
    return { op, path: target };
  }
  if (op === 'add' || op === 'set' || op === 'remove' || op === 'move' || op === 'swap') {
    rejectUnknown(label, obj, [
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
    const out: GenericDomOperation = { op };
    const target = optString(label, obj, 'path', { nonEmpty: true });
    if (target !== undefined) out.path = target;
    const parent = optString(label, obj, 'parent', { nonEmpty: true });
    if (parent !== undefined) out.parent = parent;
    const type = optString(label, obj, 'type', { nonEmpty: true });
    if (type !== undefined) out.type = type;
    if (obj.props !== undefined) {
      if (!isPlainObject(obj.props)) throw fail('invalid-argument', `${label}.props 必须是对象`);
      out.props = obj.props as Record<string, Json>;
    }
    const before = optString(label, obj, 'before', { nonEmpty: true });
    if (before !== undefined) out.before = before;
    const after = optString(label, obj, 'after', { nonEmpty: true });
    if (after !== undefined) out.after = after;
    const index = optNumber(label, obj, 'index', { integer: true, min: 0 });
    if (index !== undefined) out.index = index;
    const to = optString(label, obj, 'to', { nonEmpty: true });
    if (to !== undefined) out.to = to;
    const path2 = optString(label, obj, 'path2', { nonEmpty: true });
    if (path2 !== undefined) out.path2 = path2;
    if (op === 'add') {
      if (parent === undefined)
        throw fail('invalid-argument', `${label} 的 add 操作必须提供 parent`);
      if (type === undefined) throw fail('invalid-argument', `${label} 的 add 操作必须提供 type`);
    } else if (op === 'set') {
      if (target === undefined) throw fail('invalid-argument', `${label} 的 set 操作必须提供 path`);
      if (out.props === undefined)
        throw fail('invalid-argument', `${label} 的 set 操作必须提供 props`);
    } else if (op === 'remove' || op === 'move') {
      if (target === undefined)
        throw fail('invalid-argument', `${label} 的 ${op} 操作必须提供 path`);
    } else if (op === 'swap') {
      if (target === undefined)
        throw fail('invalid-argument', `${label} 的 swap 操作必须提供 path`);
      if (path2 === undefined)
        throw fail('invalid-argument', `${label} 的 swap 操作必须提供 path2`);
    }
    return out;
  }
  throw fail('invalid-argument', `${label}.op 不受支持：${JSON.stringify(op)}`);
}

function parseEditReq(tool: string, input: unknown): EditReq {
  const obj = asObj(tool, input);
  rejectUnknown(tool, obj, ['task', 'operations']);
  const task = parseTaskField(tool, obj);
  if (!Array.isArray(obj.operations))
    throw fail('invalid-argument', `${tool}.operations 必须是数组`);
  if (obj.operations.length === 0)
    throw fail('invalid-argument', `${tool}.operations 不能为空数组`);
  if (obj.operations.length > 500) throw fail('invalid-argument', `${tool}.operations 最多 500 项`);
  const operations = obj.operations.map((entry, index) =>
    parseOperation(`${tool}.operations[${index}]`, entry),
  );
  return { task, operations };
}

function parsePreviewReq(tool: string, input: unknown): PreviewReq {
  const obj = asObj(tool, input);
  rejectUnknown(tool, obj, ['task', 'pages', 'mode', 'range', 'dpi', 'backend']);
  const req: PreviewReq = { task: parseTaskField(tool, obj) };
  if (obj.pages !== undefined) {
    const raw = obj.pages;
    if (typeof raw === 'string') {
      if (raw.trim() === '') throw fail('invalid-argument', `${tool}.pages 不能为空字符串`);
      req.pages = raw;
    } else if (Array.isArray(raw)) {
      if (raw.length === 0) throw fail('invalid-argument', `${tool}.pages 数组不能为空`);
      const pages: number[] = [];
      for (let i = 0; i < raw.length; i += 1) {
        const entry = raw[i];
        if (typeof entry !== 'number' || !Number.isSafeInteger(entry) || entry < 1) {
          throw fail('invalid-argument', `${tool}.pages[${i}] 必须是正整数`);
        }
        pages.push(entry);
      }
      req.pages = pages;
    } else {
      throw fail('invalid-argument', `${tool}.pages 必须是页码字符串或正整数数组`);
    }
  }
  const mode = optEnum(tool, obj, 'mode', PREVIEW_MODES);
  if (mode !== undefined) req.mode = mode;
  const range = optString(tool, obj, 'range', { nonEmpty: true });
  if (range !== undefined) req.range = range;
  const dpi = optNumber(tool, obj, 'dpi');
  if (dpi !== undefined) req.dpi = dpi;
  const backend = optEnum(tool, obj, 'backend', PREVIEW_BACKENDS);
  if (backend !== undefined) req.backend = backend;
  return req;
}

function parseExecReq(tool: string, input: unknown): ExecReq {
  const obj = asObj(tool, input);
  rejectUnknown(tool, obj, ['task', 'verb', 'args', 'batchItems']);
  const req: ExecReq = {
    task: parseTaskField(tool, obj),
    verb: optString(tool, obj, 'verb', { required: true, nonEmpty: true }) as string,
  };
  if (obj.args !== undefined) {
    if (!Array.isArray(obj.args)) throw fail('invalid-argument', `${tool}.args 必须是字符串数组`);
    const args: string[] = [];
    for (let i = 0; i < obj.args.length; i += 1) {
      const arg = obj.args[i];
      if (typeof arg !== 'string')
        throw fail('invalid-argument', `${tool}.args[${i}] 必须是字符串`);
      args.push(arg);
    }
    req.args = args;
  }
  if (obj.batchItems !== undefined) {
    if (!Array.isArray(obj.batchItems))
      throw fail('invalid-argument', `${tool}.batchItems 必须是对象数组`);
    if (obj.batchItems.length === 0)
      throw fail('invalid-argument', `${tool}.batchItems 不能为空数组`);
    if (obj.batchItems.length > 500)
      throw fail('invalid-argument', `${tool}.batchItems 最多 500 项`);
    const items: BatchItem[] = [];
    for (let i = 0; i < obj.batchItems.length; i += 1) {
      const item = obj.batchItems[i];
      if (!isPlainObject(item))
        throw fail('invalid-argument', `${tool}.batchItems[${i}] 必须是对象`);
      items.push(item as BatchItem);
    }
    req.batchItems = items;
  }
  return req;
}

function parseStyleRunInput(tool: string, input: unknown): StyleRunInput {
  const obj = asObj(tool, input);
  rejectUnknown(tool, obj, [
    'fonts',
    'bold',
    'boldCs',
    'italic',
    'italicCs',
    'strike',
    'doubleStrike',
    'caps',
    'smallCaps',
    'hidden',
    'color',
    'sizePt',
    'highlight',
    'underline',
    'verticalAlign',
    'spacingPt',
  ]);
  const out: StyleRunInput = {};
  if (obj.fonts !== undefined) {
    const fonts = asObj(`${tool}.fonts`, obj.fonts);
    rejectUnknown(`${tool}.fonts`, fonts, ['ascii', 'hAnsi', 'eastAsia', 'cs']);
    const parsed: NonNullable<StyleRunInput['fonts']> = {};
    for (const key of ['ascii', 'hAnsi', 'eastAsia', 'cs'] as const) {
      const value = optString(`${tool}.fonts`, fonts, key, { nonEmpty: true });
      if (value !== undefined) parsed[key] = value;
    }
    if (Object.keys(parsed).length === 0) {
      throw fail('invalid-argument', `${tool}.fonts 不能为空对象`);
    }
    out.fonts = parsed;
  }
  for (const key of [
    'bold',
    'boldCs',
    'italic',
    'italicCs',
    'strike',
    'doubleStrike',
    'caps',
    'smallCaps',
    'hidden',
  ] as const) {
    const value = optBoolean(tool, obj, key);
    if (value !== undefined) out[key] = value;
  }
  if (obj.color !== undefined) {
    const color = optString(tool, obj, 'color', { nonEmpty: true }) as string;
    if (!/^(auto|#?[0-9a-fA-F]{6})$/.test(color.trim())) {
      throw fail(
        'invalid-argument',
        `${tool}.color 只能是 auto 或 #RRGGBB：${JSON.stringify(color)}`,
      );
    }
    out.color = color;
  }
  if (obj.sizePt !== undefined) {
    const sizePt = optNumber(tool, obj, 'sizePt') as number;
    if (sizePt <= 0 || sizePt > 400) {
      throw fail('invalid-argument', `${tool}.sizePt 必须在 (0, 400] 范围内`);
    }
    out.sizePt = sizePt;
  }
  const highlight = optString(tool, obj, 'highlight', { nonEmpty: true });
  if (highlight !== undefined) out.highlight = highlight;
  if (obj.underline !== undefined) {
    if (typeof obj.underline === 'boolean') out.underline = obj.underline;
    else if (typeof obj.underline === 'string' && obj.underline.trim() !== '') {
      out.underline = obj.underline;
    } else {
      throw fail('invalid-argument', `${tool}.underline 必须是布尔值或非空字符串`);
    }
  }
  const verticalAlign = optEnum(tool, obj, 'verticalAlign', STYLE_VERTICAL_ALIGNS);
  if (verticalAlign !== undefined) out.verticalAlign = verticalAlign;
  if (obj.spacingPt !== undefined) {
    out.spacingPt = optNumber(tool, obj, 'spacingPt') as number;
  }
  if (Object.keys(out).length === 0) {
    throw fail('invalid-argument', `${tool} 不能为空对象`);
  }
  return out;
}

function parseStyleParagraphInput(tool: string, input: unknown): StyleParagraphInput {
  const obj = asObj(tool, input);
  rejectUnknown(tool, obj, [
    'align',
    'outlineLevel',
    'keepNext',
    'keepLines',
    'pageBreakBefore',
    'widowControl',
    'spacing',
  ]);
  const out: StyleParagraphInput = {};
  const align = optEnum(tool, obj, 'align', STYLE_ALIGNS);
  if (align !== undefined) out.align = align;
  if (obj.outlineLevel !== undefined) {
    out.outlineLevel = optNumber(tool, obj, 'outlineLevel', {
      integer: true,
      min: 0,
      max: 9,
    }) as number;
  }
  for (const key of ['keepNext', 'keepLines', 'pageBreakBefore', 'widowControl'] as const) {
    const value = optBoolean(tool, obj, key);
    if (value !== undefined) out[key] = value;
  }
  if (obj.spacing !== undefined) {
    const spacingObj = asObj(`${tool}.spacing`, obj.spacing);
    rejectUnknown(`${tool}.spacing`, spacingObj, [
      'beforePt',
      'afterPt',
      'lineMultiple',
      'beforeLines',
      'afterLines',
    ]);
    const spacing: NonNullable<StyleParagraphInput['spacing']> = {};
    for (const key of ['beforePt', 'afterPt', 'beforeLines', 'afterLines'] as const) {
      const value = optNumber(`${tool}.spacing`, spacingObj, key, { min: 0 });
      if (value !== undefined) spacing[key] = value;
    }
    if (spacingObj.lineMultiple !== undefined) {
      const lineMultiple = optNumber(`${tool}.spacing`, spacingObj, 'lineMultiple') as number;
      if (lineMultiple <= 0) {
        throw fail('invalid-argument', `${tool}.spacing.lineMultiple 必须大于 0`);
      }
      spacing.lineMultiple = lineMultiple;
    }
    if (Object.keys(spacing).length === 0) {
      throw fail('invalid-argument', `${tool}.spacing 不能为空对象`);
    }
    out.spacing = spacing;
  }
  if (Object.keys(out).length === 0) {
    throw fail('invalid-argument', `${tool} 不能为空对象`);
  }
  return out;
}

function parseStyleWriteOp(
  tool: string,
  input: unknown,
  allowTaskField: boolean,
): StyleWriteOperation {
  const obj = asObj(tool, input);
  const action = optEnum(tool, obj, 'action', STYLE_WRITE_ACTIONS, true) as
    | 'create'
    | 'update'
    | 'copy'
    | 'remove';
  const prefix = allowTaskField ? ['task', 'action'] : ['action'];
  if (allowTaskField) parseTaskField(tool, obj);
  if (action === 'create') {
    rejectUnknown(tool, obj, [
      ...prefix,
      'id',
      'name',
      'type',
      'basedOn',
      'next',
      'qFormat',
      'run',
      'paragraph',
    ]);
    const type = optEnum(tool, obj, 'type', ['paragraph', 'character'], true) as
      | 'paragraph'
      | 'character';
    const id = optString(tool, obj, 'id', { required: true, nonEmpty: true }) as string;
    const name = optString(tool, obj, 'name', { required: true, nonEmpty: true }) as string;
    const op: StyleCreateOperation = { action, id, name, type };
    const basedOn = optString(tool, obj, 'basedOn', { nonEmpty: true });
    if (basedOn !== undefined) op.basedOn = basedOn;
    const next = optString(tool, obj, 'next', { nonEmpty: true });
    if (next !== undefined) {
      if (type === 'character') throw fail('invalid-argument', `${tool} 字符样式不支持 next`);
      op.next = next;
    }
    const qFormat = optBoolean(tool, obj, 'qFormat');
    if (qFormat !== undefined) op.qFormat = qFormat;
    if (obj.run !== undefined) op.run = parseStyleRunInput(`${tool}.run`, obj.run);
    if (obj.paragraph !== undefined) {
      if (type === 'character') {
        throw fail('invalid-argument', `${tool} 字符样式不支持 paragraph 段落属性`);
      }
      op.paragraph = parseStyleParagraphInput(`${tool}.paragraph`, obj.paragraph);
    }
    return op;
  }
  if (action === 'update') {
    rejectUnknown(tool, obj, [
      ...prefix,
      'id',
      'name',
      'basedOn',
      'next',
      'qFormat',
      'run',
      'paragraph',
    ]);
    const id = optString(tool, obj, 'id', { required: true, nonEmpty: true }) as string;
    const op: StyleUpdateOperation = { action, id };
    const name = optString(tool, obj, 'name', { nonEmpty: true });
    if (name !== undefined) op.name = name;
    const basedOn = optString(tool, obj, 'basedOn', { nonEmpty: true });
    if (basedOn !== undefined) op.basedOn = basedOn;
    const next = optString(tool, obj, 'next', { nonEmpty: true });
    if (next !== undefined) op.next = next;
    const qFormat = optBoolean(tool, obj, 'qFormat');
    if (qFormat !== undefined) op.qFormat = qFormat;
    if (obj.run !== undefined) op.run = parseStyleRunInput(`${tool}.run`, obj.run);
    if (obj.paragraph !== undefined) {
      op.paragraph = parseStyleParagraphInput(`${tool}.paragraph`, obj.paragraph);
    }
    if (
      op.name === undefined &&
      op.basedOn === undefined &&
      op.next === undefined &&
      op.qFormat === undefined &&
      op.run === undefined &&
      op.paragraph === undefined
    ) {
      throw fail('invalid-argument', `${tool} 至少需要一个可更新字段`);
    }
    return op;
  }
  if (action === 'copy') {
    rejectUnknown(tool, obj, [...prefix, 'id', 'newId', 'name']);
    return {
      action,
      id: optString(tool, obj, 'id', { required: true, nonEmpty: true }) as string,
      newId: optString(tool, obj, 'newId', { required: true, nonEmpty: true }) as string,
      name: optString(tool, obj, 'name', { required: true, nonEmpty: true }) as string,
    };
  }
  rejectUnknown(tool, obj, [...prefix, 'id']);
  return {
    action: 'remove',
    id: optString(tool, obj, 'id', { required: true, nonEmpty: true }) as string,
  };
}

function parseStylesReq(tool: string, input: unknown): StylesReq {
  const obj = asObj(tool, input);
  const action = optEnum(tool, obj, 'action', STYLES_ACTIONS) ?? 'list';
  if (action === 'create' || action === 'update' || action === 'copy' || action === 'remove') {
    const op = parseStyleWriteOp(tool, obj, true);
    return { task: parseTaskField(tool, obj), ...op };
  }
  if (action === 'batch') {
    rejectUnknown(tool, obj, ['task', 'action', 'operations']);
    const task = parseTaskField(tool, obj);
    if (!Array.isArray(obj.operations)) {
      throw fail('invalid-argument', `${tool}.operations 必须是数组`);
    }
    if (obj.operations.length === 0) {
      throw fail('invalid-argument', `${tool}.operations 不能为空数组`);
    }
    if (obj.operations.length > 500) {
      throw fail('invalid-argument', `${tool}.operations 最多 500 项`);
    }
    const operations = obj.operations.map((entry, index) =>
      parseStyleWriteOp(`${tool}.operations[${index}]`, entry, false),
    );
    return { task, action, operations };
  }
  const req: StylesReq = { task: parseTaskField(tool, obj), action };
  if (action === 'list') {
    rejectUnknown(tool, obj, ['task', 'action', 'type', 'name', 'customOnly', 'start', 'limit']);
    const type = optEnum(tool, obj, 'type', STYLE_TYPES);
    if (type !== undefined) req.type = type;
    const name = optString(tool, obj, 'name', { nonEmpty: true });
    if (name !== undefined) req.name = name;
    const customOnly = optBoolean(tool, obj, 'customOnly');
    if (customOnly !== undefined) req.customOnly = customOnly;
    const start = optNumber(tool, obj, 'start', { integer: true, min: 1 });
    if (start !== undefined) req.start = start;
    const limit = optNumber(tool, obj, 'limit', { integer: true, min: 1, max: 100 });
    if (limit !== undefined) req.limit = limit;
    return req;
  }
  if (action === 'get') {
    rejectUnknown(tool, obj, ['task', 'action', 'id', 'detail']);
    req.id = optString(tool, obj, 'id', { required: true, nonEmpty: true }) as string;
    req.detail = optEnum(tool, obj, 'detail', STYLE_DETAILS) ?? 'full';
    return req;
  }
  if (action === 'usage') {
    rejectUnknown(tool, obj, ['task', 'action', 'id', 'start', 'limit']);
    req.id = optString(tool, obj, 'id', { required: true, nonEmpty: true }) as string;
    const start = optNumber(tool, obj, 'start', { integer: true, min: 1 });
    if (start !== undefined) req.start = start;
    const limit = optNumber(tool, obj, 'limit', { integer: true, min: 1, max: 100 });
    if (limit !== undefined) req.limit = limit;
    return req;
  }
  rejectUnknown(tool, obj, ['task', 'action', 'id', 'otherId']);
  req.id = optString(tool, obj, 'id', { required: true, nonEmpty: true }) as string;
  req.otherId = optString(tool, obj, 'otherId', { required: true, nonEmpty: true }) as string;
  return req;
}

function parseCheckpointReq(tool: string, input: unknown): CheckpointReq {
  const obj = asObj(tool, input);
  rejectUnknown(tool, obj, ['task', 'action', 'version', 'note']);
  const req: CheckpointReq = { task: parseTaskField(tool, obj) };
  const action = optEnum(tool, obj, 'action', ['create', 'list', 'restore'] as const);
  if (action !== undefined) req.action = action;
  const version = optNumber(tool, obj, 'version', { integer: true, min: 1 });
  if (version !== undefined) req.version = version;
  const note = optString(tool, obj, 'note');
  if (note !== undefined) req.note = note;
  return req;
}

function parseDeliverReq(tool: string, input: unknown): DeliverReq {
  const obj = asObj(tool, input);
  rejectUnknown(tool, obj, ['task', 'dir', 'fileName']);
  const req: DeliverReq = { task: parseTaskField(tool, obj) };
  const dir = optString(tool, obj, 'dir', { nonEmpty: true });
  if (dir !== undefined) req.dir = dir;
  const fileName = optString(tool, obj, 'fileName', { nonEmpty: true });
  if (fileName !== undefined) req.fileName = fileName;
  return req;
}

function parseReplaceReq(tool: string, input: unknown): ReplaceReq {
  const obj = asObj(tool, input);
  rejectUnknown(tool, obj, ['task', 'confirm']);
  const task = parseTaskField(tool, obj);
  const confirm = optBoolean(tool, obj, 'confirm', true) as boolean;
  return { task, confirm };
}

function parseCloseReq(tool: string, input: unknown): CloseReq {
  const obj = asObj(tool, input);
  rejectUnknown(tool, obj, ['task', 'discard', 'keepWorkspace']);
  const req: CloseReq = { task: parseTaskField(tool, obj) };
  const discard = optBoolean(tool, obj, 'discard');
  if (discard !== undefined) req.discard = discard;
  const keepWorkspace = optBoolean(tool, obj, 'keepWorkspace');
  if (keepWorkspace !== undefined) req.keepWorkspace = keepWorkspace;
  return req;
}

/** 共享校验器：按 §8 契约解析入参，拒收额外字段、不做隐式转换；两端均经此入口。 */
export function parseRequest<K extends RequestKind>(kind: K, args: unknown): ReqMap[K] {
  const tool = `officecli_${kind}`;
  switch (kind) {
    case 'open':
      return parseOpenReq(tool, args) as ReqMap[K];
    case 'list':
      return parseListReq(tool, args) as ReqMap[K];
    case 'read':
      return parseReadReq(tool, args) as ReqMap[K];
    case 'edit':
      return parseEditReq(tool, args) as ReqMap[K];
    case 'styles':
      return parseStylesReq(tool, args) as ReqMap[K];
    case 'preview':
      return parsePreviewReq(tool, args) as ReqMap[K];
    case 'exec':
      return parseExecReq(tool, args) as ReqMap[K];
    case 'checkpoint':
      return parseCheckpointReq(tool, args) as ReqMap[K];
    case 'deliver':
      return parseDeliverReq(tool, args) as ReqMap[K];
    case 'replace':
      return parseReplaceReq(tool, args) as ReqMap[K];
    case 'close':
      return parseCloseReq(tool, args) as ReqMap[K];
    default:
      throw fail('invalid-argument', `未知工具：${String(kind)}`);
  }
}
