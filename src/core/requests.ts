/** §8 工具入参类型与 Operation 联合结构（DSH 与 MCP 共用，不依赖宿主）。 */
import type { BatchItem, Json } from './cli.js';

export type ReadScope = 'outline' | 'content' | 'node' | 'equations' | 'query';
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

export type Operation = AddEquationOperation | SetEquationOperation | RemoveEquationOperation | GenericDomOperation;

export interface OpenReq {
  path: string;
  mode?: 'read' | 'edit';
}

export interface ListReq {}

export interface ReadReq {
  task: string;
  scope?: ReadScope;
  path?: string;
  selector?: string;
  start?: number;
  limit?: number;
  includeFormatting?: boolean;
  includeOmml?: boolean;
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
  'officecli_preview',
  'officecli_exec',
  'officecli_checkpoint',
  'officecli_deliver',
  'officecli_replace',
  'officecli_close',
];
