/** 占位：安全清理与关闭逻辑将在 T09 实现。 */
import { fail } from './errors.js';
import type { CloseOptions, CloseResult, Context, Task } from './tasks.js';

export async function closeTask(_ctx: Context, _task: Task, _options: CloseOptions = {}): Promise<CloseResult> {
  throw fail('not-implemented', '清理模块尚未实现');
}
