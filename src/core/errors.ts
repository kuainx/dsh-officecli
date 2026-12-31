/** 统一的可行动错误：中文说明 + 稳定错误码 + 可选建议。 */
export class OfficeCliError extends Error {
  readonly code: string;
  readonly hint?: string;

  constructor(code: string, message: string, hint?: string) {
    super(message);
    this.name = 'OfficeCliError';
    this.code = code;
    if (hint !== undefined) this.hint = hint;
  }
}

export function fail(code: string, message: string, hint?: string): OfficeCliError {
  return new OfficeCliError(code, message, hint);
}

export function isAbortError(err: unknown): boolean {
  if (!err || typeof err !== 'object') return false;
  const e = err as { code?: unknown; name?: unknown };
  return e.code === 'aborted' || e.code === 'ABORT_ERR' || e.name === 'AbortError';
}

export function abortError(message = '操作已取消', hint?: string): OfficeCliError {
  const err = fail('aborted', message, hint);
  err.name = 'AbortError';
  return err;
}

/** 请求已取消时在安全点立即中断；未传入 signal 时保持原有同步行为。 */
export function throwIfAborted(signal?: AbortSignal, message = '操作已取消'): void {
  if (signal?.aborted) throw abortError(message);
}
