// T11 共用夹具：可编排的假转换后端（只模拟 officecli 返回信封，不替代真机验收）。
import { writeFile } from 'node:fs/promises';
import { abortError, fail } from '../../lib/src/core/errors.js';
import { buildDocx } from './docx.mjs';

export function escapeXml(text) {
  return String(text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function formulaNode(path, text, mode) {
  return { path, type: 'equation', text, format: { mode }, childCount: 0, children: [] };
}

/** 按 batch 项顺序写出每个公式的独立段落，模拟重建器只返回按序重建的文档。 */
export async function writeRebuiltDocx(file, items) {
  const body = items
    .map((item) => {
      const mode = item?.props?.mode;
      const latex = String(item?.props?.formula ?? '');
      const math = `<m:oMath><m:r><m:t xml:space="preserve">${escapeXml(latex)}</m:t></m:r></m:oMath>`;
      return mode === 'display'
        ? `<w:p><m:oMathPara>${math}</m:oMathPara></w:p>`
        : `<w:p>${math}</w:p>`;
    })
    .join('');
  await writeFile(file, await buildDocx({ body }));
}

export function defaultBatchResult(items, warnings = []) {
  return {
    exitCode: warnings.length > 0 ? 2 : 0,
    data: {
      results: items.map((_, index) => ({
        index,
        success: true,
        output: `Added equation at /body/oMathPara[${index + 1}]`,
      })),
      summary: {
        total: items.length,
        executed: items.length,
        succeeded: items.length,
        failed: 0,
        skipped: 0,
      },
    },
    warnings: warnings.map((w) => ({ ...w })),
    items: [],
  };
}

export function createFakeConversionCli(options = {}) {
  const state = { commandCalls: [], batchCalls: [] };
  const queryNodes = options.queryNodes ?? [];
  const getChildren = options.getChildren ?? {};
  const cli = {
    async runCommand(file, verb, args = [], signal) {
      state.commandCalls.push({ file, verb, args });
      if (signal?.aborted) throw abortError('OfficeCLI 命令已取消');
      if (options.onCommand) {
        const custom = await options.onCommand({ file, verb, args, signal, state });
        if (custom !== undefined) return custom;
      }
      if (verb === 'query' && args[0] === 'equation') {
        return {
          exitCode: 0,
          data: {
            matches: queryNodes.length,
            results: queryNodes.map((n) => ({
              path: n.path,
              type: 'equation',
              text: n.text,
              childCount: 0,
              format: { mode: n.mode },
              children: [],
            })),
          },
          warnings: [],
          items: [],
        };
      }
      if (verb === 'get') {
        const parent = args[0];
        const kids = getChildren[parent];
        if (!kids)
          throw fail('cli-exit', `OfficeCLI 执行失败（退出码 1）：Path not found: ${parent}`);
        return {
          exitCode: 0,
          data: {
            matches: 1,
            results: [
              {
                path: parent,
                type: 'paragraph',
                text: '',
                childCount: kids.length,
                format: {},
                children: kids.map((n) => ({
                  path: n.path,
                  type: n.type ?? 'equation',
                  text: n.text ?? '',
                  childCount: 0,
                  format: n.mode ? { mode: n.mode } : {},
                  children: n.children ?? [],
                })),
              },
            ],
          },
          warnings: [],
          items: [],
        };
      }
      return { exitCode: 0, data: {}, warnings: [], items: [] };
    },
    async runBatch(file, items, signal) {
      state.batchCalls.push({ file, items });
      if (signal?.aborted) throw abortError('OfficeCLI 命令已取消');
      if (options.onBatch) {
        const custom = await options.onBatch({ file, items, signal, state });
        if (custom !== undefined) return custom;
      }
      await writeRebuiltDocx(file, items);
      return defaultBatchResult(items, options.batchWarnings ?? []);
    },
    async flushBeforeExternalRead() {},
    async disposeTask() {},
  };
  return { cli, state };
}
