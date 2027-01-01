// 原生 DOCX 兼容探测 CLI（不依赖生产读取/写入实现）。
//
// 对四份固定样本逐个执行一组“最小改动”，用独立检查器比较改动前后的语义快照。
// 每个 (binary, fixture, operation) 都使用全新的暂存副本，固定输入文件只读。
//
// 用法：
//   OFFICECLI_BIN=/path/to/officecli [OFFICECLI_ALT_BIN=/path/to/other] \
//     node test/integration/compat-probe.mjs [--json]
// 退出码：0 = 探测完成（即使探测到原生会改写数据）；1 = 缺少二进制、操作失败、样本校验失败。
import { createHash } from 'node:crypto';
import { mkdir, mkdtemp, readFile, rm } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { spawnSync } from 'node:child_process';
import {
  COMPAT_DIR,
  COMPAT_FIXTURES,
  COMPAT_MANIFEST_NAME,
  diffCompat,
  inspectCompat,
  stageCompatFixture,
} from '../fixtures/compat.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const PROJECT_ROOT = path.resolve(HERE, '../..');
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const TEST_TMP = path.join(PROJECT_ROOT, 'test', '.tmp');
const DEFAULT_SET_TEXT = 'Compat set text';
const IND_XML = {
  old: `<w:ind xmlns:w="${W}" w:left="721" w:right="1439"/>`,
  new: `<w:ind xmlns:w="${W}" w:start="721" w:end="1439"/>`,
  mixed: `<w:ind xmlns:w="${W}" w:left="721" w:end="1439"/>`,
  conflict: `<w:ind xmlns:w="${W}" w:left="721" w:right="1439" w:start="700" w:end="1400"/>`,
};

/** 每个操作返回 officecli batch 的命令数组。 */
export const COMPAT_PROBE_OPS = Object.freeze([
  {
    name: 'set-text',
    build: () => [{ command: 'set', path: '/body/p[1]/r[1]', props: { text: DEFAULT_SET_TEXT } }],
  },
  {
    name: 'raw-append-style',
    build: () => [
      {
        command: 'raw-set',
        part: '/styles',
        xpath: '/w:styles',
        action: 'append',
        xml:
          `<w:style xmlns:w="${W}" w:type="character" w:styleId="StudyMarker" w:customStyle="1">` +
          '<w:name w:val="StudyMarker"/></w:style>',
      },
    ],
  },
  {
    name: 'raw-append-body',
    build: () => [
      {
        command: 'raw-set',
        part: '/document',
        xpath: '/w:document/w:body',
        action: 'append',
        xml: `<w:p xmlns:w="${W}"><w:r><w:t>RAW append</w:t></w:r></w:p>`,
      },
    ],
  },
  {
    name: 'raw-remove-style',
    build: () => [
      {
        command: 'raw-set',
        part: '/styles',
        xpath: "/w:styles/w:style[@w:styleId='CompatRemovable']",
        action: 'remove',
      },
    ],
  },
  {
    name: 'raw-remove-body',
    build: () => [
      {
        command: 'raw-set',
        part: '/document',
        xpath: '/w:document/w:body/w:p[12]',
        action: 'remove',
      },
    ],
  },
  {
    name: 'raw-replace-ind',
    build: (mode) => [
      {
        command: 'raw-set',
        part: '/document',
        xpath: '/w:document/w:body/w:p[2]/w:pPr/w:ind',
        action: 'replace',
        xml: IND_XML[mode],
      },
    ],
  },
]);

const sha256 = (data) => createHash('sha256').update(data).digest('hex');

function nativeEnv(tempRoot) {
  return {
    ...process.env,
    OFFICECLI_NO_AUTO_RESIDENT: '1',
    OFFICECLI_SKIP_UPDATE: '1',
    OFFICECLI_NO_AUTO_INSTALL: '1',
    TEMP: tempRoot,
    TMP: tempRoot,
  };
}

function spawnNative(binary, args, tempRoot, timeout = 120000) {
  return spawnSync(binary, args, {
    encoding: 'utf8',
    env: nativeEnv(tempRoot),
    windowsHide: true,
    maxBuffer: 32 * 1024 * 1024,
    timeout,
  });
}

function nativeError(result) {
  if (result.error) return `${result.error.code ?? 'spawn-error'}: ${result.error.message}`;
  const stderr = String(result.stderr ?? '').trim();
  const stdout = String(result.stdout ?? '').trim();
  return [stderr, stdout].filter(Boolean).join(' | ') || `exit ${result.status}`;
}

function parseJsonOutput(text) {
  const value = String(text ?? '').trim();
  if (!value) return null;
  try {
    return JSON.parse(value);
  } catch {
    const start = value.indexOf('{');
    const end = value.lastIndexOf('}');
    if (start >= 0 && end > start) {
      try {
        return JSON.parse(value.slice(start, end + 1));
      } catch {
        return null;
      }
    }
    return null;
  }
}

function batchFailure(result) {
  const parsed = parseJsonOutput(result.stdout);
  const failureItems = Array.isArray(parsed?.data?.results)
    ? parsed.data.results.filter((item) => item?.success === false)
    : [];
  if (result.status === 0 && result.error === undefined && parsed && parsed.success !== false) {
    return null;
  }
  if (failureItems.length > 0) {
    return failureItems
      .map((item) => `#${item.index + 1}: ${item.error ?? item.output ?? 'failed'}`)
      .join('; ');
  }
  return parsed ? nativeError(result) : `无法解析 batch --json 输出：${nativeError(result)}`;
}

function formatValue(value) {
  if (value === undefined) return '∅';
  if (value === null) return 'null';
  if (typeof value === 'object') return JSON.stringify(value);
  return JSON.stringify(value);
}

function formatDifference(entry) {
  const before = entry.kind !== 'added' ? ` ${formatValue(entry.before)}` : '';
  const after = entry.kind !== 'removed' ? ` → ${formatValue(entry.after)}` : '';
  return `${entry.path}: ${entry.kind}${before}${after}`;
}

function classifyDifference(entry) {
  const target = entry.path;
  if (target.endsWith('.text')) return 'text';
  if (target.endsWith('.textDirection')) {
    if (entry.kind === 'removed' || (entry.kind === 'changed' && entry.after === null)) {
      return 'directionLost';
    }
    return 'directionChanged';
  }
  if (/(^|\.)ind(\.|$)/.test(target)) return 'indent';
  if (/(^|\.)jc(\.|$)/.test(target)) return 'jc';
  if (/\.tabs(\.|\[|$)/.test(target)) return 'tabs';
  if (/\[\d+\]$/.test(target) && entry.kind !== 'changed') return 'structure';
  if (target.startsWith('styles.')) return 'style';
  return 'other';
}

const CATEGORY_NAMES = [
  'text',
  'directionLost',
  'directionChanged',
  'indent',
  'jc',
  'tabs',
  'structure',
  'style',
  'other',
];

export function categorizeDifferences(differences) {
  const categories = Object.fromEntries(CATEGORY_NAMES.map((name) => [name, []]));
  for (const difference of differences) categories[classifyDifference(difference)].push(difference);
  const counts = Object.fromEntries(CATEGORY_NAMES.map((name) => [name, categories[name].length]));
  return { counts, categories };
}

const isDirectionLoss = (entry) =>
  entry.path.endsWith('.textDirection') &&
  (entry.kind === 'removed' || (entry.kind === 'changed' && entry.after === null));
const differenceKey = (entry) => JSON.stringify(entry);

function listDelta(primaryList, alternateList) {
  const primaryKeys = new Set(primaryList.map(differenceKey));
  const alternateKeys = new Set(alternateList.map(differenceKey));
  return {
    onlyPrimary: primaryList.filter((entry) => !alternateKeys.has(differenceKey(entry))),
    onlyAlternate: alternateList.filter((entry) => !primaryKeys.has(differenceKey(entry))),
  };
}

/**
 * 基于每个 fixture/op 的实际差异列表比较两组报告：
 * - directionLost：方向丢失（textDirection 变成 null 或被移除）的增减
 * - other：其余全部变化（方向改写、缩进、对齐、制表位、文本、样式、结构等）的差异
 * 只列出差异列表不同的 fixture/op；相同的计入 identicalOps。
 */
export function compareReports(binaries) {
  if (binaries.length !== 2) return null;
  const [primary, alternate] = binaries;
  const totals = {
    primary: { directionLost: 0, other: 0 },
    alternate: { directionLost: 0, other: 0 },
  };
  const differences = [];
  let comparedOps = 0;
  let identicalOps = 0;
  for (const fixture of Object.values(primary.fixtures ?? {})) {
    for (const [opName, primaryOp] of Object.entries(fixture.ops ?? {})) {
      const alternateOp = alternate.fixtures?.[fixture.name]?.ops?.[opName];
      if (!primaryOp?.ok || !alternateOp?.ok) continue;
      comparedOps += 1;
      const primaryLost = primaryOp.differences.filter(isDirectionLoss);
      const alternateLost = alternateOp.differences.filter(isDirectionLoss);
      const primaryOther = primaryOp.differences.filter((entry) => !isDirectionLoss(entry));
      const alternateOther = alternateOp.differences.filter((entry) => !isDirectionLoss(entry));
      totals.primary.directionLost += primaryLost.length;
      totals.alternate.directionLost += alternateLost.length;
      totals.primary.other += primaryOther.length;
      totals.alternate.other += alternateOther.length;
      const lostDelta = listDelta(primaryLost, alternateLost);
      const otherDelta = listDelta(primaryOther, alternateOther);
      if (
        lostDelta.onlyPrimary.length === 0 &&
        lostDelta.onlyAlternate.length === 0 &&
        otherDelta.onlyPrimary.length === 0 &&
        otherDelta.onlyAlternate.length === 0
      ) {
        identicalOps += 1;
        continue;
      }
      differences.push({
        fixture: fixture.name,
        op: opName,
        directionLost: {
          primary: primaryLost.length,
          alternate: alternateLost.length,
          ...lostDelta,
        },
        other: {
          primary: primaryOther.length,
          alternate: alternateOther.length,
          ...otherDelta,
        },
      });
    }
  }
  return {
    primary: { label: primary.label, version: primary.version, error: primary.error ?? null },
    alternate: {
      label: alternate.label,
      version: alternate.version,
      error: alternate.error ?? null,
    },
    comparedOps,
    identicalOps,
    totals: {
      ...totals,
      directionLostDelta: totals.alternate.directionLost - totals.primary.directionLost,
      otherDelta: totals.alternate.other - totals.primary.other,
    },
    differences,
  };
}

async function fixedInputHashes() {
  const names = [...COMPAT_FIXTURES, COMPAT_MANIFEST_NAME];
  const entries = await Promise.all(
    names.map(async (name) => {
      const data = await readFile(path.join(COMPAT_DIR, name));
      return [name, sha256(data)];
    }),
  );
  return Object.fromEntries(entries);
}

function binarySpecs(env = process.env) {
  const specs = [];
  if (env.OFFICECLI_BIN) {
    specs.push({ label: 'primary', env: 'OFFICECLI_BIN', path: env.OFFICECLI_BIN });
  }
  if (env.OFFICECLI_ALT_BIN) {
    specs.push({ label: 'alternate', env: 'OFFICECLI_ALT_BIN', path: env.OFFICECLI_ALT_BIN });
  }
  return specs;
}

async function probeBinary(spec, { operations, baseline, tempRoot, timeout }) {
  const entry = {
    label: spec.label,
    env: spec.env ?? null,
    path: spec.path,
    version: null,
    fixtures: {},
  };
  const versionResult = spawnNative(spec.path, ['--version'], tempRoot, 15000);
  if (versionResult.error || versionResult.status !== 0) {
    entry.error = `版本查询失败：${nativeError(versionResult)}`;
    return entry;
  }
  entry.version =
    String(versionResult.stdout ?? '')
      .trim()
      .split(/\r?\n/)
      .find(Boolean) ?? null;
  if (!entry.version) entry.error = '版本输出为空';

  for (const name of COMPAT_FIXTURES) {
    const mode = name.replace('.docx', '');
    const fixtureEntry = { name, ops: {} };
    for (const operation of operations) {
      const opEntry = { name: operation.name, ok: false };
      let workDir;
      try {
        workDir = await mkdtemp(path.join(tempRoot, 'compat-probe-'));
        const staged = await stageCompatFixture(name, workDir);
        const commands = operation.build(mode);
        const result = spawnNative(
          spec.path,
          ['batch', staged.path, '--commands', JSON.stringify(commands), '--json'],
          tempRoot,
          timeout,
        );
        const failure = batchFailure(result);
        if (failure) {
          opEntry.error = failure;
          fixtureEntry.ops[operation.name] = opEntry;
          continue;
        }
        const afterData = await readFile(staged.path);
        const afterSha = sha256(afterData);
        const before = baseline[name];
        const after = await inspectCompat(staged.path);
        const differences = diffCompat(before, after);
        const { counts, categories } = categorizeDifferences(differences);
        Object.assign(opEntry, {
          ok: true,
          sha256Before: staged.sha256,
          sha256After: afterSha,
          bytesChanged: staged.sha256 !== afterSha,
          differenceCount: differences.length,
          counts,
          categories,
          differences,
        });
      } catch (error) {
        opEntry.error = error instanceof Error ? error.message : String(error);
      } finally {
        if (workDir) await rm(workDir, { recursive: true, force: true });
      }
      fixtureEntry.ops[operation.name] = opEntry;
    }
    entry.fixtures[name] = fixtureEntry;
  }
  return entry;
}

/**
 * 执行探测。binaries 缺省取 OFFICECLI_BIN / OFFICECLI_ALT_BIN；每个操作都使用独立暂存副本。
 * 探测到原生改写不算失败；只有环境、样本校验、原生执行或独立检查失败才使 ok=false。
 */
export async function runProbe(options = {}) {
  const env = options.env ?? process.env;
  if (!options.binaries && !env.OFFICECLI_BIN) {
    throw new Error('缺少 OFFICECLI_BIN（可选 OFFICECLI_ALT_BIN）');
  }
  const specs = options.binaries ?? binarySpecs(env);
  if (specs.length === 0) {
    throw new Error('缺少 OFFICECLI_BIN（可选 OFFICECLI_ALT_BIN）');
  }
  const tempRoot = path.resolve(options.tempRoot ?? env.OFFICECLI_SMOKE_TMP ?? TEST_TMP);
  await mkdir(tempRoot, { recursive: true });
  const operations = options.operations ?? COMPAT_PROBE_OPS;
  const timeout = options.timeout ?? 120000;
  const fixedBefore = await fixedInputHashes();
  const baseline = {};
  for (const name of COMPAT_FIXTURES) {
    baseline[name] = await inspectCompat(path.join(COMPAT_DIR, name));
  }
  const binaries = [];
  for (const spec of specs) {
    binaries.push(await probeBinary(spec, { operations, baseline, tempRoot, timeout }));
  }
  const fixedAfter = await fixedInputHashes();
  const fixedInputsUnchanged = JSON.stringify(fixedBefore) === JSON.stringify(fixedAfter);
  const opsOk = binaries.every(
    (binary) =>
      !binary.error &&
      Object.values(binary.fixtures).every((fixture) =>
        Object.values(fixture.ops).every((operation) => operation.ok),
      ),
  );
  return {
    ok: opsOk && fixedInputsUnchanged,
    environment: {
      OFFICECLI_BIN: env.OFFICECLI_BIN ?? null,
      OFFICECLI_ALT_BIN: env.OFFICECLI_ALT_BIN ?? null,
    },
    fixedInputsUnchanged,
    binaries,
    comparison: binaries.length === 2 ? compareReports(binaries) : null,
  };
}

function signed(value) {
  return value > 0 ? `+${value}` : String(value);
}

function formatEntryList(entries, render, limit = 2) {
  if (entries.length === 0) return '无';
  const shown = entries.slice(0, limit).map(render).join('; ');
  return entries.length > limit ? `${shown}; …（另有 ${entries.length - limit} 项）` : shown;
}

function formatComparison(comparison) {
  if (!comparison) return '版本差异摘要: 未设置 OFFICECLI_ALT_BIN（仅单版本）';
  const lines = [];
  const p = comparison.primary;
  const a = comparison.alternate;
  lines.push(`版本差异摘要（primary ${p.version ?? '?'} vs alternate ${a.version ?? '?'}）`);
  const errors = [p.error, a.error].filter(Boolean);
  if (errors.length > 0) lines.push(`  注意: ${errors.join('; ')}`);
  lines.push(
    `  已比较 ${comparison.comparedOps} 个 fixture/op，其中 ${comparison.identicalOps} 个差异列表一致`,
  );
  const totals = comparison.totals;
  lines.push(
    `  合计: 方向丢失 primary ${totals.primary.directionLost} → alternate ${totals.alternate.directionLost}` +
      `（alternate - primary ${signed(totals.directionLostDelta)}）；其他变化 primary ${totals.primary.other}` +
      ` → alternate ${totals.alternate.other}（alternate - primary ${signed(totals.otherDelta)}）`,
  );
  for (const entry of comparison.differences) {
    lines.push(`  ${entry.fixture} / ${entry.op}:`);
    const lost = entry.directionLost;
    const other = entry.other;
    if (lost.onlyPrimary.length > 0 || lost.onlyAlternate.length > 0) {
      lines.push(
        `    方向丢失: primary ${lost.primary}，alternate ${lost.alternate}；` +
          `仅 primary: ${formatEntryList(lost.onlyPrimary, (e) => `${e.path}（${JSON.stringify(e.before)}）`)}；` +
          `仅 alternate: ${formatEntryList(lost.onlyAlternate, (e) => `${e.path}（${JSON.stringify(e.before)}）`)}`,
      );
    }
    if (other.onlyPrimary.length > 0 || other.onlyAlternate.length > 0) {
      lines.push(
        `    其他变化: primary ${other.primary}，alternate ${other.alternate}；` +
          `仅 primary: ${formatEntryList(other.onlyPrimary, (e) => e.path)}；` +
          `仅 alternate: ${formatEntryList(other.onlyAlternate, (e) => e.path)}`,
      );
    }
  }
  return lines.join('\n');
}

export function formatProbeReport(report) {
  const lines = [];
  lines.push('OfficeCLI DOCX 兼容探测（固定输入只读；每个操作使用独立暂存副本）');
  lines.push(`固定输入未修改: ${report.fixedInputsUnchanged ? '是' : '否'}`);
  for (const binary of report.binaries) {
    lines.push('');
    lines.push(`[${binary.label}] ${binary.env ?? 'binary'}=${binary.path}`);
    if (binary.version) lines.push(`  version: ${binary.version}`);
    if (binary.error) lines.push(`  错误: ${binary.error}`);
    for (const fixture of Object.values(binary.fixtures)) {
      lines.push(`  ${fixture.name}`);
      for (const op of Object.values(fixture.ops)) {
        if (!op.ok) {
          lines.push(`    ${op.name}: 失败 - ${op.error}`);
          continue;
        }
        const c = op.counts;
        lines.push(
          `    ${op.name}: diffs=${op.differenceCount} 字节变化=${op.bytesChanged ? '是' : '否'} | ` +
            `文本=${c.text} 方向丢失=${c.directionLost} 方向改写=${c.directionChanged} 缩进=${c.indent} ` +
            `对齐=${c.jc} 制表位=${c.tabs} 结构=${c.structure} 样式=${c.style} 其他=${c.other}`,
        );
        const categoryLabels = {
          text: '文本',
          directionLost: '方向丢失',
          directionChanged: '方向改写',
          indent: '缩进',
          jc: '对齐',
          tabs: '制表位',
          structure: '结构',
          style: '样式',
        };
        for (const [category, label] of Object.entries(categoryLabels)) {
          const entries = op.categories[category];
          if (entries.length === 0) continue;
          const shown = entries.slice(0, 3).map(formatDifference).join('; ');
          const more = entries.length > 3 ? `; …（另有 ${entries.length - 3} 项）` : '';
          lines.push(`      ${label}: ${shown}${more}`);
        }
      }
    }
  }
  lines.push('');
  lines.push(formatComparison(report.comparison));
  return lines.join('\n');
}

const USAGE = `用法：OFFICECLI_BIN=<path> [OFFICECLI_ALT_BIN=<path>] node test/integration/compat-probe.mjs [--json] [--help]

  对 test/fixtures/compat/ 下的四份固定 DOCX 逐个执行 6 个原生最小改动，报告：
    - 使用的 OFFICECLI_BIN 与可选 OFFICECLI_ALT_BIN 的路径和版本
    - 每个 (binary, fixture, op) 的语义差异、方向丢失/改写、缩进、对齐、制表位等变化
    - 固定输入是否始终未被修改
  --json  输出完整机器可读报告（包含全部差异项）
  默认不修改固定样本；每个操作在独立临时副本上运行，副本结束即清理。
  探测到原生改写数据时仍退出 0；缺少二进制、样本校验失败或原生执行失败时退出 1。
`;

export async function main(argv = process.argv.slice(2)) {
  if (argv.includes('--help') || argv.includes('-h')) {
    process.stdout.write(USAGE);
    return 0;
  }
  const unknown = argv.filter((arg) => arg !== '--json');
  if (unknown.length > 0) {
    process.stderr.write(`未知参数：${unknown.join(' ')}\n${USAGE}`);
    return 1;
  }
  const json = argv.includes('--json');
  try {
    const report = await runProbe();
    if (json) process.stdout.write(`${JSON.stringify(report, null, 2)}\n`);
    else process.stdout.write(`${formatProbeReport(report)}\n`);
    return report.ok ? 0 : 1;
  } catch (error) {
    process.stderr.write(
      `compat-probe 失败：${error instanceof Error ? error.message : String(error)}\n`,
    );
    return 1;
  }
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  main().then(
    (code) => {
      process.exitCode = code;
    },
    (error) => {
      process.stderr.write(
        `compat-probe 失败：${error instanceof Error ? error.message : String(error)}\n`,
      );
      process.exitCode = 1;
    },
  );
}
