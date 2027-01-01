#!/usr/bin/env node
/**
 * T23 真实文档冒烟（npm run smoke:office）：
 *
 * - 由环境变量 OFFICECLI_BIN 指定主测试二进制（基线 1.0.166）；可选 OFFICECLI_ALT_BIN 指定目标最新版，两次运行后输出差异。
 * - 环境未就绪（缺二进制/缺编译产物）时明确列出原因并退出 1，不以空跑通过。
 * - 使用 test/fixtures/documents 中固定的 DOCX/PPTX/XLSX 样本（由生成脚本显式用 OFFICECLI_BIN 生成），
 *   先按 manifest.json 核验并独占复制到工作目录，再用共享核心 createTools 全链路打开、读取、编辑、
 *   检查点、预览、交付、关闭，核对：
 *   OMML 与无损判定、修改后回读、validate、原件哈希、预览缓存与写锁释放。
 * - 不依赖 DSH 宿主；不修改用户真实文档，全部产物位于临时目录并在结束时清理。
 */
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { access, mkdir, mkdtemp, readdir, readFile, rm, stat } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  DOCUMENT_FIXTURES,
  documentFixtureProblems,
  readDocumentManifest,
  stageDocumentFixture,
} from '../fixtures/documents.mjs';
import { commitLockPath } from '../../lib/src/core/replace.js';
import { createRuntime } from '../../lib/src/core/runtime.js';
import { createTasks } from '../../lib/src/core/tasks.js';
import { createTools } from '../../lib/src/core/tools.js';
import { verifyFormulas } from './formulas.mjs';
import { verifyNativeOmml } from './native-omml.mjs';
import { verifyStyleInheritance } from './style-inheritance.mjs';
import { verifyStyleManagement } from './style-management.mjs';
import { verifyChineseStyles } from './chinese-styles.mjs';
import { verifyThemeStyles } from './theme-styles.mjs';
import { checkParagraphStyles } from '../fixtures/paragraph-styles.mjs';
import { verifyTextStyles } from './text-styles.mjs';
import { verifyFormatStyles } from './format-styles.mjs';

const PROJECT_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const OMML_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const PNG_SIGNATURE = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const PREVIEW_BACKENDS = ['word-com', 'libreoffice', 'html'];
const TOTAL_EQUATIONS = 24; // 固定样本 smoke-formulas.docx：22 条 LaTeX 公式 + 2 条原生复杂 OMML

function out(line) {
  process.stdout.write(`${line}\n`);
}

function errLine(line) {
  process.stderr.write(`${line}\n`);
}

function check(condition, message) {
  if (!condition) throw new Error(message);
}

function sha256(data) {
  return createHash('sha256').update(data).digest('hex');
}

async function sha256File(file) {
  return sha256(await readFile(file));
}

async function exists(file) {
  try {
    await access(file);
    return true;
  } catch {
    return false;
  }
}

function canonicalLatex(value) {
  return String(value ?? '')
    .replace(/\s+/g, '')
    .replace(/[{}]/g, '');
}

function parsePng(buffer, label) {
  if (buffer.length < 33 || !buffer.subarray(0, 8).equals(PNG_SIGNATURE)) {
    throw new Error(`${label} 不是合法 PNG（签名不符）`);
  }
  const width = buffer.readUInt32BE(16);
  const height = buffer.readUInt32BE(20);
  if (width <= 0 || height <= 0) throw new Error(`${label} PNG 尺寸非法：${width}x${height}`);
  return { width, height };
}

async function countFiles(dir) {
  let entries;
  try {
    entries = await readdir(dir, { withFileTypes: true });
  } catch {
    return 0;
  }
  let total = 0;
  for (const entry of entries) {
    if (entry.isDirectory()) total += await countFiles(path.join(dir, entry.name));
    else if (entry.isFile()) total += 1;
  }
  return total;
}

async function prerequisiteProblems(env) {
  const problems = [];
  const rawBin = env.OFFICECLI_BIN?.trim();
  if (!rawBin) {
    problems.push(
      '缺少环境变量 OFFICECLI_BIN：请指向待验证的原生 officecli 二进制（基线可用受管运行时 <home>/runtime/1.0.166/officecli.exe）',
    );
  } else {
    const abs = path.resolve(rawBin);
    try {
      const info = await stat(abs);
      if (!info.isFile()) problems.push(`OFFICECLI_BIN 不是常规文件：${abs}`);
    } catch {
      problems.push(`OFFICECLI_BIN 指向的文件不存在：${abs}`);
    }
  }
  const rawAlt = env.OFFICECLI_ALT_BIN?.trim();
  if (rawAlt) {
    const abs = path.resolve(rawAlt);
    try {
      const info = await stat(abs);
      if (!info.isFile()) problems.push(`OFFICECLI_ALT_BIN 不是常规文件：${abs}`);
    } catch {
      problems.push(`OFFICECLI_ALT_BIN 指向的文件不存在：${abs}`);
    }
  }
  problems.push(
    ...(await documentFixtureProblems([
      DOCUMENT_FIXTURES.docx,
      DOCUMENT_FIXTURES.pptx,
      DOCUMENT_FIXTURES.xlsx,
      DOCUMENT_FIXTURES.chinese,
      DOCUMENT_FIXTURES.complex,
      DOCUMENT_FIXTURES.styles,
      DOCUMENT_FIXTURES.inheritance,
      DOCUMENT_FIXTURES.themeStyles,
    ])),
  );
  for (const rel of [
    'lib/src/core/runtime.js',
    'lib/src/core/tasks.js',
    'lib/src/core/tools.js',
    'lib/src/core/replace.js',
  ]) {
    try {
      const info = await stat(path.join(PROJECT_ROOT, rel));
      if (!info.isFile()) problems.push(`缺少编译产物：${rel}（请先运行 npm run build）`);
    } catch {
      problems.push(`缺少编译产物：${rel}（请先运行 npm run build）`);
    }
  }
  return problems;
}

function createCliRunner(binPath, cliEnv) {
  return function runCli(args, timeout = 120000) {
    const result = spawnSync(binPath, args, {
      encoding: 'utf8',
      env: cliEnv,
      timeout,
      windowsHide: true,
      maxBuffer: 32 * 1024 * 1024,
    });
    if (result.error) {
      throw new Error(
        `执行 officecli 失败（${args.slice(0, 4).join(' ')}）：${result.error.message}`,
      );
    }
    const stdout = result.stdout ?? '';
    const stderr = result.stderr ?? '';
    let parsed;
    if (stdout.trim() !== '') {
      try {
        parsed = JSON.parse(stdout);
      } catch {
        parsed = undefined;
      }
    }
    if (result.status !== 0) {
      const detail =
        parsed?.error?.error ??
        parsed?.error?.message ??
        (result.status === 2 ? `警告信封：${stdout.slice(0, 300)}` : stderr || stdout);
      throw new Error(
        `officecli ${args.slice(0, 4).join(' ')} 退出码 ${String(result.status)}：${String(detail).slice(0, 600)}`,
      );
    }
    if (parsed === undefined) {
      throw new Error(
        `officecli ${args.slice(0, 3).join(' ')} 未输出 JSON：${stdout.slice(0, 300)}`,
      );
    }
    if (parsed.success === false) {
      const detail = parsed.error?.error ?? parsed.error?.message ?? stdout.slice(0, 500);
      throw new Error(`officecli ${args.slice(0, 3).join(' ')} 返回失败：${String(detail)}`);
    }
    return parsed.data ?? parsed;
  };
}

function validateErrors(validation, label) {
  const errors = validation?.errors;
  if (!Array.isArray(errors))
    throw new Error(
      `${label} validate 结果缺少 errors 数组：${JSON.stringify(validation).slice(0, 300)}`,
    );
  return errors.length;
}

async function runVersion(versionRoot, binPath, label, env, cliEnv, manifest) {
  const workDir = path.join(versionRoot, 'work');
  const homeDir = path.join(versionRoot, 'home');
  await mkdir(workDir, { recursive: true });
  await mkdir(homeDir, { recursive: true });

  const baseRuntime = createRuntime(path.join(homeDir, 'runtime-data'), {
    env: cliEnv,
    platform: process.platform,
    arch: process.arch,
  });
  const binary = await baseRuntime.resolve('mcp', binPath);
  const runCli = createCliRunner(binary.path, cliEnv);
  async function stageValidatedFixture(name) {
    const staged = await stageDocumentFixture(name, workDir, manifest);
    const validation = runCli(['validate', staged.path, '--json']);
    check((await sha256File(staged.path)) === staged.sha256, `validate 修改了输入：${name}`);
    const errors = validateErrors(validation, name);
    check(errors === 0, `${name} 初始校验有 ${errors} 个错误`);
    return { ...staged, validateErrors: errors };
  }

  const previewDeps = { env: cliEnv, platform: process.platform, officeCliPath: binary.path };
  const pythonOverride = env.OFFICECLI_PYTHON?.trim();
  if (pythonOverride) previewDeps.pythonPath = path.resolve(pythonOverride);
  const toolPath = {};
  const pdftoppmOverride = env.OFFICECLI_PDFTOPPM?.trim();
  if (pdftoppmOverride) toolPath.pdftoppm = path.resolve(pdftoppmOverride);
  const sofficeOverride = env.OFFICECLI_SOFFICE?.trim();
  if (sofficeOverride) toolPath.soffice = path.resolve(sofficeOverride);
  if (Object.keys(toolPath).length > 0) previewDeps.toolPath = toolPath;

  const runtime = {
    home: baseRuntime.home,
    async resolve() {
      return binary;
    },
    async status() {
      return {
        settings: {
          runtimeVersion: binary.version,
          cleanupMode: 'auto',
          previewBackend: 'auto',
          binarySource: '',
        },
        installed: [],
        effective: binary,
        source: 'smoke:OFFICECLI_BIN',
        progress: null,
        lastCheck: null,
        guide: `冒烟使用显式二进制：OfficeCLI ${binary.version}`,
      };
    },
    async configure() {
      throw new Error('smoke:office 不修改运行时配置');
    },
  };
  const ctx = {
    sessionId: `smoke-office-${label}`,
    cwd: workDir,
    entry: 'mcp',
    home: homeDir,
    runtime,
    authorize: async () => {},
    approveReplace: async () => false,
    now: () => new Date(),
    platform: process.platform,
  };
  const tasks = createTasks();
  const specs = createTools(tasks, { preview: previewDeps });
  const toolMap = new Map(specs.map((spec) => [spec.name, spec]));
  async function call(name, args) {
    const spec = toolMap.get(name);
    if (!spec) throw new Error(`未注册工具：${name}`);
    return await spec.execute(ctx, args);
  }

  // 原生格式（PPTX/XLSX）工具级验收：编辑→交付→关闭→重开交付件回读→清理，核对原件与交付哈希。
  async function verifyNativeEdit(options) {
    const { format, label, sourcePath, sourceHash, fileName, editPath, editProps, expectedText } =
      options;
    const opened = await call('officecli_open', { path: sourcePath, mode: 'edit' });
    const editTask = opened.data.taskId;
    check(opened.data.format === format, `${label} 编辑 open format 异常：${opened.data.format}`);
    check(opened.data.mode === 'edit', `${label} 编辑 open mode 异常：${opened.data.mode}`);
    check(opened.data.sourceSha256 === sourceHash, `${label} 编辑 open sourceSha256 不一致`);
    const workspace = opened.data.workspaceDir;
    check(
      typeof workspace === 'string' && path.basename(workspace).startsWith('dsh-'),
      `${label} 编辑任务未创建受管工作目录：${String(workspace)}`,
    );
    check(path.dirname(workspace) === workDir, `${label} 编辑工作目录未位于源文件同级`);

    const edited = await call('officecli_edit', {
      task: editTask,
      operations: [
        { op: 'set', path: editPath, props: options.styleProps },
        { op: 'set', path: editPath, props: editProps },
      ],
    });
    check(edited.data.exitCode === 0, `${label} 编辑返回退出码 ${String(edited.data.exitCode)}`);

    const delivered = (await call('officecli_deliver', { task: editTask, fileName })).data;
    check(typeof delivered.path === 'string', `${label} 交付未返回路径`);
    check(
      path.dirname(delivered.path) === workDir,
      `${label} 交付路径不在源目录：${delivered.path}`,
    );
    check(
      delivered.size === (await stat(delivered.path)).size,
      `${label} 交付大小与实际文件不一致`,
    );
    const deliveredHash = await sha256File(delivered.path);
    check(delivered.sha256 === deliveredHash, `${label} 交付哈希与实际文件不一致`);
    check(deliveredHash !== sourceHash, `${label} 编辑后交付文件哈希与原件相同，修改未生效`);
    await verifyFormatStyles(format, sourcePath, delivered.path);
    check(
      Array.isArray(delivered.validationWarnings) && delivered.validationWarnings.length === 0,
      `${label} 交付 validationWarnings 非空：${JSON.stringify(delivered.validationWarnings)}`,
    );
    check((await sha256File(sourcePath)) === sourceHash, `${label} 交付后原始源文件哈希发生变化`);
    check(
      !(await exists(path.join(workspace, '.internal', 'write-lock.json'))),
      `${label} 交付后残留 write-lock.json`,
    );
    check(!(await exists(commitLockPath(ctx.home, sourcePath))), `${label} 交付后残留替换事务锁`);

    const closed = await call('officecli_close', { task: editTask });
    check(
      closed.data.retained === false,
      `${label} 编辑关闭未清理工作目录：${JSON.stringify(closed.data)}`,
    );
    check(!(await exists(workspace)), `${label} 编辑关闭后工作目录仍存在`);
    check(
      (await sha256File(sourcePath)) === sourceHash,
      `${label} 编辑关闭后原始源文件哈希发生变化`,
    );
    check(
      !(await exists(commitLockPath(ctx.home, sourcePath))),
      `${label} 编辑关闭后残留替换事务锁`,
    );

    const readOpen = await call('officecli_open', { path: delivered.path, mode: 'read' });
    const readTask = readOpen.data.taskId;
    check(
      readOpen.data.format === format,
      `${label} 交付件重开 format 异常：${readOpen.data.format}`,
    );
    check(readOpen.data.mode === 'read', `${label} 交付件重开 mode 异常：${readOpen.data.mode}`);
    check(
      readOpen.data.sourceSha256 === delivered.sha256,
      `${label} 交付件重开 sourceSha256 与交付哈希不一致`,
    );
    check(readOpen.data.workspaceDir === null, `${label} 交付件只读重开不应创建工作目录`);
    const readback = await call('officecli_read', {
      task: readTask,
      scope: 'node',
      path: editPath,
    });
    const result = readback.data.node?.results?.[0];
    check(
      result?.text === expectedText,
      `${label} 交付件回读未包含写入的新值：实际 ${JSON.stringify(result?.text)}`,
    );
    const reclosed = await call('officecli_close', { task: readTask });
    check(
      reclosed.data.retained === false,
      `${label} 交付件只读关闭异常：${JSON.stringify(reclosed.data)}`,
    );
    check((await sha256File(delivered.path)) === delivered.sha256, `${label} 交付件读取后哈希变化`);
    check(
      (await sha256File(sourcePath)) === sourceHash,
      `${label} 重开回读后原始源文件哈希发生变化`,
    );

    return {
      path: editPath,
      delivered: {
        fileName: path.basename(delivered.path),
        bytes: delivered.size,
        sha256: delivered.sha256,
        validationWarnings: delivered.validationWarnings.length,
        readback: result?.text,
      },
      sourceUnchanged: true,
      locksReleased: true,
      workspaceCleaned: true,
    };
  }

  const summary = {
    label,
    binPath: binary.path,
    version: binary.version,
    asset: binary.asset,
    node: process.version,
    platform: `${process.platform}/${process.arch}`,
    docx: {},
    pptx: {},
    xlsx: {},
  };

  try {
    await verifyTextStyles(call, await stageValidatedFixture(DOCUMENT_FIXTURES.styles));
    await verifyStyleInheritance(call, await stageValidatedFixture(DOCUMENT_FIXTURES.inheritance));
    await verifyThemeStyles(call, await stageValidatedFixture(DOCUMENT_FIXTURES.themeStyles));
    const paragraphInput = await stageValidatedFixture(DOCUMENT_FIXTURES.paragraphStyles);
    const { taskId: task } = (
      await call('officecli_open', { path: paragraphInput.path, mode: 'read' })
    ).data;
    try {
      await checkParagraphStyles(
        async (args) => (await call('officecli_read', { task, ...args })).data,
      );
      const { results } = (
        await call('officecli_read', {
          task,
          scope: 'query',
          selector: 'paragraph',
          paragraphDetail: 'effective',
        })
      ).data;
      check(results.length === 7, '段落样式样本应查询到七个段落');
      for (const [i, level] of [0, undefined, 1, 9, 0, 2, undefined].entries()) {
        const hit = results.find((item) => item.path === `/body/p[${i + 1}]`);
        check(
          hit?.paragraphFormat?.effective?.outlineLevel === level &&
            hit?.paragraphFormat &&
            hit.headingLevel === (level === undefined || level === 9 ? undefined : level + 1),
          `第 ${i + 1} 段的查询标题或大纲级别与段落定义不一致`,
        );
      }
    } finally {
      await call('officecli_close', { task });
    }
    check(
      (await sha256File(paragraphInput.path)) === paragraphInput.sha256,
      '段落样式输入哈希变化',
    );
    out('Word 段落样式：目录、段落来源、标题继承与正文覆盖通过');
    await verifyStyleManagement(call, paragraphInput);
    await verifyChineseStyles(call, await stageValidatedFixture(DOCUMENT_FIXTURES.chineseStyles));
    const chinese = await verifyFormulas(
      call,
      await stageValidatedFixture(DOCUMENT_FIXTURES.chinese),
      'CN',
      binary.version,
    );
    const complexInput = await stageValidatedFixture(DOCUMENT_FIXTURES.complex);
    const complex = await verifyFormulas(call, complexInput, 'LOSS', binary.version);
    // 上一个任务已关闭并复核原件摘要；原生编辑从同一输入创建独立草稿。
    await verifyNativeOmml(call, complexInput);
    summary.formulas = { ...chinese, ...complex };
    /* ------------------------------ DOCX ------------------------------ */
    const docxBuilt = await stageValidatedFixture(DOCUMENT_FIXTURES.docx);
    const { path: docxPath, sha256: docxHash } = docxBuilt;
    const opened = await call('officecli_open', { path: docxPath, mode: 'edit' });
    const taskId = opened.data.taskId;
    const workspaceDir = opened.data.workspaceDir;
    check(opened.data.format === 'docx', `DOCX open format 异常：${opened.data.format}`);
    check(opened.data.mode === 'edit', `DOCX open mode 异常：${opened.data.mode}`);
    check(opened.data.sourceSha256 === docxHash, 'DOCX open sourceSha256 与源文件哈希不一致');
    check(typeof taskId === 'string' && taskId.length > 0, 'DOCX open 未返回 taskId');
    check(
      typeof workspaceDir === 'string' && path.basename(workspaceDir).startsWith('dsh-'),
      `DOCX 编辑任务未创建受管工作目录：${String(workspaceDir)}`,
    );
    check(path.dirname(workspaceDir) === workDir, 'DOCX 工作目录未位于源文件同级');
    check(
      opened.data.overview?.equationCount === TOTAL_EQUATIONS,
      `DOCX 概览公式计数应为 ${TOTAL_EQUATIONS}，实际 ${String(opened.data.overview?.equationCount)}`,
    );
    const listed = await call('officecli_list', {});
    check(
      Array.isArray(listed.data.tasks) &&
        listed.data.tasks.some((task) => task.taskId === taskId && task.mode === 'edit'),
      'officecli_list 未列出当前编辑任务',
    );

    const draftPath = path.join(workspaceDir, 'draft', 'smoke-formulas.docx');

    // 公式：OMML 存在性、无损/有损双态字段完整性与计数。
    const eqRes = await call('officecli_read', {
      task: taskId,
      scope: 'equations',
      limit: 100,
      includeOmml: true,
    });
    check(
      eqRes.data.totalEquations === TOTAL_EQUATIONS,
      `公式总数应为 ${TOTAL_EQUATIONS}，实际 ${eqRes.data.totalEquations}`,
    );
    const equations = eqRes.data.equations;
    check(
      Array.isArray(equations) && equations.length === TOTAL_EQUATIONS,
      'equations 返回条数与总数不符',
    );
    for (const eq of equations) {
      check(
        typeof eq.path === 'string' && eq.path.startsWith('/body/'),
        `公式路径异常：${JSON.stringify(eq.path)}`,
      );
      check(
        typeof eq.omml === 'string' && eq.omml.includes('<m:oMath'),
        `公式 ${eq.path} 缺少合法 OMML：${String(eq.omml).slice(0, 80)}`,
      );
      if (eq.lossless === true) {
        check(
          typeof eq.latex === 'string' && eq.latex.trim() !== '',
          `无损公式 ${eq.path} 缺少 latex`,
        );
        check(
          eq.lossyReasons === undefined ||
            (Array.isArray(eq.lossyReasons) && eq.lossyReasons.length === 0),
          `无损公式 ${eq.path} 不应带 lossyReasons`,
        );
      } else if (eq.lossless === false) {
        check(
          Array.isArray(eq.lossyReasons) && eq.lossyReasons.length > 0,
          `有损公式 ${eq.path} 缺少 lossyReasons`,
        );
        check(
          typeof eq.previewNote === 'string' && eq.previewNote.includes('omml'),
          `有损公式 ${eq.path} 缺少以 omml 为准的提示`,
        );
        check(
          typeof eq.omml === 'string' && eq.omml.length > 0,
          `有损公式 ${eq.path} 缺少原始 OMML`,
        );
      } else {
        throw new Error(`公式 ${eq.path} lossless 字段不是布尔值：${JSON.stringify(eq.lossless)}`);
      }
    }
    const losslessEquations = equations.filter((eq) => eq.lossless === true);
    const lossyEquations = equations.filter((eq) => eq.lossless === false);
    check(
      losslessEquations.length >= 20,
      `无损判定数量过低：${losslessEquations.length}/${TOTAL_EQUATIONS}（剩余公式应可在 OMML 模式处理）`,
    );

    // 混排 content 与原生 query：批注/图片存在且行内公式以标记形式出现在 annotatedPreview。
    const contentRes = await call('officecli_read', {
      task: taskId,
      scope: 'content',
      start: 1,
      limit: 100,
    });
    check(
      Array.isArray(contentRes.data.blocks) && contentRes.data.blocks.length > 0,
      'DOCX content 未返回块',
    );
    const markerCount = JSON.stringify(contentRes.data.blocks).match(/<<eq:/g)?.length ?? 0;
    check(markerCount >= 1, 'DOCX content 的 annotatedPreview 未包含公式标记');

    // compact 代表断言：先广读定位；公式仅占位/路径/短预览/lossless，不含 OMML 或 segments。
    const compactRes = await call('officecli_read', {
      task: taskId,
      scope: 'content',
      view: 'compact',
      limit: 100,
    });
    check(
      compactRes.data.view === 'compact' &&
        compactRes.data.totalBlocks === contentRes.data.totalBlocks,
      'compact content 的分页元数据与 structured 不一致',
    );
    const compactText = JSON.stringify(compactRes.data.blocks);
    check(
      !compactText.includes('"segments"') &&
        !compactText.includes('"annotatedPreview"') &&
        !compactText.includes('"omml"') &&
        !compactText.includes('"lossyReasons"') &&
        !compactText.includes('"previewNote"') &&
        !compactText.includes('<m:oMath'),
      'compact content 重复了 segments/annotatedPreview、透传诊断或输出完整 OMML',
    );
    check(/\[eq:\/body\//.test(compactText), 'compact content 未包含公式占位符');
    const compactEqHints = [];
    const collectEqHints = (blocks) => {
      for (const block of blocks) {
        if (block.type === 'table') collectEqHints(block.children);
        else
          for (const hint of block.objectHints ?? [])
            if (hint.type === 'equation') compactEqHints.push(hint);
      }
    };
    collectEqHints(compactRes.data.blocks);
    check(
      compactEqHints.length >= 1 &&
        compactEqHints.every(
          (hint) =>
            typeof hint.path === 'string' &&
            typeof hint.lossless === 'boolean' &&
            hint.writeBack === false &&
            !('lossyReasons' in hint) &&
            !('previewNote' in hint) &&
            !('omml' in hint),
        ),
      'compact 公式提示缺少路径/lossless、透传诊断或未标记不可写回',
    );
    check(
      compactEqHints.some((hint) => hint.lossless === true && typeof hint.preview === 'string'),
      'compact 无损公式缺少短预览',
    );
    check(
      compactEqHints.some(
        (hint) => hint.lossless === false && hint.approximate === true && hint.writeBack === false,
      ),
      'compact 有损公式未明确标记近似且不可写回',
    );
    const commentQuery = await call('officecli_read', {
      task: taskId,
      scope: 'query',
      selector: 'comment',
    });
    check(
      commentQuery.data.matches >= 1 &&
        JSON.stringify(commentQuery.data.results).includes('这是一条批注'),
      'DOCX query comment 未命中批注',
    );
    const pictureQuery = await call('officecli_read', {
      task: taskId,
      scope: 'query',
      selector: 'picture',
    });
    check(
      pictureQuery.data.matches >= 1 &&
        JSON.stringify(pictureQuery.data.results).includes('测试图片'),
      'DOCX query picture 未命中图片',
    );

    // 修改：行内无损公式改 LaTeX，回读必须仍无损且其余公式保持一致。
    const target = losslessEquations.find((eq) => eq.mode === 'inline');
    check(target !== undefined, '未找到可用于修改验证的行内无损公式');
    const editedLatex = await call('officecli_edit', {
      task: taskId,
      operations: [{ op: 'set_equation', path: target.path, latex: 'x^2+y^2=z^2' }],
    });
    check(
      editedLatex.data.exitCode === 0,
      `set_equation latex 返回退出码 ${String(editedLatex.data.exitCode)}`,
    );
    const afterLatex = await call('officecli_read', {
      task: taskId,
      scope: 'equations',
      limit: 100,
      includeOmml: true,
    });
    check(afterLatex.data.totalEquations === TOTAL_EQUATIONS, 'LaTeX 修改后公式总数发生变化');
    const editedEq = afterLatex.data.equations.find((eq) => eq.path === target.path);
    check(editedEq !== undefined, 'LaTeX 修改后未找到目标公式');
    check(
      editedEq.lossless === true,
      `LaTeX 修改回读应无损：${JSON.stringify(editedEq).slice(0, 300)}`,
    );
    check(
      canonicalLatex(editedEq.latex) === 'x^2+y^2=z^2',
      `LaTeX 修改回读内容不符：${String(editedEq.latex)}`,
    );
    const beforeByPath = new Map(equations.map((eq) => [eq.path, eq]));
    for (const eq of afterLatex.data.equations) {
      if (eq.path === target.path) continue;
      const before = beforeByPath.get(eq.path);
      check(before !== undefined, `LaTeX 修改后出现未知公式路径：${eq.path}`);
      check(eq.lossless === before.lossless, `未修改公式 ${eq.path} 的无损判定发生变化`);
      if (before.lossless === true) {
        check(
          canonicalLatex(eq.latex) === canonicalLatex(before.latex),
          `未修改公式 ${eq.path} 的 LaTeX 内容发生变化`,
        );
      } else {
        check(
          JSON.stringify(eq.lossyReasons) === JSON.stringify(before.lossyReasons),
          `未修改有损公式 ${eq.path} 的原因发生变化`,
        );
      }
    }

    // 有损公式保护：默认拒绝 LaTeX 静默覆盖（且草稿保持不变），显式 OMML 覆盖成功并可正确回读。
    const lossyTarget = lossyEquations.find((eq) => eq.mode === 'inline') ?? lossyEquations[0];
    check(lossyTarget !== undefined, '未找到有损公式用于覆盖保护验证');
    const draftHashBeforeReject = await sha256File(draftPath);
    let rejectedError = null;
    try {
      await call('officecli_edit', {
        task: taskId,
        operations: [{ op: 'set_equation', path: lossyTarget.path, latex: 'q=1' }],
      });
    } catch (err) {
      rejectedError = err;
    }
    check(rejectedError !== null, '有损公式的 LaTeX 覆盖应被默认拒绝');
    check(
      rejectedError.code === 'lossy-overwrite',
      `有损公式拒绝错误码应为 lossy-overwrite，实际 ${String(rejectedError.code)}：${rejectedError.message}`,
    );
    check(
      /拒绝静默覆盖有损公式/.test(rejectedError.message) &&
        /allowLossyOverwrite/.test(rejectedError.message),
      `有损覆盖拒绝消息缺少保护说明：${rejectedError.message.slice(0, 300)}`,
    );
    check((await sha256File(draftPath)) === draftHashBeforeReject, '被拒绝的有损覆盖仍改动了草稿');
    const replacementOmml = `<m:oMath xmlns:m="${OMML_NS}"><m:r><m:t>w=7</m:t></m:r></m:oMath>`;
    const editedOmml = await call('officecli_edit', {
      task: taskId,
      operations: [{ op: 'set_equation', path: lossyTarget.path, omml: replacementOmml }],
    });
    check(
      editedOmml.data.exitCode === 0,
      `set_equation omml 返回退出码 ${String(editedOmml.data.exitCode)}`,
    );
    const afterOmml = await call('officecli_read', {
      task: taskId,
      scope: 'equations',
      limit: 100,
      includeOmml: true,
    });
    check(afterOmml.data.totalEquations === TOTAL_EQUATIONS, 'OMML 修改后公式总数发生变化');
    const rewritten = afterOmml.data.equations.find((eq) => eq.path === lossyTarget.path);
    check(rewritten !== undefined, 'OMML 修改后未找到目标公式');
    check(
      rewritten.lossless === true,
      `OMML 覆盖回读应无损：${JSON.stringify(rewritten).slice(0, 300)}`,
    );
    check(
      canonicalLatex(rewritten.latex) === 'w=7',
      `OMML 覆盖回读 LaTeX 不符：${String(rewritten.latex)}`,
    );
    check(
      rewritten.omml.includes('<m:t>w=7</m:t>') || rewritten.omml.includes('w=7'),
      'OMML 覆盖回读的 OMML 未包含写入文本',
    );

    // validate：工具受控 exec 通道。
    const validateRes = await call('officecli_exec', { task: taskId, verb: 'validate' });
    check(
      validateRes.data.exitCode === 0,
      `officecli_exec validate 返回退出码 ${String(validateRes.data.exitCode)}`,
    );
    const toolValidateErrors = validateErrors(validateRes.data.data, 'DOCX 编辑后');
    check(toolValidateErrors === 0, `DOCX 编辑后 validate 仍有 ${toolValidateErrors} 个错误`);
    const writeLockFile = path.join(workspaceDir, '.internal', 'write-lock.json');
    check(!(await exists(writeLockFile)), 'DOCX 写入后残留 write-lock.json');

    // 检查点。
    const checkpointRes = await call('officecli_checkpoint', {
      task: taskId,
      action: 'create',
      note: 'smoke-office',
    });
    check(
      Array.isArray(checkpointRes.data.checkpoints) && checkpointRes.data.checkpoints.length === 1,
      `checkpoint create 应返回 1 个检查点：${JSON.stringify(checkpointRes.data).slice(0, 200)}`,
    );
    const checkpointFiles = await countFiles(path.join(workspaceDir, 'checkpoints'));
    check(checkpointFiles === 1, `检查点目录应恰好 1 个文件，实际 ${checkpointFiles}`);

    // 预览：真实后端出图、元数据一致、缓存落在任务 .internal/preview-cache。
    const previewRes = await call('officecli_preview', { task: taskId, pages: '1' });
    const previewMeta = previewRes.data;
    check(
      PREVIEW_BACKENDS.includes(previewMeta.backend),
      `预览后端异常：${String(previewMeta.backend)}`,
    );
    check(
      Array.isArray(previewMeta.images) && previewMeta.images.length === 1,
      '预览元数据 images 应为 1 项',
    );
    check(
      Array.isArray(previewRes.images) && previewRes.images.length === 1,
      '预览未返回 1 张图片',
    );
    check(
      JSON.stringify(previewMeta.renderedPages) === JSON.stringify([1]),
      `预览页号应为 [1]，实际 ${JSON.stringify(previewMeta.renderedPages)}`,
    );
    const previewImage = previewRes.images[0];
    check(previewImage.mimeType === 'image/png', '预览图片 mimeType 非 image/png');
    check(Buffer.isBuffer(previewImage.data) && previewImage.data.length > 0, '预览图片数据为空');
    const previewSize = parsePng(previewImage.data, 'DOCX 预览图');
    check(
      previewSize.width === previewImage.width && previewSize.height === previewImage.height,
      `预览 PNG 尺寸 ${previewSize.width}x${previewSize.height} 与描述 ${previewImage.width}x${previewImage.height} 不一致`,
    );
    check(
      previewMeta.images[0].width === previewImage.width &&
        previewMeta.images[0].height === previewImage.height,
      '预览元数据尺寸与图片描述不一致',
    );
    const cacheFiles = await countFiles(path.join(workspaceDir, '.internal', 'preview-cache'));
    check(cacheFiles > 0, '预览后 .internal/preview-cache 为空');

    // 交付：独占另存到源目录、哈希一致、原件不变。
    const deliverRes = await call('officecli_deliver', {
      task: taskId,
      fileName: 'smoke-edited.docx',
    });
    const delivery = deliverRes.data;
    check(typeof delivery.path === 'string', 'deliver 未返回路径');
    check(path.dirname(delivery.path) === workDir, `交付路径不在源目录：${delivery.path}`);
    const deliveredInfo = await stat(delivery.path);
    check(delivery.size === deliveredInfo.size, 'deliver 返回大小与实际文件不一致');
    const deliveredHash = await sha256File(delivery.path);
    check(delivery.sha256 === deliveredHash, 'deliver 返回哈希与实际文件不一致');
    check(deliveredHash !== docxHash, '编辑后交付文件哈希与原件相同，修改未生效');
    check(
      Array.isArray(delivery.validationWarnings) && delivery.validationWarnings.length === 0,
      `deliver validationWarnings 非空：${JSON.stringify(delivery.validationWarnings)}`,
    );
    check((await sha256File(docxPath)) === docxHash, '交付后原始源文件哈希发生变化');
    check(!(await exists(writeLockFile)), '交付后残留 write-lock.json');
    check(!(await exists(commitLockPath(ctx.home, docxPath))), '交付后残留替换事务锁');

    // 关闭：已验证交付后自动清理工作目录（含缓存与检查点）。
    const closeRes = await call('officecli_close', { task: taskId });
    check(
      closeRes.data.retained === false,
      `DOCX 关闭未清理工作目录：${JSON.stringify(closeRes.data)}`,
    );
    check(!(await exists(workspaceDir)), 'DOCX 关闭后工作目录仍存在');
    check((await sha256File(docxPath)) === docxHash, 'DOCX 关闭后原始源文件哈希发生变化');
    check(!(await exists(commitLockPath(ctx.home, docxPath))), 'DOCX 关闭后残留替换事务锁');

    summary.docx = {
      builtValidateErrors: docxBuilt.validateErrors,
      totalEquations: TOTAL_EQUATIONS,
      lossless: losslessEquations.length,
      lossy: lossyEquations.length,
      lossyDetails: lossyEquations.map((eq) => ({
        path: eq.path,
        reasons: eq.lossyReasons,
        preview: eq.latexPreview ?? '',
      })),
      markerCount,
      editedPath: target.path,
      editedLatex: editedEq.latex,
      rejectCode: rejectedError.code,
      ommlOverwritePath: lossyTarget.path,
      ommlOverwriteLatex: rewritten.latex,
      validateErrors: toolValidateErrors,
      checkpointFiles,
      preview: {
        backend: previewMeta.backend,
        fidelity: previewMeta.fidelity,
        totalPages: previewMeta.totalPages,
        width: previewImage.width,
        height: previewImage.height,
        bytes: previewImage.data.length,
      },
      cacheFiles,
      delivered: {
        fileName: path.basename(delivery.path),
        bytes: delivery.size,
        sha256: delivery.sha256,
        validationWarnings: delivery.validationWarnings.length,
      },
      workspaceCleaned: true,
      sourceUnchanged: true,
      locksReleased: true,
    };

    /* ------------------------------ PPTX ------------------------------ */
    const pptxBuilt = await stageValidatedFixture(DOCUMENT_FIXTURES.pptx);
    const { path: pptxPath, sha256: pptxHash } = pptxBuilt;
    const pptxOpen = await call('officecli_open', { path: pptxPath, mode: 'read' });
    const pptxTask = pptxOpen.data.taskId;
    check(pptxOpen.data.format === 'pptx', `PPTX open format 异常：${pptxOpen.data.format}`);
    check(pptxOpen.data.mode === 'read', `PPTX open mode 异常：${pptxOpen.data.mode}`);
    check(pptxOpen.data.sourceSha256 === pptxHash, 'PPTX open sourceSha256 不一致');
    check(pptxOpen.data.workspaceDir === null, 'PPTX 只读任务不应创建工作目录');
    const pptxOutline = await call('officecli_read', { task: pptxTask, scope: 'outline' });
    check(
      pptxOutline.data.outline?.totalSlides === 2,
      `PPTX outline totalSlides 应为 2：${JSON.stringify(pptxOutline.data).slice(0, 200)}`,
    );
    const pptxContent = await call('officecli_read', {
      task: pptxTask,
      scope: 'content',
      start: 1,
      limit: 2,
    });
    check(
      Array.isArray(pptxContent.data.blocks) && pptxContent.data.blocks.length === 2,
      'PPTX content 应返回 2 张幻灯片',
    );
    check(
      pptxContent.data.blocks[0].path === '/slide[1]' &&
        pptxContent.data.blocks[1].path === '/slide[2]',
      `PPTX content 路径异常：${pptxContent.data.blocks.map((block) => block.path).join(', ')}`,
    );
    check(
      JSON.stringify(pptxContent.data.blocks[0]).includes('幻灯片标题'),
      'PPTX content 未包含第一页标题',
    );
    const pptxNode = await call('officecli_read', {
      task: pptxTask,
      scope: 'node',
      path: '/slide[1]',
    });
    const pptxNodeJson = JSON.stringify(pptxNode.data.node);
    check(
      pptxNodeJson.includes('幻灯片标题') && pptxNodeJson.includes('/slide[1]'),
      'PPTX node /slide[1] 未返回幻灯片结构',
    );
    const pptxValidate = await call('officecli_exec', { task: pptxTask, verb: 'validate' });
    check(pptxValidate.data.exitCode === 0, 'PPTX validate 执行失败');
    const pptxValidateErrors = validateErrors(pptxValidate.data.data, 'PPTX');
    check(pptxValidateErrors === 0, `PPTX validate 有 ${pptxValidateErrors} 个错误`);
    const pptxClose = await call('officecli_close', { task: pptxTask });
    check(
      pptxClose.data.retained === false,
      `PPTX 只读关闭异常：${JSON.stringify(pptxClose.data)}`,
    );
    check((await sha256File(pptxPath)) === pptxHash, 'PPTX 源文件哈希发生变化');

    // 编辑 → 交付 → 关闭 → 重开交付件回读 → 清理（原件哈希不变）。
    const pptxEditedTitle = '编辑后标题：冒烟';
    const pptxEdit = await verifyNativeEdit({
      format: 'pptx',
      label: 'PPTX',
      sourcePath: pptxPath,
      sourceHash: pptxHash,
      fileName: 'smoke-edited.pptx',
      editPath: '/slide[1]/shape[@id=2]',
      styleProps: {
        bold: true,
        italic: true,
        color: '#C00000',
        fill: '#FFEE00',
        align: 'center',
        underline: true,
      },
      editProps: { text: pptxEditedTitle },
      expectedText: pptxEditedTitle,
    });

    summary.pptx = {
      builtValidateErrors: pptxBuilt.validateErrors,
      slides: pptxOutline.data.outline.totalSlides,
      contentBlocks: pptxContent.data.blocks.length,
      validateErrors: pptxValidateErrors,
      sourceUnchanged: true,
      edited: pptxEdit,
    };

    /* ------------------------------ XLSX ------------------------------ */
    const xlsxBuilt = await stageValidatedFixture(DOCUMENT_FIXTURES.xlsx);
    const { path: xlsxPath, sha256: xlsxHash } = xlsxBuilt;
    const xlsxOpen = await call('officecli_open', { path: xlsxPath, mode: 'read' });
    const xlsxTask = xlsxOpen.data.taskId;
    check(xlsxOpen.data.format === 'xlsx', `XLSX open format 异常：${xlsxOpen.data.format}`);
    check(xlsxOpen.data.mode === 'read', `XLSX open mode 异常：${xlsxOpen.data.mode}`);
    check(xlsxOpen.data.sourceSha256 === xlsxHash, 'XLSX open sourceSha256 不一致');
    check(xlsxOpen.data.workspaceDir === null, 'XLSX 只读任务不应创建工作目录');
    const xlsxNode = await call('officecli_read', {
      task: xlsxTask,
      scope: 'node',
      path: '/Sheet1/A1:B3',
    });
    const xlsxNodeJson = JSON.stringify(xlsxNode.data.node);
    check(
      xlsxNodeJson.includes('项目') && xlsxNodeJson.includes('Alpha'),
      'XLSX node 未返回单元格内容',
    );
    const cellCount = xlsxNode.data.node?.results?.[0]?.children?.length;
    check(cellCount === 6, `XLSX A1:B3 应有 6 个单元格，实际 ${String(cellCount)}`);
    const xlsxComments = await call('officecli_read', {
      task: xlsxTask,
      scope: 'query',
      selector: 'comment',
    });
    check(
      xlsxComments.data.matches === 1 &&
        JSON.stringify(xlsxComments.data.results).includes('单元格批注'),
      'XLSX query comment 未命中批注',
    );
    const xlsxPictures = await call('officecli_read', {
      task: xlsxTask,
      scope: 'query',
      selector: 'picture',
    });
    check(
      xlsxPictures.data.matches === 1 &&
        JSON.stringify(xlsxPictures.data.results).includes('/Sheet1/picture[1]'),
      'XLSX query picture 未命中图片',
    );
    const xlsxValidate = await call('officecli_exec', { task: xlsxTask, verb: 'validate' });
    check(xlsxValidate.data.exitCode === 0, 'XLSX validate 执行失败');
    const xlsxValidateErrors = validateErrors(xlsxValidate.data.data, 'XLSX');
    check(xlsxValidateErrors === 0, `XLSX validate 有 ${xlsxValidateErrors} 个错误`);
    const xlsxClose = await call('officecli_close', { task: xlsxTask });
    check(
      xlsxClose.data.retained === false,
      `XLSX 只读关闭异常：${JSON.stringify(xlsxClose.data)}`,
    );
    check((await sha256File(xlsxPath)) === xlsxHash, 'XLSX 源文件哈希发生变化');

    // 编辑 → 交付 → 关闭 → 重开交付件回读 → 清理（原件哈希不变）。
    const xlsxEditedValue = '冒烟单元格B2';
    const xlsxEdit = await verifyNativeEdit({
      format: 'xlsx',
      label: 'XLSX',
      sourcePath: xlsxPath,
      sourceHash: xlsxHash,
      fileName: 'smoke-edited.xlsx',
      editPath: '/Sheet1/B2',
      styleProps: {
        bold: true,
        italic: true,
        'font.color': '#C00000',
        fill: '#FFEE00',
        border: 'thin',
        numFmt: '0.00',
      },
      editProps: { value: xlsxEditedValue },
      expectedText: xlsxEditedValue,
    });

    summary.xlsx = {
      builtValidateErrors: xlsxBuilt.validateErrors,
      cells: cellCount,
      comments: 1,
      pictures: 1,
      validateErrors: xlsxValidateErrors,
      sourceUnchanged: true,
      edited: xlsxEdit,
    };

    return summary;
  } finally {
    await tasks.closeSession(ctx).catch(() => undefined);
  }
}

function printSummary(result) {
  const { docx, pptx, xlsx } = result;
  out(`=== OfficeCLI ${result.label}：${result.version} (${result.asset}) ===`);
  out(`二进制: ${result.binPath}`);
  out(`环境: 平台=${result.platform}，Node=${result.node}`);
  out(
    `DOCX: 公式 ${docx.totalEquations}（无损 ${docx.lossless}，有损 ${docx.lossy}）；初始 validate 错误 ${docx.builtValidateErrors}；content 公式标记 ${docx.markerCount}`,
  );
  for (const item of docx.lossyDetails) {
    out(
      `  有损 ${item.path}: [${item.reasons.join(', ')}]${item.preview ? ` 预览=${item.preview}` : ''}`,
    );
  }
  out(
    `  修改回读: ${docx.editedPath} latex → "${docx.editedLatex}"；有损覆盖拒绝=${docx.rejectCode}；OMML 覆盖 ${docx.ommlOverwritePath} → "${docx.ommlOverwriteLatex}"；validate 错误 ${docx.validateErrors}`,
  );
  out(
    `  检查点 ${docx.checkpointFiles} 个；预览 backend=${docx.preview.backend} fidelity=${docx.preview.fidelity} totalPages=${String(docx.preview.totalPages)} page1=${docx.preview.width}x${docx.preview.height}/${docx.preview.bytes}B；缓存文件 ${docx.cacheFiles} 个`,
  );
  out(
    `  交付 ${docx.delivered.fileName} ${docx.delivered.bytes}B sha256=${docx.delivered.sha256.slice(0, 12)}…（校验警告 ${docx.delivered.validationWarnings}）；关闭已清理目录，原件哈希未变，写锁/事务锁已释放`,
  );
  out(
    `PPTX: 幻灯片 ${pptx.slides}；content 块 ${pptx.contentBlocks}；validate 错误 ${pptx.validateErrors}；只读关闭已清理，原件哈希未变`,
  );
  out(
    `  PPTX 编辑回读: ${pptx.edited.path} → "${pptx.edited.delivered.readback}"；交付 ${pptx.edited.delivered.fileName} ${pptx.edited.delivered.bytes}B sha256=${pptx.edited.delivered.sha256.slice(0, 12)}…（校验警告 ${pptx.edited.delivered.validationWarnings}）；关闭已清理，原件哈希未变`,
  );
  out(
    `XLSX: 单元格 ${xlsx.cells}；批注 ${xlsx.comments}；图片 ${xlsx.pictures}；validate 错误 ${xlsx.validateErrors}；只读关闭已清理，原件哈希未变`,
  );
  out(
    `  XLSX 编辑回读: ${xlsx.edited.path} → "${xlsx.edited.delivered.readback}"；交付 ${xlsx.edited.delivered.fileName} ${xlsx.edited.delivered.bytes}B sha256=${xlsx.edited.delivered.sha256.slice(0, 12)}…（校验警告 ${xlsx.edited.delivered.validationWarnings}）；关闭已清理，原件哈希未变`,
  );
}

function printDifference(base, alt) {
  out(`=== 双版本差异：${base.label} ${base.version} vs ${alt.label} ${alt.version} ===`);
  out(`平台/Node: ${base.platform}/${base.node} vs ${alt.platform}/${alt.node}`);
  const diffs = [];
  if (base.asset !== alt.asset) diffs.push(`资产名不同：${base.asset} vs ${alt.asset}`);
  if (base.docx.totalEquations !== alt.docx.totalEquations) {
    diffs.push(`公式总数不同：${base.docx.totalEquations} vs ${alt.docx.totalEquations}`);
  }
  if (base.docx.lossless !== alt.docx.lossless || base.docx.lossy !== alt.docx.lossy) {
    diffs.push(
      `公式无损判定不同：${base.docx.lossless}/${base.docx.lossy} vs ${alt.docx.lossless}/${alt.docx.lossy}`,
    );
  }
  const basePaths = base.docx.lossyDetails.map((item) => item.path).sort();
  const altPaths = alt.docx.lossyDetails.map((item) => item.path).sort();
  const onlyBase = basePaths.filter((item) => !altPaths.includes(item));
  const onlyAlt = altPaths.filter((item) => !basePaths.includes(item));
  if (onlyBase.length > 0 || onlyAlt.length > 0) {
    diffs.push(
      `有损集合不同：仅 ${base.version} 有损 [${onlyBase.join(', ')}]；仅 ${alt.version} 有损 [${onlyAlt.join(', ')}]`,
    );
  }
  for (const item of base.docx.lossyDetails) {
    const other = alt.docx.lossyDetails.find((candidate) => candidate.path === item.path);
    if (other && JSON.stringify(item.reasons) !== JSON.stringify(other.reasons)) {
      diffs.push(
        `有损原因不同 ${item.path}：${item.reasons.join(',')} vs ${other.reasons.join(',')}`,
      );
    }
  }
  if (
    base.docx.preview.backend !== alt.docx.preview.backend ||
    base.docx.preview.fidelity !== alt.docx.preview.fidelity
  ) {
    diffs.push(
      `预览后端不同：${base.docx.preview.backend}/${base.docx.preview.fidelity} vs ${alt.docx.preview.backend}/${alt.docx.preview.fidelity}`,
    );
  }
  if (base.docx.preview.totalPages !== alt.docx.preview.totalPages) {
    diffs.push(
      `预览总页数不同：${JSON.stringify(base.docx.preview.totalPages)} vs ${JSON.stringify(alt.docx.preview.totalPages)}`,
    );
  }
  for (const [id, entry] of Object.entries(base.formulas)) {
    const a = JSON.stringify(entry),
      b = JSON.stringify(alt.formulas[id]);
    if (a !== b) diffs.push(`${id} 公式往返不同：${a} vs ${b}`);
  }
  const validateValues = [
    ['DOCX 初始', base.docx.builtValidateErrors, alt.docx.builtValidateErrors],
    ['DOCX 编辑后', base.docx.validateErrors, alt.docx.validateErrors],
    ['PPTX', base.pptx.validateErrors, alt.pptx.validateErrors],
    ['XLSX', base.xlsx.validateErrors, alt.xlsx.validateErrors],
  ];
  for (const [name, a, b] of validateValues) {
    if (a !== b) diffs.push(`${name} validate 错误数不同：${a} vs ${b}`);
  }
  if (diffs.length === 0) {
    out('未观察到差异：公式无损判定、有损原因集合、预览后端与 validate 结果在本批样本上一致。');
  } else {
    for (const diff of diffs) out(`- ${diff}`);
  }
  out('说明：差异仅反映本次双版本实测输出；不将基线版本的能力缺口推定为目标版本必然行为。');
}

async function run() {
  const env = process.env;
  const problems = await prerequisiteProblems(env);
  if (problems.length > 0) {
    errLine('smoke:office 未就绪，未执行任何检查：');
    for (const problem of problems) errLine(`- ${problem}`);
    return 1;
  }

  // 默认在仓库忽略目录 test/.tmp 下工作（某些沙箱会拒绝 officecli 写入系统临时目录）；可用 OFFICECLI_SMOKE_TMP 覆盖。
  const rawTempBase = env.OFFICECLI_SMOKE_TMP?.trim();
  const tempBase = rawTempBase
    ? path.resolve(rawTempBase)
    : path.join(PROJECT_ROOT, 'test', '.tmp');
  await mkdir(tempBase, { recursive: true });
  const root = await mkdtemp(path.join(tempBase, 'smoke-office-'));
  const previousTemp = env.TEMP;
  const previousTmp = env.TMP;
  let result;
  let altResult;
  try {
    const childTemp = path.join(root, 'tmp');
    await mkdir(childTemp, { recursive: true });
    // StatelessCliExecutor 继承 process.env；统一把 TEMP/TMP 指向可写临时目录并关闭驻留/自动更新/惰性下载。
    env.TEMP = childTemp;
    env.TMP = childTemp;
    const cliEnv = {
      ...env,
      OFFICECLI_NO_AUTO_RESIDENT: '1',
      OFFICECLI_SKIP_UPDATE: '1',
      OFFICECLI_NO_AUTO_INSTALL: '1',
      TEMP: childTemp,
      TMP: childTemp,
    };

    const primaryBin = path.resolve(env.OFFICECLI_BIN.trim());
    const primaryLabel = '基线';
    const primaryRoot = path.join(root, 'baseline');
    await mkdir(primaryRoot, { recursive: true });
    // 两次运行固定同一份清单；中途更新样本不得造成跨输入比较。
    const manifest = await readDocumentManifest();
    result = await runVersion(primaryRoot, primaryBin, primaryLabel, env, cliEnv, manifest);
    printSummary(result);

    const rawAlt = env.OFFICECLI_ALT_BIN?.trim();
    if (rawAlt) {
      const altBin = path.resolve(rawAlt);
      const altLabel = '目标';
      const altRoot = path.join(root, 'target');
      await mkdir(altRoot, { recursive: true });
      altResult = await runVersion(altRoot, altBin, altLabel, env, cliEnv, manifest);
      printSummary(altResult);
      printDifference(result, altResult);
    } else {
      out('未设置 OFFICECLI_ALT_BIN：仅验证单一版本；可用该变量指定目标最新版以输出双版本差异。');
    }
    out('smoke:office 通过（固定文档样本、公式双态读写、校验与清理）');
    return 0;
  } finally {
    env.TEMP = previousTemp;
    env.TMP = previousTmp;
    await rm(root, { recursive: true, force: true }).catch(() => undefined);
  }
}

run().then(
  (code) => {
    process.exitCode = code;
  },
  (error) => {
    if (error && typeof error === 'object' && 'code' in error) {
      errLine(`smoke:office 失败（${String(error.code)}）：${error.message}`);
      if ('hint' in error && error.hint) errLine(`提示：${String(error.hint)}`);
    } else {
      errLine(
        `smoke:office 失败：${error instanceof Error ? (error.stack ?? error.message) : String(error)}`,
      );
    }
    process.exitCode = 1;
  },
);
