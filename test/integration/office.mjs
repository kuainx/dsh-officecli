#!/usr/bin/env node
/**
 * T23 真实文档冒烟（npm run smoke:office）：
 *
 * - 由环境变量 OFFICECLI_BIN 指定主测试二进制（基线 1.0.166）；可选 OFFICECLI_ALT_BIN 指定目标最新版，两次运行后输出差异。
 * - 环境未就绪（缺二进制/缺编译产物）时明确列出原因并退出 1，不以空跑通过。
 * - 通过真实 officecli 合成 DOCX/PPTX/XLSX（文字、表格、样式、批注、图片、公式、幻灯片、单元格公式），
 *   再用共享核心 createTools 全链路打开、读取、编辑、检查点、预览、交付、关闭，核对：
 *   OMML 与无损判定、修改后回读、validate、原件哈希、预览缓存与写锁释放。
 * - 不依赖 DSH 宿主；不修改用户真实文档，全部产物位于临时目录并在结束时清理。
 */
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { access, mkdir, mkdtemp, readdir, readFile, rm, stat, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { PNG } from 'pngjs';
import { commitLockPath } from '../../lib/src/core/replace.js';
import { createRuntime } from '../../lib/src/core/runtime.js';
import { createTasks } from '../../lib/src/core/tasks.js';
import { createTools } from '../../lib/src/core/tools.js';

const PROJECT_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const OMML_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const PNG_SIGNATURE = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const PREVIEW_BACKENDS = ['word-com', 'libreoffice', 'html'];
const FORMULAS = [
  'a+b=c',
  'x^2+y^2=r^2',
  '\\frac{a+b}{c}',
  '\\sqrt{x+1}',
  'E=mc^2',
  '\\alpha+\\beta=\\gamma',
  '\\sum_{i=1}^{n} i',
  '\\prod_{k=1}^{n} k',
  '\\int_{0}^{1} x dx',
  'x_{1}+x_{2}',
  '\\frac{1}{2}',
  '\\sin(x)+\\cos(y)',
  '\\lim_{x\\to 0} \\frac{\\sin x}{x}',
  '(a+b)^2',
  '\\sqrt{\\frac{a}{b}}',
  'e^{i\\pi}+1=0',
  '\\vec{v}',
  '\\overline{AB}',
  '\\hat{x}',
  'a \\le b \\le c',
  '\\frac{x^2}{y^3}',
  '\\sqrt{a^2+b^2}',
];
const XML_EQUATIONS = [
  // 前置上下标 m:sPre（officecli 1.0.166 转换器不覆盖，预期判有损并保留 OMML）
  `<m:oMath xmlns:m="${OMML_NS}"><m:sPre><m:sub><m:r><m:t>a</m:t></m:r></m:sub><m:sup><m:r><m:t>b</m:t></m:r></m:sup><m:e><m:r><m:t>X</m:t></m:r></m:e></m:sPre></m:oMath>`,
  // 幻影占位 m:phant（同上）
  `<m:oMath xmlns:m="${OMML_NS}"><m:phant><m:phantPr><m:show m:val="0"/></m:phantPr><m:e><m:r><m:t>H</m:t></m:r></m:e></m:phant><m:r><m:t>=1</m:t></m:r></m:oMath>`,
];
const TOTAL_EQUATIONS = FORMULAS.length + XML_EQUATIONS.length;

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

function createCliRunner(binPath, cliEnv, scratchDir) {
  let batchSeq = 0;
  async function runCli(args, timeout = 120000) {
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
  }

  async function runBatch(file, items) {
    batchSeq += 1;
    const batchPath = path.join(scratchDir, `batch-${batchSeq}.json`);
    await writeFile(batchPath, JSON.stringify(items), 'utf8');
    return await runCli(['batch', file, '--input', batchPath, '--stop-on-error', '--json']);
  }

  return { runCli, runBatch };
}

async function writePixelPng(file) {
  const png = new PNG({ width: 48, height: 32 });
  for (let i = 0; i < png.data.length; i += 4) {
    png.data[i] = 40;
    png.data[i + 1] = 120;
    png.data[i + 2] = 200;
    png.data[i + 3] = 255;
  }
  await writeFile(file, PNG.sync.write(png));
  return file;
}

function validateErrors(validation, label) {
  const errors = validation?.errors;
  if (!Array.isArray(errors))
    throw new Error(
      `${label} validate 结果缺少 errors 数组：${JSON.stringify(validation).slice(0, 300)}`,
    );
  return errors.length;
}

async function buildDocx(run, workDir, pngPath) {
  const file = path.join(workDir, 'smoke-formulas.docx');
  await run.runCli(['create', file, '--json']);
  const items = [
    {
      command: 'add',
      parent: '/body',
      type: 'paragraph',
      props: { text: 'Smoke 文档标题', style: 'Heading1' },
    },
    {
      command: 'add',
      parent: '/body',
      type: 'paragraph',
      props: {
        text: '正文段落：文字、样式与混排公式。',
        bold: true,
        color: '#1F4E79',
        size: '14pt',
        align: 'center',
      },
    },
    { command: 'add', parent: '/body', type: 'paragraph', props: { text: '表格段落' } },
    {
      command: 'add',
      parent: '/body',
      type: 'table',
      props: {
        rows: 3,
        cols: 3,
        data: 'H1,H2,H3;R1C1,R1C2,R1C3;R2C1,R2C2,R2C3',
        style: 'medium2',
        width: '80%',
      },
    },
    {
      command: 'add',
      parent: '/styles',
      type: 'style',
      props: {
        id: 'SmokeAccent',
        name: 'Smoke Accent',
        type: 'paragraph',
        basedOn: 'Normal',
        font: 'Georgia',
        size: '13pt',
        bold: true,
        color: '#C00000',
      },
    },
    { command: 'add', parent: '/body', type: 'paragraph', props: { text: '自定义样式段落' } },
    { command: 'set', path: '/body/p[4]', props: { style: 'SmokeAccent' } },
    {
      command: 'add',
      parent: '/body/p[2]',
      type: 'comment',
      props: { text: '这是一条批注', author: '测试者', initials: 'T' },
    },
    { command: 'add', parent: '/body', type: 'paragraph', props: { text: '图片段落：' } },
    {
      command: 'add',
      parent: '/body/p[5]',
      type: 'picture',
      props: { src: pngPath, width: '2cm', height: '1.5cm', alt: '测试图片' },
    },
    { command: 'add', parent: '/body', type: 'paragraph', props: { text: '公式测试段落' } },
  ];
  for (const [index, formula] of FORMULAS.entries()) {
    items.push({
      command: 'add',
      parent: '/body',
      type: 'equation',
      props: { mode: index % 2 === 0 ? 'display' : 'inline', formula },
    });
  }
  for (const xml of XML_EQUATIONS) {
    items.push({
      command: 'add',
      parent: '/body',
      type: 'equation',
      props: { mode: 'inline', formula: 'placeholder', xml },
    });
  }
  await run.runBatch(file, items);
  const validation = await run.runCli(['validate', file, '--json']);
  return { file, validateErrors: validateErrors(validation, 'DOCX 合成') };
}

async function buildPptx(run, workDir) {
  const file = path.join(workDir, 'smoke.pptx');
  await run.runCli(['create', file, '--json']);
  await run.runBatch(file, [
    {
      command: 'add',
      parent: '/',
      type: 'slide',
      props: { title: '幻灯片标题', text: '第一页正文' },
    },
    {
      command: 'add',
      parent: '/slide[1]',
      type: 'table',
      props: { rows: 2, cols: 2, data: 'A,B;1,2' },
    },
    { command: 'add', parent: '/', type: 'slide', props: { title: '第二页' } },
  ]);
  const validation = await run.runCli(['validate', file, '--json']);
  return { file, validateErrors: validateErrors(validation, 'PPTX 合成') };
}

async function buildXlsx(run, workDir, pngPath) {
  const file = path.join(workDir, 'smoke.xlsx');
  await run.runCli(['create', file, '--json']);
  await run.runBatch(file, [
    { command: 'set', path: '/Sheet1/A1', props: { value: '项目', bold: true, fill: '#D9E2F3' } },
    { command: 'set', path: '/Sheet1/B1', props: { value: '数量', bold: true } },
    { command: 'set', path: '/Sheet1/A2', props: { value: 'Alpha' } },
    { command: 'set', path: '/Sheet1/B2', props: { value: '10' } },
    { command: 'set', path: '/Sheet1/C2', props: { formula: 'SUM(B2:B3)' } },
    { command: 'set', path: '/Sheet1/A3', props: { value: 'Beta' } },
    { command: 'set', path: '/Sheet1/B3', props: { value: '20' } },
    {
      command: 'add',
      parent: '/Sheet1/A1',
      type: 'comment',
      props: { text: '单元格批注', author: '测试者', initials: 'T' },
    },
    {
      command: 'add',
      parent: '/Sheet1/E1',
      type: 'picture',
      props: { src: pngPath, width: '2cm', height: '1.5cm' },
    },
  ]);
  const validation = await run.runCli(['validate', file, '--json']);
  return { file, validateErrors: validateErrors(validation, 'XLSX 合成') };
}

async function runVersion(versionRoot, binPath, label, env, cliEnv) {
  const workDir = path.join(versionRoot, 'work');
  const scratchDir = path.join(versionRoot, 'scratch');
  const homeDir = path.join(versionRoot, 'home');
  await mkdir(workDir, { recursive: true });
  await mkdir(scratchDir, { recursive: true });
  await mkdir(homeDir, { recursive: true });

  const baseRuntime = createRuntime(path.join(homeDir, 'runtime-data'), {
    env: cliEnv,
    platform: process.platform,
    arch: process.arch,
  });
  const binary = await baseRuntime.resolve('mcp', binPath);
  const run = createCliRunner(binary.path, cliEnv, scratchDir);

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
      operations: [{ op: 'set', path: editPath, props: editProps }],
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
    const pngPath = await writePixelPng(path.join(scratchDir, 'pixel.png'));

    /* ------------------------------ DOCX ------------------------------ */
    const docxBuilt = await buildDocx(run, workDir, pngPath);
    const docxPath = docxBuilt.file;
    const docxHash = await sha256File(docxPath);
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
    const pptxBuilt = await buildPptx(run, workDir);
    const pptxPath = pptxBuilt.file;
    const pptxHash = await sha256File(pptxPath);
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
    const xlsxBuilt = await buildXlsx(run, workDir, pngPath);
    const xlsxPath = xlsxBuilt.file;
    const xlsxHash = await sha256File(xlsxPath);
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
    `DOCX: 公式 ${docx.totalEquations}（无损 ${docx.lossless}，有损 ${docx.lossy}）；合成 validate 错误 ${docx.builtValidateErrors}；content 公式标记 ${docx.markerCount}`,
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
  const validateValues = [
    ['DOCX 合成', base.docx.builtValidateErrors, alt.docx.builtValidateErrors],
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
    result = await runVersion(primaryRoot, primaryBin, primaryLabel, env, cliEnv);
    printSummary(result);

    const rawAlt = env.OFFICECLI_ALT_BIN?.trim();
    if (rawAlt) {
      const altBin = path.resolve(rawAlt);
      const altLabel = '目标';
      const altRoot = path.join(root, 'target');
      await mkdir(altRoot, { recursive: true });
      altResult = await runVersion(altRoot, altBin, altLabel, env, cliEnv);
      printSummary(altResult);
      printDifference(result, altResult);
    } else {
      out('未设置 OFFICECLI_ALT_BIN：仅验证单一版本；可用该变量指定目标最新版以输出双版本差异。');
    }
    out('smoke:office 通过（真实文档合成、公式双态读写、校验与清理）');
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
