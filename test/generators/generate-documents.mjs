#!/usr/bin/env node
/**
 * 固定集成测试样本生成器（仅维护者显式运行）：
 *
 *   OFFICECLI_BIN=<officecli 二进制路径> node test/generators/generate-documents.mjs [--force]
 *
 * - 使用 OFFICECLI_BIN 创建四份冒烟样本，独立打包原生公式、样式与样式继承样本，统一验证和登记。
 * - 子进程在隔离临时目录中运行且只接收相对路径；生成后检查样本 ZIP 内不包含本机绝对路径等元数据。
 * - 目标已存在时默认拒绝覆盖，只有显式传入 --force 才覆盖；冒烟测试不会调用本脚本。
 */
import { spawnSync } from 'node:child_process';
import { constants } from 'node:fs';
import {
  copyFile,
  lstat,
  mkdir,
  mkdtemp,
  readdir,
  readFile,
  rename,
  rm,
  stat,
  writeFile,
} from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { PNG } from 'pngjs';
import yauzl from 'yauzl';
import { buildDocx as packDocx } from '../fixtures/docx.mjs';
import { cases } from './formula-cases.mjs';
import { buildStyleInheritance } from './style-inheritance.mjs';
import { buildTextStyles } from './text-styles.mjs';
import { buildThemeStyles } from './theme-styles.mjs';
import { buildParagraphStyles } from './paragraph-styles.mjs';
import { buildChineseStyles } from './chinese-styles.mjs';
import {
  DOCUMENTS_DIR,
  DOCUMENT_FIXTURES,
  DOCUMENT_MANIFEST_NAME,
  PROJECT_ROOT,
  sha256,
} from '../fixtures/documents.mjs';

const SCRIPT_PATH = fileURLToPath(import.meta.url);
const SCRIPT_REL = 'test/generators/generate-documents.mjs';
const OMML_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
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
const USAGE = `用法：OFFICECLI_BIN=<officecli 二进制路径> node ${SCRIPT_REL} [--force]

  生成固定集成测试样本及 manifest.json 到 test/fixtures/documents/。
  已存在的目标默认拒绝覆盖；确认覆盖需显式传入 --force。
`;

function out(line) {
  process.stdout.write(`${line}\n`);
}

function errLine(line) {
  process.stderr.write(`${line}\n`);
}

function parseArgs(argv) {
  let force = false;
  let help = false;
  for (const arg of argv) {
    if (arg === '--force') force = true;
    else if (arg === '--help' || arg === '-h') help = true;
    else throw new Error(`未知参数：${arg}。\n${USAGE}`);
  }
  return { force, help };
}

async function publishDocuments(files, force) {
  // 暂存和旧件都在目标目录所在卷。先写齐整套字节，清单最后发布。
  const staging = await mkdtemp(path.join(DOCUMENTS_DIR, '.publish-'));
  const replaced = [];
  let keep = false;
  try {
    for (const { name, data } of files) await writeFile(path.join(staging, name), data);
    for (const { name } of files) {
      const target = path.join(DOCUMENTS_DIR, name);
      const backup = path.join(staging, `old-${name}`);
      const prior = await lstat(target).catch((error) => {
        if (error.code !== 'ENOENT') throw error;
        return null;
      });
      if (prior && (!force || !prior.isFile())) throw new Error(`拒绝覆盖：${target}`);
      if (prior) await rename(target, backup);
      const item = { target, backup: prior ? backup : null, published: false };
      replaced.push(item);
      await copyFile(path.join(staging, name), target, constants.COPYFILE_EXCL);
      item.published = true;
    }
  } catch (error) {
    for (const item of replaced.reverse()) {
      try {
        if (item.published) await rm(item.target);
        if (item.backup) await copyFile(item.backup, item.target, constants.COPYFILE_EXCL);
      } catch {
        keep = true;
      }
    }
    if (keep) throw new Error(`发布失败且未完全恢复，保留备份：${staging}。${error.message}`);
    throw error;
  } finally {
    if (!keep) await rm(staging, { recursive: true, force: true });
  }
}

async function resolveBinary(env) {
  const raw = env.OFFICECLI_BIN?.trim();
  if (!raw) {
    throw new Error('缺少环境变量 OFFICECLI_BIN：固定样本必须由显式指定的 officecli 二进制生成');
  }
  const abs = path.resolve(raw);
  let info;
  try {
    info = await stat(abs);
  } catch {
    throw new Error(`OFFICECLI_BIN 指向的文件不存在：${abs}`);
  }
  if (!info.isFile()) throw new Error(`OFFICECLI_BIN 不是常规文件：${abs}`);
  return abs;
}

function parseEnvelope(result, args) {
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
    throw new Error(`officecli ${args.slice(0, 3).join(' ')} 未输出 JSON：${stdout.slice(0, 300)}`);
  }
  if (parsed.success === false) {
    const detail = parsed.error?.error ?? parsed.error?.message ?? stdout.slice(0, 500);
    throw new Error(`officecli ${args.slice(0, 3).join(' ')} 返回失败：${String(detail)}`);
  }
  return parsed.data ?? parsed;
}

function createRunner(binPath, cwd, cliEnv) {
  let batchSeq = 0;
  async function runCli(args, timeout = 120000) {
    const result = spawnSync(binPath, args, {
      cwd,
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
    return parseEnvelope(result, args);
  }

  async function runBatch(file, items) {
    batchSeq += 1;
    const batchName = `batch-${batchSeq}.json`;
    await writeFile(path.join(cwd, batchName), JSON.stringify(items), 'utf8');
    return await runCli(['batch', file, '--input', batchName, '--stop-on-error', '--json']);
  }

  return { runCli, runBatch };
}

async function readVersion(binPath, cwd, cliEnv) {
  const result = spawnSync(binPath, ['--version'], {
    cwd,
    encoding: 'utf8',
    env: cliEnv,
    timeout: 30000,
    windowsHide: true,
  });
  if (result.error) throw new Error(`执行 officecli --version 失败：${result.error.message}`);
  if (result.status !== 0) {
    throw new Error(
      `officecli --version 退出码 ${String(result.status)}：${(result.stderr || result.stdout || '').trim().slice(0, 300)}`,
    );
  }
  const output = `${result.stdout ?? ''}\n${result.stderr ?? ''}`.trim();
  const version = output.split(/\r?\n/)[0]?.trim() ?? '';
  if (!version) throw new Error('officecli --version 未输出版本信息');
  return version;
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
}

function validateErrorCount(validation, label) {
  const errors = validation?.errors;
  if (!Array.isArray(errors)) {
    throw new Error(
      `${label} validate 结果缺少 errors 数组：${JSON.stringify(validation).slice(0, 300)}`,
    );
  }
  return errors.length;
}

async function validateFile(run, file, label) {
  const validation = await run.runCli(['validate', file, '--json']);
  const errors = validateErrorCount(validation, label);
  if (errors > 0) {
    throw new Error(
      `${label} 初始 validate 有 ${errors} 个错误：${JSON.stringify(validation.errors).slice(0, 600)}`,
    );
  }
  return errors;
}

async function buildDocx(run) {
  const file = DOCUMENT_FIXTURES.docx;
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
      props: { src: 'pixel.png', width: '2cm', height: '1.5cm', alt: '测试图片' },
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
  return { file, validateErrors: await validateFile(run, file, 'DOCX 固定样本') };
}

async function buildPptx(run) {
  const file = DOCUMENT_FIXTURES.pptx;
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
  return { file, validateErrors: await validateFile(run, file, 'PPTX 固定样本') };
}

async function buildXlsx(run) {
  const file = DOCUMENT_FIXTURES.xlsx;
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
      props: { src: 'pixel.png', width: '2cm', height: '1.5cm' },
    },
  ]);
  return { file, validateErrors: await validateFile(run, file, 'XLSX 固定样本') };
}

async function buildTwoPageDocx(run) {
  const file = DOCUMENT_FIXTURES.twoPages;
  await run.runCli(['create', file, '--json']);
  await run.runBatch(file, [
    {
      command: 'add',
      parent: '/body',
      type: 'paragraph',
      props: { text: 'Smoke 两页预览 · 第 1 页', bold: true, size: '24pt', align: 'center' },
    },
    { command: 'add', parent: '/body/p[1]', type: 'pagebreak', props: { type: 'page' } },
    {
      command: 'add',
      parent: '/body',
      type: 'paragraph',
      props: { text: 'Smoke 两页预览 · 第 2 页' },
    },
  ]);
  return { file, validateErrors: await validateFile(run, file, '两页 DOCX 固定样本') };
}

async function readZipEntries(file) {
  const buffer = await readFile(file);
  return await new Promise((resolve, reject) => {
    yauzl.fromBuffer(buffer, { lazyEntries: true }, (openErr, zip) => {
      if (openErr || !zip) {
        reject(
          new Error(`无法打开样本 ZIP ${path.basename(file)}：${openErr?.message ?? '未知错误'}`),
        );
        return;
      }
      const entries = [];
      zip.on('error', reject);
      zip.on('end', () => resolve(entries));
      zip.on('entry', (entry) => {
        if (entry.fileName.endsWith('/')) {
          entries.push({ name: entry.fileName, data: Buffer.alloc(0) });
          zip.readEntry();
          return;
        }
        zip.openReadStream(entry, (streamErr, stream) => {
          if (streamErr || !stream) {
            reject(
              new Error(
                `无法读取样本 ZIP 条目 ${entry.fileName}：${streamErr?.message ?? '未知错误'}`,
              ),
            );
            return;
          }
          const chunks = [];
          stream.on('data', (chunk) => chunks.push(chunk));
          stream.on('error', reject);
          stream.on('end', () => {
            entries.push({ name: entry.fileName, data: Buffer.concat(chunks) });
            zip.readEntry();
          });
        });
      });
      zip.readEntry();
    });
  });
}

function pathVariants(value) {
  const forward = value.replaceAll('\\', '/');
  const back = value.replaceAll('/', '\\');
  return [...new Set([value, forward, back])].filter((item) => item.length > 0);
}

function sensitiveNeedles(roots) {
  const needles = new Set();
  for (const root of roots) {
    if (typeof root !== 'string' || root.length === 0) continue;
    if (path.parse(root).root === root) continue;
    for (const variant of pathVariants(root)) needles.add(variant);
  }
  return [...needles];
}

// 防止固定样本固化本机绝对路径或临时目录等元数据。
async function scanForAbsolutePathMetadata(file, needles) {
  const leaks = [];
  const entries = await readZipEntries(file);
  for (const entry of entries) {
    if (/^(?:[A-Za-z]:|[\\/])/.test(entry.name) || /(^|[\\/])\.\.([\\/]|$)/.test(entry.name)) {
      leaks.push(`ZIP 条目名 ${entry.name} 不是安全相对路径`);
    }
    for (const needle of needles) {
      if (entry.data.includes(Buffer.from(needle, 'utf8'))) {
        leaks.push(`条目 ${entry.name} 含本机路径 ${needle}`);
        break;
      }
    }
    if (/\.(?:xml|rels)$/i.test(entry.name)) {
      const text = entry.data.toString('utf8');
      const drive = text.match(/(?<![A-Za-z])[A-Za-z]:[\\/][^\s<>"'&]{1,160}/);
      if (drive) leaks.push(`条目 ${entry.name} 含绝对路径 ${drive[0]}`);
      const unc = text.match(/(?<![A-Za-z0-9])\\\\[A-Za-z0-9._-]+\\[A-Za-z0-9._$-]+/);
      if (unc) leaks.push(`条目 ${entry.name} 含 UNC 路径 ${unc[0]}`);
      const fileUri = text.match(/file:\/\/[^\s"'<>]*/i);
      if (fileUri) leaks.push(`条目 ${entry.name} 含 file:// URI ${fileUri[0].slice(0, 160)}`);
    }
  }
  if (leaks.length > 0) {
    throw new Error(
      `固定样本 ${path.basename(file)} 写入本机绝对路径等元数据，拒绝写入 fixtures：\n- ${leaks.join('\n- ')}`,
    );
  }
}

function tempBase(env) {
  const raw = env.OFFICECLI_SMOKE_TMP?.trim();
  return raw ? path.resolve(raw) : path.join(PROJECT_ROOT, 'test', '.tmp');
}

async function main(argv) {
  const { force, help } = parseArgs(argv);
  if (help) {
    out(USAGE);
    return 0;
  }
  const env = process.env;
  const binPath = await resolveBinary(env);

  await mkdir(DOCUMENTS_DIR, { recursive: true });
  if (!force) {
    const existing = await readdir(DOCUMENTS_DIR);
    if (
      [...Object.values(DOCUMENT_FIXTURES), DOCUMENT_MANIFEST_NAME].some((name) =>
        existing.includes(name),
      )
    ) {
      throw new Error('目标固定样本已存在，默认拒绝覆盖。确认覆盖请显式传入 --force。');
    }
  }

  const base = tempBase(env);
  await mkdir(base, { recursive: true });
  const root = await mkdtemp(path.join(base, 'generate-documents-'));
  try {
    const workDir = path.join(root, 'work');
    const homeDir = path.join(root, 'home');
    const childTemp = path.join(root, 'tmp');
    await mkdir(workDir, { recursive: true });
    await mkdir(homeDir, { recursive: true });
    await mkdir(childTemp, { recursive: true });
    const cliEnv = {
      ...env,
      DSH_HOME: homeDir,
      TEMP: childTemp,
      TMP: childTemp,
      OFFICECLI_NO_AUTO_RESIDENT: '1',
      OFFICECLI_SKIP_UPDATE: '1',
      OFFICECLI_NO_AUTO_INSTALL: '1',
    };
    const run = createRunner(binPath, workDir, cliEnv);
    const version = await readVersion(binPath, workDir, cliEnv);
    const binarySha256 = sha256(await readFile(binPath));
    await writePixelPng(path.join(workDir, 'pixel.png'));

    // 不通过被测转换器生成原生公式，避免生成和回读同时漏掉同一段中文。
    function nativeFormulas(file, prefix) {
      return {
        name: file,
        format: 'docx',
        async build() {
          const body = cases
            .filter((c) => c.id.startsWith(prefix))
            .map(({ mode, omml }) =>
              mode === 'display'
                ? `<w:p><m:oMathPara>${omml}</m:oMathPara></w:p>`
                : `<w:p>${omml}</w:p>`,
            )
            .join('');
          await writeFile(
            path.join(workDir, file),
            await packDocx({ body, mainContentType: true }),
          );
          return { file, validateErrors: await validateFile(run, file, file) };
        },
      };
    }
    const specs = [
      { name: DOCUMENT_FIXTURES.docx, format: 'docx', build: buildDocx },
      { name: DOCUMENT_FIXTURES.pptx, format: 'pptx', build: buildPptx },
      { name: DOCUMENT_FIXTURES.xlsx, format: 'xlsx', build: buildXlsx },
      { name: DOCUMENT_FIXTURES.twoPages, format: 'docx', build: buildTwoPageDocx },
      nativeFormulas(DOCUMENT_FIXTURES.chinese, 'CN-'),
      nativeFormulas(DOCUMENT_FIXTURES.complex, 'LOSS-'),
      {
        name: DOCUMENT_FIXTURES.styles,
        format: 'docx',
        async build() {
          const file = DOCUMENT_FIXTURES.styles;
          await writeFile(path.join(workDir, file), await buildTextStyles());
          return { file, validateErrors: await validateFile(run, file, file) };
        },
      },
      {
        name: DOCUMENT_FIXTURES.inheritance,
        format: 'docx',
        async build() {
          const file = DOCUMENT_FIXTURES.inheritance;
          await writeFile(path.join(workDir, file), await buildStyleInheritance());
          return { file, validateErrors: await validateFile(run, file, file) };
        },
      },
      {
        name: DOCUMENT_FIXTURES.themeStyles,
        format: 'docx',
        async build() {
          const file = DOCUMENT_FIXTURES.themeStyles;
          await writeFile(path.join(workDir, file), await buildThemeStyles());
          return { file, validateErrors: await validateFile(run, file, file) };
        },
      },
      {
        name: DOCUMENT_FIXTURES.paragraphStyles,
        format: 'docx',
        async build() {
          const file = DOCUMENT_FIXTURES.paragraphStyles;
          await writeFile(path.join(workDir, file), await buildParagraphStyles());
          return { file, validateErrors: await validateFile(run, file, file) };
        },
      },
      {
        name: DOCUMENT_FIXTURES.chineseStyles,
        format: 'docx',
        async build() {
          const file = DOCUMENT_FIXTURES.chineseStyles;
          await writeFile(path.join(workDir, file), await buildChineseStyles());
          return { file, validateErrors: await validateFile(run, file, file) };
        },
      },
    ];
    const needles = sensitiveNeedles([
      PROJECT_ROOT,
      DOCUMENTS_DIR,
      base,
      root,
      workDir,
      homeDir,
      childTemp,
      os.homedir(),
      env.USERPROFILE,
      env.HOME,
    ]);
    const generated = [];
    for (const spec of specs) {
      const built = await spec.build(run);
      const file = path.join(workDir, built.file);
      await scanForAbsolutePathMetadata(file, needles);
      const data = await readFile(file);
      generated.push({
        name: spec.name,
        format: spec.format,
        bytes: data.length,
        sha256: sha256(data),
        validateErrors: built.validateErrors,
        data,
      });
    }

    const manifest = {
      schemaVersion: 1,
      source: {
        generator: SCRIPT_REL,
        generatorSha256: sha256(await readFile(SCRIPT_PATH)),
        stylesGeneratorSha256: sha256(
          await readFile(new URL('./text-styles.mjs', import.meta.url)),
        ),
        styleInheritanceGeneratorSha256: sha256(
          await readFile(new URL('./style-inheritance.mjs', import.meta.url)),
        ),
        themeStylesGeneratorSha256: sha256(
          await readFile(new URL('./theme-styles.mjs', import.meta.url)),
        ),
        paragraphStylesGeneratorSha256: sha256(
          await readFile(new URL('./paragraph-styles.mjs', import.meta.url)),
        ),
        chineseStylesGeneratorSha256: sha256(
          await readFile(new URL('./chinese-styles.mjs', import.meta.url)),
        ),
        formulaCasesSha256: sha256(JSON.stringify(cases)),
        binary: 'OFFICECLI_BIN',
        version,
        binarySha256,
      },
      documents: Object.fromEntries(
        generated.map((item) => [
          item.name,
          {
            format: item.format,
            bytes: item.bytes,
            sha256: item.sha256,
            validateErrors: item.validateErrors,
          },
        ]),
      ),
    };
    const manifestText = `${JSON.stringify(manifest, null, 2)}\n`;

    await publishDocuments(
      [...generated, { name: DOCUMENT_MANIFEST_NAME, data: manifestText }],
      force,
    );

    out(`OfficeCLI ${version}（bin sha256=${binarySha256.slice(0, 12)}…）`);
    for (const item of generated) {
      out(
        `  ${item.name}: ${item.bytes}B sha256=${item.sha256} validateErrors=${item.validateErrors}`,
      );
    }
    out(
      `固定样本已写入 ${path.relative(PROJECT_ROOT, DOCUMENTS_DIR).replaceAll('\\', '/')}/（含 ${DOCUMENT_MANIFEST_NAME}）`,
    );
    return 0;
  } finally {
    await rm(root, { recursive: true, force: true }).catch(() => undefined);
  }
}

main(process.argv.slice(2)).then(
  (code) => {
    process.exitCode = code;
  },
  (error) => {
    errLine(`generate-documents 失败：${error instanceof Error ? error.message : String(error)}`);
    process.exitCode = 1;
  },
);
