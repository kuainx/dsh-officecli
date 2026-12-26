#!/usr/bin/env node
/**
 * T23 独立 MCP 发布包冒烟（npm run smoke:stdio）：
 *
 * - 由环境变量 DSH_OFFICECLI_TEST_BIN 指定“已安装包”的 bin 入口；未指定或路径不存在时明确失败并列原因。
 * - 真实启动 `dsh-officecli mcp` 子进程，完成握手、tools/list（恰好 10 项）、打开合成两页 DOCX、
 *   预览两张 PNG、默认拒绝原件替换与关闭清理。
 * - 不依赖 DSH 宿主模块；stdout 只按 MCP JSON-RPC 协议解析，stderr 诊断独立收集。
 */
import { spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { access, mkdir, mkdtemp, readFile, rm, stat, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import yauzl from 'yauzl';
import yazl from 'yazl';

const PROJECT_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const EXPECTED_TOOLS = [
  'officecli_checkpoint',
  'officecli_close',
  'officecli_deliver',
  'officecli_edit',
  'officecli_exec',
  'officecli_list',
  'officecli_open',
  'officecli_preview',
  'officecli_read',
  'officecli_replace',
];
const PNG_SIGNATURE = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

function out(line) {
  process.stdout.write(`${line}\n`);
}

function errLine(line) {
  process.stderr.write(`${line}\n`);
}

function sha256(data) {
  return createHash('sha256').update(data).digest('hex');
}

async function sha256File(file) {
  return sha256(await readFile(file));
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

async function readZipEntries(file) {
  const buffer = await readFile(file);
  return await new Promise((resolve, reject) => {
    yauzl.fromBuffer(buffer, { lazyEntries: true }, (openErr, zip) => {
      if (openErr || !zip) {
        reject(new Error(`无法打开模板 ZIP：${openErr?.message ?? '未知错误'}`));
        return;
      }
      const entries = [];
      zip.on('error', reject);
      zip.on('end', () => resolve(entries));
      zip.on('entry', (entry) => {
        zip.openReadStream(entry, (streamErr, stream) => {
          if (streamErr || !stream) {
            reject(new Error(`无法读取 ZIP 条目 ${entry.fileName}：${streamErr?.message ?? ''}`));
            return;
          }
          const chunks = [];
          stream.on('data', (chunk) => chunks.push(chunk));
          stream.on('end', () => {
            entries.push([entry.fileName, Buffer.concat(chunks)]);
            zip.readEntry();
          });
          stream.on('error', reject);
        });
      });
      zip.readEntry();
    });
  });
}

async function writeZipEntries(entries) {
  return await new Promise((resolve, reject) => {
    const zip = new yazl.ZipFile();
    const chunks = [];
    zip.outputStream.on('data', (chunk) => chunks.push(chunk));
    zip.outputStream.on('error', reject);
    zip.outputStream.on('end', () => resolve(Buffer.concat(chunks)));
    for (const [name, data] of entries) zip.addBuffer(data, name);
    zip.end();
  });
}

async function buildTwoPageDocx(template, target) {
  const entries = await readZipEntries(template);
  const body =
    '<w:body>' +
    '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="48"/></w:rPr>' +
    '<w:t xml:space="preserve">Smoke 两页预览 · 第 1 页</w:t></w:r></w:p>' +
    '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' +
    '<w:p><w:r><w:t xml:space="preserve">Smoke 两页预览 · 第 2 页</w:t></w:r></w:p>' +
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
    '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/></w:sectPr>' +
    '</w:body>';
  let patched = false;
  const next = entries.map(([name, data]) => {
    if (name !== 'word/document.xml') return [name, data];
    const xml = data.toString('utf8');
    if (!/<w:body>[\s\S]*<\/w:body>/.test(xml))
      throw new Error('模板 word/document.xml 缺少 w:body');
    patched = true;
    return [name, Buffer.from(xml.replace(/<w:body>[\s\S]*<\/w:body>/, body), 'utf8')];
  });
  if (!patched) throw new Error('模板缺少 word/document.xml');
  await writeFile(target, await writeZipEntries(next));
}

class RpcClient {
  constructor(child) {
    this.child = child;
    this.buffer = '';
    this.nextId = 1;
    this.pending = new Map();
    this.rawLines = [];
    this.invalidLines = [];
    this.stderr = '';
    this.stdoutChunks = 0;
    child.stdout.setEncoding('utf8');
    child.stderr.setEncoding('utf8');
    child.stdout.on('data', (chunk) => {
      this.stdoutChunks += chunk.length;
      this.buffer += chunk;
      while (true) {
        const idx = this.buffer.indexOf('\n');
        if (idx < 0) break;
        const line = this.buffer.slice(0, idx).replace(/\r$/, '');
        this.buffer = this.buffer.slice(idx + 1);
        if (line.trim() === '') continue;
        this.rawLines.push(line);
        let message;
        try {
          message = JSON.parse(line);
        } catch {
          this.invalidLines.push(line.slice(0, 200));
          continue;
        }
        if (message && message.id !== undefined && this.pending.has(message.id)) {
          const waiter = this.pending.get(message.id);
          this.pending.delete(message.id);
          clearTimeout(waiter.timer);
          if (message.error) {
            waiter.reject(
              new Error(
                `JSON-RPC 错误 ${message.error.code ?? ''}: ${message.error.message ?? '未知错误'}`,
              ),
            );
          } else {
            waiter.resolve(message);
          }
        }
      }
    });
    child.stderr.on('data', (chunk) => {
      this.stderr += chunk;
    });
    this.exitPromise = new Promise((resolve) => {
      child.once('error', (err) => {
        for (const waiter of this.pending.values()) {
          clearTimeout(waiter.timer);
          waiter.reject(new Error(`MCP 进程启动失败：${err.message}`));
        }
        this.pending.clear();
        resolve({ code: null, signal: null, error: err });
      });
      child.once('close', (code, signal) => {
        for (const waiter of this.pending.values()) {
          clearTimeout(waiter.timer);
          waiter.reject(new Error('MCP 进程在响应前退出'));
        }
        this.pending.clear();
        resolve({ code, signal });
      });
    });
  }

  writeRaw(message) {
    this.child.stdin.write(`${JSON.stringify(message)}\n`);
  }

  notify(method, params) {
    this.writeRaw({ jsonrpc: '2.0', method, ...(params !== undefined ? { params } : {}) });
  }

  request(method, params, timeoutMs = 180000) {
    const id = this.nextId;
    this.nextId += 1;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(id);
        reject(new Error(`等待 MCP 响应超时（${timeoutMs}ms）：${method}`));
      }, timeoutMs);
      this.pending.set(id, { resolve, reject, timer });
      this.writeRaw({
        jsonrpc: '2.0',
        id,
        method,
        ...(params !== undefined ? { params } : {}),
      });
    });
  }

  async callTool(name, args, timeoutMs = 180000) {
    return await this.request('tools/call', { name, arguments: args }, timeoutMs);
  }
}

async function prerequisiteProblems(env) {
  const problems = [];
  const rawBin = env.DSH_OFFICECLI_TEST_BIN?.trim();
  if (!rawBin) {
    problems.push(
      '缺少环境变量 DSH_OFFICECLI_TEST_BIN：请传入已安装 dsh-officecli 包的 bin 入口绝对路径（例如 <消费目录>/node_modules/dsh-officecli/lib/src/bin/officecli-plugin.js）',
    );
  } else {
    const abs = path.resolve(rawBin);
    try {
      const info = await stat(abs);
      if (!info.isFile()) problems.push(`DSH_OFFICECLI_TEST_BIN 不是常规文件：${abs}`);
    } catch {
      problems.push(`DSH_OFFICECLI_TEST_BIN 指向的文件不存在：${abs}`);
    }
  }
  const officecli = env.OFFICECLI_BIN?.trim();
  if (officecli) {
    try {
      const info = await stat(path.resolve(officecli));
      if (!info.isFile()) problems.push(`OFFICECLI_BIN 不是常规文件：${officecli}`);
    } catch {
      problems.push(`OFFICECLI_BIN 指向的文件不存在：${officecli}`);
    }
  } else {
    // 独立 MCP 启动任务前需解析运行时：允许 PATH 中的 officecli，否则必须显式指定。
    const { statSync } = await import('node:fs');
    const rawPath = env.PATH ?? env.Path ?? '';
    const executableNames =
      process.platform === 'win32' ? ['officecli.exe', 'officecli'] : ['officecli'];
    const found = rawPath
      .split(path.delimiter)
      .filter(Boolean)
      .some((dir) =>
        executableNames.some((name) => {
          try {
            return statSync(path.join(dir, name)).isFile();
          } catch {
            return false;
          }
        }),
      );
    if (!found) {
      problems.push(
        '未设置 OFFICECLI_BIN，且 PATH 中未找到 officecli 可执行文件：独立 MCP 在打开文档前需要可用运行时（请设置 OFFICECLI_BIN 指向原生 officecli 二进制，或先执行 dsh-officecli runtime install）',
      );
    }
  }
  const template = path.join(PROJECT_ROOT, 'assets', 'empty.docx');
  try {
    await access(template);
  } catch {
    problems.push(`缺少合成两页 DOCX 所需模板：${template}`);
  }
  return problems;
}

async function resolveLaunch(binPath) {
  const abs = path.resolve(binPath);
  const lower = abs.toLowerCase();
  if (lower.endsWith('.js') || lower.endsWith('.mjs')) {
    return { command: process.execPath, args: [abs, 'mcp'], kind: 'node-script' };
  }
  if (process.platform === 'win32' && (lower.endsWith('.cmd') || lower.endsWith('.bat'))) {
    return {
      command: process.env.ComSpec || 'cmd.exe',
      args: ['/d', '/s', '/c', `"${abs}" mcp`],
      kind: 'cmd-wrapper',
    };
  }
  return { command: abs, args: ['mcp'], kind: 'executable' };
}

async function run() {
  const env = process.env;
  const problems = await prerequisiteProblems(env);
  if (problems.length > 0) {
    errLine('smoke:stdio 未就绪，未执行任何检查：');
    for (const problem of problems) errLine(`- ${problem}`);
    return 1;
  }

  // 默认在仓库忽略目录 test/.tmp 下工作（某些沙箱会拒绝 officecli 写入系统临时目录）；可用 OFFICECLI_SMOKE_TMP 覆盖。
  const rawTempBase = env.OFFICECLI_SMOKE_TMP?.trim();
  const tempBase = rawTempBase
    ? path.resolve(rawTempBase)
    : path.join(PROJECT_ROOT, 'test', '.tmp');
  await mkdir(tempBase, { recursive: true });
  const root = await mkdtemp(path.join(tempBase, 'smoke-stdio-'));
  const previousTemp = env.TEMP;
  const previousTmp = env.TMP;
  let child;
  try {
    const homeDir = path.join(root, 'home');
    const workDir = path.join(root, 'work');
    const childTemp = path.join(root, 'tmp');
    await mkdir(homeDir, { recursive: true });
    await mkdir(workDir, { recursive: true });
    await mkdir(childTemp, { recursive: true });
    // 父进程的 os.tmpdir() 会决定只读任务副本位置；与子进程统一到本次隔离临时目录。
    env.TEMP = childTemp;
    env.TMP = childTemp;
    const docxPath = path.join(workDir, 'two-pages.docx');
    await buildTwoPageDocx(path.join(PROJECT_ROOT, 'assets', 'empty.docx'), docxPath);
    const docxHash = await sha256File(docxPath);

    const binPath = path.resolve(env.DSH_OFFICECLI_TEST_BIN.trim());
    const launch = await resolveLaunch(binPath);
    const childEnv = { ...env };
    delete childEnv.OFFICECLI_ALLOW_REPLACE;
    // 只隔离 OfficeCLI 数据根（DSH_HOME），保留真实用户配置供 Word COM 等本机后端使用。
    childEnv.DSH_HOME = homeDir;
    childEnv.TEMP = childTemp;
    childEnv.TMP = childTemp;
    child = spawn(launch.command, launch.args, {
      cwd: PROJECT_ROOT,
      env: childEnv,
      stdio: ['pipe', 'pipe', 'pipe'],
      windowsHide: true,
    });
    const client = new RpcClient(child);

    const init = await client.request(
      'initialize',
      {
        protocolVersion: '2025-03-26',
        capabilities: {},
        clientInfo: { name: 'dsh-officecli-smoke', version: '0.1.0' },
      },
      30000,
    );
    const serverInfo = init.result?.serverInfo ?? {};
    if (serverInfo.name !== 'dsh-officecli') {
      throw new Error(
        `握手返回的 serverInfo.name 非 dsh-officecli：${JSON.stringify(init.result)}`,
      );
    }
    if (!init.result?.capabilities?.tools) throw new Error('握手响应缺少 capabilities.tools');
    client.notify('notifications/initialized');

    const listed = await client.request('tools/list', {}, 30000);
    const tools = listed.result?.tools;
    if (!Array.isArray(tools)) throw new Error('tools/list 未返回 tools 数组');
    const names = tools.map((tool) => tool.name);
    if (names.length !== EXPECTED_TOOLS.length) {
      throw new Error(
        `tools/list 应恰好列出 10 项工具，实际 ${names.length} 项：${names.join(', ')}`,
      );
    }
    const sortedNames = [...names].sort();
    if (JSON.stringify(sortedNames) !== JSON.stringify(EXPECTED_TOOLS)) {
      throw new Error(`tools/list 工具集合不符：${JSON.stringify(sortedNames)}`);
    }
    for (const tool of tools) {
      if (!tool.description || tool.inputSchema?.type !== 'object') {
        throw new Error(`工具 ${tool.name} 缺少描述或对象 Schema`);
      }
      if (tool.inputSchema.additionalProperties !== false) {
        throw new Error(`工具 ${tool.name} Schema 未禁止额外字段`);
      }
    }
    if (names.some((name) => /install|update|rollback|probe|settings/.test(name))) {
      throw new Error(`运维动作不得暴露为 Agent 工具：${names.join(', ')}`);
    }

    const openedResp = await client.callTool('officecli_open', { path: docxPath, mode: 'read' });
    if (openedResp.result?.isError) {
      throw new Error(`officecli_open 失败：${openedResp.result.content?.[0]?.text ?? ''}`);
    }
    const opened = JSON.parse(openedResp.result.content[0].text);
    if (opened.format !== 'docx' || opened.mode !== 'read') {
      throw new Error(`officecli_open 返回格式/模式异常：${JSON.stringify(opened)}`);
    }
    if (opened.sourceSha256 !== docxHash) {
      throw new Error('officecli_open 返回的 sourceSha256 与源文件哈希不一致');
    }
    const taskId = opened.taskId;
    if (typeof taskId !== 'string' || taskId.length === 0)
      throw new Error('officecli_open 未返回 taskId');

    const previewResp = await client.callTool(
      'officecli_preview',
      { task: taskId, pages: '1-2' },
      180000,
    );
    if (previewResp.result?.isError) {
      throw new Error(
        `officecli_preview 失败：${previewResp.result.content?.[0]?.text ?? ''}。请确认本机存在可用预览后端（Windows Word COM + pywin32 + Poppler，或 LibreOffice + Poppler，或原生 officecli HTML 截图）`,
      );
    }
    const content = previewResp.result?.content;
    if (!Array.isArray(content) || content.length !== 3) {
      throw new Error(
        `officecli_preview 应返回 1 个文本元数据块 + 2 张 PNG，实际块数：${Array.isArray(content) ? content.length : typeof content}`,
      );
    }
    if (
      content[0]?.type !== 'text' ||
      content[1]?.type !== 'image' ||
      content[2]?.type !== 'image'
    ) {
      throw new Error(
        `预览内容块顺序应为 text,image,image，实际 ${content.map((c) => c.type).join(',')}`,
      );
    }
    const meta = JSON.parse(content[0].text);
    if (!Array.isArray(meta.images) || meta.images.length !== 2) {
      throw new Error(`预览元数据 images 应为 2 项：${JSON.stringify(meta)}`);
    }
    const metaPages = meta.images.map((image) => image.page);
    if (JSON.stringify(metaPages) !== JSON.stringify([1, 2])) {
      throw new Error(`预览图片页号顺序应为 [1,2]，实际 ${JSON.stringify(metaPages)}`);
    }
    const pngSizes = [];
    for (let i = 1; i <= 2; i += 1) {
      const block = content[i];
      if (block.mimeType !== 'image/png') throw new Error(`第 ${i} 张图片 mimeType 非 image/png`);
      if (typeof block.data !== 'string' || block.data.length === 0) {
        throw new Error(`第 ${i} 张图片缺少 base64 数据`);
      }
      const bytes = Buffer.from(block.data, 'base64');
      const size = parsePng(bytes, `第 ${i} 张预览图`);
      const declaredWidth = meta.images[i - 1]?.width;
      const declaredHeight = meta.images[i - 1]?.height;
      if (declaredWidth !== size.width || declaredHeight !== size.height) {
        throw new Error(
          `第 ${i} 张图片实际尺寸 ${size.width}x${size.height} 与元数据 ${declaredWidth}x${declaredHeight} 不一致`,
        );
      }
      pngSizes.push({ page: i, bytes: bytes.length, width: size.width, height: size.height });
    }
    const previewBackend = meta.backend;
    const previewFidelity = meta.fidelity;
    if (!['word-com', 'libreoffice', 'html'].includes(previewBackend)) {
      throw new Error(`预览后端异常：${String(previewBackend)}`);
    }
    if (meta.totalPages !== null && meta.totalPages !== 2) {
      throw new Error(`预览总页数应为 2，实际 ${JSON.stringify(meta.totalPages)}`);
    }

    const replaceResp = await client.callTool('officecli_replace', { task: taskId, confirm: true });
    if (replaceResp.result?.isError !== true) {
      throw new Error('独立 MCP 默认应禁用原件替换，但 officecli_replace 未返回 isError=true');
    }
    const replaceText = replaceResp.result.content?.[0]?.text ?? '';
    if (!/未启用原件替换|tool-denied/.test(replaceText) || !/deliver/.test(replaceText)) {
      throw new Error(`原件替换默认拒绝诊断不含预期说明：${replaceText}`);
    }
    const hashAfterReplace = await sha256File(docxPath);
    if (hashAfterReplace !== docxHash) throw new Error('默认拒绝替换后源文件哈希发生变化');

    const closeResp = await client.callTool('officecli_close', { task: taskId });
    if (closeResp.result?.isError) {
      throw new Error(`officecli_close 失败：${closeResp.result.content?.[0]?.text ?? ''}`);
    }
    const closed = JSON.parse(closeResp.result.content[0].text);
    if (closed.retained !== false || closed.workspaceDir !== null) {
      throw new Error(`只读任务关闭结果异常：${JSON.stringify(closed)}`);
    }

    // 关闭写端触发 EOF，服务应退出且仅输出 JSON-RPC 帧。
    child.stdin.end();
    const exit = await Promise.race([
      client.exitPromise,
      new Promise((resolve) => setTimeout(() => resolve({ code: null, signal: 'timeout' }), 30000)),
    ]);
    if (exit.error) throw exit.error;
    if (exit.code !== 0) {
      throw new Error(
        `MCP 进程退出码异常：${String(exit.code)}（signal=${String(exit.signal)}）；stderr=${client.stderr.slice(0, 500)}`,
      );
    }
    if (client.invalidLines.length > 0) {
      throw new Error(`stdout 出现非 JSON-RPC 行：${client.invalidLines.join(' | ')}`);
    }
    if (client.buffer.trim() !== '') {
      throw new Error(`stdout 尾部存在未解析残留：${client.buffer.slice(0, 200)}`);
    }
    for (const line of client.rawLines) {
      const parsed = JSON.parse(line);
      if (parsed.jsonrpc !== '2.0')
        throw new Error(`stdout JSON 帧缺少 jsonrpc=2.0：${line.slice(0, 200)}`);
    }

    out('smoke:stdio 通过（已安装发布包独立 MCP 入口）');
    out(`入口: ${binPath}`);
    out(
      `服务器: ${serverInfo.name} ${serverInfo.version ?? ''}（协议 ${init.result.protocolVersion ?? '已协商'}）`,
    );
    out(`工具(${sortedNames.length}): ${sortedNames.join(', ')}`);
    out(
      `打开两页 DOCX: task=${taskId} format=${opened.format} mode=${opened.mode} sourceSha256=${opened.sourceSha256.slice(0, 12)}…`,
    );
    out(
      `预览: backend=${previewBackend} fidelity=${previewFidelity} totalPages=${JSON.stringify(meta.totalPages)} renderedPages=${JSON.stringify(meta.renderedPages)} images=${pngSizes.map((item) => `page${item.page}:${item.width}x${item.height}/${item.bytes}B`).join(', ')}`,
    );
    out(
      `默认拒绝替换: isError=true，源文件哈希未变（${replaceText.replace(/\s+/g, ' ').slice(0, 120)}…）`,
    );
    out(`关闭: retained=${closed.retained} workspaceDir=${JSON.stringify(closed.workspaceDir)}`);
    out(
      `退出: code=0，stdout JSON-RPC 行数=${client.rawLines.length}，stderr=${client.stderr.trim() === '' ? '空' : '有诊断'}`,
    );
    return 0;
  } finally {
    if (child && child.exitCode === null) {
      try {
        child.kill();
      } catch {
        // ignore
      }
    }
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
    errLine(`smoke:stdio 失败：${error instanceof Error ? error.message : String(error)}`);
    process.exitCode = 1;
  },
);
