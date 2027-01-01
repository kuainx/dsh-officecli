// T23：发布包清单、编译入口、可执行 bin、随包资源与独立入口不依赖 DSH 的打包验收。
import test from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { readFile, stat } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

const REQUIRED_FILES = [
  'LICENSE',
  'README.md',
  'client/client.js',
  'cordis.patch.yml',
  'package.json',
  'scripts/docx_preview.py',
  'scripts/html_screenshot_guard.ps1',
  'assets/empty.docx',
  'lib/src/index.js',
  'lib/src/index.d.ts',
  'lib/src/bin/officecli-plugin.js',
  'lib/src/dsh/control.js',
  'lib/src/mcp/server.js',
];

const EXPECTED_PACK_FILES = [
  'README.md',
  'assets/empty.docx',
  'client/client.js',
  'cordis.patch.yml',
  'lib/src',
  'scripts/docx_preview.py',
  'scripts/html_screenshot_guard.ps1',
];

const DSH_SPECIFIER_RE =
  /(?:from\s*|import\s*\(\s*|require\s*\(\s*)['"](@deepseek-ai\/[^'"]+|@hyzyn\/[^'"]+)['"]/g;

async function readPackageJson() {
  return JSON.parse(await readFile(path.join(ROOT, 'package.json'), 'utf8'));
}

function packDryRun() {
  const command = process.platform === 'win32' ? 'npm.cmd' : 'npm';
  const result = spawnSync(command, ['pack', '--dry-run', '--json', '--ignore-scripts'], {
    cwd: ROOT,
    encoding: 'utf8',
    shell: process.platform === 'win32',
    windowsHide: true,
    timeout: 120000,
  });
  if (result.error) throw result.error;
  assert.equal(result.status, 0, `npm pack 失败：${result.stderr || result.stdout}`);
  let parsed;
  try {
    parsed = JSON.parse(result.stdout);
  } catch (err) {
    assert.fail(`npm pack 未输出 JSON：${result.stdout.slice(0, 500)}（${err.message}）`);
  }
  assert.equal(Array.isArray(parsed), true, 'npm pack JSON 应为数组');
  assert.equal(parsed.length, 1, '应只生成一个包描述');
  return parsed[0];
}

test('发布清单包含所有运行资产且不含测试文档', async () => {
  const pkg = await readPackageJson();

  // 测试在预先构建后运行：缺少编译产物时直接给出明确失败原因，不依赖隐式构建。
  for (const required of [
    'lib/src/index.js',
    'lib/src/index.d.ts',
    'lib/src/bin/officecli-plugin.js',
  ]) {
    const info = await stat(path.join(ROOT, required));
    assert.equal(info.isFile(), true, `缺少构建产物 ${required}，请先运行 npm run build`);
  }

  // 发布白名单锁定：只允许随包运行所需的六项，防止测试文档或源码意外进入 tarball。
  assert.deepEqual([...pkg.files].sort(), [...EXPECTED_PACK_FILES].sort());

  // 编译入口、类型声明与 bin 映射。
  assert.equal(pkg.main, 'lib/src/index.js');
  assert.equal(pkg.types, 'lib/src/index.d.ts');
  assert.deepEqual(pkg.bin, { 'dsh-officecli': 'lib/src/bin/officecli-plugin.js' });
  assert.equal(pkg.exports['.'].default, './lib/src/index.js');
  assert.equal(pkg.exports['.'].types, './lib/src/index.d.ts');
  assert.equal(pkg.exports['./client'], './client/client.js');

  // 独立入口不引入 DSH 模块；bin 仅依赖核心与独立 MCP 服务端。
  const binPath = 'lib/src/bin/officecli-plugin.js';
  const binSource = await readFile(path.join(ROOT, binPath), 'utf8');
  assert.ok(binSource.startsWith('#!/usr/bin/env node\n'), 'bin 入口必须保留 Node shebang');
  assert.equal(DSH_SPECIFIER_RE.test(binSource), false, 'bin 入口不得导入 DSH 模块');
  DSH_SPECIFIER_RE.lastIndex = 0;
  assert.equal(
    /from\s+['"]\.\.\/index\.js['"]/.test(binSource),
    false,
    'bin 不得加载 DSH 插件主入口',
  );

  // 依赖声明：常规 dependencies 不含任何 DSH 包，宿主 peer 全部可选。
  for (const name of Object.keys(pkg.dependencies ?? {})) {
    assert.equal(
      /^@deepseek-ai\/|^@hyzyn\//.test(name),
      false,
      `dependencies 不得硬依赖 DSH 模块：${name}`,
    );
  }
  for (const name of ['@deepseek-ai/cordis', '@deepseek-ai/schemastery', '@hyzyn/dsh-kit']) {
    assert.ok(pkg.peerDependencies?.[name], `缺少可选 peer 声明：${name}`);
    assert.equal(pkg.peerDependenciesMeta?.[name]?.optional, true, `${name} 必须为 optional peer`);
  }

  // 打包清单实际内容。
  const packed = packDryRun();
  const files = packed.files.map((entry) => entry.path);
  const fileSet = new Set(files);
  assert.ok(files.includes('scripts/docx_preview.py'), '缺少随包 Word COM 导出脚本');
  assert.ok(files.includes('assets/empty.docx'), '缺少随包公式转换模板 assets/empty.docx');
  assert.equal(
    files.some((p) => p.startsWith('test/')),
    false,
    '发布包不得包含测试文档',
  );
  assert.equal(
    files.some((p) => p.startsWith('.scratch/') || p.startsWith('docs/') || p.startsWith('src/')),
    false,
    '发布包不得包含源码、文档或临时目录',
  );
  for (const required of REQUIRED_FILES) {
    assert.ok(fileSet.has(required), `发布清单缺少 ${required}`);
  }
  assert.ok(files.includes('lib/src/dsh/control.js'), '发布清单缺少控制面编译产物');

  // 独立入口链路的编译产物不得静态导入 DSH 模块（核心层与 MCP 层保持零宿主耦合）。
  const independent = files.filter(
    (p) =>
      p.endsWith('.js') &&
      (p.startsWith('lib/src/core/') || p.startsWith('lib/src/mcp/') || p === binPath),
  );
  assert.ok(independent.length > 0, '发布清单应包含独立的编译产物');
  for (const rel of independent) {
    const source = await readFile(path.join(ROOT, rel), 'utf8');
    DSH_SPECIFIER_RE.lastIndex = 0;
    assert.equal(
      DSH_SPECIFIER_RE.test(source),
      false,
      `${rel} 不得导入 DSH 模块，保持独立入口零宿主依赖`,
    );
  }
});

test('prepack 只构建且两条冒烟脚本指向真实集成入口', async () => {
  const pkg = await readPackageJson();
  assert.equal(pkg.scripts?.prepack, 'npm run build');
  assert.equal(pkg.scripts?.['smoke:office'], 'node test/integration/office.mjs');
  assert.equal(pkg.scripts?.['smoke:stdio'], 'node test/integration/stdio.mjs');
  assert.equal(pkg.scripts?.['fixtures:generate'], 'node test/generators/generate-documents.mjs');
  assert.equal(
    pkg.scripts?.['test:integration'],
    'npm run build && npm run smoke:stdio && npm run smoke:office',
    '集成测试只消费样本，不应隐式重建基准',
  );
  for (const rel of ['test/integration/office.mjs', 'test/integration/stdio.mjs']) {
    const info = await stat(path.join(ROOT, rel));
    assert.equal(info.isFile(), true, `缺少冒烟脚本 ${rel}`);
  }
  // README 是交付说明，不应停留在单行标题。
  const readme = await readFile(path.join(ROOT, 'README.md'), 'utf8');
  assert.ok(readme.trim().length > 200, 'README.md 需包含实际使用说明');
});
