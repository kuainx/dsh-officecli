// 固定集成测试样本的清单读取、核验与独占复制辅助。
// 样本由 test/generators/generate-documents.mjs 显式生成；冒烟只读取固定字节，不自动重建。
import { createHash } from 'node:crypto';
import { constants as fsConstants } from 'node:fs';
import { copyFile, lstat, readFile, rm } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

export const PROJECT_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
export const DOCUMENTS_DIR = path.join(PROJECT_ROOT, 'test', 'fixtures', 'documents');
export const DOCUMENT_MANIFEST_NAME = 'manifest.json';
export const DOCUMENT_FIXTURES = Object.freeze({
  docx: 'smoke-formulas.docx',
  pptx: 'smoke.pptx',
  xlsx: 'smoke.xlsx',
  twoPages: 'two-pages.docx',
  chinese: 'formulas-chinese.docx',
  complex: 'formulas-complex.docx',
  styles: 'text-styles.docx',
  inheritance: 'style-inheritance.docx',
  themeStyles: 'theme-styles.docx',
  paragraphStyles: 'paragraph-styles.docx',
  chineseStyles: 'chinese-styles.docx',
});
export const REGENERATE_COMMAND =
  'OFFICECLI_BIN=<officecli 二进制路径> node test/generators/generate-documents.mjs --force';

export function sha256(data) {
  return createHash('sha256').update(data).digest('hex');
}

export async function sha256File(file) {
  return sha256(await readFile(file));
}

export async function readDocumentManifest() {
  const manifestPath = path.join(DOCUMENTS_DIR, DOCUMENT_MANIFEST_NAME);
  let text;
  try {
    text = await readFile(manifestPath, 'utf8');
  } catch (error) {
    if (error?.code === 'ENOENT') {
      throw new Error(
        `缺少固定文档样本清单：${manifestPath}。请由维护者显式生成：${REGENERATE_COMMAND}（冒烟不会自动重建）`,
      );
    }
    throw error;
  }
  let manifest;
  try {
    manifest = JSON.parse(text);
  } catch (error) {
    throw new Error(`固定文档样本清单不是合法 JSON：${manifestPath}：${error.message}`);
  }
  if (
    manifest?.schemaVersion !== 1 ||
    typeof manifest.documents !== 'object' ||
    manifest.documents === null ||
    Array.isArray(manifest.documents)
  ) {
    throw new Error(
      `固定文档样本清单格式不受支持（需要 schemaVersion=1 且 documents 为对象）：${manifestPath}`,
    );
  }
  return manifest;
}

function manifestEntry(manifest, name) {
  const entry = manifest.documents[name];
  if (!entry || typeof entry !== 'object') {
    throw new Error(
      `固定文档样本清单未登记 ${name}。请由维护者显式重新生成：${REGENERATE_COMMAND}`,
    );
  }
  if (
    typeof entry.sha256 !== 'string' ||
    !/^[0-9a-f]{64}$/.test(entry.sha256) ||
    !Number.isSafeInteger(entry.bytes) ||
    entry.bytes <= 0
  ) {
    throw new Error(`固定文档样本清单中 ${name} 的 sha256/bytes 字段非法，请重新生成固定样本`);
  }
  return entry;
}

async function verifyFile(name, file, entry, label) {
  let info;
  try {
    info = await lstat(file);
  } catch (error) {
    if (error?.code === 'ENOENT') {
      throw new Error(
        `缺少${label}：${file}。请由维护者显式生成：${REGENERATE_COMMAND}（冒烟不会自动重建）`,
      );
    }
    throw error;
  }
  if (!info.isFile()) throw new Error(`${label}不是常规文件：${file}`);
  if (info.size !== entry.bytes) {
    throw new Error(
      `${label} ${name} 的字节数与 manifest.json 不一致（实际 ${info.size}，清单 ${entry.bytes}）。请显式重新生成固定样本：${REGENERATE_COMMAND}`,
    );
  }
  const hash = await sha256File(file);
  if (hash !== entry.sha256) {
    throw new Error(
      `${label} ${name} 的 sha256 与 manifest.json 不一致（实际 ${hash}，清单 ${entry.sha256}）。请显式重新生成固定样本：${REGENERATE_COMMAND}`,
    );
  }
  return entry;
}

// 核验 test/fixtures/documents 下的源样本与清单一致。
export async function verifyDocumentFixture(name, manifest) {
  const resolved = manifest ?? (await readDocumentManifest());
  const entry = manifestEntry(resolved, name);
  return await verifyFile(name, path.join(DOCUMENTS_DIR, name), entry, '固定文档样本');
}

// 独占复制固定样本到调用者工作目录，并核验复制件与清单一致；目标已存在时拒绝覆盖。
export async function stageDocumentFixture(name, workDir, manifest) {
  const entry = await verifyDocumentFixture(name, manifest);
  const source = path.join(DOCUMENTS_DIR, name);
  const target = path.join(workDir, name);
  try {
    await copyFile(source, target, fsConstants.COPYFILE_EXCL);
  } catch (error) {
    if (error?.code === 'EEXIST') {
      throw new Error(`工作目录已存在同名文件，拒绝覆盖固定样本：${target}`);
    }
    throw error;
  }
  try {
    await verifyFile(name, target, entry, '已复制的固定文档样本');
  } catch (error) {
    await rm(target, { force: true }).catch(() => undefined);
    throw error;
  }
  return {
    name,
    path: target,
    format: entry.format,
    bytes: entry.bytes,
    sha256: entry.sha256,
  };
}

// 供冒烟脚本的“未就绪”检查汇总问题；不抛错、不触发复制或重建。
export async function documentFixtureProblems(names = Object.values(DOCUMENT_FIXTURES)) {
  let manifest;
  try {
    manifest = await readDocumentManifest();
  } catch (error) {
    return [error instanceof Error ? error.message : String(error)];
  }
  const problems = [];
  for (const name of names) {
    try {
      await verifyDocumentFixture(name, manifest);
    } catch (error) {
      problems.push(error instanceof Error ? error.message : String(error));
    }
  }
  return problems;
}
