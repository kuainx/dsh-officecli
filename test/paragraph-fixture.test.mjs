import assert from 'node:assert/strict';
import path from 'node:path';
import test from 'node:test';
import { read } from '../lib/src/core/read.js';
import {
  DOCUMENTS_DIR,
  DOCUMENT_FIXTURES,
  readDocumentManifest,
  sha256File,
  verifyDocumentFixture,
} from './fixtures/documents.mjs';
import { checkParagraphStyles } from './fixtures/paragraph-styles.mjs';

test('固定段落样本：清单、生成器、目录、大纲、段落与轻量视图', async () => {
  const manifest = await readDocumentManifest();
  const file = DOCUMENT_FIXTURES.paragraphStyles;
  await verifyDocumentFixture(file, manifest);
  assert.equal(
    await sha256File(new URL('./generators/paragraph-styles.mjs', import.meta.url)),
    manifest.source.paragraphStylesGeneratorSha256,
  );
  const task = { source: { format: 'docx' }, workFile: path.join(DOCUMENTS_DIR, file) };
  await checkParagraphStyles((args) => read(task, args));
});
