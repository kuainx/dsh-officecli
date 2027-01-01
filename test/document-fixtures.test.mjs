import assert from 'node:assert/strict';
import { mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import test from 'node:test';
import {
  DOCUMENT_FIXTURES,
  documentFixtureProblems,
  readDocumentManifest,
  sha256File,
  stageDocumentFixture,
  verifyDocumentFixture,
} from './fixtures/documents.mjs';

async function workspace(t) {
  const dir = await mkdtemp(path.join(tmpdir(), 'office-fixtures-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  return dir;
}

test('固定输入：全部文档与清单一致，修改工作副本不影响原件，已有文件不覆盖', async (t) => {
  const dir = await workspace(t);
  const manifest = await readDocumentManifest();
  assert.deepEqual(await documentFixtureProblems(), []);
  assert.deepEqual(Object.keys(manifest.documents).sort(), Object.values(DOCUMENT_FIXTURES).sort());
  for (const name of Object.values(DOCUMENT_FIXTURES)) {
    const copy = await stageDocumentFixture(name, dir, manifest);
    assert.equal(copy.path, path.join(dir, name));
    assert.equal(await sha256File(copy.path), manifest.documents[name].sha256);
    await writeFile(copy.path, 'changed');
    await assert.rejects(stageDocumentFixture(name, dir, manifest), /拒绝覆盖/);
    assert.equal(await readFile(copy.path, 'utf8'), 'changed');
    await verifyDocumentFixture(name, manifest);
  }
});

test('固定输入：使用传入的清单快照，摘要或大小不符时不复制、不重建', async (t) => {
  const dir = await workspace(t);
  const name = DOCUMENT_FIXTURES.docx;
  const snapshot = await readDocumentManifest();
  snapshot.documents[name].sha256 = '0'.repeat(64);
  await assert.rejects(stageDocumentFixture(name, dir, snapshot), /sha256 与 manifest/);
  snapshot.documents[name].bytes++;
  await assert.rejects(stageDocumentFixture(name, dir, snapshot), /字节数与 manifest/);
  assert.deepEqual(await readdir(dir), []);
  await verifyDocumentFixture(name);
});
