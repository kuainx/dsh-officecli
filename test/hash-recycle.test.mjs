// 回收删除脚本回归：删除前流式哈希仅对计算异常重试最多 3 次，每次释放流/哈希对象；
// 摘要不符、文件变化与真实回收操作不重试。运行测试时一律把 DeleteFile 替换为桩，
// 绝不执行真实删除或回收。
import test from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { DELETE_SCRIPT } from '../lib/src/core/recycle.js';

const isWindows = process.platform === 'win32';
const sha256 = (buf) => createHash('sha256').update(buf).digest('hex');

const DELETE_LINE =
  "  [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($full,'OnlyErrorDialogs','SendToRecycleBin')\n";

/** 把生产脚本中的唯一真实删除行替换为指定桩代码；替换失败直接抛错，绝不运行未净化的脚本。 */
function stubDelete(script, replacement) {
  assert.ok(script.includes(DELETE_LINE), '生产删除脚本应包含唯一的 DeleteFile 调用行');
  const safe = script.replace(DELETE_LINE, replacement);
  assert.ok(
    !safe.includes('::DeleteFile(') && !safe.includes('SendToRecycleBin'),
    '净化后的脚本不得再包含真实删除/回收调用',
  );
  return safe;
}

function parseLastJson(stdout) {
  const line = stdout
    .split(/\r?\n/)
    .map((entry) => entry.trim())
    .filter(Boolean)
    .pop();
  if (line === undefined) return undefined;
  try {
    return JSON.parse(line);
  } catch {
    return undefined;
  }
}

/** 在独立 PowerShell 中执行已净化的删除脚本；可选由包装脚本以 FileShare.None 锁住原文件。 */
async function runSanitizedDelete(script, file, expectedHash, holdExclusive = false) {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'dsh-recycle-hash-'));
  try {
    const inner = path.join(dir, 'inner.ps1');
    const wrapper = path.join(dir, 'wrapper.ps1');
    await writeFile(inner, script, 'utf8');
    await writeFile(
      wrapper,
      [
        '$lock=$null',
        "if ($env:DSH_TEST_HOLD_EXCLUSIVE -eq '1') {",
        "  $lock=[System.IO.File]::Open($env:DSH_OFFICECLI_RECYCLE_PATH,'Open','Read','None')",
        '}',
        '$rc=0',
        'try {',
        '  & $env:DSH_TEST_DELETE_SCRIPT',
        '  if ($null -ne $LASTEXITCODE) { $rc=$LASTEXITCODE }',
        '} finally {',
        '  if ($null -ne $lock) { $lock.Dispose() }',
        '}',
        'exit $rc',
        '',
      ].join('\n'),
      'utf8',
    );
    return await new Promise((resolve, reject) => {
      const child = spawn(
        'powershell.exe',
        ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', wrapper],
        {
          env: {
            ...process.env,
            DSH_OFFICECLI_RECYCLE_PATH: file,
            DSH_OFFICECLI_RECYCLE_HASH: expectedHash,
            DSH_TEST_DELETE_SCRIPT: inner,
            DSH_TEST_HOLD_EXCLUSIVE: holdExclusive ? '1' : '0',
          },
          timeout: 15000,
          windowsHide: true,
          stdio: ['ignore', 'pipe', 'pipe'],
        },
      );
      let stdout = '';
      let stderr = '';
      child.stdout.on('data', (chunk) => {
        stdout += chunk.toString('utf8');
      });
      child.stderr.on('data', (chunk) => {
        stderr += chunk.toString('utf8');
      });
      child.on('error', reject);
      child.on('close', (code) => resolve({ code, stdout: stdout.trim(), stderr: stderr.trim() }));
    });
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}

async function withTempFile(fn) {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'dsh-recycle-file-'));
  try {
    const file = path.join(dir, '原件.bin');
    await writeFile(file, 'original-v1');
    return await fn(file);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}

test('删除脚本结构：哈希计算异常最多 3 次且每次释放流/哈希对象，摘要比较与删除不在重试内', () => {
  const script = DELETE_SCRIPT;
  assert.match(script, /for \(\$i=1; \$i -le 3; \$i\+\+\) \{/);
  assert.equal((script.match(/ComputeHash\(/g) ?? []).length, 1, '每轮仅一次 ComputeHash');
  assert.equal((script.match(/\$stream\.Dispose\(\)/g) ?? []).length, 1, '流只释放一次');
  assert.equal((script.match(/\$sha\.Dispose\(\)/g) ?? []).length, 1, '哈希对象只释放一次');
  assert.equal((script.match(/::DeleteFile\(/g) ?? []).length, 1, '删除调用唯一');

  const loopStart = script.indexOf('for ($i=1; $i -le 3; $i++) {');
  const computeAt = script.indexOf('ComputeHash(');
  const finallyAt = script.indexOf('} finally {', loopStart);
  const disposeStreamAt = script.indexOf('$stream.Dispose()', finallyAt);
  const disposeShaAt = script.indexOf('$sha.Dispose()', finallyAt);
  const loopFailureAt = script.indexOf('if ($null -eq $hash) {');
  const mismatchAt = script.indexOf('$hash -ne $expected');
  const deleteAt = script.indexOf('::DeleteFile(');
  assert.ok(loopStart >= 0 && computeAt > loopStart && computeAt < finallyAt);
  assert.ok(disposeStreamAt > finallyAt && disposeShaAt > finallyAt, '释放必须位于 finally 块内');
  assert.ok(loopFailureAt > computeAt, '3 次失败后才在循环外判定失败');
  assert.ok(
    mismatchAt > loopFailureAt && deleteAt > mismatchAt,
    '摘要比较与真实删除必须在哈希重试循环之外',
  );
  assert.ok(
    script.indexOf('exit 6') > loopFailureAt && script.indexOf('exit 6') < mismatchAt,
    '哈希读取失败必须早于摘要比较退出',
  );
  assert.ok(
    script.indexOf('exit 5') > mismatchAt && script.indexOf('exit 5') < deleteAt,
    '摘要不符必须直接退出而不重试、不删除',
  );
});

test(
  '删除前流式哈希异常：恰好 3 次尝试后失败，不执行删除且保留原文件',
  { skip: !isWindows },
  async () => {
    await withTempFile(async (file) => {
      const expectedHash = sha256(Buffer.from('original-v1'));
      const safe = stubDelete(DELETE_SCRIPT, "  throw 'delete-stub'\n");
      const result = await runSanitizedDelete(safe, file, expectedHash, true);
      assert.equal(result.code, 6, `stderr=${result.stderr}`);
      const parsed = parseLastJson(result.stdout);
      assert.equal(parsed?.ok, false);
      assert.match(String(parsed?.error), /^hash-read-failed after 3 attempts: /);
      assert.doesNotMatch(result.stdout, /hash-changed|delete-stub/);
      assert.equal(await readFile(file, 'utf8'), 'original-v1', '不得删除或改动原文件');
    });
  },
);

test('摘要不符：不重试、不执行删除（桩），原文件保持不变', { skip: !isWindows }, async () => {
  await withTempFile(async (file) => {
    const safe = stubDelete(DELETE_SCRIPT, "  throw 'delete-stub'\n");
    const result = await runSanitizedDelete(safe, file, sha256(Buffer.from('different-content')));
    assert.equal(result.code, 5, `stderr=${result.stderr}`);
    const parsed = parseLastJson(result.stdout);
    assert.equal(parsed?.ok, false);
    assert.equal(parsed?.error, 'hash-changed');
    assert.doesNotMatch(result.stdout, /hash-read-failed|delete-stub/);
    assert.equal(await readFile(file, 'utf8'), 'original-v1');
  });
});

test('摘要一致：单次哈希后进入删除阶段（桩），不执行真实回收', { skip: !isWindows }, async () => {
  await withTempFile(async (file) => {
    const expectedHash = sha256(Buffer.from('original-v1'));
    const safe = stubDelete(
      DELETE_SCRIPT,
      '  Write-Output (@{ok=$true; attempts=$hashAttempts} | ConvertTo-Json -Compress); exit 0\n',
    );
    const result = await runSanitizedDelete(safe, file, expectedHash);
    assert.equal(result.code, 0, `stderr=${result.stderr}`);
    const parsed = parseLastJson(result.stdout);
    assert.deepEqual(parsed, { ok: true, attempts: 1 });
    assert.equal(await readFile(file, 'utf8'), 'original-v1', '桩脚本不得删除原文件');
  });
});
