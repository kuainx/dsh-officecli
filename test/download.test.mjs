// T02：版本探测、固定版本下载、代理/重定向与 SHA256/魔数硬校验单元测试。
// 约定：只导入编译产物 ../lib/src/core/download.js；严禁访问公网（HTTP 全部走假 fetch 或本机 127.0.0.1 临时服务）。
import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises';
import http from 'node:http';
import net from 'node:net';
import os from 'node:os';
import path from 'node:path';
import { getGlobalDispatcher } from 'undici';

import {
  latest as defaultLatest,
  download as defaultDownload,
  createDownloader,
  createPauseSource,
  proxyForUrl,
} from '../lib/src/core/download.js';

const MiB = 1024 * 1024;
const WIN_X64 = 'officecli-win-x64.exe';
const WIN_ARM64 = 'officecli-win-arm64.exe';
const LINUX_X64 = 'officecli-linux-x64';
const MAC_ARM64 = 'officecli-mac-arm64';
const MAC_X64 = 'officecli-mac-x64';

const sha256 = (buf) => createHash('sha256').update(buf).digest('hex');

/** 构造 ≥1MiB 的合法 PE 头夹具（其余字节填充确定性伪随机图案）。 */
function makePe(arch = 'x64', size = MiB + 8192) {
  const buf = Buffer.alloc(size);
  for (let i = 0; i < size; i += 1) buf[i] = (i * 31 + 7) & 0xff;
  buf[0] = 0x4d; // M
  buf[1] = 0x5a; // Z
  const peOffset = 0x80;
  buf.writeUInt32LE(peOffset, 0x3c); // e_lfanew
  buf[peOffset] = 0x50; // P
  buf[peOffset + 1] = 0x45; // E
  buf[peOffset + 2] = 0;
  buf[peOffset + 3] = 0;
  buf.writeUInt16LE(arch === 'arm64' ? 0xaa64 : 0x8664, peOffset + 4);
  return buf;
}

/** 构造合法 ELF64 小端头夹具。 */
function makeElf(arch = 'x64', size = MiB + 4096) {
  const buf = Buffer.alloc(size, 0x5a);
  buf[0] = 0x7f;
  buf[1] = 0x45;
  buf[2] = 0x4c;
  buf[3] = 0x46;
  buf[4] = 2; // EI_CLASS = ELFCLASS64
  buf[5] = 1; // EI_DATA = ELFDATA2LSB
  buf.writeUInt16LE(arch === 'arm64' ? 183 : 62, 18); // e_machine
  return buf;
}

/** 构造合法 Mach-O 64 位夹具。 */
function makeMachO(arch = 'arm64', size = MiB + 4096) {
  const buf = Buffer.alloc(size, 0x11);
  buf[0] = 0xcf;
  buf[1] = 0xfa;
  buf[2] = 0xed;
  buf[3] = 0xfe;
  buf.writeUInt32LE(arch === 'arm64' ? 0x0100000c : 0x01000007, 4); // cputype
  return buf;
}

function sumsLine(asset, hash, star = false) {
  return `${hash} ${star ? '*' : ' '}${asset}`;
}

function makeSums(entries) {
  return `${entries.map(([asset, hash, star]) => sumsLine(asset, hash, star)).join('\n')}\n`;
}

function toAsyncChunks(buf, chunkSize = 65536) {
  return (async function* () {
    for (let offset = 0; offset < buf.length; offset += chunkSize) {
      yield buf.subarray(offset, Math.min(offset + chunkSize, buf.length));
    }
  })();
}

/** 构造最小 Response-like 对象。 */
function fakeRes({ status = 200, url, headers = {}, body = '' } = {}) {
  const buf = Buffer.isBuffer(body) ? body : Buffer.from(String(body), 'utf8');
  return {
    status,
    url,
    headers,
    body: toAsyncChunks(buf),
    async text() {
      return buf.toString('utf8');
    },
  };
}

function lowerHeaders(headers = {}) {
  const out = {};
  for (const [k, v] of Object.entries(headers)) out[k.toLowerCase()] = v;
  return out;
}

async function withTempDir(fn) {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'dsh-dl-test-'));
  try {
    return await fn(dir);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}

// ---------------------------------------------------------------------------

test('固定版本不查 latest，截断或缺摘要不落盘', async () => {
  await withTempDir(async (dir) => {
    const good = makePe('x64');
    const goodHash = sha256(good);

    for (const scenario of [
      'mismatch',
      'truncated-hash',
      'http-404',
      'empty',
      'duplicate',
      'no-match',
    ]) {
      let latestHits = 0;
      const requestedUrls = [];
      const fetchLike = async (url) => {
        requestedUrls.push(String(url));
        if (String(url).includes('/releases/latest')) latestHits += 1;
        if (String(url).endsWith('/SHA256SUMS')) {
          switch (scenario) {
            case 'mismatch':
              return fakeRes({ body: makeSums([[WIN_X64, sha256(Buffer.from('other binary'))]]) });
            case 'truncated-hash':
              return fakeRes({ body: makeSums([[WIN_X64, goodHash.slice(0, 32)]]) });
            case 'http-404':
              return fakeRes({ status: 404, body: 'not found' });
            case 'empty':
              return fakeRes({ body: '\n\n' });
            case 'duplicate':
              return fakeRes({
                body: makeSums([
                  [WIN_X64, goodHash],
                  [WIN_X64, goodHash],
                ]),
              });
            case 'no-match':
              return fakeRes({ body: makeSums([['officecli-win-arm64.exe', goodHash]]) });
          }
        }
        return fakeRes({ body: good });
      };

      const { download } = createDownloader({ fetchLike, env: {} });
      // 默认源 ''：HTTP 404 / 清单问题也绝不换源掩盖
      await assert.rejects(
        download('', '1.0.166', WIN_X64, dir, new AbortController().signal),
        (err) => {
          if (scenario === 'mismatch') return err.code === 'checksum-mismatch';
          return err instanceof Error && typeof err.code === 'string' && err.code !== '';
        },
        `场景 ${scenario} 应拒绝`,
      );
      assert.equal(latestHits, 0, `场景 ${scenario} 不得请求 latest`);
      assert.deepEqual(await readdir(dir), [], `场景 ${scenario} 目录不得残留`);
      assert.ok(requestedUrls.length >= 1);
      // 只用第一个默认源（SHA256SUMS 失败不得换源）
      const hosts = new Set(requestedUrls.map((u) => new URL(u).host));
      assert.deepEqual([...hosts], ['d.officecli.ai']);
      assert.ok(
        requestedUrls.some((u) => u.includes('/releases/download/v1.0.166/')),
        '必须使用固定版本不可变路径',
      );
      assert.ok(!requestedUrls.some((u) => u.includes('/releases/latest/download/')));

      // 非 64 位十六进制摘要行（含混入垃圾摘要）必须直接报错
      if (scenario === 'mismatch') {
        const badHexFetch = async (url) =>
          String(url).endsWith('/SHA256SUMS')
            ? fakeRes({ body: `zzzz${'a'.repeat(60)}  ${WIN_X64}\n` })
            : fakeRes({ body: good });
        await assert.rejects(
          createDownloader({ fetchLike: badHexFetch, env: {} }).download(
            '',
            '1.0.166',
            WIN_X64,
            dir,
            new AbortController().signal,
          ),
        );
        assert.deepEqual(await readdir(dir), []);
      }
    }
  });
});

test('正常路径：固定版本下载 Windows x64 假 PE 字段与字节一致，* 星号与大写摘要兼容', async () => {
  await withTempDir(async (dir) => {
    const pe = makePe('x64');
    const digest = sha256(pe).toUpperCase();
    const urls = [];
    const fetchLike = async (url) => {
      urls.push(String(url));
      if (String(url).endsWith('/SHA256SUMS')) {
        return fakeRes({ body: makeSums([[WIN_X64, digest, true]]) });
      }
      return fakeRes({ body: pe });
    };
    const { download } = createDownloader({ fetchLike, env: {} });
    const result = await download(
      'https://mirror.example.com/officecli/',
      '1.0.166-test.1',
      WIN_X64,
      dir,
      new AbortController().signal,
    );

    assert.equal(result.source, 'https://mirror.example.com/officecli');
    assert.equal(result.asset, WIN_X64);
    assert.equal(result.sha256, digest.toLowerCase());
    assert.equal(result.size, pe.length);
    assert.equal(path.dirname(result.tempPath), path.resolve(dir));
    assert.deepEqual(urls, [
      'https://mirror.example.com/officecli/releases/download/v1.0.166/SHA256SUMS',
      'https://mirror.example.com/officecli/releases/download/v1.0.166/officecli-win-x64.exe',
    ]);
    const onDisk = await readFile(result.tempPath);
    assert.ok(onDisk.equals(pe), '落盘字节必须与源完全一致');
  });
});

test('体积不足 1 MiB、假魔数、坏 PE 头与错误架构一律拒绝并清理', async () => {
  await withTempDir(async (dir) => {
    const small = makePe('x64', 64 * 1024);
    const textFake = Buffer.alloc(MiB + 100, 0x20);
    textFake.write('MZ fake', 0, 'ascii'); // 长度足够但 e_lfanew/PE 头不合法

    const peArm = makePe('arm64');
    const elfArm = makeElf('arm64');
    const elf32 = makeElf('x64');
    elf32[4] = 1; // EI_CLASS 非 64 位
    const machIntel = makeMachO('x64');

    const cases = [
      ['体积不足', small, WIN_X64],
      ['MZ 文本假魔数', textFake, WIN_X64],
      ['PE arm64 头配 x64 资产', peArm, WIN_X64],
      ['ELF arm64 架构配 x64 资产', elfArm, LINUX_X64],
      ['ELF EI_CLASS 非 64 位', elf32, LINUX_X64],
      ['Mach-O x86_64 cputype 配 arm64 资产', machIntel, MAC_ARM64],
    ];

    for (const [label, payload, asset] of cases) {
      const fetchLike = async (url) =>
        String(url).endsWith('/SHA256SUMS')
          ? fakeRes({ body: makeSums([[asset, sha256(payload)]]) })
          : fakeRes({ body: payload });
      const { download } = createDownloader({ fetchLike, env: {} });
      await assert.rejects(
        download('https://custom.test', '1.0.166', asset, dir, new AbortController().signal),
        undefined,
        label,
      );
      assert.deepEqual(await readdir(dir), [], `${label} 后目录必须为空`);
    }

    // 正向补充：Linux ELF、macOS Mach-O、Windows arm64 合法头应通过魔数门禁
    const positive = [
      [makeElf('x64'), LINUX_X64],
      [makeElf('arm64'), 'officecli-linux-arm64'],
      [makeMachO('arm64'), MAC_ARM64],
      [makeMachO('x64'), MAC_X64],
      [makePe('arm64'), WIN_ARM64],
    ];
    for (const [payload, asset] of positive) {
      const fetchLike = async (url) =>
        String(url).endsWith('/SHA256SUMS')
          ? fakeRes({ body: makeSums([[asset, sha256(payload)]]) })
          : fakeRes({ body: payload });
      const { download } = createDownloader({ fetchLike, env: {} });
      const out = await download(
        'https://custom.test',
        '1.0.166',
        asset,
        dir,
        new AbortController().signal,
      );
      assert.equal(out.size, payload.length);
      assert.ok((await readFile(out.tempPath)).equals(payload));
      await rm(out.tempPath, { force: true });
    }
  });
});

test('失败时只清理本次临时文件，不动 dir 中原有文件', async () => {
  await withTempDir(async (dir) => {
    const existing = path.join(dir, 'keep-me.txt');
    await writeFile(existing, 'pre-existing');
    const fetchLike = async (url) =>
      String(url).endsWith('/SHA256SUMS')
        ? fakeRes({ body: makeSums([[WIN_X64, sha256(Buffer.from('different'))]]) })
        : fakeRes({ body: makePe('x64') });
    const { download } = createDownloader({ fetchLike, env: {} });
    await assert.rejects(
      download('https://custom.test', '1.0.166', WIN_X64, dir, new AbortController().signal),
      { code: 'checksum-mismatch' },
    );
    assert.deepEqual(await readdir(dir), ['keep-me.txt']);
    assert.equal(await readFile(existing, 'utf8'), 'pre-existing');
  });
});

test('取消：预取消零请求拒绝，中途取消中断流、清理 .part 且不换默认源', async () => {
  await withTempDir(async (dir) => {
    const isAbort = (err) => err.code === 'aborted' || err.name === 'AbortError';

    // 预取消
    let calls = 0;
    const pre = new AbortController();
    pre.abort();
    const preDl = createDownloader({
      env: {},
      fetchLike: async () => {
        calls += 1;
        return fakeRes();
      },
    });
    await assert.rejects(preDl.download('', '1.0.166', WIN_X64, dir, pre.signal), isAbort);
    assert.equal(calls, 0);
    assert.deepEqual(await readdir(dir), []);

    // 中途取消（边下边触发 abort，并模拟流随 signal 中断）
    const mid = new AbortController();
    const hosts = new Set();
    const pe = makePe('x64');
    const midFetch = async (url, init) => {
      hosts.add(new URL(String(url)).host);
      if (String(url).endsWith('/SHA256SUMS')) {
        return fakeRes({ body: makeSums([[WIN_X64, sha256(pe)]]) });
      }
      const signal = init.signal;
      return {
        status: 200,
        url: String(url),
        headers: {},
        body: (async function* () {
          yield pe.subarray(0, 65536);
          mid.abort();
          if (signal.aborted) {
            const err = new Error('aborted');
            err.name = 'AbortError';
            throw err;
          }
          yield pe.subarray(65536);
        })(),
        async text() {
          return '';
        },
      };
    };
    const midDl = createDownloader({ fetchLike: midFetch, env: {} });
    await assert.rejects(midDl.download('', '1.0.166', WIN_X64, dir, mid.signal), isAbort);
    assert.deepEqual([...hosts], ['d.officecli.ai'], '取消不得触发换源重试');
    assert.deepEqual(await readdir(dir), []);
  });
});

test('latest：从最终 /releases/tag/vX.Y.Z 提取，HEAD 405/403/501 回退 GET，8 秒超时换默认源', async () => {
  // 1) 重定向后从最终响应 URL 提取（忽略 HTML 正文）
  const urls1 = [];
  const dl1 = createDownloader({
    env: {},
    fetchLike: async (url, init) => {
      urls1.push({ url: String(url), method: init.method });
      if (String(url).endsWith('/releases/latest')) {
        return fakeRes({
          status: 302,
          url: String(url),
          headers: { location: '/releases/tag/v1.0.166' },
        });
      }
      return fakeRes({ status: 200, url: String(url), body: '<html>latest</html>' });
    },
  });
  assert.equal(await dl1.latest('https://mirror.test/'), '1.0.166');
  assert.equal(urls1[0].method, 'HEAD');

  // 2) HEAD 405 / 403 / 501 回退 GET 并丢弃正文
  for (const code of [405, 403, 501]) {
    const methods = [];
    const dl = createDownloader({
      env: {},
      fetchLike: async (url, init) => {
        methods.push(init.method);
        if (init.method === 'HEAD') return fakeRes({ status: code, url: String(url) });
        return fakeRes({ status: 200, url: 'https://mirror.test/releases/tag/v2.3.4', body: 'ok' });
      },
    });
    assert.equal(await dl.latest('https://mirror.test'), '2.3.4');
    assert.deepEqual(methods, ['HEAD', 'GET']);
  }

  // 3) 最终 URL 不含合法数字三段版本（含预发布后缀也按三段规则拒绝非数字形态）
  const dlBad = createDownloader({
    env: {},
    fetchLike: async () => fakeRes({ status: 200, url: 'https://mirror.test/releases' }),
  });
  await assert.rejects(dlBad.latest('https://mirror.test'));

  const dlPre = createDownloader({
    env: {},
    fetchLike: async () => fakeRes({ status: 200, url: 'https://mirror.test/releases/tag/v1.0' }),
  });
  await assert.rejects(dlPre.latest('https://mirror.test'));

  // 4) 8 秒探测超时（注入短超时）在默认源下切换下一源；指定源只报超时
  const visited = [];
  const dlTimeout = createDownloader({
    env: {},
    timeoutMs: 40,
    fetchLike: (url, init) =>
      new Promise((resolve, reject) => {
        visited.push(String(url));
        if (String(url).startsWith('https://d.officecli.ai')) {
          // AbortSignal.timeout 的定时器在 Node 中为 unref：假连接须持有 ref 句柄模拟真实挂起 socket
          const holdHandle = setTimeout(() => {}, 10_000);
          init.signal.addEventListener(
            'abort',
            () => {
              clearTimeout(holdHandle);
              reject(init.signal.reason);
            },
            { once: true },
          );
        } else {
          resolve(
            fakeRes({
              status: 200,
              url: 'https://github.com/iOfficeAI/OfficeCLI/releases/tag/v1.0.166',
            }),
          );
        }
      }),
  });
  assert.equal(await dlTimeout.latest(''), '1.0.166');
  assert.equal(visited.length, 2);
  await assert.rejects(
    dlTimeout.latest('https://d.officecli.ai'),
    (err) => err.name === 'TimeoutError' || err.code === 'aborted',
  );
});

test('重定向：最多 10 跳（循环拒绝）、拒绝 HTTPS→HTTP 降级、跨源清除凭据头', async () => {
  // latest 与 download 循环跳转 >10 跳均拒绝
  for (const kind of ['latest', 'download']) {
    await withTempDir(async (dir) => {
      let count = 0;
      const { latest, download } = createDownloader({
        env: {},
        fetchLike: async (url) => {
          count += 1;
          return fakeRes({ status: 302, url: String(url), headers: { location: `/hop/${count}` } });
        },
      });
      const signal = new AbortController().signal;
      await assert.rejects(
        kind === 'latest'
          ? latest('https://loop.test')
          : download('https://loop.test', '1.0.166', WIN_X64, dir, signal),
      );
      assert.ok(count <= 11, `请求次数应不超过 11（初次 + 10 跳），实际 ${count}`);
      assert.deepEqual(await readdir(dir), []);
    });
  }

  // HTTPS → HTTP 降级拒绝，且绝不发出 http 请求
  for (const kind of ['latest', 'download']) {
    await withTempDir(async (dir) => {
      const urls = [];
      const { latest, download } = createDownloader({
        env: {},
        fetchLike: async (url) => {
          urls.push(String(url));
          if (String(url).endsWith('SHA256SUMS')) {
            return fakeRes({ body: makeSums([[WIN_X64, sha256(makePe())]]) });
          }
          return fakeRes({
            status: 302,
            url: String(url),
            headers: { location: 'http://insecure.test/payload' },
          });
        },
      });
      await assert.rejects(
        kind === 'latest'
          ? latest('https://sec.test')
          : download('https://sec.test', '1.0.166', WIN_X64, dir, new AbortController().signal),
      );
      assert.ok(urls.every((u) => u.startsWith('https://')));
      assert.deepEqual(await readdir(dir), []);
    });
  }

  // 同源重定向保留凭据头，跨源重定向清除 authorization / cookie / proxy-authorization
  await withTempDir(async (dir) => {
    const pe = makePe('x64');
    const seen = [];
    const fetchLike = async (url, init) => {
      const u = String(url);
      seen.push({ url: u, headers: { ...init.headers } });
      if (u.endsWith('/SHA256SUMS')) return fakeRes({ body: makeSums([[WIN_X64, sha256(pe)]]) });
      if (u === `https://sec.test/releases/download/v1.0.166/${WIN_X64}`) {
        return fakeRes({ status: 302, url: u, headers: { location: 'https://sec.test/same-hop' } });
      }
      if (u === 'https://sec.test/same-hop') {
        return fakeRes({
          status: 302,
          url: u,
          headers: { location: 'https://cdn.other.test/blob/1' },
        });
      }
      return fakeRes({ status: 200, url: u, body: pe });
    };
    const { download } = createDownloader({
      env: {},
      fetchLike,
      headers: {
        Authorization: 'Bearer secret-token',
        Cookie: 'sid=abc',
        'Proxy-Authorization': 'Basic cred',
        'User-Agent': 'dsh-test-agent',
      },
    });
    await download('https://sec.test', '1.0.166', WIN_X64, dir, new AbortController().signal);
    assert.equal(seen.length, 4); // [SHA256SUMS, 资产初始请求, 同源跳转, 跨源跳转]
    // 初次、同源跳转与跨源前最后一跳均带凭据
    for (const step of [0, 1, 2]) {
      const h = lowerHeaders(seen[step].headers);
      assert.equal(h.authorization, 'Bearer secret-token');
      assert.equal(h.cookie, 'sid=abc');
      assert.equal(h['proxy-authorization'], 'Basic cred');
    }
    // 跨源后敏感头全部清除、普通 UA 保留
    const cross = lowerHeaders(seen[3].headers);
    assert.equal(cross.authorization, undefined);
    assert.equal(cross.cookie, undefined);
    assert.equal(cross['proxy-authorization'], undefined);
    assert.equal(cross['user-agent'], 'dsh-test-agent');
  });
});

test('默认源仅网络层故障换源重试同版本，HTTP 404 与 checksum-mismatch 不换源；指定源不回退', async () => {
  await withTempDir(async (dir) => {
    const pe = makePe('x64');
    const digest = sha256(pe);

    // 1) 网络不可达（ECONNREFUSED）换第二默认源成功
    const hosts1 = [];
    const fetchNet = async (url) => {
      const u = new URL(String(url));
      hosts1.push(u.host);
      if (u.host === 'd.officecli.ai') {
        throw Object.assign(new TypeError('fetch failed'), { cause: { code: 'ECONNREFUSED' } });
      }
      assert.equal(u.pathname.startsWith('/iOfficeAI/OfficeCLI/releases/download/v1.0.166/'), true);
      return String(url).endsWith('/SHA256SUMS')
        ? fakeRes({ body: makeSums([[WIN_X64, digest]]) })
        : fakeRes({ body: pe });
    };
    const d1 = createDownloader({ fetchLike: fetchNet, env: {} });
    const out = await d1.download('', '1.0.166', WIN_X64, dir, new AbortController().signal);
    assert.equal(out.source, 'https://github.com/iOfficeAI/OfficeCLI');
    assert.deepEqual(hosts1, ['d.officecli.ai', 'github.com', 'github.com']);
    await rm(out.tempPath, { force: true });

    // 2) 首源 HTTP 404 绝不换源
    let githubHits = 0;
    const d404 = createDownloader({
      env: {},
      fetchLike: async (url) => {
        if (String(url).includes('github.com')) githubHits += 1;
        return fakeRes({ status: 404, body: 'nf' });
      },
    });
    await assert.rejects(d404.download('', '1.0.166', WIN_X64, dir, new AbortController().signal));
    assert.equal(githubHits, 0);
    assert.deepEqual(await readdir(dir), []);

    // 3) 首源摘要 checksum-mismatch 绝不换源（即使首源响应 HTTP 200 但哈希错）
    let githubHits2 = 0;
    const dMismatch = createDownloader({
      env: {},
      fetchLike: async (url) => {
        const u = String(url);
        if (u.includes('github.com')) githubHits2 += 1;
        if (u.endsWith('/SHA256SUMS'))
          return fakeRes({ body: makeSums([[WIN_X64, 'a'.repeat(64)]]) });
        return fakeRes({ body: pe });
      },
    });
    await assert.rejects(
      dMismatch.download('', '1.0.166', WIN_X64, dir, new AbortController().signal),
      {
        code: 'checksum-mismatch',
      },
    );
    assert.equal(githubHits2, 0);
    assert.deepEqual(await readdir(dir), []);

    // 4) 指定源只使用该源（规范化末尾 /），失败也不回退到默认源
    const onlyHosts = [];
    const dOnly = createDownloader({
      env: {},
      fetchLike: async (url) => {
        onlyHosts.push(new URL(String(url)).host);
        throw Object.assign(new TypeError('fetch failed'), { cause: { code: 'ENOTFOUND' } });
      },
    });
    await assert.rejects(
      dOnly.download(
        'https://only.example.com///',
        '1.0.166',
        WIN_X64,
        dir,
        new AbortController().signal,
      ),
    );
    assert.deepEqual([...new Set(onlyHosts)], ['only.example.com']);

    // 5) latest 指定源 404 不换源
    let defHits = 0;
    const lOnly = createDownloader({
      env: {},
      fetchLike: async (url) => {
        if (String(url).includes('d.officecli.ai') || String(url).includes('github.com'))
          defHits += 1;
        return fakeRes({ status: 404 });
      },
    });
    await assert.rejects(lOnly.latest('https://only.example.com'));
    assert.equal(defHits, 0);
  });
});

test('默认导出的 latest / download 存在且接口可调用（参数校验同步失败不触网）', async () => {
  assert.equal(typeof defaultLatest, 'function');
  assert.equal(typeof defaultDownload, 'function');

  await withTempDir(async (dir) => {
    const { latest, download } = createDownloader({
      env: {},
      fetchLike: async () => {
        throw new Error('不应发出网络请求');
      },
    });
    const signal = new AbortController().signal;
    for (const badSource of [
      'ftp://x.test',
      'file:///etc/passwd',
      'https://u:p@x.test',
      'not a url',
    ]) {
      await assert.rejects(latest(badSource));
      await assert.rejects(download(badSource, '1.0.166', WIN_X64, dir, signal));
    }
    for (const badAsset of [
      '../officecli-win-x64.exe',
      'officecli-win/x64.exe',
      'officecli-win\\x64.exe',
      'officecli-win x64.exe',
      'officecli-win-x64.exe\n',
      'other-x64.exe',
    ]) {
      await assert.rejects(download('https://ok.test', '1.0.166', badAsset, dir, signal));
    }
    for (const badVersion of ['../1.0.166', 'latest', '1.2']) {
      await assert.rejects(download('https://ok.test', badVersion, WIN_X64, dir, signal));
    }
    assert.deepEqual(await readdir(dir), []);
  });
});

function startServer(handler) {
  return new Promise((resolve, reject) => {
    const server = http.createServer(handler);
    server.once('error', reject);
    server.listen(0, '127.0.0.1', () => {
      const addr = server.address();
      resolve({
        server,
        port: addr.port,
        origin: `http://127.0.0.1:${addr.port}`,
        close: () =>
          new Promise((done) => {
            server.closeAllConnections();
            server.close(() => done());
          }),
      });
    });
  });
}

test('代理：NO_PROXY 绕行、ALL_PROXY 回退、宿主 dispatcher 优先，不改 process.env 与全局代理', async () => {
  const proxyUrl = 'http://proxy.local:3128';
  const env = {
    HTTP_PROXY: 'http://http-proxy.local:8080',
    HTTPS_PROXY: proxyUrl,
    ALL_PROXY: 'http://all-proxy.local:1080',
    NO_PROXY: 'bypass.example.com,.internal.test,subdomain.test:8443',
  };

  // 纯函数判定
  assert.equal(proxyForUrl('https://dl.example.com/a', env).useProxy, true);
  assert.equal(proxyForUrl('https://dl.example.com/a', env).httpsProxy, proxyUrl);
  assert.equal(proxyForUrl('https://bypass.example.com/a', env).useProxy, false);
  assert.equal(proxyForUrl('https://x.internal.test/a', env).useProxy, false);
  assert.equal(proxyForUrl('http://subdomain.test:8443/a', env).useProxy, false);
  assert.equal(proxyForUrl('http://subdomain.test:80/a', env).useProxy, true);

  const allOnly = proxyForUrl('https://any.example.com/a', { ALL_PROXY: 'http://all.local:1080' });
  assert.equal(allOnly.useProxy, true);
  assert.equal(allOnly.httpsProxy, 'http://all.local:1080');
  assert.equal(allOnly.httpProxy, 'http://all.local:1080');
  assert.equal(
    proxyForUrl('http://any.example.com/a', { NO_PROXY: '*', HTTP_PROXY: proxyUrl }).useProxy,
    false,
  );

  // 经 download 验证注入到 fetchLike 的 dispatcher 行为
  const pe = makePe('x64');
  const dispatchers = [];
  const fetchLike = async (url, init) => {
    dispatchers.push(init.dispatcher);
    return String(url).endsWith('/SHA256SUMS')
      ? fakeRes({ body: makeSums([[WIN_X64, sha256(pe)]]) })
      : fakeRes({ body: pe });
  };
  await withTempDir(async (dir) => {
    const d = createDownloader({
      fetchLike,
      env: { HTTPS_PROXY: proxyUrl, NO_PROXY: 'direct.example.com' },
    });
    await d.download(
      'https://proxied.example.com',
      '1.0.166',
      WIN_X64,
      dir,
      new AbortController().signal,
    );
    assert.ok(dispatchers[0] !== undefined, '非 NO_PROXY 源应传入 EnvHttpProxyAgent dispatcher');
    dispatchers.length = 0;
    await d.download(
      'https://direct.example.com',
      '1.0.166',
      WIN_X64,
      dir,
      new AbortController().signal,
    );
    assert.equal(dispatchers[0], undefined, 'NO_PROXY 命中的源不得走代理 dispatcher');

    // ALL_PROXY 回退生效
    const dAll = createDownloader({ fetchLike, env: { ALL_PROXY: proxyUrl } });
    dispatchers.length = 0;
    await dAll.download(
      'https://allproxy.example.com',
      '1.0.166',
      WIN_X64,
      dir,
      new AbortController().signal,
    );
    assert.ok(dispatchers[0] !== undefined, '仅 ALL_PROXY 时也应启用代理 dispatcher');

    // 宿主注入 dispatcher 优先
    const hostDispatcher = { name: 'host-agent' };
    const dHost = createDownloader({
      fetchLike,
      dispatcher: hostDispatcher,
      env: { HTTPS_PROXY: proxyUrl },
    });
    dispatchers.length = 0;
    await dHost.download(
      'https://hostproxy.example.com',
      '1.0.166',
      WIN_X64,
      dir,
      new AbortController().signal,
    );
    assert.equal(dispatchers[0], hostDispatcher);
  });

  // 端到端本地离线代理测试：真实 undici fetch + EnvHttpProxyAgent，不发公网请求
  const beforeGlobal = getGlobalDispatcher();
  const proxyEnvBefore = {
    HTTP_PROXY: process.env.HTTP_PROXY,
    HTTPS_PROXY: process.env.HTTPS_PROXY,
    ALL_PROXY: process.env.ALL_PROXY,
    NO_PROXY: process.env.NO_PROXY,
  };
  const elf = makeElf('x64');
  let targetHits = 0;
  let proxyHits = 0;

  const target = await startServer((req, res) => {
    targetHits += 1;
    serveFixture(req.url, res, elf);
  });
  // 代理服务器直接应答（不转发外部），通过 hit 计数即可判断请求是否确实经过代理
  let proxyConnects = 0;
  const proxy = await startServer((req, res) => {
    proxyHits += 1;
    const u = new URL(req.url); // HTTP 代理普通请求收到绝对 URI
    serveFixture(u.pathname, res, elf);
  });
  // undici ProxyAgent 通过 HTTP CONNECT 建立隧道；本地代理只做本机回环隧道转发
  proxy.server.on('connect', (req, clientSocket, head) => {
    proxyConnects += 1;
    const [host, portStr] = String(req.url).split(':');
    if (host !== '127.0.0.1') {
      clientSocket.destroy();
      return;
    }
    const upstream = net.connect(Number(portStr), host, () => {
      clientSocket.write('HTTP/1.1 200 Connection Established\r\n\r\n');
      if (head.length > 0) upstream.write(head);
      upstream.pipe(clientSocket);
      clientSocket.pipe(upstream);
    });
    upstream.on('error', () => clientSocket.destroy());
    clientSocket.on('error', () => upstream.destroy());
  });

  try {
    const asset = LINUX_X64;
    await withTempDir(async (dir) => {
      // 1) NO_PROXY 命中 127.0.0.1：直连目标，代理 0 命中
      const dDirect = createDownloader({
        env: { HTTP_PROXY: proxy.origin, NO_PROXY: '127.0.0.1' },
      });
      await dDirect
        .download(target.origin, '1.0.166', asset, dir, new AbortController().signal)
        .then(async (out) => {
          assert.ok((await readFile(out.tempPath)).equals(elf));
        });
      assert.ok(targetHits >= 2);
      assert.equal(proxyHits, 0);
      assert.equal(proxyConnects, 0, 'NO_PROXY 命中时不应建立代理 CONNECT 隧道');

      // 2) 不命中 NO_PROXY：经过 HTTP 代理 CONNECT 隧道
      const dProxied = createDownloader({
        env: { HTTP_PROXY: proxy.origin, NO_PROXY: 'unrelated.example.com' },
      });
      await dProxied
        .download(target.origin, '1.0.166', asset, dir, new AbortController().signal)
        .then(async (out) => {
          assert.ok((await readFile(out.tempPath)).equals(elf));
        });
      assert.ok(proxyConnects >= 1, '走代理时应经过代理 CONNECT 隧道');

      // 3) ALL_PROXY 回退走真实代理（无 HTTP_PROXY 时由 ALL_PROXY 接管）
      proxyConnects = 0;
      const dAll = createDownloader({
        env: { ALL_PROXY: proxy.origin },
      });
      await dAll
        .download(target.origin, '1.0.166', asset, dir, new AbortController().signal)
        .then(async (out) => {
          assert.ok((await readFile(out.tempPath)).equals(elf));
        });
      assert.ok(proxyConnects >= 1, '仅 ALL_PROXY 时也应经过代理隧道');
    });
  } finally {
    await target.close();
    await proxy.close();
  }

  assert.equal(getGlobalDispatcher(), beforeGlobal, '不得调用 setGlobalDispatcher 改全局代理');
  assert.equal(process.env.HTTP_PROXY, proxyEnvBefore.HTTP_PROXY);
  assert.equal(process.env.HTTPS_PROXY, proxyEnvBefore.HTTPS_PROXY);
  assert.equal(process.env.ALL_PROXY, proxyEnvBefore.ALL_PROXY);
  assert.equal(process.env.NO_PROXY, proxyEnvBefore.NO_PROXY);
});

function serveFixture(pathname, res, elf) {
  if (pathname.endsWith('/SHA256SUMS')) {
    res.writeHead(200, { 'content-type': 'text/plain' });
    res.end(makeSums([[LINUX_X64, sha256(elf)]]));
    return;
  }
  if (pathname.includes('/releases/download/v1.0.166/')) {
    res.writeHead(200, { 'content-type': 'application/octet-stream' });
    res.end(elf);
    return;
  }
  res.writeHead(404);
  res.end();
}

// ---------------------- 评审修复回归测试（T02 review round） ----------------------

test('评审回归①：非网络 TypeError / 无网络 cause 的 fetch failed 在默认源下绝不换源', async () => {
  await withTempDir(async (dir) => {
    // 1) 首源直接抛本地代码 TypeError：不请求第二源，原样报错
    const localBug = new TypeError('boom local bug');
    const hosts1 = [];
    const d1 = createDownloader({
      env: {},
      fetchLike: async (url) => {
        hosts1.push(new URL(String(url)).host);
        throw localBug;
      },
    });
    await assert.rejects(
      d1.download('', '1.0.166', WIN_X64, dir, new AbortController().signal),
      (err) => {
        assert.equal(err, localBug, '应原样拒绝本地 TypeError');
        return true;
      },
    );
    assert.deepEqual(hosts1, ['d.officecli.ai'], '本地 TypeError 不得触发换源');

    const beforeLatest = hosts1.length;
    await assert.rejects(
      d1.latest(''),
      (err) => err === localBug,
      'latest 遇本地 TypeError 同样不得换源',
    );
    assert.deepEqual(
      hosts1.slice(beforeLatest),
      ['d.officecli.ai'],
      'latest 本地 TypeError 不得触发第二默认源',
    );

    // 2) 下载流中途抛本地 TypeError：已落盘 .part 被清理，不换第二源
    const pe = makePe('x64');
    const streamBug = new TypeError('stream local bug');
    const hosts2 = [];
    const d2 = createDownloader({
      env: {},
      fetchLike: async (url) => {
        hosts2.push(new URL(String(url)).host);
        if (String(url).endsWith('/SHA256SUMS')) {
          return fakeRes({ body: makeSums([[WIN_X64, sha256(pe)]]) });
        }
        return {
          status: 200,
          url: String(url),
          headers: {},
          body: (async function* () {
            yield pe.subarray(0, 65536);
            throw streamBug;
          })(),
          async text() {
            return '';
          },
        };
      },
    });
    await assert.rejects(
      d2.download('', '1.0.166', WIN_X64, dir, new AbortController().signal),
      (err) => err === streamBug,
    );
    assert.deepEqual(hosts2, ['d.officecli.ai', 'd.officecli.ai']);
    assert.deepEqual(await readdir(dir), []);

    // 3) 没有明确网络 cause 的 'fetch failed' 也不换源
    const hosts3 = [];
    const d3 = createDownloader({
      env: {},
      fetchLike: async (url) => {
        hosts3.push(new URL(String(url)).host);
        throw Object.assign(new TypeError('fetch failed'), {
          cause: new TypeError('Cannot read properties of undefined'),
        });
      },
    });
    await assert.rejects(d3.download('', '1.0.166', WIN_X64, dir, new AbortController().signal));
    assert.deepEqual(hosts3, ['d.officecli.ai']);
  });
});

test('评审回归②：调用方取消（signal.aborted / UND_ERR_ABORTED / AbortError）立即原样拒绝且不换源', async () => {
  await withTempDir(async (dir) => {
    // 1) UND_ERR_ABORTED 错误（未设 signal.aborted 时也必须识别为取消）绝不换源，原样抛出
    const abortUndici = Object.assign(new Error('Request aborted'), { code: 'UND_ERR_ABORTED' });
    const hosts1 = [];
    const d1 = createDownloader({
      env: {},
      fetchLike: async (url) => {
        hosts1.push(new URL(String(url)).host);
        throw abortUndici;
      },
    });
    await assert.rejects(
      d1.download('', '1.0.166', WIN_X64, dir, new AbortController().signal),
      (err) => {
        assert.equal(err, abortUndici, 'UND_ERR_ABORTED 必须原样立即拒绝');
        return true;
      },
    );
    assert.deepEqual(hosts1, ['d.officecli.ai']);

    const beforeLatest = hosts1.length;
    await assert.rejects(d1.latest(''), (err) => err === abortUndici);
    assert.deepEqual(
      hosts1.slice(beforeLatest),
      ['d.officecli.ai'],
      'latest 遇 UND_ERR_ABORTED 不得换源',
    );

    // 2) 请求中途调用方 abort signal，fetch 拒绝 UND_ERR_ABORTED：不换源、无残留
    const caller = new AbortController();
    const hosts2 = [];
    const d2 = createDownloader({
      env: {},
      fetchLike: async (url, init) => {
        hosts2.push(new URL(String(url)).host);
        if (String(url).endsWith('/SHA256SUMS')) {
          return fakeRes({ body: makeSums([[WIN_X64, sha256(makePe())]]) });
        }
        caller.abort();
        assert.ok(init.signal.aborted);
        throw Object.assign(new Error('The operation was aborted.'), { code: 'UND_ERR_ABORTED' });
      },
    });
    await assert.rejects(
      d2.download('', '1.0.166', WIN_X64, dir, caller.signal),
      (err) =>
        err.code === 'UND_ERR_ABORTED' || err.code === 'aborted' || err.name === 'AbortError',
    );
    assert.deepEqual(
      hosts2,
      ['d.officecli.ai', 'd.officecli.ai'],
      'SHA256SUMS 与资产均在首源，不得换源',
    );
    assert.deepEqual(await readdir(dir), []);

    // 3) 预取消 signal.aborted：零网络请求立即拒绝
    const pre = new AbortController();
    pre.abort();
    let calls = 0;
    const d3 = createDownloader({
      env: {},
      fetchLike: async () => {
        calls += 1;
        return fakeRes();
      },
    });
    await assert.rejects(
      d3.download('', '1.0.166', WIN_X64, dir, pre.signal),
      (err) => err.code === 'aborted' || err.name === 'AbortError',
    );
    assert.equal(calls, 0);
  });
});

test('评审回归③：传相对 dir 时成功返回绝对路径 tempPath 且文件完整', async () => {
  const relDir = `.tmp-t02-rel-${process.pid}-${Math.random().toString(36).slice(2)}`;
  const absDir = path.resolve(relDir);
  try {
    const pe = makePe('x64');
    const fetchLike = async (url) =>
      String(url).endsWith('/SHA256SUMS')
        ? fakeRes({ body: makeSums([[WIN_X64, sha256(pe)]]) })
        : fakeRes({ body: pe });
    const { download } = createDownloader({ fetchLike, env: {} });
    const out = await download(
      'https://rel.example.com',
      '1.0.166',
      WIN_X64,
      path.join(relDir, 'nested'),
      new AbortController().signal,
    );
    assert.equal(path.isAbsolute(out.tempPath), true, 'tempPath 必须是绝对路径');
    assert.equal(path.dirname(out.tempPath), path.resolve(relDir, 'nested'));
    assert.ok((await readFile(out.tempPath)).equals(pe));
  } finally {
    await rm(absDir, { recursive: true, force: true });
  }
});

// ---------------------------------------------------------------------------
// 暂停/恢复/取消（Range 断点续传）

/** 构造可被 AbortSignal 中断的响应体：先产出首块，随后挂起直到被中止。 */
function hangingBody(firstChunk, signal, onWaiting) {
  return (async function* () {
    yield firstChunk;
    onWaiting();
    await new Promise((_resolve, reject) => {
      const abortError = () => Object.assign(new Error('aborted'), { name: 'AbortError' });
      if (signal.aborted) {
        reject(abortError());
        return;
      }
      signal.addEventListener('abort', () => reject(abortError()), { once: true });
    });
  })();
}

async function waitForFileBytes(dir, expected) {
  for (let i = 0; i < 100; i += 1) {
    const names = await readdir(dir);
    const part = names.find((name) => name.startsWith('.part.'));
    if (part && (await readFile(path.join(dir, part))).equals(expected)) return part;
    await new Promise((resolve) => setTimeout(resolve, 5));
  }
  return null;
}

test('暂停保留 .part 并在恢复后用 Range 续传（206 校验 Content-Range）', async () => {
  await withTempDir(async (dir) => {
    const pe = makePe('x64', MiB + 16384);
    const chunkSize = 65536;
    const firstChunk = pe.subarray(0, chunkSize);
    const firstLen = firstChunk.length;
    let markWaiting;
    const waiting = new Promise((resolve) => {
      markWaiting = resolve;
    });
    let attempt = 0;
    const assetRequests = [];
    const fetchLike = async (url, init) => {
      if (String(url).endsWith('/SHA256SUMS')) {
        return fakeRes({ body: makeSums([[WIN_X64, sha256(pe)]]) });
      }
      attempt += 1;
      assetRequests.push({ range: init.headers.range });
      if (attempt === 1) {
        return {
          status: 200,
          headers: {},
          body: hangingBody(firstChunk, init.signal, markWaiting),
        };
      }
      assert.equal(attempt, 2, '只应发起一次续传请求');
      const offset = firstLen;
      return {
        status: 206,
        headers: { 'content-range': `bytes ${offset}-${pe.length - 1}/${pe.length}` },
        body: toAsyncChunks(pe.subarray(offset), chunkSize),
      };
    };
    const { download } = createDownloader({ fetchLike, env: {} });
    const pauseSource = createPauseSource();
    const controller = new AbortController();
    const progress = [];
    let settled = false;
    const pending = download(
      'https://custom.test',
      '1.0.166',
      WIN_X64,
      dir,
      controller.signal,
      pauseSource.token,
      (item) => progress.push(item),
    );
    pending.then(
      () => {
        settled = true;
      },
      () => {
        settled = true;
      },
    );
    await waiting;
    assert.ok(await waitForFileBytes(dir, firstChunk), '首块应已写入 .part');
    assert.equal(pauseSource.pause(), true);
    assert.equal(pauseSource.pause(), false, '重复暂停应幂等');
    await new Promise((resolve) => setTimeout(resolve, 30));
    assert.equal(settled, false, '暂停期间下载不得结束');
    const part = (await readdir(dir)).find((name) => name.startsWith('.part.'));
    assert.ok(part, '暂停期间必须保留 .part');
    assert.ok((await readFile(path.join(dir, part))).equals(firstChunk));
    assert.equal(assetRequests.length, 1, '暂停期间不得发新请求');
    assert.equal(pauseSource.isPaused(), true);
    assert.equal(pauseSource.resume(), true);
    assert.equal(pauseSource.resume(), false, '未暂停时恢复应返回 false');

    const out = await pending;
    assert.equal(out.size, pe.length);
    assert.equal(out.sha256, sha256(pe));
    assert.ok((await readFile(out.tempPath)).equals(pe), '续传后字节必须与源完全一致');
    assert.deepEqual(assetRequests, [{ range: undefined }, { range: `bytes=${firstLen}-` }]);
    assert.deepEqual(await readdir(dir), [path.basename(out.tempPath)]);
    // 206 Content-Range 携带总大小，续传时已在首包报告 offset 与总字节，最终报告完整大小
    assert.ok(
      progress.some((item) => item.downloaded === firstLen && item.total === pe.length),
      '206 响应应报告已写 offset 与总大小',
    );
    assert.deepEqual(progress[progress.length - 1], {
      downloaded: pe.length,
      total: pe.length,
    });
  });
});

test('下载进度回调：初始 0/总大小并随写入字节推进（200 Content-Length）', async () => {
  await withTempDir(async (dir) => {
    const pe = makePe('x64', MiB + 16384);
    const fetchLike = async (url) => {
      if (String(url).endsWith('/SHA256SUMS')) {
        return fakeRes({ body: makeSums([[WIN_X64, sha256(pe)]]) });
      }
      return fakeRes({
        status: 200,
        headers: { 'content-length': String(pe.length) },
        body: pe,
      });
    };
    const { download } = createDownloader({ fetchLike, env: {} });
    const progress = [];
    const out = await download(
      'https://custom.test',
      '1.0.166',
      WIN_X64,
      dir,
      new AbortController().signal,
      undefined,
      (item) => progress.push(item),
    );
    assert.equal(out.size, pe.length);
    assert.deepEqual(progress[0], { downloaded: 0, total: pe.length });
    assert.deepEqual(progress[progress.length - 1], {
      downloaded: pe.length,
      total: pe.length,
    });
    for (let i = 1; i < progress.length; i += 1) {
      assert.ok(progress[i].downloaded >= progress[i - 1].downloaded, '进度不得回退');
      assert.equal(progress[i].total, pe.length);
    }
    assert.ok(
      progress.some((item) => item.downloaded > 0 && item.downloaded < pe.length),
      '应报告中间进度',
    );
  });
});

test('续传时服务端忽略 Range 返回 200、416 或 Content-Range 不符：丢弃部分并完整重下', async () => {
  const pe = makePe('x64', MiB + 16384);
  const chunkSize = 65536;
  const firstChunk = pe.subarray(0, chunkSize);
  const firstLen = firstChunk.length;

  for (const scenario of ['ignore-range', 'status-416', 'bad-content-range']) {
    await withTempDir(async (dir) => {
      let markWaiting;
      const waiting = new Promise((resolve) => {
        markWaiting = resolve;
      });
      let attempt = 0;
      const assetRequests = [];
      const fetchLike = async (url, init) => {
        if (String(url).endsWith('/SHA256SUMS')) {
          return fakeRes({ body: makeSums([[WIN_X64, sha256(pe)]]) });
        }
        attempt += 1;
        assetRequests.push({ range: init.headers.range });
        if (attempt === 1) {
          return {
            status: 200,
            headers: {},
            body: hangingBody(firstChunk, init.signal, markWaiting),
          };
        }
        if (attempt === 2) {
          if (scenario === 'status-416') return fakeRes({ status: 416, body: 'range' });
          if (scenario === 'bad-content-range') {
            return {
              status: 206,
              headers: { 'content-range': `bytes 0-${pe.length - 1}/${pe.length}` },
              body: toAsyncChunks(pe),
            };
          }
          return fakeRes({ status: 200, body: pe, headers: {} });
        }
        return fakeRes({ status: 200, body: pe });
      };
      const { download } = createDownloader({ fetchLike, env: {} });
      const pauseSource = createPauseSource();
      const pending = download(
        'https://custom.test',
        '1.0.166',
        WIN_X64,
        dir,
        new AbortController().signal,
        pauseSource.token,
      );
      await waiting;
      assert.ok(await waitForFileBytes(dir, firstChunk));
      pauseSource.pause();
      await new Promise((resolve) => setTimeout(resolve, 20));
      pauseSource.resume();
      const out = await pending;
      assert.equal(out.size, pe.length, scenario);
      assert.ok((await readFile(out.tempPath)).equals(pe), `${scenario} 最终文件必须完整`);
      if (scenario === 'ignore-range') {
        // 服务端返回 200 完整内容时直接以本次响应从头写入，无需第三次请求
        assert.equal(attempt, 2, scenario);
        assert.deepEqual(
          assetRequests.map((item) => item.range),
          [undefined, `bytes=${firstLen}-`],
          scenario,
        );
      } else {
        assert.equal(attempt, 3, `${scenario} 应重启一次`);
        assert.deepEqual(
          assetRequests.map((item) => item.range),
          [undefined, `bytes=${firstLen}-`, undefined],
          `${scenario} 重启请求不得再带 Range`,
        );
      }
      assert.deepEqual(await readdir(dir), [path.basename(out.tempPath)]);
    });
  }
});

test('续传持续异常时达到重启上限并清理 .part', async () => {
  await withTempDir(async (dir) => {
    const pe = makePe('x64');
    let assetRequests = 0;
    const fetchLike = async (url) => {
      if (String(url).endsWith('/SHA256SUMS')) {
        return fakeRes({ body: makeSums([[WIN_X64, sha256(pe)]]) });
      }
      assetRequests += 1;
      return {
        status: 206,
        headers: { 'content-range': `bytes 0-${pe.length - 1}/${pe.length}` },
        body: toAsyncChunks(pe),
      };
    };
    const { download } = createDownloader({ fetchLike, env: {} });
    await assert.rejects(
      download(
        'https://custom.test',
        '1.0.166',
        WIN_X64,
        dir,
        new AbortController().signal,
        createPauseSource().token,
      ),
      { code: 'range-restart-limit' },
    );
    assert.equal(assetRequests, 3, '0 偏移收到 206 也应有限次重启后报错');
    assert.deepEqual(await readdir(dir), []);
  });
});

test('暂停后取消：清理 .part、拒绝 aborted、不发后续请求且不换默认源', async () => {
  await withTempDir(async (dir) => {
    const pe = makePe('x64');
    const firstChunk = pe.subarray(0, 4096);
    let markWaiting;
    const waiting = new Promise((resolve) => {
      markWaiting = resolve;
    });
    const hosts = new Set();
    const fetchLike = async (url, init) => {
      hosts.add(new URL(String(url)).host);
      if (String(url).endsWith('/SHA256SUMS')) {
        return fakeRes({ body: makeSums([[WIN_X64, sha256(pe)]]) });
      }
      return { status: 200, headers: {}, body: hangingBody(firstChunk, init.signal, markWaiting) };
    };
    const { download } = createDownloader({ fetchLike, env: {} });
    const pauseSource = createPauseSource();
    const controller = new AbortController();
    const pending = download('', '1.0.166', WIN_X64, dir, controller.signal, pauseSource.token);
    await waiting;
    assert.ok(await waitForFileBytes(dir, firstChunk));
    pauseSource.pause();
    await new Promise((resolve) => setTimeout(resolve, 20));
    assert.equal((await readdir(dir)).length, 1, '暂停时应保留 .part');
    controller.abort();
    await assert.rejects(pending, (err) => err.code === 'aborted' || err.name === 'AbortError');
    assert.deepEqual(await readdir(dir), [], '取消后必须清理 .part');
    assert.deepEqual([...hosts], ['d.officecli.ai'], '取消不得触发换源重试');
  });
});

test('清单请求期间暂停：中止后恢复重试清单并正常完成下载', async () => {
  await withTempDir(async (dir) => {
    const pe = makePe('x64');
    let manifestAttempts = 0;
    let assetAttempts = 0;
    let markWaiting;
    const waiting = new Promise((resolve) => {
      markWaiting = resolve;
    });
    const fetchLike = async (url, init) => {
      if (String(url).endsWith('/SHA256SUMS')) {
        manifestAttempts += 1;
        if (manifestAttempts === 1) {
          markWaiting();
          await new Promise((_resolve, reject) => {
            init.signal.addEventListener(
              'abort',
              () => reject(Object.assign(new Error('aborted'), { name: 'AbortError' })),
              { once: true },
            );
          });
        }
        return fakeRes({ body: makeSums([[WIN_X64, sha256(pe)]]) });
      }
      assetAttempts += 1;
      return fakeRes({ body: pe });
    };
    const { download } = createDownloader({ fetchLike, env: {} });
    const pauseSource = createPauseSource();
    const pending = download(
      'https://custom.test',
      '1.0.166',
      WIN_X64,
      dir,
      new AbortController().signal,
      pauseSource.token,
    );
    await waiting;
    pauseSource.pause();
    await new Promise((resolve) => setTimeout(resolve, 20));
    assert.equal(manifestAttempts, 1);
    pauseSource.resume();
    const out = await pending;
    assert.equal(manifestAttempts, 2, '恢复后应重试清单请求');
    assert.equal(assetAttempts, 1);
    assert.ok((await readFile(out.tempPath)).equals(pe));
  });
});
