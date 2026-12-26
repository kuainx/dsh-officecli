// T01：原生运行时资产映射、发布标签与 Linux libc 探测的单元测试。
// 约定：只导入编译产物 ../lib/src/core/release.js；不访问公网、不真实执行外部 ldd、不修改系统文件。
// libc 探测通过 decideLibc 纯函数与 detectLibc 的可注入探测依赖进行隔离测试。
import test from 'node:test';
import assert from 'node:assert/strict';

import { assetFor, releaseTag, detectLibc, decideLibc } from '../lib/src/core/release.js';

/** 错误信息必须为中文（校验失败一律抛带中文说明的 Error）。 */
const CHINESE_ERROR = /[\u4e00-\u9fff]/;

/** 断言调用抛出带中文信息的 Error，并返回该错误以便进一步检查。 */
function assertChineseError(fn, label) {
  let captured;
  assert.throws(
    fn,
    (error) => {
      captured = error;
      return error instanceof Error && CHINESE_ERROR.test(error.message);
    },
    `${label}：应抛出带中文信息的 Error`,
  );
  return captured;
}

test('8 种资产与非法版本', () => {
  // 计划指定的最小断言
  assert.equal(assetFor('linux', 'arm64', 'musl'), 'officecli-linux-alpine-arm64');
  assert.equal(releaseTag('1.0.166-test.1'), 'v1.0.166');
  assert.throws(() => releaseTag('../1.0.166'));

  // 表驱动覆盖 8 种合法组合（Windows 仅额外带 .exe；linux musl 走 alpine 资产名）
  const cases = [
    ['win32', 'x64', undefined, 'officecli-win-x64.exe'],
    ['win32', 'arm64', undefined, 'officecli-win-arm64.exe'],
    ['darwin', 'x64', undefined, 'officecli-mac-x64'],
    ['darwin', 'arm64', undefined, 'officecli-mac-arm64'],
    ['linux', 'x64', 'glibc', 'officecli-linux-x64'],
    ['linux', 'arm64', 'glibc', 'officecli-linux-arm64'],
    ['linux', 'x64', 'musl', 'officecli-linux-alpine-x64'],
    ['linux', 'arm64', 'musl', 'officecli-linux-alpine-arm64'],
  ];
  for (const [os, arch, libc, expected] of cases) {
    assert.equal(assetFor(os, arch, libc), expected, `资产映射 ${os}/${arch}/${String(libc)}`);
  }

  // 未知架构、不支持的系统、linux 缺少/非法 libc、非 linux 多余 libc：一律拒绝，不猜测
  const invalidAssetCalls = [
    ['linux', 'x64', undefined],
    ['linux', 'arm64', undefined],
    ['linux', 'x64', ''],
    ['linux', 'x64', 'glibc2'],
    ['linux', 'x64', 'MUSL'],
    ['linux', 'ia32', 'glibc'],
    ['linux', 'arm', 'musl'],
    ['linux', 'X64', 'glibc'],
    ['linux', 'x64 ', 'glibc'],
    ['win32', 'ia32'],
    ['win32', 'arm'],
    ['win32', 'X64'],
    ['win32', 'x64', 'musl'],
    ['darwin', 'ppc64'],
    ['darwin', 'x64', 'glibc'],
    ['freebsd', 'x64'],
    ['aix', 'x64', 'glibc'],
    ['Linux', 'x64', 'glibc'],
    ['linux ', 'x64', 'glibc'],
    ['', 'x64'],
    [undefined, 'x64', 'glibc'],
    ['linux', undefined, 'glibc'],
  ];
  for (const [os, arch, libc] of invalidAssetCalls) {
    const error = assertChineseError(
      () => assetFor(os, arch, libc),
      `非法资产参数 ${String(os)}/${String(arch)}/${String(libc)}`,
    );
    assert.match(error.message, /操作系统|架构|libc/i);
  }

  // 合法版本：预发布 `-` 与构建 `+` 后缀全部剥离，取数字三段；返回值一律以 v 开头
  const validVersions = [
    ['1.0.166', 'v1.0.166'],
    ['1.0.166-test.1', 'v1.0.166'],
    ['1.0.166+build.5', 'v1.0.166'],
    ['1.0.166-rc.1+build.5', 'v1.0.166'],
    ['0.0.0', 'v0.0.0'],
    ['10.20.30-alpha-0.3.7', 'v10.20.30'],
    ['2026.12.25-0.3.7', 'v2026.12.25'],
  ];
  for (const [version, expected] of validVersions) {
    assert.equal(releaseTag(version), expected, `发布标签 ${version}`);
  }

  // 畸形版本：路径穿越、段数不对、带 v 前缀、空格、反斜杠、控制字符、非法后缀等全部拒绝
  const malformedVersions = [
    '../1.0.166',
    '..\\1.0.166',
    '1.0.166/..',
    '1.0.166\\',
    '1.2',
    '1.2.3.4',
    'v1.0.166',
    'V1.0.166',
    '1.0.166 ',
    ' 1.0.166',
    '1.0. 166',
    '1.0.166\n',
    '1.0.166\r\n',
    '1.0.166\t',
    '1.0.166\u0000',
    '1.0.166\u0007',
    '1.0.166\u007f',
    '1.0.166-test.1/evil',
    '1.0.166-test.1\\evil',
    '1.0.166-test.1 evil',
    '1.0.166-测试',
    '',
    '.1.2',
    '1.2.',
    '1..3',
    '-1.2.3',
    '01.2.3',
    '1.0.01',
    '1.0.166-',
    '1.0.166+',
    '1.0.166-a.',
    '1.0.166-.a',
    '1.0.166-a..b',
    '1.0.166-a+b+c',
    '1.0.166+a..b',
    '1.0.166++',
  ];
  for (const version of malformedVersions) {
    assertChineseError(() => releaseTag(version), `畸形版本 ${JSON.stringify(version)}`);
  }

  // 非字符串输入同样拒绝（防御 JS 调用方绕过类型检查）
  for (const bad of [undefined, null, 166, {}, ['1.0.166']]) {
    assertChineseError(() => releaseTag(bad), `非字符串版本 ${String(bad)}`);
  }
});

test('libc 判定优先级与不猜测', () => {
  // 1) glibcVersionRuntime 有值即命中 glibc，优先于 Alpine 标记与 ldd 输出
  assert.equal(decideLibc({ glibcVersionRuntime: '2.39' }), 'glibc');
  assert.equal(
    decideLibc({ glibcVersionRuntime: '2.39', alpineRelease: '3.20.3', lddOutput: 'musl libc' }),
    'glibc',
  );

  // 2) 无 glibcVersionRuntime 时，/etc/alpine-release 有内容即命中 musl（优先于 ldd）
  assert.equal(decideLibc({ alpineRelease: '3.20.3' }), 'musl');
  assert.equal(decideLibc({ alpineRelease: '3.20.3', lddOutput: 'ldd (GNU libc) 2.39' }), 'musl');

  // 3) 前两项均无结论时，ldd --version 输出含 musl（大小写不敏感）才命中 musl
  assert.equal(decideLibc({ lddOutput: 'musl libc (x86_64)\nVersion 1.2.5' }), 'musl');
  assert.equal(decideLibc({ lddOutput: 'MUSL libc' }), 'musl');
  assert.equal(
    decideLibc({ glibcVersionRuntime: '   ', alpineRelease: '\n', lddOutput: 'musl libc' }),
    'musl',
  );

  // 4) 无法确认时不猜：空白值、GNU ldd 输出、命令缺失、空探测全部抛中文错误
  const unknownProbes = [
    {},
    { glibcVersionRuntime: '' },
    { glibcVersionRuntime: '  ' },
    { glibcVersionRuntime: '  ', alpineRelease: ' \n' },
    { lddOutput: 'ldd (GNU libc) 2.39' },
    { lddOutput: 'GNU C Library (GNU libc) stable release version 2.39.' },
    { lddOutput: 'ldd: command not found' },
    { lddOutput: '' },
    { alpineRelease: '', lddOutput: 'GNU libc 2.39' },
  ];
  for (const probe of unknownProbes) {
    const error = assertChineseError(
      () => decideLibc(probe),
      `未知 libc 探测 ${JSON.stringify(probe)}`,
    );
    assert.match(error.message, /libc|glibc|musl/i);
  }
});

test('detectLibc 按优先级探测并短路，未知时抛中文错误', async () => {
  const calls = { glibc: 0, alpine: 0, ldd: 0 };
  const reset = () => {
    calls.glibc = 0;
    calls.alpine = 0;
    calls.ldd = 0;
  };

  // 可注入探测依赖：模拟 glibcVersionRuntime、/etc/alpine-release 与 ldd --version，
  // 不触碰真实 process.report / 文件系统 / 子进程。
  const makeDeps = (inputs) => ({
    readGlibcVersionRuntime: () => {
      calls.glibc += 1;
      if (inputs.glibc instanceof Error) throw inputs.glibc;
      return inputs.glibc;
    },
    readAlpineRelease: async () => {
      calls.alpine += 1;
      if (inputs.alpine instanceof Error) throw inputs.alpine;
      return inputs.alpine;
    },
    readLddVersion: async () => {
      calls.ldd += 1;
      if (inputs.ldd instanceof Error) throw inputs.ldd;
      return inputs.ldd;
    },
  });

  // 1) glibcVersionRuntime 有值 → glibc，且不再读取 Alpine 标记或执行 ldd
  reset();
  assert.equal(
    await detectLibc(makeDeps({ glibc: '2.39', alpine: '3.20.3', ldd: 'musl libc' })),
    'glibc',
  );
  assert.deepEqual(calls, { glibc: 1, alpine: 0, ldd: 0 });

  // 2) glibcVersionRuntime 缺失 → Alpine 标记命中 musl，且不再执行 ldd
  reset();
  assert.equal(
    await detectLibc(makeDeps({ alpine: '3.20.3', ldd: 'ldd (GNU libc) 2.39' })),
    'musl',
  );
  assert.deepEqual(calls, { glibc: 1, alpine: 1, ldd: 0 });

  // 3) glibcVersionRuntime 仅为空白 → 视为缺失，继续检查 Alpine 标记
  reset();
  assert.equal(
    await detectLibc(makeDeps({ glibc: '  \n', alpine: '3.20.3', ldd: 'musl libc' })),
    'musl',
  );
  assert.deepEqual(calls, { glibc: 1, alpine: 1, ldd: 0 });

  // 4) 前两项无结论 → 检查 ldd --version 输出是否含 musl
  reset();
  assert.equal(await detectLibc(makeDeps({ ldd: 'musl libc (x86_64)\nVersion 1.2.5' })), 'musl');
  assert.deepEqual(calls, { glibc: 1, alpine: 1, ldd: 1 });

  // 5) 前序探测抛错视为无结论，继续后续探测（不把系统异常泄漏为判定依据）
  reset();
  assert.equal(
    await detectLibc(
      makeDeps({
        glibc: new Error('report 不可用'),
        alpine: new Error('EACCES'),
        ldd: 'musl libc',
      }),
    ),
    'musl',
  );
  assert.deepEqual(calls, { glibc: 1, alpine: 1, ldd: 1 });

  // 6) 所有探测均无法确认（ldd 仅报告 GNU libc）→ 拒绝且给出中文错误，不猜测
  reset();
  let unknownError;
  await assert.rejects(
    detectLibc(makeDeps({ ldd: 'ldd (GNU libc) 2.39' })),
    (error) => {
      unknownError = error;
      return error instanceof Error && CHINESE_ERROR.test(error.message);
    },
    '未知 libc 应抛中文 Error',
  );
  assert.match(unknownError.message, /libc|glibc|musl/i);
  assert.deepEqual(calls, { glibc: 1, alpine: 1, ldd: 1 });

  // 7) 三个探测回调全部抛错 → 同样以中文错误拒绝
  reset();
  await assert.rejects(
    detectLibc(makeDeps({ glibc: new Error('x'), alpine: new Error('y'), ldd: new Error('z') })),
    (error) => error instanceof Error && CHINESE_ERROR.test(error.message),
    '探测全失败应抛中文 Error',
  );
  assert.deepEqual(calls, { glibc: 1, alpine: 1, ldd: 1 });
});
