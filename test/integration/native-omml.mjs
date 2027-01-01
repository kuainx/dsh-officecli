import assert from 'node:assert/strict';
import path from 'node:path';
import { sha256File } from '../fixtures/documents.mjs';
import { cases } from '../generators/formula-cases.mjs';
import { math, tree } from './formulas.mjs';

const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const r = (s) => `<m:r><m:t>${s}</m:t></m:r>`;
const cn = (s) => `<m:r><m:rPr><m:nor/></m:rPr><m:t>${s}</m:t></m:r>`;
const wrap = (body) => `<m:oMath xmlns:m="${M}">${body}</m:oMath>`;
const frac = (num, den) => `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;
const sSub = (base, sub) => `<m:sSub><m:e>${base}</m:e><m:sub>${sub}</m:sub></m:sSub>`;
const sPre = (sub, sup, base) =>
  `<m:sPre><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup><m:e>${base}</m:e></m:sPre>`;
const phant = (body) =>
  `<m:phant><m:phantPr><m:show m:val="0"/></m:phantPr><m:e>${body}</m:e></m:phant>`;
const eqArr = (...rows) => `<m:eqArr>${rows.map((row) => `<m:e>${row}</m:e>`).join('')}</m:eqArr>`;
const mat2 = (a, b, c, d) =>
  `<m:m><m:mr><m:e>${a}</m:e><m:e>${b}</m:e></m:mr><m:mr><m:e>${c}</m:e><m:e>${d}</m:e></m:mr></m:m>`;
const box = (body) => `<m:box><m:boxPr><m:noBreak m:val="1"/></m:boxPr><m:e>${body}</m:e></m:box>`;

const shape = (omml) => tree(math(omml));
const entry = (id, mode, omml) => ({ id, mode, shape: shape(omml) });
const sample = (s) => entry(s.id, s.mode, s.omml);

const samples = cases.filter((c) => c.id.startsWith('LOSS-'));
const matrixAdd = wrap(mat2(cn('甲'), cn('乙'), cn('丙'), cn('丁')));
const matrixEdit = wrap(mat2(r('a'), r('b'), r('c'), cn('中')));
const sPreEdit = wrap(sPre(cn('前下'), cn('前上'), r('A')));
const phantEdit = wrap(phant(cn('保留')) + r('=0'));
const eqArrEdit = wrap(eqArr(cn('收入') + r('=100'), cn('支出') + r('=70')));
const boxEdit = wrap(box(cn('甲−乙')));
const inlineAdd = wrap(cn('余额') + r('=') + sSub(r('B'), cn('期末')));
const editedFraction = frac(cn('利润'), cn('数量')); // 04：分子改“利润”，分母保留新增分式的“数量”。
const expected = [
  sample(samples[0]),
  sample(samples[1]),
  sample(samples[2]),
  // 03：原矩阵第二行第二列 d → 中文“中”。
  entry('LOSS-05', 'display', matrixEdit),
  sample(samples[5]),
  sample(samples[6]),
  sample(samples[7]),
  // 10：混合批中把带 noBreak 的 box 改为中文。
  entry('LOSS-09', 'inline', boxEdit),
  sample(samples[9]),
  sample(samples[11]),
  // 07：幻影文字改为中文，show=0 属性必须完整保留。
  entry('LOSS-13', 'inline', phantEdit),
  // 06：中文前置上下标。
  entry('LOSS-14', 'display', sPreEdit),
  // 08：只改第二行，保留第一行和原来的两行结构。
  entry('LOSS-15', 'display', eqArrEdit),
  // 01 新增中文分式 → 04 改分子 → 05 加中文下标。
  entry('A1', 'display', wrap(sSub(editedFraction, cn('合计')))),
  entry('A2', 'display', matrixAdd),
  // 10：混合批新增的中文行内公式。
  entry('A3', 'inline', inlineAdd),
];

function checkAll(actual, list, label) {
  assert.equal(actual.length, list.length, `${label}：公式数量`);
  list.forEach((x, i) => {
    assert.equal(actual[i].mode, x.mode, `${label} ${x.id} 模式`);
    assert.deepEqual(tree(math(actual[i].omml)), x.shape, `${label} ${x.id} 完整 OMML`);
  });
}

export async function verifyNativeOmml(call, staged) {
  const opened = (await call('officecli_open', { path: staged.path, mode: 'edit' })).data;
  const { taskId: task, workspaceDir } = opened;
  const draft = path.join(workspaceDir, 'draft', staged.name);
  const read = async (id) =>
    (await call('officecli_read', { task: id, scope: 'equations', includeOmml: true, limit: 100 }))
      .data.equations;

  const initial = await read(task);
  checkAll(initial, samples.map(sample), '原始');
  const originalHash = await sha256File(draft);
  const [checkpoint] = (
    await call('officecli_checkpoint', { task, action: 'create', note: '原生 OMML 基线' })
  ).data.checkpoints;
  assert.equal(checkpoint.sha256, originalHash, '检查点哈希与草稿一致');
  const at = (id) => initial[samples.findIndex((c) => c.id === id)].path;

  // 01 新增中文分式，02 新增中文矩阵。
  const fractionAdd = wrap(frac(cn('成本'), cn('数量')));
  await call('officecli_edit', {
    task,
    operations: [
      { op: 'add_equation', parent: '/body', mode: 'display', omml: fractionAdd },
      { op: 'add_equation', parent: '/body', mode: 'display', omml: matrixAdd },
    ],
  });
  const added = await read(task);
  assert.equal(added.length, samples.length + 2);
  const addedFraction = added[samples.length];
  const addedMatrix = added[samples.length + 1];
  assert.equal(addedFraction.mode, 'display');
  assert.deepEqual(tree(math(addedFraction.omml)), shape(fractionAdd), '01 原生新增中文分式');
  assert.equal(addedMatrix.mode, 'display');
  assert.deepEqual(tree(math(addedMatrix.omml)), shape(matrixAdd), '02 新增中文矩阵');

  // 03 改矩阵第二行第二列，04 改分子保留分母，06 前置上下标，07 幻影中文，08 多行改一行。
  await call('officecli_edit', {
    task,
    operations: [
      { op: 'set_equation', path: at('LOSS-05'), omml: matrixEdit },
      { op: 'set_equation', path: addedFraction.path, omml: wrap(editedFraction) },
      { op: 'set_equation', path: at('LOSS-14'), omml: sPreEdit },
      { op: 'set_equation', path: at('LOSS-13'), omml: phantEdit },
      { op: 'set_equation', path: at('LOSS-15'), omml: eqArrEdit },
    ],
  });
  const mid = await read(task);
  assert.equal(mid.length, samples.length + 2);
  assert.equal(mid[samples.length].mode, 'display');
  assert.deepEqual(
    tree(math(mid[samples.length].omml)),
    shape(wrap(editedFraction)),
    '04 改分子保留分母',
  );

  // 05 给新增分式加入中文下标。
  await call('officecli_edit', {
    task,
    operations: [
      {
        op: 'set_equation',
        path: addedFraction.path,
        omml: wrap(sSub(editedFraction, cn('合计'))),
      },
    ],
  });

  // 09 删除指定公式；前后邻居 LOSS-10、LOSS-12 由最终完整序列核对不变。
  await call('officecli_edit', {
    task,
    operations: [{ op: 'remove_equation', path: at('LOSS-11') }],
  });

  // 10 混合批：新增、修改、删除各一。
  await call('officecli_edit', {
    task,
    operations: [
      { op: 'add_equation', parent: '/body', mode: 'inline', omml: inlineAdd },
      { op: 'set_equation', path: at('LOSS-09'), omml: boxEdit },
      { op: 'remove_equation', path: at('LOSS-04') },
    ],
  });

  // 11 非法 OMML 拒绝且草稿字节不变；每个非法批都先带一个有效操作。
  const beforeInvalid = await sha256File(draft);
  const validAdd = {
    op: 'add_equation',
    parent: '/body',
    mode: 'display',
    omml: wrap(cn('不应落盘')),
  };
  await assert.rejects(
    call('officecli_edit', {
      task,
      operations: [
        validAdd,
        {
          op: 'add_equation',
          parent: '/body',
          mode: 'display',
          omml: `<m:oMath xmlns:m="${M}"><m:r><m:t>坏</m:t></m:r>`,
        },
      ],
    }),
    { code: 'invalid-omml' },
    '11 畸形 OMML 应在规划期以 invalid-omml 拒绝',
  );
  assert.equal(await sha256File(draft), beforeInvalid, '11 畸形 OMML 拒绝后草稿哈希不变');
  await assert.rejects(
    call('officecli_edit', {
      task,
      operations: [
        validAdd,
        {
          op: 'add_equation',
          parent: '/body',
          mode: 'display',
          // 合法 XML，但 m:r 内 m:t 出现在 m:rPr 之前，违反 OMML Schema 顺序。
          omml: `<m:oMath xmlns:m="${M}"><m:r><m:t>顺序错误</m:t><m:rPr><m:nor/></m:rPr></m:r></m:oMath>`,
        },
      ],
    }),
    (e) => {
      assert.equal(e.code, 'cli-exit', `${e.code}: ${e.message}`);
      assert.match(e.message, /Schema/i);
      assert.match(e.message, /rPr/);
      return true;
    },
    '11 合法 XML、非法 Schema 的 OMML 应在写入校验阶段被拒绝',
  );
  assert.equal(await sha256File(draft), beforeInvalid, '11 Schema 拒绝后草稿哈希不变');

  checkAll(await read(task), expected, '全部原生编辑后');

  // 12 交付重开验证全部结果，再恢复检查点核对原始公式与哈希。
  const delivery = (await call('officecli_deliver', { task, fileName: `native-${staged.name}` }))
    .data;
  assert.equal(await sha256File(delivery.path), delivery.sha256, '交付文件哈希');
  assert.equal(await sha256File(staged.path), staged.sha256, '交付后原件副本哈希不变');
  const reopened = (await call('officecli_open', { path: delivery.path, mode: 'read' })).data
    .taskId;
  checkAll(await read(reopened), expected, '12 交付重开');
  await call('officecli_close', { task: reopened });

  await call('officecli_checkpoint', {
    task,
    action: 'restore',
    version: checkpoint.version,
  });
  assert.equal(await sha256File(draft), originalHash, '12 恢复后草稿哈希等于检查点');
  checkAll(await read(task), samples.map(sample), '12 恢复原始');
  await call('officecli_close', { task, discard: true });
  assert.equal(await sha256File(staged.path), staged.sha256, '12 结束后原件副本哈希不变');
  console.log(
    `原生 OMML 01–12：原始 ${samples.length}，交付 ${expected.length}，两类非法批次均未改变草稿，恢复后哈希一致`,
  );
}
