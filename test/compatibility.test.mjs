import assert from 'node:assert/strict';
import path from 'node:path';
import test from 'node:test';
import { indexDocx } from '../lib/src/core/docx/index.js';
import { DOCUMENTS_DIR, sha256, verifyDocumentFixture } from './fixtures/documents.mjs';

// 固定 5e5dd6f 的五份 DOCX 索引输出（含字段顺序）。已与继承功能前的两份合并摘要核对。
// 新增样本不改变这组基线。失败时先检查原件与索引差异，勿随样本生成自动刷新。
const snapshots = {
  'formulas-chinese.docx': {
    basic: '9e5c69bf72b2c86516d663b3ebb95a258dbe39c871b834b9508328d5dd3c4852',
    direct: '9e5c69bf72b2c86516d663b3ebb95a258dbe39c871b834b9508328d5dd3c4852',
  },
  'formulas-complex.docx': {
    basic: '3a434abb4975b5a86d4126042bc9d50023994dec0a32459cdbecc4d09a98d038',
    direct: '3a434abb4975b5a86d4126042bc9d50023994dec0a32459cdbecc4d09a98d038',
  },
  'smoke-formulas.docx': {
    basic: '4401142923a13f942ff565204c92c54db3481192f5f2fa1da93af2ebfabeae46',
    direct: 'cc8d7b81f4e796b0df7431f54492f965e06e2cac55e9283e56cbe8a72f016a66',
  },
  'text-styles.docx': {
    basic: '5633e9ad59dec763f33822252548fb0ae823f775a39c7e0c470b2a60cbaa7efd',
    direct: '878d88e2c96b17d2ad6584dd13925cc9d10cb3c505ab1e9f37c34a1058a01fc2',
  },
  'two-pages.docx': {
    basic: 'bf623ec54768d3a1ae043124aee28f595a4d096cdffe9bd0ee1eb0173cdf02d4',
    direct: '308c21529cdf2f327d77be3bd72018c086539a21357628b29f68d408e8ac6400',
  },
};

for (const [name, modes] of Object.entries(snapshots)) {
  for (const [formatDetail, expected] of Object.entries(modes)) {
    test(`DOCX 索引兼容快照：${name} / ${formatDetail}`, async () => {
      await verifyDocumentFixture(name);
      const task = { workFile: path.join(DOCUMENTS_DIR, name) };
      const { blocks, parts } = await indexDocx(task, undefined, { formatDetail });
      assert.equal(sha256(JSON.stringify({ blocks, parts })), expected);
      if (formatDetail === 'basic') {
        const defaults = await indexDocx(task);
        const output = JSON.stringify({ blocks: defaults.blocks, parts: defaults.parts });
        assert.equal(sha256(output), expected, `${name} 省略参数时应保持 basic 输出`);
      }
    });
  }
}
