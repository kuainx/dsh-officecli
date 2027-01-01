# dsh-officecli 首版验收记录（T23）

- 验收日期：2026-12-26（Asia/Shanghai）
- 验收对象：`dsh-officecli` 0.1.0 首版（T01–T23）；分支 `main`，前置提交 `4c2ea5f`（T22），T23 提交见 `git log`。
- 原则：只记录实际执行过的真机命令与观察结果。未执行、受环境限制或待用户真机执行的项目标为「未验证」或「待实测」，不宣称通过；单元测试的模拟宿主不计作真实宿主验收。
- 状态图例：**通过**（真机实测且核对输出）；**未验证**（环境缺失或实测受阻，能力不宣称可用）；**待实测**（已备好安装包与步骤，等待在真实 DSH 桌面宿主中执行）。

## 1. 环境与已知限制

| 项目 | 实测值 / 说明 |
| --- | --- |
| 操作系统 | Windows，`win32/x64`，Git Bash |
| Node / npm | 基线 `v22.23.4`（满足 `>=22.12.0`）；npm 随 Node 安装；T23 补充复测（§5.1）使用 Node `v24.22.1` |
| Python | `Python 3.13.14`，含 `pywin32`（`win32com`） |
| Microsoft Word | 本机 Word COM 可用；验收基线 `WINWORD.EXE` 进程列表为空，未触碰用户自行启动的 Word |
| Poppler | `pdftoppm` 来自 TeX Live（`D:\texlive\2025\bin\windows\pdftoppm.exe`） |
| LibreOffice | **未安装**（无 `soffice`） |
| OfficeCLI 运行时 | 基线 `1.0.166`（受管安装）；目标最新版 `1.0.167`（经 `runtime install/update` 纯 HTTP 安装到隔离数据根） |
| DSH 桌面宿主 | 已安装 `D:\DSH\DeepSeek Harness.exe`（`@deepseek-ai/dsh-desktop` `0.3.0-rc.5`，内置运行时 Node `24.22.3`）；`C:\Users\KUAI\.dsh\profiles\{desktop,web}` 存在；验收时 **未运行**；本机 `PATH` 中没有 `dsh` 命令 |
| 沙箱限制 A | 系统临时目录 `%TEMP%` 下 officecli 写 `.internal\tmp*.tmp` 会被拒绝（`Access denied`）；所有实测均把 `TEMP/TMP` 指向可写的仓库内目录（`.scratch/tmp`、`test/.tmp/...` 或测试专属临时目录） |
| 沙箱限制 B | 批量删除保护：单次递归删除超过 50 项会被拦截并要求确认（`SAFE_DELETE_BULK_CONFIRM_REQUIRED`）。仅影响部分测试遗留目录的自动清理；这些目录都在被忽略的 `test/.tmp/` 或 `.scratch/` 下，不是核心清理逻辑错误 |

## 2. 结果速览

| 验收面 | 状态 | 关键证据 |
| --- | --- | --- |
| 发布清单、构建、全部测试 | 通过 | `npm run check`：135 tests / 135 pass / 0 fail；`test/package.test.mjs` 2 项通过 |
| 洁净检出 `npm ci` + `npm run check` + `npm pack` | 通过 | 隔离副本 `.scratch/t23/clean-final`；tarball 178,219 B，75 个文件，`assets/empty.docx` 与 `scripts/docx_preview.py` 在包内，无 `test/`、`docs/` |
| 消费目录 `npm install --omit=peer` + `npm run smoke:stdio` | 通过 | 新增 101 包，无 `@deepseek-ai/*` / `@hyzyn/*`；stdin/stdout 握手、10 工具、两页 PNG、默认拒绝替换、退出码 0 |
| 真实文档 `npm run smoke:office`（1.0.166 与 1.0.167） | 通过 | 合成 DOCX/PPTX/XLSX；24 条公式（21 无损 / 3 有损）、DOCX 公式编辑回读、PPTX/XLSX 编辑→交付→重开回读新值、validate 0、缓存、原件哈希不变、工作目录清理；双版本交付字节数有差异（§5.1） |
| `python -m unittest discover -s test -p test_word_preview.py` | 通过 | 17 tests OK（0.936s），真实 Word COM 导出链路 |
| Word COM 预览（pages 1,3-4 / grid / 显式后端） | 通过 | 4 页合成 DOCX；`word-com/native`，3 张 993×1404 页图；缓存复读 674ms；grid 1 张 676×980 |
| HTML 预览（pages / grid） | 通过 | `html/approximate-html`，3 张 794×1123 页图；`totalPages=null` 附带原因；grid 676×982 |
| `range` 模式（仅 HTML 后端） | **未验证（实测受阻）** | 工具层 `/body/p[1]` 在 1.0.167 下 60s 超时（`preview-backend-unavailable`）；直接调用 officecli `--range` 在 1.0.166/1.0.167 多次 90s 超时、仅个别次成功；上游不稳定 |
| LibreOffice 预览后端 | **未验证** | 本机未安装 `soffice`；探测返回不可用，显式请求返回 `preview-backend-unavailable`（未降级冒充） |
| 原件替换 / 审批拒绝 / 平台门禁 / 回收站 / 中断恢复 | 通过 | 审批拒绝与默认禁用不改原件；真实 Windows 回收站可查到原件；在 `recycled` 阶段中断后 `recoverCommits` 从可信备份还原且哈希一致 |
| 非 Windows 真实主机 | **未验证** | 仅通过注入 `platform:'linux'` 验证门禁返回 `recycle-unavailable`；未在真实 Linux/macOS 主机上运行 |
| 纯 HTTP 运行时安装/检查/更新/回退 | 通过（隔离 `DSH_HOME`） | `runtime install 1.0.166` → `update 1.0.167` → `rollback 1.0.166` → `check`；已装版本 1.0.166/1.0.167，当前 1.0.166，最新 1.0.167 |
| 真实 DSH 桌面宿主（卡片、`/officecli`、审批允许/拒绝、视觉/纯文本投递、会话隔离、中断/回退/离线、无外部 node/npm 安装） | **部分通过（工具级已实测，其余待实测）** | 真实 DSH Desktop `0.3.0-rc.5`（`desktop` profile，链接本仓库）三轮工具级实测通过：10 项 `officecli_*` 工具、只读读取/校验/清理、24 条公式判定、编辑→检查点→交付→原件哈希不变、纯文本模型降级为中文元数据、视觉模型实收 4 张页图；另完成第四轮替换审批拒绝→允许实测（§8.1）；卡片交互、`/officecli` 命令、替换后复读与回收站入站、会话隔离、中断/离线、无外部 node/npm 桌面安装仍待实测（§8） |

## 3. 发布清单与包内容（`test/package.test.mjs`）

- 测试：`test('发布清单包含所有运行资产且不含测试文档')`、`test('prepack 只构建且两条冒烟脚本指向真实集成入口')`。
- **RED**：`npm run test:one -- test/package.test.mjs` → `# pass 0 / # fail 2`：`pkg.files` 缺少 `assets/empty.docx`；`prepack`/`smoke:*` 脚本缺失且 `README.md` 仅标题。
- **GREEN**：
  - `package.json` 的 `files` 锁定为 `lib/src`、`client.js`、`cordis.patch.yml`、`scripts/docx_preview.py`、`assets/empty.docx`、`README.md`；
  - `scripts` 增加 `"prepack": "npm run build"`、`"smoke:office": "node test/integration/office.mjs"`、`"smoke:stdio": "node test/integration/stdio.mjs"`；
  - 测试检查编译入口 `lib/src/index.js`、声明 `lib/src/index.d.ts`、可执行 bin `lib/src/bin/officecli-plugin.js`（首行 `#!/usr/bin/env node`、不导入 DSH、不导入 `../index.js`）、`client.js`、`cordis.patch.yml`；`dependencies` 不含 `@deepseek-ai/*` / `@hyzyn/*`；三个 peer 均为 optional；生成的编译产物中 `lib/src/core/**`、`lib/src/mcp/**`、bin 无 DSH 模块导入；`README.md` 非空且超过 200 字符。
- 当前 `npm run check`：`# tests 135 / # pass 135 / # fail 0`。新增/修改的 T23 文件经 `npx oxfmt --write` 与 `npx oxlint` 检查为 0 警告；仓库既有 20 个历史文件未通过 `fmt:check`、历史 `oxlint` 有 27 个 warning（0 error），均为 T23 之前已存在，未在 T23 扩大修改范围。
- 负例（未就绪明确失败）：
  - `env -u DSH_OFFICECLI_TEST_BIN -u OFFICECLI_BIN -u OFFICECLI_ALT_BIN node test/integration/stdio.mjs` → 退出码 1，列出「缺少环境变量 DSH_OFFICECLI_TEST_BIN…」「未设置 OFFICECLI_BIN，且 PATH 中未找到 officecli…」；
  - `env -u OFFICECLI_BIN -u OFFICECLI_ALT_BIN node test/integration/office.mjs` → 退出码 1，列出「缺少环境变量 OFFICECLI_BIN…」。

## 4. 洁净包验收

全部在隔离副本 `.scratch/t23/clean-final`（从工作区复制，排除 `node_modules`、`lib`、`.git`、`.scratch`、`.workbuddy`、`test/.tmp`、`*.tgz`）执行：

1. `npm ci --no-audit --no-fund` → `added 120 packages`，退出码 0。
2. `npm run check` → 构建成功，`# tests 135 / # pass 135 / # fail 0`，退出码 0。
3. `npm pack --json` → `dsh-officecli-0.1.0.tgz`：`size=178219`、`unpackedSize=666403`、`entries=75`、`shasum=236bac5aa289e8d5ed2aef0b3898ddc19249b176`；文件清单含 `assets/empty.docx` 与 `scripts/docx_preview.py`，不含 `test/`、`docs/`。
4. 消费目录 `.scratch/t23/consumer-final`：`npm install --omit=peer --no-audit --no-fund <上述 tgz 绝对路径>` → `added 101 packages`，退出码 0；`node_modules` 下**无** `@deepseek-ai`、`@hyzyn` 作用域；`node_modules/dsh-officecli` 含 `client.js`、`assets/empty.docx`、`scripts/docx_preview.py`、`lib/src/bin/officecli-plugin.js` 等发布文件。
5. 从项目根执行 `npm run smoke:stdio`（`DSH_OFFICECLI_TEST_BIN=<消费目录>/node_modules/dsh-officecli/lib/src/bin/officecli-plugin.js`，`OFFICECLI_BIN=<1.0.166 原生二进制>`）→ 通过：
   - 服务器 `dsh-officecli 0.1.0`（协议 `2025-03-26`）；
   - 工具恰好 10 项：`officecli_checkpoint/close/deliver/edit/exec/list/open/preview/read/replace`，无运维/设置工具；
   - `officecli_open {mode:'read'}` 打开合成的两页 DOCX，`format=docx`、`sourceSha256=817bbd4bc3e8…`；
   - `officecli_preview {pages:'1-2'}` → `backend=word-com`、`fidelity=native`、`totalPages=2`、`renderedPages=[1,2]`，返回 2 个 `image/png` 内容块：page1 993×1404 / 15,889 B，page2 993×1404 / 10,109 B，PNG 签名与 IHDR 尺寸和元数据一致；
   - `officecli_replace {confirm:true}` → `isError=true`，错误为 `tool-denied`（「当前入口未启用原件替换（外部 MCP 需启动参数 --allow-replace 或环境变量 OFFICECLI_ALLOW_REPLACE=1；DSH 需宿主审批授权）」并建议改用 `officecli_deliver`），源文件 SHA-256 未变；
   - `officecli_close` → `retained=false`、`workspaceDir=null`；
   - 关闭 stdin 后子进程退出码 0；stdout 6 行全部为合法 JSON-RPC 2.0，无杂散输出，stderr 为空。

## 5. 真实文档验收（`npm run smoke:office`）

命令：`OFFICECLI_BIN=<1.0.166> OFFICECLI_ALT_BIN=<1.0.167> npm run smoke:office`（两版本分别完整执行并输出差异）。合成资产：DOCX（标题/段落样式/自定义样式/表格/批注/PNG 图片/22 条 LaTeX 公式 + 2 条原生复杂 OMML 公式）、PPTX（2 页、表格）、XLSX（单元格/公式/批注/图片）。

以下表格保留 2026-12-26 首次真机记录（Word COM 可用、Node `v22.23.4`）；T23 补充后的 PPTX/XLSX 写入链复测见 §5.1。

| 项目 | 1.0.166（基线） | 1.0.167（目标最新版） |
| --- | --- | --- |
| 环境 | `win32/x64`，Node `v22.23.4` | 同左 |
| 二进制 | 受管运行时 `runtime/1.0.166/officecli.exe` | 经 `runtime update 1.0.167` 安装的 `runtime/1.0.167/officecli.exe` |
| DOCX 公式 | 24 条：无损 21，有损 3 | 24 条：无损 21，有损 3 |
| 有损公式与原因 | `/body/oMathPara[7]` `scope-diff:/m:oMath/m:limLow/m:lim`；`/body/p[18]/oMath[1]` `diff:/m:sPre`；`/body/p[19]/oMath[1]` `diff:/m:phant` | 同左 |
| 合成文档 `validate` | DOCX/PPTX/XLSX 均 0 errors | 均 0 errors |
| 编辑回读 | 行内公式 `/body/p[7]/oMath[1]` 用 LaTeX 改为 `x^2+y^2=z^2` 后读回一致；有损公式用 LaTeX 覆盖被 `lossy-overwrite` 拒绝；改用 OMML 覆盖 `/body/p[18]/oMath[1]` 为 `w=7` 成功；修改后 `validate` 0 errors | 同左 |
| 预览与缓存 | `word-com/native`，`totalPages=1`，page1 993×1404 / 65,522 B；任务 `.internal/preview-cache` 4 个文件 | 同左 |
| 检查点/交付/清理 | 检查点 1 个；交付 `smoke-edited.docx` 7,918 B，`sha256=629ec5ee3a1f…`，校验警告 0；关闭后工作目录已清理，原件哈希未变，写锁与事务锁文件不存在 | 交付 `smoke-edited.docx` 7,917 B，`sha256=69b96ac47389…`，校验警告 0；其余同左 |
| PPTX | 幻灯片 2、content 块 2、validate 0；只读关闭已清理，原件哈希未变 | 同左 |
| XLSX | 单元格 6、批注 1、图片 1、validate 0；只读关闭已清理，原件哈希未变 | 同左 |
| 双版本差异 | 本批样本：公式无损判定、有损原因集合、预览后端、validate 结果一致；交付文件仅字节大小与哈希相差 1 B（`7918` vs `7917`） | 仅反映本次双版本实测，不把 1.0.166 的能力缺口推定为目标版本必然行为 |

实测行为备注（记录事实，不改变安全边界）：

- 块级公式用 `set_equation {latex}` 写回后，读回可能变为有损（试验样本观察到 `diff:/m:oMathParaPr/m:jc`，`omml` 仍可读）；行内公式 LaTeX 改写可保持无损。工具层默认按往返判定如实报告，不宣称无损。
- 有损公式的 LaTeX 覆盖默认被拒（`lossy-overwrite`，提示可显式 `allowLossyOverwrite:true` 或改用 `omml`）；OMML 覆盖可成功。

### 5.1 T23 补充复测：PPTX/XLSX 编辑→交付→重开回读（2026-12-29）

- 命令：`OFFICECLI_BIN=<1.0.166> OFFICECLI_ALT_BIN=<1.0.167> OFFICECLI_PYTHON=<仓库>/.scratch/no-python.exe npm run smoke:office`（沙箱外执行，退出码 0）。
- 环境：Windows x64，Node `v24.22.1`；为禁用 Word COM，显式将 `OFFICECLI_PYTHON` 指向不存在的 `.scratch/no-python.exe`；预览经 HTML 回退。
- 共通：DOCX/PPTX/XLSX 校验错误 0；公式 24 条（21 无损 / 3 有损）；HTML 预览 794×1123 / 40,898 B / 缓存 2 文件；保留的只读 PPTX/XLSX 与 DOCX 覆盖全部通过。

| 项目 | 1.0.166（基线） | 1.0.167（目标最新版） |
| --- | --- | --- |
| PPTX 写入链 | `officecli_edit` 写 `/slide[1]/shape[@id=2]` 为 `编辑后标题：冒烟` → 交付 `smoke-edited.pptx` 10,999 B，`sha256=de6be07d40d8…`，校验警告 0 → 关闭后重开交付件回读一致；原件哈希不变，工作目录已清理 | 交付 11,006 B，`sha256=05c7915eafcf…`，校验警告 0；其余同左 |
| XLSX 写入链 | `officecli_edit` 写 `/Sheet1/B2` 为 `冒烟单元格B2` → 交付 `smoke-edited.xlsx` 7,201 B，`sha256=afb46d1d0311…`，校验警告 0 → 关闭后重开交付件回读一致；原件哈希不变，工作目录已清理 | 交付 7,204 B，`sha256=51327dd50622…`，校验警告 0；其余同左 |

环境限制与附带修复：

- 本轮显式禁用 Word COM，故不覆盖 Word COM 原生导出；`word-com` 记录保留于 §6.1/§6.2，未在本轮复验，不宣称本轮验证了 Word COM。
- HTML 预览下截图子进程曾共享临时目录，导致 DOCX 关闭残留 `.internal/<GUID>.tmp`；本批修复 `src/core/cli.ts`：仅对 HTML 截图命令在 executor 临时目录下创建独占子目录并只传入本次 `TEMP/TMP`，命令结束（含失败/取消）后只清理该子目录，清理失败不覆盖原错误。单测 `npm run test:one -- test/cli.test.mjs` 16/16 通过，复测 DOCX 关闭清理通过。
- 非 Windows 主机仍未验证。

## 6. 真实渲染与原件替换验收

### 6.1 Word COM 脚本单元测试

- 命令：`python -m unittest discover -s test -p test_word_preview.py`
- 结果：`Ran 17 tests in 0.936s — OK`（真实 `docx_preview.py` + Word COM 链路，非 Mock）。

### 6.2 多页渲染（`.scratch/t23/accept-render.mjs`，合成 4 页 DOCX）

样本：`four-pages.docx`（`sha256=ec05bc3da19d…`，`validate` 0 errors）。验收前后进程基线：`WINWORD=[]`、`soffice=[]`、`officecli=[]`。

探测结果：`word-com` 可用（Word + Python 3.13.14 + pywin32 + pdftoppm）；`libreoffice` 不可用（缺少 `soffice`）；`html` 可用（显式 `--render html`）。

| 场景 | 耗时 | 后端 / 保真度 | 页数与图片 | 状态 |
| --- | --- | --- | --- | --- |
| `auto` + `pages:'1,3-4'` | 10,660 ms | `word-com` / `native` | `totalPages=4`，`renderedPages=[1,3,4]`，3 张 993×1404（25,951 / 26,425 / 26,132 B） | 通过 |
| 同上（缓存复读） | 674 ms | `word-com` / `native` | 3 张图，缓存文件保持 8 个未增加 | 通过 |
| `auto` + `pages:'1-4'` + `mode:'grid'` | 2,147 ms | `word-com` / `native` | 1 张联系表 676×980，`pages=[1,2,3,4]` | 通过 |
| 显式 `backend:'word-com'` + `pages:'1'` | 783 ms | `word-com` / `native` | 1 张 993×1404，`totalPages=4` | 通过 |
| 显式 `backend:'word-com'` + `mode:'range'`，`range:'/body/p[2]'` | 0 ms | 拒绝 | `preview-backend-unavailable`：「预览后端 word-com 不支持 docx 的 range 模式；当前可用后端：html」 | 符合预期（不降级冒充） |
| 显式 `backend:'libreoffice'` + `pages:'1'` | 762 ms | 拒绝 | `preview-backend-unavailable`：「预览后端 libreoffice 当前不可用：缺少 soffice…」 | 符合预期 |
| 显式 `backend:'html'` + `pages:'1,3-4'` | 11,905 ms | `html` / `approximate-html` | `totalPages=null`（附原因），3 张 794×1123（17,387 / 17,815 / 17,639 B） | 通过 |
| 显式 `backend:'html'` + `pages:'1-4'` + `mode:'grid'` | 5,436 ms | `html` / `approximate-html` | 1 张 676×982，`pages=[1,2,3,4]` | 通过 |
| 工具层 `mode:'range'`（仅支持 HTML） | 61,321 ms（1.0.167） | — | `preview-backend-unavailable`：「所有候选预览后端均失败：html: OfficeCLI 命令执行超时（60000ms）」 | **未验证（上游不稳定）** |

`range` 补充实测（1.0.166/1.0.167）：直接调用 `officecli view <docx> screenshot --render html --range …` 多次超时（1.0.166 对 `/body/p[1]`、`/body/p[2]` 在 90s 超时；1.0.167 对 `/body/p[2]` 90s 超时），仅个别次成功（1.0.167 对 `/body/p[1]` 一次 7,009 ms 产出 PNG；另一轮 `/body/p[2]` 12.7s 成功）。结论：`range` 在 HTML 截图路径上受上游 officecli 不稳定影响，首版**未验证通过**，不宣称该模式真机可用；其他模式不受影响。

清理与弹窗/进程观察：

- Word COM 任务与 HTML `pages/grid` 任务关闭均返回 `retained=false`、`workspaceDir=null`，只读临时副本已删除；HTML 读任务目录关闭后不存在。
- 结束时 `WINWORD=[]`、`soffice=[]`、`officecli=[]`，无新增残留；脚本强制 `Visible=False`、`DisplayAlerts=0`、`AutomationSecurity=3`，未观察到弹窗（人工目视为准）。
- **例外**：`range` 超时测试遗留了本次任务自己的 HeadlessEdge 临时目录（861 项）及 8 个 headless `msedge.exe` 进程（父进程已退出）；已按命令行属于仓库 `.scratch` 路径精确清理该进程树（未触碰用户自己的 Edge/Word）。任务关闭返回 `retained=true`，原因是被沙箱的批量删除保护（阈值 50 项）拦截，详见 §1 沙箱限制 B。

### 6.3 原件替换、回收站与中断恢复（`.scratch/t23/accept-replace.mjs`）

| 场景 | 预期 | 实测 | 状态 |
| --- | --- | --- | --- |
| 宿主审批拒绝（`approveReplace` 返回 false） | 拒绝，原件不变 | `approval-denied`「用户未批准替换原件，操作已取消」；源文件哈希不变 | 通过 |
| 非 Windows 平台（注入 `platform:'linux'`） | 只准另存，绝不永久删除 | `recycle-unavailable`「仅 Windows 支持回收站替换；当前平台请使用 officecli_deliver 另存」；源文件哈希不变 | 通过（仅代码路径；真实非 Windows 主机未验证） |
| 默认入口未启用替换 | 拒绝并引导 `deliver` | `tool-denied`（见 §4 stdio 冒烟）；源文件哈希不变 | 通过 |
| 真实替换（Windows 回收站） | 审批通过 + 授权 + 锁；回收站可找回原件；交付草稿；无残留事务/锁 | 替换成功，`sha256=82ac50cb9b98…`、`size=5256`、校验警告 0；`commits/tx-*` 无残留，写锁/事务锁文件不存在；回收站中查询到 `accept-replace-a.docx`、`accept-replace-b.docx` | 通过 |
| 在 `recycled` 阶段中断后恢复 | `recoverCommits` 从可信备份还原原件，哈希与初始一致，事务与锁清理 | 现场 `tx=tx-my4j40yi-50427d90 state=recycled`、源文件缺失、备份哈希匹配；恢复报告「事务 … 已从可信备份还原原件」；恢复后源文件哈希与初始一致；事务目录残余 `[]`，锁文件不存在 | 通过 |
| 关闭 | 仅清理本次任务目录 | 两个任务关闭均 `retained=false`，原因「已通过三道安全闸门并清理工作目录」 | 通过 |

注：回收站中的两条测试文件与 `test/.tmp/accept-replace-*`（ignored）作为真机证据保留，未做永久删除。

### 6.4 §2 红线与反目标复核

| 红线 | 复核结果与证据 |
| --- | --- |
| 禁止静默有损改写 | 有损公式 LaTeX 覆盖默认 `lossy-overwrite` 拒绝（§5）；有损公式读取返回原始 `omml` + `latexPreview` + `lossyReasons`；OMML 覆盖须显式提供 |
| 禁止弹窗与误杀用户进程 | `docx_preview.py` 使用 `DispatchEx`、`Visible=False`、`DisplayAlerts=0`、`AutomationSecurity=3`，仅按记录的专属 PID 清理；17 项 Python 真机单测通过；4 页渲染前后无新增 `WINWORD` 残留，验收基线无用户的 Word 进程被操作 |
| 禁止打开文档时静默联网 | `StatelessCliExecutor` 固定 `OFFICECLI_NO_AUTO_RESIDENT=1`、`OFFICECLI_SKIP_UPDATE=1`、`OFFICECLI_NO_AUTO_INSTALL=1`；运行时解析只读本地，安装/更新只由 `runtime` 或控制动作显式触发；独立 MCP 冒烟在离线解析路径下打开文档成功 |
| 禁止绕过安全边界 | 工具 schema 仅暴露受控操作；`replace` 默认禁用（MCP 需显式参数）、DSH 需宿主批准；非 Windows 返回 `recycle-unavailable`；交付仅源目录或子目录独占另存；清理和原件保护由 `test/replace.test.mjs`、`test/cleanup.test.mjs` 等覆盖 |
| 单包双入口、核心不依赖宿主 | `lib/src/core/**`、`lib/src/mcp/**`、bin 编译产物无 DSH 模块导入（`test/package.test.mjs`）；消费目录 `--omit=peer` 安装后 stdio 冒烟通过（§4） |
| OMML 是事实来源 | 24 条真实公式实测：21 条往返无损展示 LaTeX，3 条有损展示 OMML + 原因；修改回读经 `validate` 0 errors 核对（§5） |
| 预览优先级与显式后端不冒充 | `auto` 实测 `word-com`；HTML 显式返回 `approximate-html` 且 `totalPages=null` 并说明原因；显式不可用/不支持后端直接报错不降级（§6.2） |
| 不自动操作用户原件/环境 | 验收全部使用 `.scratch/` 与 `test/.tmp/` 下合成文件；未 push、未发布、未升级用户环境 |

## 7. 纯 HTTP 运行时安装、检查、更新与回退（隔离数据根）

隔离目录：`<repo>/.scratch/t23/alt-dsh`（`DSH_HOME` 指向该目录，不触碰真实 `~/.dsh` 运行时）。

| 步骤 | 实际结果 |
| --- | --- |
| `dsh-officecli runtime install 1.0.166` | 纯 HTTP 下载官方资产并经 `SHA256SUMS`、体积与原生魔数校验后原子安装，`--version` 冒烟通过；`runtime/1.0.166/officecli.exe` 与 `manifest.json` 生成 |
| `dsh-officecli runtime update 1.0.167` | 安装 `/runtime/1.0.167/officecli.exe`，`settings.runtimeVersion` 指向 `1.0.167`；随后回退并验证 1.0.167 可独立作为 `OFFICECLI_ALT_BIN` 使用（§5） |
| `dsh-officecli runtime rollback 1.0.166` | 当前生效版本回到 `1.0.166`，旧版本与清单完好 |
| `dsh-officecli runtime status` | 打印「已就绪 1.0.166…」「已安装版本：1.0.166、1.0.167」「下载源：默认」「清理模式：auto；预览偏好：auto」及三级预览探测结果 |
| `dsh-officecli runtime check` | 联网读取最新版本：`最新版本：1.0.167；当前版本：1.0.166；可执行更新` |
| 无外部 node/npm 依赖 | 安装器直接由当前进程走 HTTP 下载与 SHA-256 校验，不调用外部 `node`/`npm` 或 JS 启动包装器；隔离目录内无 Node 运行时。说明：本次命令经本包 CLI 进程触发，真实 DSH 桌面内「无外部 node/npm」的点击安装仍列在 §8 待实测 |

## 8. 真实 DSH 宿主验收（工具级通过，其余待实测）

环境与方式：本机 `D:\DSH\DeepSeek Harness.exe`（`@deepseek-ai/dsh-desktop` `0.3.0-rc.5`）运行中；使用 `C:\Users\KUAI\.dsh\profiles\desktop` profile，`dsh-officecli` 以 `link:D:/Github/dsh-officecli` 接入（非独立测试 profile）；受管运行时为 `1.0.167`，`settings.json` 的 `binarySource=https://d.officecli.ai`、`cleanupMode=auto`、`previewBackend=auto`。以下结果来自真实 DSH 会话中模型调用 `officecli_*` 工具的实际返回（第一轮纯文本/不支持图片输入的模型；第二轮切换支持视觉的模型重跑预览项；第三轮再次以纯文本模型复核 `four-pages.docx` 的多页预览，结果与前两轮一致；第四轮实测替换审批的拒绝与允许）。未以静态服务器或模拟宿主替代。

### 8.1 已实测通过（工具级，2026-12-27）

| 验收点 | 实际结果（证据） | 状态 |
| --- | --- | --- |
| 插件在真实宿主加载、工具清单 | 模型可见且恰好 10 个 `officecli_*` 工具：`open/read/edit/preview/exec/checkpoint/deliver/replace/close/list`；无运维/设置工具 | **通过** |
| 只读打开、读取与清理（`sample.docx`） | taskId `5695bf6e`，`mode=read`，`workspaceDir=null`，`sourceSha256=07b7f52a…9335`，`totalBlocks=8`、`equationCount=2`；`read(scope="content")` 读到标题/正文/表格 `/body/tbl[1]`（3×3）/图片 `/body/p[5]/drawing[1]`（alt=测试图片，2×1.5cm）等块；`exec(verb="validate")` 退出码 0、0 错误 0 警告；`close` 返回 `retained=false`、`reason=只读临时副本已清理`、`workspaceDir=null` | **通过** |
| `outline` 口径复核 | 首轮提示词要求“outline 能看到文字、表格、图片”，实际 `outline` 仅返回标题、顶层块总数与块级/行内公式统计（8 块、1 个 H1「Smoke 文档标题」、2 条公式），表格/图片需读取 `content`。与设计稿 §8 的 `outline` 契约一致，属验收提示词措辞偏差而非缺陷；补读 `content` 后该项通过 | **通过（按契约）** |
| 公式无损判定（`formulas.docx`） | taskId `7cda8c68`；`read(scope="equations")` 返回 `totalEquations=24`、`hasMore=false`、21 无损 / 3 有损；有损原因分别为 `scope-diff:/m:oMath/m:limLow/m:lim`（`/body/oMathPara[7]`）、`diff:/m:sPre`（`/body/p[13]/oMath[1]`）、`diff:/m:phant`（`/body/p[14]/oMath[1]`）；`close` 清理成功 | **通过** |
| 编辑→检查点→交付（`sample.docx` 副本） | 先复制到 `.scratch/t23/dsh-run/edit-copy.docx`（源/副本 SHA-256 均为 `07B7F52A…9335`）；taskId `84ca1fed`，`mode=edit`；`edit([{op:"set",path:"/body/p[3]",props:{text:"验收修改：表格段落（t23 edit set）"}}])` 成功且回读一致；`checkpoint(create)` 生成 v1（`1b5e429b…`）；`deliver(dir="delivered")` 产出 7176 B、`sha256=1B5E429B…588A`、`validationWarnings=[]`；`close` 返回 `retained=false`、`reason=已通过三道安全闸门并清理工作目录`，工作目录已从磁盘移除、delivered 文件保留；原件 `sample.docx` 哈希保持 `07B7F52A…9335` 不变 | **通过** |
| 替换审批（拒绝→允许） | taskId `4d5a3efb`，对 `.scratch/t23/dsh-run/replace-copy.docx`（7141 B，初始 SHA-256 `07B7F52A…179335`，与 `sample.docx` 一致）先编辑 `/body/p[4]`「自定义样式段落」→「替换验收段落」（`succeeded 1, failed 0`）。第一次 `replace {task, confirm:true}`：宿主拒绝，模型收到 `Error: the user rejected tool "officecli_replace"`（无独立错误码文本），副本字节、大小、mtime（7141 B / `23:13:10`）均未变，编辑仅停留草稿；第二次（重试）允许：返回成功对象含 `path`/`size`/`sha256`/`validationWarnings=[]`，目标文件变为 7145 B、SHA-256 `63F52E45…6593F`（与磁盘实测一致），同一草稿无需重新编辑即可提交；`close` 返回 `retained=false`、`reason=已通过三道安全闸门并清理工作目录`，工作目录已删除，原件 `sample.docx` 哈希保持 `07B7F52A…179335` 不变。本轮未打开替换后的文件复读内容，也未核对原件是否在回收站（见 §8.2） | **通过（拒绝与允许；回收站入站、替换后复读与弹窗文案原文未核对）** |
| 纯文本（不支持图片输入）模型投递 | 调用 `preview(pages="1")` 与 `preview(pages="1,3-4")` 均未收到图片附件，工具返回中文降级提示「当前模型不支持图片输入，已降级为仅返回预览元数据（未附图片）」；模型仅转述文字元数据并如实声明未看到图片。元数据：`sample.docx` → `word-com/native/totalPages=1/renderedPages=[1]`、1 张 993×1404；`four-pages.docx` → `word-com/native/totalPages=4/renderedPages=[1,3,4]`、3 张 993×1404；第三轮复核 `four-pages.docx`（taskId `ef6d18a8`）：`open(mode="read")` 返回 `workspaceDir=null`、`sourceSha256=9137aad4…c40ef`、`totalBlocks=11`、`equationCount=0`、`headings=[]`，`preview(pages="1,3-4")` 仍只返回降级诊断原文与元数据（`backend=word-com`、`fidelity=native`、`totalPages=4`、`renderedPages=[1,3,4]`、`dpi=120`、`mode=pages`；`images` 仅 3 项尺寸信息，均为 993×1404、`kind=page`），模型确认未收到任何图片且不对版式作判断，`close` 返回 `retained=false`、`reason=只读临时副本已清理` | **通过** |
| 视觉模型投递（单页 + 多页） | 第二轮换支持视觉的模型重跑：`sample.docx` 第 1 页（taskId `d13dc77c`）收到 1 张 993×1404 图片（sha256 `fe08349b…2929`），模型实际辨认出蓝色标题「Smoke 文档标题」、正文与行内公式 $x^2+y^2=r^2$、「表格段落」与 3×3 表格、红色自定义样式段落、图片占位图、居中块级公式与结束段落，与 `content` 结构一致；`four-pages.docx` 请求 `pages="1,3-4"`（taskId `c56c1104`）实际到达 3 张 993×1404 图片（页 1/3/4），模型看到各页页眉「第 1 页 / 第 3 页 / 第 4 页」与正文，未渲染第 2 页，`renderedPages=[1,3,4]`；两任务关闭后均 `retained=false`、`workspaceDir=null` | **通过** |

### 8.2 仍待实测（不得视为通过）

原始步骤 2–9 中以下部分尚未在真实宿主回传结果：设置页「`dsh-officecli`」卡片渲染与偏好持久化、`/officecli` 命令（状态/检测预览/检查更新/更新/回退）、两会话 `taskId` 互不可见、安装中断/断网/离线运行、以及不依赖外部 `node`/`npm` 的桌面端纯 HTTP 运行时安装。替换审批的拒绝/允许主链路已实测（§8.1），但本轮未在允许后重新打开文件复读编辑内容、未核对原件是否出现在回收站、也未回传弹窗文案原文；审批文案的哈希展示已改为仅显示源/候选哈希前 8 位（`src/index.ts`，单测覆盖“含前 8 位、不含完整哈希”），改动后的真实宿主弹窗尚待复验。在补齐前，这些 DSH 专用能力保持“未验证”，不宣称真机通过；安全默认值（替换默认禁用、审批拒绝不改原件）仍由单元测试与独立入口实测兜底。

补充说明：
- 本轮 `desktop` profile 直接链接仓库目录（而非此前建议的独立 `officecli-test`），未污染 `web` profile；`model-provider` 等 profile 配置保持用户原有内容。
- 第一轮与第三轮纯文本模型的工具提示、第二轮视觉模型的实收图片，三者相互印证了“按模型图片能力决定是否附图片，不静默丢图”的契约。
- 替换实测中目标文件的 mtime 为草稿编辑落盘时刻（`00:42:39`），早于 replace 完成时刻约 70 秒（`00:43:49`）；判断是否/何时替换应以 SHA-256 及工具返回对象为准，不应依赖 mtime。
- 本轮按用户反馈调整替换审批提示：原提示展示 64 位完整 SHA-256，现改为仅展示源/候选哈希前 8 位（含完整哈希的校验与票据绑定逻辑不变），以缩短宿主弹窗文案。

供手测的资产（均已生成，路径相对仓库根）：

- 安装包：`.scratch/t23/dsh-kit/dsh-officecli-0.1.0.tgz`（SHA-256 `7e8050289c96dda2e7d6ef144124504b3ea427e73ebe6357f8bad4f44e5cd887`，与 `npm pack` 产物一致）；或直接链接仓库目录 `D:\Github\dsh-officecli`（已含构建产物 `lib/`）。
- 合成样本文档：`.scratch/t23/dsh-kit/sample.docx`（文字/表格/样式/批注/图片/公式）、`sample.pptx`、`sample.xlsx`、`four-pages.docx`（4 页，用于多页预览）、`formulas.docx`（24 条公式）。

仍待实测步骤（建议在现有真实 DSH 会话中继续）：

1. 卡片：设置 → 插件 → `dsh-officecli`，核对运行时区、预览后端区、偏好区、结果区；当前应显示受管版本 `1.0.167`、`word-com` 可用、`libreoffice` 不可用并说明原因、`html` 可用；切换清理模式/预览偏好/下载源并重启确认保留；安装/检查/暂停等操作忙时按钮禁用且不重复提交。
2. 命令：依次执行 `/officecli 状态`、`/officecli 检测预览`、`/officecli 检查更新`、`/officecli 回退 1.0.166` 与 `/officecli 更新 1.0.167`，核对结果与卡片状态一致。
3. 替换审批补项：在已测拒绝/允许基础上，允许后打开替换后的文件复读「替换验收段落」、确认原件可在 Windows 回收站找到且清理后无残留锁，并核对弹窗文案（现行提示仅展示源/候选哈希前 8 位）。
4. 会话隔离：会话 A 只读打开文档并记下 `taskId`；会话 B 用同一 `taskId` 调 `officecli_read`/`preview`/`close` 应返回 `not-found`。
5. 安装中断与离线：安装或更新过程中断网/取消，确认旧版本仍可用；断网状态下卡片加载、`/officecli 状态`、打开与预览文档正常。
6. 无外部 node/npm 安装：在不把外部 `node`/`npm` 加入 `PATH` 的桌面环境中从卡片触发运行时安装，确认仅凭纯 HTTP 私有下载完成并可打开文档。

## 9. 首版验收索引对照

| 设计要求 | 主要验证任务 | 本轮证据与状态 |
| --- | --- | --- |
| §1–3 目标、隔离与分发 | T01、T19–T23 | 单包双入口：`package.test.mjs` + 洁净消费目录 `smoke:stdio` 通过；核心无宿主依赖；隔离副本/工作目录由单测与本记录 §4–6 佐证（§1–3：**通过**，真实 DSH 宿主见 §8） |
| §4 安装与执行 | T01–T04、T22–T23 | 缺清单/坏哈希/魔数等单测通过；纯 HTTP 安装 1.0.166/1.0.167、回退、检查更新实测通过（§7）；打开文档不触发下载由 CLI 固定环境与测试覆盖；退出码 2 不重放由单元测试覆盖（真机离线打开见 §8 待测） |
| §5 文件生命周期 | T05–T09、T21 | 只读临时副本清理、编辑工作目录与检查点/交付、原件哈希不变在 `smoke:office` 实测（§5）；PPTX/XLSX 编辑→交付→重开回读与原件哈希不变实测（§5.1）；`replace` 拒绝/回收/中断恢复真机实测（§6.3）；DSH 审批拒绝/允许实测通过（§8.1），回收站入站与替换后复读待补 |
| §6.1–6.5 公式 | T10–T14、T23 | 24 条真实公式（22 LaTeX + 2 原生复杂 OMML）：21 无损、3 有损且原因正确；修改回读与防覆盖实测（§5）；双版本一致；块级 LaTeX 写回可能转有损已如实记录 |
| §7 预览 | T15–T18、T20–T21 | Word COM 与 HTML 的 `pages`/`grid`、缓存命中、显式后端不冒充真实测（§6.2）；`range` 因上游不稳定未验证通过；LibreOffice 本机未安装未验证（§2、§6.2） |
| §8–9 工具和卡片 | T06、T13–T15、T19–T23 | 10 项工具契约与 MCP 输出真实测（§4）；真实 DSH `desktop` profile 下工具级三轮实测通过（10 工具、读取/公式/编辑交付/视觉与纯文本投递，§8.1）；卡片渲染与 `/officecli` 命令的真实宿主交互仍待实测（单测通过） |
| §10–11 阶段与技术边界 | 全部首版任务 | T01–T23 逐任务独立提交并全量回归通过；真机证据见 §4–6、§8.1，未验证/待实测项已在 §2、§6.2、§8.2 单列 |

## 10. 未验证与遗留事项

1. **真实 DSH 宿主验收未全量完成**（§8）：工具级链路（加载、只读/公式/编辑交付、视觉与纯文本模型投递）已在真实 DSH `desktop` profile 三轮实测通过；卡片交互、`/officecli` 命令、替换审批的回收站入站与替换后复读、两会话隔离、安装中断/回退/离线、无外部 node/npm 桌面安装仍待实测，回填前不宣称这些能力真机通过（替换审批拒绝/允许已实测，§8.1）。
2. **`range` 预览模式未验证通过**：仅 HTML 后端支持，但 officecli 1.0.166/1.0.167 的 `--render html --range` 多次超时，偶发成功；超时后可能遗留 headless Edge 临时目录与进程（本次已手工清理自己创建的进程树）。属上游行为，建议后续升级 officecli 或二期前单独排查重试策略。
3. **LibreOffice 预览后端未验证**：本机未安装 `soffice`，仅验证了探测返回不可用且显式请求报错不降级。
4. **非 Windows 真实平台未验证**：仅通过注入 `platform:'linux'` 验证 `recycle-unavailable` 门禁与「只能另存」文案；未在真实 Linux/macOS 主机执行构建与测试。
5. **块级公式 LaTeX 写回行为**：块级公式用 `set_equation {latex}` 写回后可能因 `m:oMathParaPr/m:jc` 被判定为有损；行内公式可保持无损。当前行为按 OMML 为准、如实报告有损，不视为回归安全缺陷，但应在用户文档/后续版本说明。
6. **历史遗留（非 T23 引入）**：`npm run fmt:check` 仍有 20 个历史文件格式差异、`npm run lint` 有 27 个 warning（0 error）；`test/fixtures/word-math.docx` 含 2 个 `validate` schema 错误；`readDocxParaIds` 仅扫描主文档；devDependencies 声明的 SemVer 与当前安装版本存在漂移；`normalizeSource` 抛普通 `Error` 时 `control()` 归为 `control-failed`（HTTP 500）；`probe` 对 HTML 后端仅检查 `--version`；极早超时下 `docx_preview.py` 的 `cleanupRisk` 可能残留本次自建的唯一 WINWORD 进程；`pdftoppm` 来自 TeX Live 环境。
7. **沙箱环境限制**：系统 `%TEMP%` 的 officecli 临时文件 ACL 拒绝需以 `TEMP/TMP` 覆盖绕过；批量删除超过 50 项的临时目录会被沙箱拦截，导致部分 HTML/`range` 失败任务遗留 ignored 临时目录（`.scratch/`、`test/.tmp/`），并非核心删除逻辑缺陷，但未在无该保护的宿主中回归验证。
8. 本轮未执行任何 `git push` 或软件发布动作；三份设计/计划文档已随早期提交入库。
9. **T23 补充复测的环境限制**：2026-12-29 的 `smoke:office` 复测显式禁用 Word COM（`OFFICECLI_PYTHON` 指向不存在文件），预览走 HTML 回退；Word COM 导出沿用 §6.1/§6.2 先前记录，本轮未复验；非 Windows 主机仍未验证。

## 11. 复核命令

- `git diff --check` → 无输出（退出码 0）。
- `npm run check` → `# tests 135 / # pass 135 / # fail 0`。
- 洁净副本 `.scratch/t23/clean-final` → `npm ci`、`npm run check`、`npm pack --json`、消费目录 `npm install --omit=peer`、`npm run smoke:stdio` 全部退出码 0。

## 12. 第四阶段模块整理复验（2027-01-01）

本轮从 `91bcacc` 开始，使用 Windows、Node.js 24.22.1、Python 3.13.9。前文的真实宿主、原生 OfficeCLI、桌面 Word 和回收站记录是历史结果，不代表本轮重新执行过。

### 回归边界

- 预览：从原渲染入口调用探测与预览，共用 Word 熔断状态。普通取消不熔断；无法确认清理时熔断并告警。缓存仍校验产物实际内容、页序、版本与尺寸，损坏时重建。
- 运行时：安装激活前重新读取设置，保留其他实例在这次读取前已保存的偏好；回退只改版本。此项不保证两个实例同时读改写时没有冲突。配置补丁的陌生字段须在读盘前拒绝。
- 配置卡片：主操作共用一把忙锁，暂停、继续、取消共用另一把忙锁；取消完成后，先前轮询迟到的成功或错误都不得覆盖新状态或重新启动定时器。
- 替换与清理：替换和崩溃恢复共用锁实现。保留未确认记账时的恢复证据；不拆分清理末尾的同步身份、清单和内容复核，不在复核与删除之间引入异步等待。

### 本轮验证范围

- `python -B -m unittest discover -s test -p test_word_preview.py`：受限环境无法读写 Python 创建的临时子目录；经批准在沙箱外复跑，26/26 通过。使用替身，不启动真实 Word。
- `npm run build`、`npm run lint -- --deny-warnings`、`npm run fmt:check`、单独的 `oxfmt --check client/client.js` 及 `git diff --check` 通过。拆分前后三个入口（渲染、运行时、替换）的运行时导出名称一致。
- Node 全量回归：沙箱内 424/432，另 8 项无法派生子进程；获准后以 `node --test --experimental-test-isolation=none --test-reporter=dot 'test/*.test.mjs'` 运行全部测试，退出码 0。打包测试仍有 Node DEP0190 警告。
- 审核后将回退改由不带偏好写入钩子的实例执行，避免测试自行恢复偏好。复跑三项新增回归（未知字段拒绝、激活和回退保留偏好、迟到轮询错误），3/3 通过。

### 隔离的真实 OfficeCLI 冒烟

- 使用 [OfficeCLI v1.0.166 官方发布记录](https://github.com/iOfficeAI/OfficeCLI/releases/tag/v1.0.166) 的 Windows x64 资产。普通下载链接超时，改用官方发布 API 分段获取，核对 33,604,581 字节、PE 架构及官方 SHA-256 `bb070c12e3b232d478232f1e701b897ceb9ef4bef1a2a606a79fcf58de0a8dbf`。`OFFICECLI_BIN` 指向项目 `.scratch/phase4-166/officecli.exe`，`--version` 返回 `1.0.166`。未切换用户运行时，二进制不进版本库。
- `npm run smoke:stdio` 通过。`DSH_OFFICECLI_TEST_BIN` 为本地构建的 `lib/src/bin/officecli-plugin.js`，不是另装的消费包。10 个工具，两页 HTML 预览，默认拒绝替换，原件哈希未变；退出码 0，stderr 为空。
- `npm run smoke:office` 初次在复杂 DOCX 的 HTML 截图达到 60 秒超时。缩短 `OFFICECLI_SMOKE_TMP` 至项目 `.scratch`，显式设置 `OFFICECLI_NO_AUTO_INSTALL=1`，保留原超时和全部断言后通过。两次均通过不存在的 `OFFICECLI_PYTHON` 禁用 Word COM，未找到 LibreOffice。未单独确定首次超时原因，不能据此认定截图超时已解决。
- 复测 DOCX 24 条公式（21 无损、3 有损），验证有损覆盖拒绝、LaTeX/OMML 编辑回读、检查点、HTML 预览（794×1123，缓存 2 文件）；PPTX 两页、XLSX 六个单元格，均完成编辑、交付与回读。三种格式校验均为 0 错误，原件哈希不变，工作目录清理通过。未复验其他版本、真实回收站、桌面 Word 或非 Windows 环境。

## 13. DOCX 结构化读取：格式字典评估（2027-01-01）

在 `3c27730` 基线上，使用 `scope:content`、`limit:100`，统计读取结果经 `JSON.stringify` 序列化的 UTF-8 字节数。字典列是离线估算：按 `format` 的序列化内容去重，替换为从 0 起的 `formatId`，并在同一响应中附上 `formats` 数组。没有新增接口。字节数不等于模型 token 数，也不代表解析耗时。

| 样本 | compact | basic | direct | effective | full | full 改用字典 |
|---|---:|---:|---:|---:|---:|---:|
| 固定继承样本，8 段 | 1,373 | 2,169 | 2,665 | 4,375 | 9,345 | 7,819 |
| 100 段、500 个片段、5 种格式 | 20,361 | 50,286 | 70,286 | 106,786 | 202,286 | 58,273 |
| 同样文字，500 种格式 | 20,361 | 50,286 | 70,286 | 106,786 | 202,286 | 205,188 |

两个合成样本均继承宋体和 12 磅字号，每段 5 个片段，分别按段内序号或全篇序号分配不同文字颜色。重复度高时字典减少约 71% 的 `full` 字节；每个片段格式各异时反而增加约 1.4%。暂不引入跨片段引用，全文定位用 `compact` 的段落提示，按路径精读时再取 `effective` 或 `full`。

## Word 段落样式编辑边界（OfficeCLI 1.0.166，Windows x64）

在 `style-inheritance.docx` 的隔离副本上，以现有 `officecli_edit` 通用批处理向 `/styles` 新建 `ProjectTitle`（基于 `Normal`），给第 1、2、4 段套用，再单独修改 `/styles/ProjectTitle`。第 1、2 段颜色从 `#238645` 变到 `#1188BB`，来源均为该段落样式；作为对照，第 3 段字符样式色 `#333333` 和第 4 段直接色 `#FF0000` 不变。自动验收在关闭时丢弃草稿并复核输入 SHA-256。修改定义可能影响多段，不能作为只改一段的替代操作。

另外在临时副本直接探测原生命令：该版本不识别 `copy` 动词，`basedOn` 是继承而非独立复制。对第 4 段文字设置 `color=none` 后，虽然 Schema 校验为零错误，XML 仍有 `<w:color w:val="auto" w:themeColor="none"/>`，并未删除直接属性。未把这两种做法包装成“复制样式”或“清除直接格式”接口。

## 自定义样式管理（OfficeCLI 1.0.166，Windows x64）

`test/integration/style-management.mjs` 在 `paragraph-styles.docx` 的隔离草稿上验证九种操作，包括创建段落及字符样式、复制后增量修改原样式、按字段比较、应用到正文后查询引用、交付重开和恢复检查点。直接解析交付前的样式部件核对东亚字体、字号、行距与父样式。复制由插件处理，不依赖原生 `copy` 动词。

**不能只依赖 Schema 校验判断删除是否安全。** 对独立副本直接执行原生 `remove /styles/Chapter`，定义从 1 条变为 0 条，正文中的 `pStyle` 引用仍有 2 处，原生 `validate` 报 0 个错误。插件回归分别尝试通用编辑、直接执行和批量执行删除，并核对拒绝后草稿 SHA-256 不变。

工具成本按 `Buffer.byteLength(JSON.stringify(...))` 计 UTF-8 字节，不含宿主封装，不等同模型 Token。`createTools` 由原先 10 项 16,810 字节增加到 11 项；初版 28,472 字节，合并批量创建与更新的重复格式定义并更正旧入口说明后 25,177 字节。六样式样本原 `read(scope:styles)` 完整目录 4,842 字节、关闭格式时 1,374 字节；新 `styles(action:list)` 默认 1,341 字节。新工具主要节省默认响应长度，不会抵消每次都发送完整工具定义的成本。
