# 首版审查修复实施计划（Implementation Plan）

> **执行方式：** 使用 subagent-driven-development，DeepSeek 子代理按批实施，主代理复核后提交。每批一个本地提交，提交后暂停，用户手动启动下一批。

**目标：** 修复审查编号 1–15，补齐 T23 的写入验收，不启动二期。

**架构：** 沿用两个入口和共享核心。按原始身份校验文件、公式和进程；不能证明操作安全时拒绝操作并说明原因，不用禁用整个工作流代替修复。

**技术栈：** Node.js ≥22.12、TypeScript、node:test、Python unittest。设计依据：[首版设计](../specs/2026-12-24-dsh-officecli-design.md)、[原计划](2026-12-25-dsh-officecli.md)。

## Global Constraints（全局约束）

- 子代理不得提交；由主代理检查差异、回归结果与 git diff --check，在本地 main 提交，不推送。
- 只用隔离的临时目录、合成文档和测试替身，不操作用户文档、真实配置、用户进程或真实回收站。真机验收另列，不用模拟冒充。
- 每批先执行下列反例确认旧版失败，再修复、构建、复跑专项测试及 npm run check；预期新增用例通过，已有测试无回退。每次只实施用户启动的一批。

## Review Focus（重点复核）

1. 原生进程只在标准错误输出告警，不能误判成功。
2. 审批后校验期间换稿，不能发布未经审批的字节。
3. Word 漏枚举时恰好有用户进程启动，不得认领。
4. 插段后的公式不能以新序号反查原索引。
5. 两实例共用数据根，取消不能删除别人安装的版本。

### Task 1: 隔离测试并保持 CLI 退出状态（14、6）

范围：`test/bin.test.mjs`、`test/cli.test.mjs`、`src/core/cli.ts`；按需补 `test/mutation.test.mjs`。复用 `test/fixtures/cli.mjs`，不改真实运行时查找优先级。

- [x] RED：用受控父环境确认 `minimalEnv(home, extra)` 继承了外部 DSH_HOME；覆盖路径变量、替换开关及显式覆盖。
- [x] RED：假进程退出 2，JSON 为 `{success:true,data:{changed:true}}`，原版返回 0，`mutate` 未拒绝该写入。用例还覆盖批处理、纯文本、空诊断、已有结构化告警及退出 0 的普通诊断。
- [x] 使用 `node --test --experimental-test-isolation=none --test-name-pattern` 分开运行新增用例，以实际断言差异为准，不把管道权限错误当成红灯。
- [x] GREEN：`RawOutput` 传递原生 0/2，已有结构化警告和索引不变；缺少警告时用最多 500 字符的 stderr 或通用警告。测试只保留必要系统变量和显式覆盖，不改变真实运行时配置。
- [x] 主代理复验：Windows、Node 24.22.1，`npm run check` 构建及 156/156 项测试通过；3 个变更代码文件的 oxlint 为 0 警告、0 错误。本批本地提交后暂停。

### Task 2: 原件替换（3、4）

- [x] 在 `test/dsh.test.mjs`、`test/replace.test.mjs` 覆盖审批消费后换稿、不可回收盘及回收站旧同名项；断言不发布、保留恢复证据。新增反例还覆盖缺失记录列表、原目录缺失、扩展名不符、路径状态未知及候选快照被改写。
- [x] 在 `src/dsh/tools.ts`、`src/core/replace.ts`、`src/core/recycle.ts` 及相应上下文中绑定已审批哈希和候选快照。回收前检查卷、策略与容量，回收后核对唯一新增记录；无法确认时停止发布。最终以 `wx` 独占写入已验字节，不重新读取候选路径，代价是多占用一份候选大小的内存。
- [x] 主代理复验：Windows、Node 24.22.1，`npm run check` 构建及 173/173 通过，替换、DSH 和工具专项 36/36 通过；六个文件 oxlint 为 7 个既有警告、0 错误。三段 PowerShell 5.1 脚本仅做静态解析。合成测试覆盖三阶段恢复，真实卷策略、回收站记录与文件移动仍需隔离环境验收。

### Task 3: 预览隔离与取消（5、9、12）

- [x] 在 `test/test_word_preview.py`、`test/preview.test.mjs`、`test/renderers.test.mjs` 覆盖漏枚举、跨会话错误、已取消与多页取消；断言不误杀、不泄露、不继续截图。
- [x] 在 `scripts/docx_preview.py` 绑定 COM 实例归属；在 `src/core/preview/render.ts`、`src/core/preview/html.ts`、`src/core/cli.ts` 限定共享诊断并传递取消和等待专属进程退出。补跑 Python 单测后提交。
- [x] 主代理复验：Windows、Node 24.22.1，`npm run check` 构建及 192/192 通过，Python 单测 26/26，lint 0 错误（25 项存量告警），构建后生产入口自建进程树检查正常/取消/超时均无 `late` 后代。HTML 截图使用 Windows Job Object 与 POSIX 独立进程组，取消同时保留 Word 清理风险提示，POSIX 直接子进程退出后仍确认组清理；真实 POSIX 实机与 Office/浏览器实机未验证。本批本地提交后暂停。

### Task 4: 公式保真（1、2、10）

- [x] 在 `test/edit.test.mjs` 验证插段后通用和专用删除均保留 Y、等价 XPath 不能删含公式父段、LaTeX 写回不得丢书签。
- [x] 在 `src/core/docx/write.ts`、`src/core/edit.ts`、`src/core/policy.ts` 按原始身份定位且仅移动一次，校验实际目标和写后公式，无法保留书签则拒绝覆盖。回读合成文档后提交。
- [x] 主代理复验：共用 `src/core/docx/index.ts` 的字面 XPath 解析；专项 27/27、独立合成检查 12/12、Windows 沙箱外 `npm run check` 207/207。验证公式位置、顺序和完整 OMML，不保证识别对公式影响完全相同的普通文字错位；未使用真实 Office 和用户文档。提交后暂停。

### Task 5: 运行时安装与激活（7、11）

- [x] `test/runtime.test.mjs`、`test/control.test.mjs`：同根双实例并发取消不破坏成功安装；回退 166 后更新，断言 `resolve('dsh')` 返回 1.0.167 且不重复下载。
- [x] 在 `src/core/runtime.ts` 对同版跨进程独占，锁内重验，只清自己产物；已安装版本校验后激活。`src/core/control.ts` 已共用安装入口，无需修改。
- 验证：专项 18/18，独立双进程取消、保留原有文件及重新激活通过，全量获批沙箱外 211/211。仅用假下载器与假冒烟检查。异常退出遗留的锁需确认无安装后再手动清理。

### Task 6: 文件授权与关闭队列（8、13、15）

- [x] `test/tasks.test.mjs`、`test/deliver.test.mjs`、`test/dsh.test.mjs`、`test/mcp.test.mjs`：拒绝授权时不读内容、不建目录、不自动恢复；关闭前排队项完成、新项拒绝。
- [x] 核实宿主权限接口并在 `src/index.ts`、`src/bin/officecli-plugin.ts` 接入可信边界；`src/core/paths.ts`、`src/core/tasks.ts`、`src/core/deliver.ts`、`src/core/replace.ts` 先授权、核实真实父路径，再操作；关闭等待已接收队列。复验并提交。
- 复验：专项 64/64，独立 MCP 合成事务 3/3，沙箱内 225/231，获批在沙箱外重跑 `npm run check` 231/231。DSH 无会话授权时不自动恢复；独立 MCP 仅在明确启用替换且原件位于启动工作目录内时恢复。

### Task 7: 补齐验收（T23）

- [x] `test/integration/office.mjs` 增加 PPTX、XLSX 编辑后交付、重开、回读和原件哈希不变的断言。1.0.166 分段实测两种格式漏写均因交付哈希未变化而失败。
- [x] 通过插件真实工具执行合成样本写入，`npm run smoke:office` 在 1.0.166 和 1.0.167 均通过；实测数据及环境限制见 `docs/acceptance.md` §5.1。
- 复验时发现 HTML 截图临时文件导致 DOCX 工作目录被保留。仅为本次截图创建并清理独占临时目录，保留未知文件保护。Windows、Node 24.22.1：沙箱内 226/232，获批外跑 232/232；Python 替身 26/26，严格 lint、格式检查及本地构建入口的 MCP 冒烟通过。本轮未复验真实 Word COM、回收站或非 Windows 平台。
