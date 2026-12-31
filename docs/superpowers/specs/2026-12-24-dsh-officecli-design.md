# dsh-officecli 技术设计文档

- **日期**：2026-12-24
- **参考基线**：`dsh-betteroffice` 安全架构与配置卡片实现、[officecli-report.md](../../reference/officecli-report.md)（`@officecli/officecli@1.0.166` 能力边界实测报告）
- **定位**：面向编码 Agent 的完整架构与规格说明（聚焦边界、契约、数据流与判定规则，不包含具体实现代码）

---

## 1. 背景与意图

`dsh-betteroffice` 已经验证了一套成熟的办公文档安全操作模型：按任务隔离副本、工作文件夹与检查点台账、默认另存不覆盖原件、Windows 回收站事务替换，以及 DSH 插件详情页自绘配置卡片。但 BetterOffice 对 `.docx` 的结构化支持不足（公式、图片与复杂混排容易丢失信息，编辑仅停留在文本级）。

[officecli-report.md](../../reference/officecli-report.md) 对 `@officecli/officecli@1.0.166` 的实测与源码核查表明，`officecli` 具备真正的 OOXML DOM 读写能力（含原生 `m:oMath` / `m:oMathPara` 公式、样式、主题、表格、图片、批注与 `batch` 原子批处理），但直接裸露给 Agent 存在四处关键短板：

1. **无安全根目录与文件锁风险**：`officecli` 没有任何 `--root` 或只读限制，任意命令可读写宿主机路径；默认会自动拉起 60 秒驻留进程持有写锁，且后台存在自动更新检查。
2. **混排与行内公式易漏检**：`view text` 与 `view outline` 不标记行内公式；`view annotated` 会把行内公式挪到段末并丢掉文字颜色与底纹；`get <段落> --json` 的聚合文本会压平公式，且行内公式节点不返回原始 OMML XML。
3. **复杂公式转 LaTeX 静默有损**：`officecli` 的 OMML → LaTeX 仅覆盖 17 类核心数学节点，遇到 `m:sPre`（前置上下标）、`m:phant`（幻影占位）、`m:box`、自定义公式字体等结构时不报任何有损标志，直接静默丢弃结构；而 `set --prop formula=...` 会整棵重建公式并丢弃 `<w:rPr>` 字体属性。
4. **原生预览链路缺陷**：`officecli --render native` 在本机触发 Word COM 事件异常（`0x800A1772`），`--render auto` 静默退化为 HTML 近似截图；而已验证的高保真路径（Python `pywin32` 驱动隐藏 Word 导 PDF + `pdftoppm` 栅格化）需要与多后端降级、页级缓存及宿主图片附件通路整合。

本项目的目标是构建 **`dsh-officecli`**：继承 `dsh-betteroffice` 的文件安全骨架，补齐 `.docx` **公式双态（LaTeX / OMML）无损识别与编辑**、**Codex 式多页高保真图片预览**，并通过**单包双入口**架构同时服务 DeepSeek Harness（DSH）与外部标准 MCP 客户端（Claude Desktop、Cursor、Codex 等）。

---

## 2. 目标、非目标与反目标

### 2.1 目标（Goals）

- **单包双入口复用**：同一套零宿主耦合的核心引擎，既可作为 DSH 原生插件进程内直调，也可通过 `dsh-officecli mcp` 作为标准 stdio MCP 服务供其他客户端接入。
- **强制安全副本隔离**：绝不让 `officecli` 或预览进程直接读写用户原文件。**编辑任务强制在源文件同级建立独占工作目录**操作副本；**只读任务在系统临时目录建立私有副本**操作，不污染源文件目录。
- **`.docx` 公式显式识别与双态读写**：
  - 读取混合段落时，严格按原始 DOM 顺序输出文字片段与行内/块级公式，明确标识公式位置。
  - 自动判定公式与 LaTeX 互转是否无损：**无损公式默认展示 LaTeX**；**有损公式展示原始 OMML，并附带标明“有损预览”的 LaTeX 字符串与有损原因**。
  - 编辑与新建公式同时支持输入 **LaTeX** 与 **OMML**，对有损公式提供防误覆盖保护，并妥善处理公式字体包装与用户字体编辑。
- **多页分级保真预览**：Agent 按页码/页段请求预览图（支持单页/多页、联系表 `grid`、元素裁剪 `range`）；`.docx` 按 `Word COM → LibreOffice headless → officecli HTML` 自动择优降级并做页级缓存；DSH 内走 `AttachmentStore` 返回原生图片引用，MCP 入口返回标准 `image/png` 内容块。
- **`.pptx` / `.xlsx` 平滑覆盖**：在首版聚焦 `.docx` 深度增强的同时，`.pptx` 与 `.xlsx` 纳入同一套副本/工作目录/交付/替换生命周期，读写与截图保持 `officecli` 默认设计。
- **DSH 官方规范配置界面**：在「设置 → 插件 → `dsh-officecli`」使用 `plugins.bundle.config` 槽位提供自绘配置卡片（管理 `officecli` 私有运行时版本、展示预览后端就绪探测状态、配置清理模式/预览偏好/安装源），配套 `/officecli` 命令；对话内预览直接复用 DSH 原生工具图片展示。

### 2.2 非目标（Non-Goals）

- 首版不在前端自建独立富文本/公式可视化编辑器，也不新增会话侧边栏任务面板或自定义 `tool.call.toolview` 画廊（后续视实际体验再评估）。
- 首版不托管下载数百 MB 的 LibreOffice 或 Poppler 私有运行时（采用本机探测自动择优 + HTML 保底）。
- 首版不为 `.pptx` / `.xlsx` 单独开发 COM 导出脚本或公式 AST 分析器（保持 `officecli` 默认能力）。
- 首版默认不启用 `officecli` 驻留进程模式（采用无驻留 + `batch` 批处理，但预留驱动层扩展接口）。

### 2.3 反目标（Anti-Goals）

- **禁止静默有损改写**：绝不允许把有损 OMML 悄悄转成 LaTeX 再写回导致原公式结构或自定义字体永久丢失。
- **禁止桌面弹窗与误杀用户进程**：Word COM 预览在任何异常、宏警告、字体缺失或未激活场景下绝不能向用户桌面弹出可见窗口，超时清理绝不能误杀用户自己打开的 `WINWORD.EXE`。
- **禁止打开文档时静默联网**：打开或编辑文档时绝不触发 `officecli` 的惰性二进制下载或后台自更新。
- **禁止绕过安全边界**：不向 Agent 暴露可读写任意宿主机路径的裸 CLI 参数（如 `-o`、`--save`、`--input`、`merge`），平台或路径不支持系统回收站时绝不退化为永久删除原文件。

---

## 3. 架构方案对比与选定设计

在设计阶段评估了三种跨客户端架构方案：

| 方案 | 做法 | 核心权衡 | 结论 |
| --- | --- | --- | --- |
| **方案 A：统一核心引擎 + 单包双入口（DSH 直调 / 标准 MCP）** | 核心业务（CLI 驱动、工作目录与替换事务、OMML 双态公式引擎、多后端预览与缓存、工具定义与分发）全部收进零宿主依赖的 `core` 层；同一个 npm 包对外同时暴露 DSH 插件入口与 `bin`（`dsh-officecli mcp` / `runtime`）。 | 一份核心逻辑两端 100% 同步；DSH 内进程直调无额外子进程，预览 PNG 直接以字节写入 `AttachmentStore` 零 base64 往返；仅需极薄的两端适配层处理图片封装、替换审批与配置读取差异。 | **已选定** |
| **方案 B：自建独立 MCP 服务，DSH 插件再通过 stdio 连它** | 把增强逻辑全部做成 MCP Server，DSH 插件像 `dsh-betteroffice` 一样每任务或全局 spawn 该 MCP 子进程。 | 两端走同一协议，但 DSH 内多一层常驻子进程与 JSON-RPC 保活，多页高清 PNG 需经 `文件 → base64 → stdio → 解码 → AttachmentStore` 双重序列化，排错链路拉长。 | 放弃 |
| **方案 C：独立增强 CLI + Skill（不提供 MCP）** | 封装成新命令行工具，配合 Skill 让带终端的 Agent 调用。 | 无法向纯对话或无本地看图工具的 MCP 客户端（如 Claude Desktop）原生返回多页图片块，跨客户端通用性不足。 | 放弃 |

### 3.1 分层架构与包结构

整个仓库发布为单一 npm 包 `dsh-officecli`（ESM，TypeScript 编译到 `lib/`，客户端卡片为无打包器 CommonJS `client.js`）：

1. **核心引擎层（`src/core/`，仅依赖 Node.js 标准库与轻量 XML/ZIP 解析库，严禁导入 `@deepseek-ai/*` 或 `@hyzyn/dsh-kit`）**
   - `cli-executor`：`officecli` 原生二进制进程调用器（参数数组执行、环境变量隔离、退出码 `0/1/2` 与 JSON 信封/警告解析、`batch` JSON 文件投递；预留驻留模式切换接口）。
   - `runtime-manager`：零外部 `node`/`npm` 依赖的 `officecli` 原生二进制版本探测、纯 HTTP 流式下载、`SHA256SUMS` 与文件魔数硬校验、原子落盘、多版本回退，以及外部可执行路径解析。
   - `task-manager`：会话与任务注册表、只读临时副本、编辑强制同级工作目录、台账读写、自动备份与检查点恢复、安全另存交付、Windows 回收站替换事务与启动崩溃恢复、三道闸门清理。
   - `docx-formula`：`.docx` 部件原始 XML 提取、逻辑路径与字面 XPath 双向映射、混排段落保序合并、可插拔 `FormulaConverter`（首版 `officecli` 内置批量转换，预留二期 `texmath-batch`）、往返 DOM 规范化无损判定器、字体包装处理与 LaTeX/OMML 双态写入器。
   - `preview-engine`：后端可用性探测器、`word-com`（内置 Python 脚本 + `pdftoppm`）/ `libreoffice` / `html` 三级渲染管线、异常熔断器、基于内容哈希的 PDF + PNG 二级缓存。
   - `tool-specs`：与宿主无关的 10 个工具 JSON Schema、入参校验与统一执行分发器（返回结构化数据与本地图片文件路径描述符）。
2. **DSH 插件适配层（`src/dsh/` + `client.js` + `cordis.patch.yml`）**
   - 按 `agent/created` 与 `agent/disposed` 绑定会话生命周期与动态 `cwd`。
   - 将 `tool-specs` 注册为 DSH `ToolDefinition`：预览结果通过 `ctx.get('attachments')` 转存为 `ImageAttachmentRef` 图片块；拦截 `officecli_replace` 挂接 `tools/pre-execute` 宿主审批弹窗。
   - 注册 `/officecli` 斜杠命令与 `webServer` 控制路由（`/api/officecli/status`、`/api/officecli/action`，经 `admitRoute` 鉴权）。
   - `client.js` 在 `plugins.bundle.config`（`key: "dsh-officecli"`）渲染自绘配置卡片。
3. **标准 MCP 与运维 CLI 适配层（`src/mcp/` + `src/bin/officecli-plugin.ts`）**
   - `dsh-officecli mcp`：轻量标准 MCP stdio JSON-RPC 服务（可复用自包含 JSON-RPC 传输层或官方 SDK，不拉入 DSH 依赖），暴露同一组工具；预览图片编码为 MCP `{ type: "image", data, mimeType: "image/png" }`；整个 stdio 连接视为单一会话，连接断开时自动回收只读临时副本并按清理策略收尾。
   - `dsh-officecli runtime <status|install|check|update|rollback|probe>`：供非 DSH 用户在终端完成运行时安装与预览后端自检。

### 3.2 依赖与分发契约

- **Node 引擎要求**：`>=22.12.0`（对齐 DSH 宿主运行环境；外部 MCP 模式亦以 Node 22 LTS 为基准）。
- **DSH 宿主依赖处理**：`@deepseek-ai/cordis`、`@deepseek-ai/schemastery`、`@hyzyn/dsh-kit` 声明在 `peerDependencies` 中，并通过 `peerDependenciesMeta` 全部标记为 `optional: true`。DSH 加载主入口 `lib/src/index.js` 时由宿主注入；外部用户执行 `npx -y dsh-officecli mcp` 时走独立 `bin` 入口，完全不触发任何 DSH 模块导入。
- **随包静态资源**：`files` 清单除编译产物、`client.js`、`cordis.patch.yml` 外，必须包含 Windows Word COM 导出脚本 `scripts/docx_preview.py`。

---

## 4. 运行时发现、安装与 `officecli` 调用模型

### 4.1 零 `node`/`npm` 依赖的原生二进制直下与硬校验安装

核查 `@officecli/officecli` 发行包与官方安装器源码（`install-binary.js`、`install.sh`、`UpdateChecker.cs`）确认：其 npm 包本身不含任何原生二进制，仅是一个在 `postinstall` 阶段从官方镜像下载单文件可执行程序的薄壳，且官方 JS 脚本在拉不到 `SHA256SUMS` 时会静默跳过哈希校验。此外，DSH 桌面打包版（Electron）用户的系统 `PATH` 中未必安装有独立的 `node` 与 `npm`。

因此，`runtime-manager` **完全不调用外部 `node` 或 `npm` 命令**，直接在宿主内置运行时中通过纯 HTTP + `node:crypto` + `node:fs` 管理原生二进制：

1. **私有目录布局**：
   - 默认数据主目录在 DSH 下取 `<dshHome>/officecli/`，在独立 MCP 模式下若未检测到 `DSH_HOME` 且无 `~/.dsh`，则回退到用户目录下的 `~/.dsh-officecli/`（统称 `<dataHome>/officecli/`）。
   - 各版本独立并列存放在 `<dataHome>/officecli/runtime/<version>/`，目录内仅包含单文件二进制 `officecli.exe`（Windows）或 `officecli`（macOS/Linux）以及记录安装元数据的 `manifest.json`（含 `version`、`asset`、`source`、`sha256`、`size`、`installedAt`），无 `node_modules` 或 `.npm-cache`。
2. **纯 HTTP 版本检测策略**：
   - 所有安装、检查更新与升级**仅在用户主动触发时执行**，后台绝不自动联网检查或静默升级。当前路径映射与公式往返判定以 `>=1.0.166` 为验证基线（已装版本低于 `1.0.166` 时在状态区提示建议升级）。
   - 若用户显式指定版本号（如 `1.0.166`），校验语义化版本号格式后直接使用（若有预发布后缀，按官方规则剥离 `-`/`+` 后缀推导 release tag `vX.Y.Z`）。
   - 若未指定版本号（安装最新 / 检查更新），按所选下载源发轻量 HTTP `HEAD/GET` 请求访问 `{base}/releases/latest` 并跟随重定向，从最终 URL `/releases/tag/v(\d+\.\d+\.\d+)` 解析最新版本号（默认主镜像 `https://d.officecli.ai` 5–10 秒超时后自动回退 `https://github.com/iOfficeAI/OfficeCLI`；无需调用 GitHub REST API，零 API 限流风险；仍不可达时可选纯 HTTP GET `registry.npmmirror.com/@officecli/officecli/latest` 读取 `version` 字段兜底）。
3. **平台资产映射（含 Linux musl 识别）**：
   - 严格对齐官方 `install-binary.js` 的 8 平台资产表：`win32` → `officecli-win-{x64|arm64}.exe`；`darwin` → `officecli-mac-{x64|arm64}`；`linux` 必须先检测是否为 Alpine/musl 环境（检查 `process.report` 中 `glibcVersionRuntime` 缺失、`/etc/alpine-release` 或 `ldd --version` 含 `musl`），分别映射到 `officecli-linux-alpine-{x64|arm64}` 与 `officecli-linux-{x64|arm64}`（不得照搬 C# `UpdateChecker` 漏掉 alpine 分支的写法）。
4. **不可变路径下载、严格校验与原子落盘**：
   - **必须使用版本化不可变路径** `{base}/releases/download/v{version}/{asset}` 与 `{base}/releases/download/v{version}/SHA256SUMS`（严禁使用 `/releases/latest/download/` 可变路径，规避发版窗口期 CDN 4 小时缓存不一致问题）。
   - **重定向与代理兼容**：HTTP 客户端需支持跨源 301/302/303/307/308 重定向（GitHub Release 资产会跨源跳转至 `release-assets.githubusercontent.com`，跨源跳转时不转发敏感请求头，最多 10 跳），并显式兼容 `HTTPS_PROXY` / `HTTP_PROXY` / `ALL_PROXY` / `NO_PROXY` 环境变量。
   - **硬校验门禁（拒绝静默跳过）**：
     1. 拉取并解析 `SHA256SUMS`，按文件名精确匹配当前平台 `{asset}` 对应的 64 位十六进制摘要；清单获取失败或无匹配行一律直接报错终止。
     2. 流式下载二进制写入目标版本目录下的临时文件 `.part.<pid>.<rand>`，同时用 `crypto.createHash('sha256')` 流式计算哈希；下载完成后校验文件体积 `>= 1MB`、SHA256 完全一致（忽略大小写），并校验原生可执行文件魔数（Windows `MZ`、Linux `0x7F ELF`、macOS `Mach-O`）。
     3. Unix 平台在 `rename` 前对临时文件执行 `chmod 0o755`（macOS 若存在 `codesign` 可选做 `--strict` 校验，**严禁对官方已公证二进制执行 ad-hoc 重签**）。
     4. 同目录原子 `rename` 为最终 `officecli(.exe)`，随后固定注入 `OFFICECLI_SKIP_UPDATE=1`、`OFFICECLI_NO_AUTO_RESIDENT=1`、`OFFICECLI_NO_AUTO_INSTALL=1` 执行一次 `--version`（5 秒超时，同时排空 stdout/stderr 校验输出匹配版本号），通过后原子写入 `manifest.json`。
     5. 上述任何一步失败，必须在 `finally` 中清理 `.part.*` 与未完成产物，绝不留下损坏或半截二进制。
   - **同源信任边界说明**：`SHA256SUMS` 与二进制来自同一源，用于防止网络截断、CDN 缓存错版或传输损坏；`manifest.json` 持久化首次校验通过的哈希值，幂等检查时同时核对文件存在、字节数与记录信息。
5. **运行期直接调用与二进制查找优先级**：
   - 运行期直接 spawn 原生二进制，无需任何 Node 包装脚本。
   - 显式配置的本机可执行路径（DSH 配置项 `officecliPath` / MCP 启动参数 `--officecli-bin` / 环境变量 `OFFICECLI_BIN`）→ `<dataHome>/officecli/settings.json` 中激活的私有受管版本 →（仅外部 MCP 模式兜底）系统 `PATH` 中的 `officecli`。
   - DSH 模式下不自动抢占或执行系统 `PATH` 中未经用户指定的外部 `officecli`，与 `dsh-betteroffice` 安全原则保持一致。

### 4.2 无驻留 CLI 执行模型与 `batch` 批处理

1. **强制注入环境变量**：每次调用 `officecli` 子进程均固定注入：
   - `OFFICECLI_NO_AUTO_RESIDENT=1`：禁止普通命令自动拉起 60 秒后台驻留进程，保证命令结束即刻释放文件句柄，彻底消除预览、备份、交付与外部程序读取时的文件占锁（`being used by another process`）。
   - `OFFICECLI_SKIP_UPDATE=1` 与 `OFFICECLI_NO_AUTO_INSTALL=1`：禁止后台版本检查、覆写自身二进制或刷新外部目录技能文件。
   - 规范化的系统临时目录变量 `TEMP` / `TMP`（Windows 下强制转为原生反斜杠绝对路径，防止 MSYS/POSIX 风格路径引发子进程或 COM 异常）。
2. **退出码与警告信封解析**：
   - `officecli` 全部结构化调用统一追加 `--json`。
   - 严格区分退出码：`0` 为完全成功；`1` 为执行失败；**`2` 为“已落盘但带警告/不支持属性/未识别 LaTeX 命令”**（例如 `UNSUPPORTED props`、`unrecognized_latex_command` 或 `raw-set` 校验器新增告警）。调用器不得像普通 CLI 那样仅把 `0` 当成功或忽略 `2` 的告警文本，必须将 JSON 信封中的 `warnings` 与 `UNSUPPORTED` 提示提取为结构化字段返回给 Agent，并在高风险编辑（如公式改写失败）中依据策略决定回滚。
3. **批量编辑走 `officecli batch`**：
   - 当 `officecli_edit` 收到多步操作时，插件将可合并的 DOM 操作组装为 `BatchItem[]` JSON 数组，写入工作目录内部暂存文件 `<workspace>/.internal/batch-<seq>.json`，以 `officecli batch <draftPath> --input <jsonPath> --stop-on-error --json` 执行。
   - 这样整批操作在**单次解压 → 内存连续修改 → 原子写回**中完成，同时规避了长文本或大段 OMML 在 Windows 命令行参数长度（32KB）上的截断限制，以及 `--commands` 内联转义问题。
4. **后续驻留模式扩展备注（预留设计）**：
   - `cli-executor` 抽象为统一接口（`runCommand` / `runBatch` / `flushBeforeExternalRead` / `disposeTask`）。首版实现为 `StatelessCliExecutor`（`flushBeforeExternalRead` 与 `disposeTask` 为空操作）。
   - **设计备注**：若未来针对超大型文档高频单步交互引入 `ResidentCliExecutor`（在任务打开时对工作副本执行 `officecli open`），只需替换该执行器实现，并在预览、检查点、交付、`raw` 读取前通过 `flushBeforeExternalRead` 自动触发 `save`/`close` 放锁，上层工具、公式与预览模块无需改动。

---

## 5. 工作目录、任务隔离与文件安全生命周期

### 5.1 只读与编辑模式对比（强制编辑工作目录）

与 `dsh-betteroffice` 不同，`dsh-officecli` **不提供「是否使用工作文件夹」开关**，按打开模式固定采用以下隔离策略：

| 模式 | 副本与目录策略 | 生命周期与安全约束 |
| --- | --- | --- |
| **只读任务**（`mode: "read"`，默认） | **不在源文件旁创建任何目录**。在系统临时目录下创建会话私有的 `<tmpdir>/dsh-officecli-read-<taskId>/`，将源文件复制进去后设为只读操作对象。 | 仅开放 `read`、`preview` 与 `exec` 中的只读动词（`get`/`query`/`view`/`validate`/`raw`/`help`）。任务 `close`、会话销毁或进程退出时自动删除该临时目录。全程不触碰、不锁定源文件。 |
| **编辑任务**（`mode: "edit"`） | **强制在源文件同级创建独占工作目录**：`dsh-<原文件名含扩展名>-<YYMMDD-HHmmss>-<8位taskId>`，将源文件复制到 `<workspace>/draft/<原文件名>`。 | 所有修改只作用于 `draft/<原文件名>`；源文件哈希在打开时记录并在替换前复核。源文件所在目录不可写时直接报错提示申请写权限，绝不静默降级到临时目录冒充持久工作区。 |

**路径身份校验**（复用 `dsh-betteroffice` 规则）：打开文件时解析绝对路径并校验 `realpath` 与规范化路径一致（Windows 下忽略大小写比较），若中间存在符号链接或目录联接（Junction）指向别处，直接拒绝（`path-redirected`）；只接受 `.docx`、`.xlsx`、`.pptx` 常规文件。

### 5.2 编辑工作目录结构与备份/检查点机制

```text
dsh-年度报告.docx-261224-153000-a1b2c3d4/
  ├── .officecli-task.json       # 任务台账（排他创建 flag: 'wx'）
  ├── draft/
  │   └── 年度报告.docx           # 当前工作副本（唯一被修改的文件）
  ├── checkpoints/               # 显式检查点与里程碑备份（只增不改，绝不覆盖）
  │   └── 年度报告-261224-153512-v1.docx
  └── .internal/                 # 插件受管内部暂存区（清理时视为插件自有产物）
      ├── last-good.docx         # 每次写操作前的自动回滚快照
      ├── batch-*.json           # 批处理命令临时载荷（用完即清）
      └── preview-cache/         # 当前任务的 PDF 与单页 PNG 预览缓存
```

1. **命名规范**：保留中文与扩展名；将路径分隔符、控制字符及 Windows 非法字符（`<>:"/\|?*`）替换为 `_`，剔除尾部空格与点；UTF-8 总字节上限 200 字节，超长时仅截断文件名主体，完整保留扩展名、时间戳与 8 位十六进制短 ID；`mkdir` 非递归独占创建，冲突则重新生成 ID，绝不接管已有目录。
2. **双层备份与恢复（满足按需备份与防损坏要求）**：
   - **自动写前快照（`last-good`）**：每次执行 `officecli_edit` 或写模式的 `officecli_exec` 前，核心层先将当前 `draft/<name>` 复制为 `.internal/last-good.<ext>`。若本次写入命令返回退出码 `1`、XML 损坏，或触发了被拦截的有损覆盖/严重校验回退条件，立即用 `last-good` 覆盖回 `draft/<name>`，保证草稿永远停留在合法可打开状态。
   - **显式检查点（`officecli_checkpoint`）**：支持 `create`、`list`、`restore` 三个动作。`create` 将当前草稿校验存在与哈希后保存为 `checkpoints/<stem>-<YYMMDD-HHmmss>-v<N>.<ext>`（版本号递增跳过已存在文件，绝不覆盖历史检查点）并记入台账；`restore` 允许指定历史检查点编号 `v<N>` 将其恢复为当前 `draft/<name>`（恢复前先把当前草稿自动存为一个备份检查点或快照，防止误恢复丢稿）。

### 5.3 交付（另存）、原件替换与工作目录清理

1. **另存交付（`officecli_deliver`，默认安全出口）**：
   - 仅允许交付到**源文件所在目录或其子目录**（同时对字面路径与 `realpath` 做边界断言，阻断软链接越界）。
   - 支持可选指定子目录 `dir` 与期望文件名 `fileName`；若目标路径已存在，自动按 `stem (2).ext` … `stem (99).ext` 选取未占用名，并使用 `COPYFILE_EXCL` 独占复制落盘，绝不覆盖任何已有文件。
   - 交付前自动跑一次 `officecli validate`，校验通过直接交付；若存在历史遗留 OOXML 警告，在交付返回结果中附带 `validationWarnings` 供 Agent 告知用户。交付成功后记入台账 `deliveries[]`。
2. **就地替换原件（`officecli_replace`）**：
   - **两端权限差异**：
     - **DSH 插件入口**：要求参数 `confirm: true`，且插件在 `tools/pre-execute` 钩子中返回 `{ kind: "ask", reason: "..." }` 触发宿主原生审批弹窗，用户点击同意后才执行。
     - **外部 MCP 入口**：因外部客户端无统一宿主二次弹窗，**默认禁用**（调用时直接报错引导改用 `officecli_deliver`）；仅当用户在 MCP 启动配置中显式传入 `--allow-replace`（或 `OFFICECLI_ALLOW_REPLACE=1`）且调用带 `confirm: true` 时才放行。
   - **Windows 回收站事务与崩溃恢复**（完全复用 `dsh-betteroffice` 已验证机制）：
     - 仅在 `win32` 开放；非 Windows 平台或不支持回收站的网络盘/挂载盘一律返回 `recycle-unavailable` 并提示另存，**绝不用永久删除兜底**。
     - 流程：取目标路径文件锁（带陈旧 PID 探测）→ 复核原文件当前 `sha256` 与 `open` 时一致（防止覆盖用户外部修改）→ 在 `<dataHome>/officecli/commits/` 生成恢复备份与原子持久化事务日志（写 `.tmp` + `fsync` + `rename`）→ 通过 PowerShell 调用 `Microsoft.VisualBasic.FileIO.FileSystem.DeleteFile(..., 'SendToRecycleBin')`（强制 UTF-8 编码，经环境变量传路径防注入，并枚举 Shell 回收站命名空间确认原件确已进回收站）→ 用 `COPYFILE_EXCL` 将候选草稿独占发布到原路径并复核 `sha256` → 更新打开任务的基准哈希并清理事务日志。
     - 插件启动（或 MCP 服务启动）时自动扫描未完成事务日志，按 `prepared / recycled / published` 三阶段确定性恢复或保留备份交人工处理。
3. **工作目录清理（`cleanupMode`）**：
   - 三档设置（与 `dsh-betteroffice` 保持一致）：`off`（禁用自动删除，始终保留工作目录）、`auto`（默认，任务关闭时按下方三道安全闸门自动清理；若调用 `officecli_close` 时显式传 `keepWorkspace: true` 则跳过清理以便后续续改）、`on`（开启强制收尾清理：只要通过下方三道安全闸门，关闭任务时一律清理，忽略 Agent 侧的 `keepWorkspace` 保留请求；**注意：`on` 绝不绕过安全闸门，未交付且未显式 `discard: true` 的草稿在任何档位下都绝不删除**）。
   - **三道清理安全闸门**：① 台账存在且证明目录确系本插件创建；② 已有落盘在工作目录外的已验证交付，**或者**调用 `officecli_close` 时显式声明 `discard: true`；③ 遍历工作目录，除 `.officecli-task.json`、`draft/<源文件名>`、台账已登记的 `checkpoints/*` 以及 `.internal/**` 外，**没有任何用户或外部程序新增的未登记文件**。任一条件不满足即保留目录并记录原因。

---

## 6. `.docx` 混排读取与公式（OMML ↔ LaTeX）双态引擎

### 6.1 混排段落保序读取与公式精准发现

基于 [officecli-report.md](../../reference/officecli-report.md) 第 3、6、7 节结论与 `officecli` 源码（`OutputFormatter.cs` 会剥离 `_omathXml` 内部字段），`officecli_read` 对 `.docx` **不依赖** `view text`、`view outline`、`view annotated` 或段落顶层扁平化 `text`，而是采用**「`officecli` 结构化节点 + 部件原始 XML 树对齐」**的双源合并策略：

1. **读取范围覆盖全部公式宿主部件**：不仅扫描正文 `/document`（`word/document.xml`），还按需扫描页眉 `/header[N]`、页脚 `/footer[N]`、脚注 `/footnotes`、尾注 `/endnotes` 以及表格单元格内的段落。
2. **逻辑路径与字面 XML XPath 双向对齐规则（关键防坑契约）**：
   - 在字面 `word/document.xml` 中，块级独立公式通常是仅包裹单个 `<m:oMathPara>` 的宿主 `<w:p>`。
   - `officecli` 的路径解析器会将这类纯公式包装段落单独编号为 `/body/oMathPara[1..M]`，而 `/body/p[1..N]` **只对非纯公式包装的正文段落计数**；但在 `raw` / `raw-set` 使用的标准 XML XPath 中，`/w:document/w:body/w:p[K]` 会把所有 `<w:p>` 一并计入。
   - 因此，核心层遍历部件 XML DOM 时，必须执行与 `officecli` 一致的 `IsOMathParaWrapperParagraph` 判定，同时为每个节点算出：
     - **逻辑路径（Logical Path）**：供 Agent 阅读与后续传参，如 `/body/oMathPara[1]`、`/body/p[2]/oMath[1]`、`/body/p[2]/hyperlink[1]/oMath[1]`、`/body/tbl[1]/tr[1]/tc[2]/p[1]/oMath[1]`；
     - **精确字面 XPath（Literal Part + XPath）**：供插件内部执行原始 OMML 提取与 `raw-set` 原地替换，如 `part="/document"`、`xpath="/w:document/w:body/w:p[3]/m:oMath[1]"`，杜绝 `//m:oMath[1]` 全局匹配误伤或段落序号错位。
3. **段落内容保序结构**：
   - 每个普通段落输出有序 `segments` 数组，严格按 XML 子节点出现顺序排列：`text`（含文本及可选显式格式如 `bold`、`italic`、`color`、`highlight`/`fill`）、`equation`（行内或段内公式节点）、`image`（内嵌图片尺寸/alt/路径）、`commentRange` / `hyperlink` 等标记。
   - 同时生成一段仅供快速扫读的 `annotatedPreview` 文本，在行内公式原位置嵌入明确占位标记（无损公式形如 `<<eq:/body/p[2]/oMath[1] latex="\frac{-b \pm \sqrt{b^2-4ac}}{2a}">>`，有损公式形如 `<<eq:/body/p[2]/oMath[2] LOSSY preview="abX">>`），确保 Agent 无论看摘要还是看结构化 `segments`，都绝不会漏掉任何一处行内公式，也不会读到被压平损坏的伪公式文本。

### 6.2 可插拔转换抽象与「往返生成 + 轻量 DOM 规范化比对」无损判定

实证分析表明，手工维护庞大的静态标签/属性白名单不仅复杂度高，还会漏掉解析器词法边界导致的**假阴性语义丢失**（例如 `officecli` 解析无花括号的 `\int_0^\infty f(x)dx` 时积分主体 `<m:e>` 只吃单个 token `f`，纯标签白名单会误判为无损，而真实写回会破坏公式作用域）；同时，直接对裸 OMML 字符串做往返比对又会因命名空间、默认 `Cambria Math` 包装、run 切分碎片与默认属性显隐差异把所有普通公式误判为有损。

因此，核心层统一采用**「可插拔 `FormulaConverter` 批量往返（`原始 OMML → LaTeX → 重建 OMML`）+ 6 条轻量 DOM 规范化树比对」**机制：

1. **可插拔 `FormulaConverter` 接口（首版实现 `OfficeCliFormulaConverter`）**：
   - 抽象统一的批量双向接口：`ommlToLatexBatch(items)` 与 `latexToOmmlBatch(items)`，使无损判定器、混排读取器、双态写入器与底层具体转换引擎彻底解耦。
   - **首版默认实现（`OfficeCliFormulaConverter`）**：读取时直接利用 `officecli` 提取各公式节点的反解析 LaTeX，并在系统临时空 `.docx` 上通过**单次 `officecli batch`** 一次性把全篇非空 LaTeX 重建回 OMML（结果按当前副本 `sha256` 缓存，整篇文档仅需 1 次批处理开销）；凡出现空输出或 `unrecognized_latex_command` 警告的公式直接判为 `lossless: false`。
2. **6 条轻量 DOM 规范化（Canonicalize）规则**（对「原始 `<m:oMath>`」与「往返重建 `<m:oMath>`」对称执行）：
   - **规则 1（格式与命名空间归一）**：按元素与属性的 LocalName 比较，剥离 `xmlns` 声明位置差异、元素间缩进换行空白及 `<m:t>` 上的 `xml:space="preserve"` 属性（**严格保留 `<m:t>` 内部正文字符与空格**）。
   - **规则 2（空包装与编辑痕迹剥离）**：移除无数学语义的 `<m:ctrlPr>`、`w:rsid*`、`w:proofErr`、书签空锚点（`w:bookmarkStart`/`End`）及规范化后变为空的 `*Pr` 属性容器；**绝不移除** `w:ins`/`w:del`（修订）、`w:object`（MathType OLE）、`w:drawing`（图片）等携带实质内容的节点。
   - **规则 3（默认字体包装消解与自定义样式保留）**：仅当 `<m:r>` 下的 `<w:rPr>` 只包含默认 `Cambria Math`（`w:rFonts`）、默认 `w:lang` 及与宿主段落一致的统一基线字号（`w:sz`/`w:szCs`）时将其视作默认包装消解；保留 `w:color` 参与两侧比对（可经 `\textcolor` 往返）；一旦存在**非 `Cambria Math` 自定义字体、局部异构字号、底纹/高亮（`w:shd`/`w:highlight`）、下划线、删除线、边框**等样式则原样保留（重建侧无此节点 → 比对不等 → 自动判有损，保护用户样式）。
   - **规则 4（OOXML Schema 默认属性折叠）**：将 OOXML 布尔属性（`1` / `on` / `true` 或缺省 `val`）统一归一为 `true`；折叠与标准默认值等价的显式属性（如 `m:fPr/m:type="bar"`、`m:dPr` 默认圆括号 `(` `)`、`m:naryPr/m:chr="∫"`、呈现属性 `m:groupChrPr/m:vertJc` 等）。
   - **规则 5（正体函数节点归一）**：将 Word 原生 `<m:func><m:fName>name</m:fName><m:e>arg</m:e></m:func>` 统一归一化为等价的 `<m:r><m:rPr><m:nor/></m:rPr><m:t>name</m:t></m:r>` 后接 `<m:e>` 子节点序列，与 LaTeX `\sin` 等重建出的正体 run 对齐。
   - **规则 6（同父相邻等样式 Run 合并）**：仅在**同一直接父节点内部**（**严禁跨越** `m:e`/`m:num`/`m:den`/`m:sub`/`m:sup`/`m:lim` 等容器边界，确保 `\int f(x)dx` 主体截断等作用域漂移必定暴露），将相邻且规范化后 `m:rPr`/`w:rPr` 完全一致的 `<m:r>` 文本合并到单个 `<m:t>`，并剔除空文本 `<m:r>`。
3. **树相等判定与差异原因生成**：
   - 递归比较两棵规范化 DOM 树的标签名、属性键值、文本内容与子节点序列（块级公式若带 `<m:oMathParaPr>`，额外检查是否含 `m:jc` 对齐之外无法还原的排版属性）。
   - 完全一致则 `lossless: true`；存在任何未匹配节点、属性或容器边界差异均判为 `lossless: false`（宁可有假阳性退回安全 OMML，绝不放过假阴性丢数据），并将首个差异位置自动格式化进 `lossyReasons`（如 `diff:/m:sPre`、`scope-diff:/m:nary/m:e`、`style-diff:w:rFonts`）。

### 6.3 读取输出契约（无损 vs 有损）

- **当 `lossless: true` 时**：
  - 默认输出：`{ type: "equation", path, mode: "inline" | "display", lossless: true, align?, latex: "<LaTeX>" }`。
  - 默认省略冗长的原始 `omml` 以节省 Agent 上下文开销（仅当调用方显式传 `includeOmml: true` 时一并返回）。
- **当 `lossless: false` 时**：
  - 默认输出：`{ type: "equation", path, mode: "inline" | "display", lossless: false, align?, omml: "<m:oMath...>...</m:oMath...>", latexPreview: "<LaTeX>", previewNote: "有损 LaTeX 预览，仅供参考；结构或样式以 omml 为准", lossyReasons: [...] }`。

### 6.4 双态编辑契约与防误覆盖保护

`officecli_edit` 的公式新增（`add_equation`）与公式修改（`set_equation`）均允许调用方传入 **`latex`** 或 **`omml`**（二选一互斥必填）：

1. **有损公式防误伤门禁**：
   - 当修改已有公式（`set_equation`）且目标节点当前被判定为 `lossless: false` 时，若 Agent 传入的是 `latex` 且未显式设置 `allowLossyOverwrite: true`，插件**直接拒绝执行**，并在错误信息中列出该公式的 `lossyReasons` 与当前原始 `omml`，提示 Agent：「改用 `omml` 参数在原 XML 上修改以保留复杂结构/自定义字体，或在确认允许丢失上述特性时传 `allowLossyOverwrite: true`」。
2. **输入为 `omml` 时的写入流程**：
   - 在插件侧做 XML 良构性校验与命名空间补齐：确保根节点声明 `xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"`（若内部使用了 `w:*` 属性则同时补齐 `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`），检查文本节点内无裸 `&` 等非法实体。
   - 自动对齐外层容器与 `mode`：行内模式（`inline`）统一规范为裸 `<m:oMath>`；块级模式（`display`）统一规范为 `<m:oMathPara>`（若设置了 `align` 则写入 `<m:oMathParaPr><m:jc m:val="..."/></m:oMathParaPr>`）。
   - 新增公式走 `officecli add --type equation --prop mode=... --prop formula=<占位说明> --prop xml=<omml>`（若需插入在段落内指定 run 之前/之后，则走精确 XPath 的 `raw-set insertbefore/insertafter`）；修改已有公式走精确 `(part, literalXPath)` 的 `officecli raw-set --action replace --xml <omml>`，彻底绕开 `officecli set` 不支持 `xml` 属性的限制。
3. **输入为 `latex` 时的写入流程**：
   - 先通过 `officecli` 的公式写入路径将 `latex` 解析生成 OMML，并严格检查是否产生 `unrecognized_latex_command` 警告（若存在未识别命令且非宽松模式，回滚并提示具体出错的 LaTeX 命令，避免把拼写错误的命令写成普通斜体字母）。
   - **自动补齐基线 `<w:rPr>`**：针对 `officecli` 从 LaTeX 重建公式会丢失每个 `<m:r>` 上 `<w:rPr>`（导致 Word 回退为正文字体与错误字号）的缺陷，插件在 LaTeX 生成 OMML 后自动为各 `<m:r>` 补齐基线 `<w:rPr>`（见 6.5 节）。

### 6.5 设计备注与代码注释要求：公式字体包装与用户字体编辑

> **【设计备注（实现时必须在公式分类器与写入器源码处保留等价注释）】**
>
> 1. **为什么忽略默认 `Cambria Math` 包装不会妨碍用户编辑公式字体？**
>    Word 创建任何原生公式时，都会默认给每个 `<m:r>` 附带 `<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>` 及 `<m:ctrlPr>`。若不忽略这一默认包装，所有 Word 原生简单公式都会被误判为“有损”而退化成冗长的 XML。插件**只将默认 `Cambria Math`（及与宿主段落一致的统一基线字号）视为无语义噪音忽略**；一旦用户或原文档在公式内设置了**非 `Cambria Math` 的自定义字体**（如 `Times New Roman`、宋体等）或局部特殊字号，分类器会立即将其标为 `lossless: false`（原因：`custom-font` / `custom-run-size`），从而保护该字体设置不被默认的 LaTeX 编辑路径静默抹除。
> 2. **用户编辑公式内字体是否允许？如何支持？**
>    **完全允许**，提供两条路径：
>    - **精细控制（局部不同字体/字号）**：Agent 使用 `omml` 输入模式，直接在目标 `<m:r>` 的 `<w:rPr>` 中编写或修改 `<w:rFonts>`、`<w:sz>`、`<w:color>` 等属性，按原样写入 OOXML。
>    - **整体字体/字号便捷设置与继承**：`add_equation` 与 `set_equation` 提供可选参数 `mathFont`（例如 `"Cambria Math"`、`"Times New Roman"`）与 `fontSizePt`；在用 `latex` 模式修改已有公式时，若未显式指定这两个参数，插件自动继承原公式统一的基线字体与字号（新建公式默认补齐 `Cambria Math` 并继承宿主段落字号），注入到生成的每个 `<m:r>/<w:rPr>` 中。需注意：一旦通过 `mathFont` 将公式设为非 `Cambria Math` 字体，下次读取该公式时它将按规则呈现为 `lossless: false`（OMML + LaTeX 预览），这是符合预期的保护行为。

### 6.6 分步演进规划：二期接入 `jgm/texmath`（`texmath-batch` 原生批处理后端）

公式转换层按**分步演进**设计，首版编码实现时需保证 `FormulaConverter` 接口边界干净，以便二期无缝挂载 `jgm/texmath` 提升复杂公式无损覆盖率：

1. **首版（阶段 3 交付）**：默认使用 `OfficeCliFormulaConverter` + 6.2 的往返 DOM 规范化比对。零额外二进制构建负担、开箱即用；`officecli` 无法无损还原的 `m:sPre`、`m:phant`、复杂积分等公式均会被往返比对自动拦截并落入 `omml` + `latexPreview` 安全双态，不丢失任何文档信息。
2. **二期增强（方案 1：`texmath-batch` 原生二进制 + GitHub Actions 构建 + 复用纯 HTTP 下载器）**：
   - **批量桥接器（`texmath-batch`）**：鉴于上游 `jgm/texmath` 官方 CLI 每次仅转换单条公式且未发预编译包，二期在配套构建目录提供约 50 行 Haskell 薄包装（直接调用 `Text.TeXMath` 的 `readTeX`/`readOMML`/`writeOMML`/`writeTeX` 与内置 `aeson`），通过 `stdin/stdout` JSON 数组在单次进程调用（毫秒级）内完成整批公式的双向转换与往返生成，彻底省去临时 `.docx` 开销。
   - **跨平台构建与按需下载**：通过 GitHub Actions 矩阵（`win-x64`、`mac-arm64`、`mac-x64`、`linux-x64`）用 `haskell-actions/setup` + `cabal build` 自动编译单文件二进制并生成 `SHA256SUMS` 发布至 Releases（Windows 产物须经 `dumpbin /dependents` 验证无缺失运行时 DLL）；插件侧直接复用 §4.1 的纯 HTTP 下载与 SHA256/魔数硬校验器按需安装至 `<dataHome>/officecli/texmath/<version>/`（亦支持配置 `texmathPath` / `OFFICECLI_TEXMATH_BIN`）。
   - **无缝切换与兜底**：启用 `TexMathBatchConverter` 后，读写全程绕开 `officecli` 内置 `FormulaParser`（`latex` 经 `texmath-batch` 转为 OMML 并处理字体/字号后，统一走 `officecli raw-set` / `add --prop xml=...` 落盘）；**6.2 的 6 条 DOM 规范化往返比对、6.4 的有损覆盖门禁与 6.5 的字体策略无需修改即可直接复用**，`m:sPre`、`m:phant`、无花括号复杂积分等将自动通过往返比对升级为 `lossless: true`。未安装 `texmath-batch` 或处于未提供预编译包的架构（如 `win-arm64`/`linux-alpine`）时自动回退至 `OfficeCliFormulaConverter`。
   - **暂不首发 GHC WASM 的原因备注**：`jgm/texmath` 虽可经 `ghc-wasm-meta` 编译为单文件 `texmath.wasm`，但其生成的 WebAssembly `try_table` 异常指令（opcode `0x1f`）硬性要求 Node `>=22.22` 或 Node 24，在低小版本 Node 22 / Electron 宿主上会加载失败，故留作远期评估，二期优先采用原生二进制方案。

---

## 7. 多后端多页预览引擎（参考 Codex 预览架构）

### 7.1 分级渲染后端与择优策略

预览引擎面向 Agent 提供类似 Codex 文档技能的「文档 → PDF → 按页栅格化图片 → 注入模型视觉上下文」能力，但不捆绑数百 MB 运行时，而是采用本机高保真优先、逐级无感降级的策略：

- **`.docx` 渲染优先级（`backend: "auto"`）**：
  1. **`word-com`**（Windows 首选，保真度 `native`）：Python + `pywin32` 驱动隐藏 Word 实例导出 PDF + Poppler `pdftoppm` 按页转 PNG。样式、主题色、高亮、行内与块级复杂 OMML 公式、表格、图片、图表均 100% 与 Word 实际排版一致。
  2. **`libreoffice`**（跨平台高保真次选，保真度 `libreoffice`）：本机已安装的 `soffice --headless` 导出 PDF + `pdftoppm` 按页转 PNG。
  3. **`html`**（零外部依赖兜底，保真度 `approximate-html`）：调用 `officecli view <copy> screenshot --render html` 按页输出 PNG。
- **`.pptx` / `.xlsx` 渲染策略**：
  - 按首版范围约定，默认走 `officecli` 自带截图设计（显式传 `--render html`，禁止 `--render auto/native` 触发本机 COM 异常）；若用户显式指定 `backend: "libreoffice"` 且本机就绪，也允许经 LibreOffice + `pdftoppm` 出图。
- **配置偏好与工具显式指定后端的降级/报错规则（实现默认约定）**：
  - **工具调用为 `backend: "auto"`（或未传）且采用全局配置偏好时**：配置页的「预览后端偏好」作为**首选起点**而非死锁开关——若首选后端不适用于当前格式（如偏好设为 `word-com` 但打开的是 `.pptx/.xlsx`）、本机缺少依赖，或运行期触发异常熔断，自动按优先级静默降级到下一可用后端直至 `html`，并在返回元数据中填入 `degradedFrom` 与降级原因。
  - **工具单次调用显式传入非 `"auto"` 后端（如 `backend: "word-com"` 或 `"libreoffice"`）时**：视为调用方明确断言需要该后端——若该后端不支持当前文档格式、探测不可用或正处于熔断/执行失败状态，**直接返回明确错误（说明不可用原因与当前可用后端列表），不静默拿 `html` 近似图冒充高保真结果**。

### 7.2 Word COM 与 LibreOffice「零弹窗、零残留」硬约束

为彻底避免 [officecli-report.md](../../reference/officecli-report.md) 第 9、10 节记录的弹窗、卡死与孤儿进程问题，实现必须严格遵守以下红线：

1. **绝不通过 `officecli --render auto/native` 或 PowerShell 调 Word 导出**：`officecli` 调用截图时永远显式带 `--render html`；Word 导出仅走插件随包分发的 `scripts/docx_preview.py`（`python` + `pywin32`）。
2. **Word COM 隔离与静默参数**：
   - 使用 `DispatchEx("Word.Application")` 启动全新独立 COM 进程，**绝不使用 `Dispatch`**（避免附着并干扰用户桌面正在编辑的 Word 窗口）。
   - 打开文档前设置 `Visible = False`、`DisplayAlerts = 0`（`wdAlertsNone`）、`AutomationSecurity = 3`（`msoAutomationSecurityForceDisable`，强制禁用宏）。
   - 先把草稿复制到纯 ASCII、原生 Windows 反斜杠路径的独立临时子目录中，以 `ReadOnly=True, AddToRecentFiles=False, ConfirmConversions=False, NoEncodingDialog=True` 打开，调用 `ExportAsFixedFormat(pdfPath, 17)` 导出 PDF，随后 `Close(SaveChanges=0)` 并 `Quit()`。
3. **精确 PID 追踪与超时强杀**：
   - 启动 `DispatchEx` 前后记录或通过窗口/进程句柄定位**本次新建的那一个 `WINWORD.EXE` PID**。
   - 单次导出设硬超时（默认 30 秒）；一旦超时或异常退出，**仅按记录的专属 PID 终止该子进程**，严禁执行无差别 `taskkill /IM WINWORD.EXE`。
4. **健康熔断器（Circuit Breaker）**：
   - 若 `word-com` 在运行中出现未激活弹窗超时、COM 异常或 `pdftoppm` 失败，当前进程内将 `word-com` 标记为熔断冷却（例如 10 分钟，用户点击配置卡片「重新检测」或执行 `/officecli 检测预览` 可立即重置），自动静默降级至下一可用后端，并在预览元数据中记录 `degradedFrom: "word-com"` 与原因。
5. **LibreOffice 配置隔离**：
   - 调用 `soffice` 时必须传入独立的临时用户配置目录 `-env:UserInstallation=file:///<isolatedTempDir>`，配合 `--headless --nologo --nofirststartwizard --norestore`，防止在本机已有打开的 LibreOffice GUI 时发生进程锁冲突或弹出恢复向导。

### 7.3 页码请求、二级缓存与上下文防爆保护

1. **多页与视图模式**：
   - `pages` 支持灵活页码表达：单页（`"2"`）、连续区间（`"1-4"`）、离散组合（`"1,3,5-6"`）或整数数组（`[1, 3]`），缺省为 `"1"`。
   - 三种预览模式：
     - `mode: "pages"`（默认）：每个请求页码返回一张独立高清 PNG（默认 `120 DPI`，可选 `72–200 DPI`）。走 `html` 后端时，由插件对每个页码循环调用 `--page N` 生成独立文件（规避 `officecli --page 1-2 -o x.png` 只输出单文件的限制）。
     - `mode: "grid"`（联系表缩略图）：将指定页段（如 `"1-9"`）拼成一张多列网格总览图并标注页码，便于 Agent 先低成本浏览整份长文档版式，再针对目标页用 `mode: "pages"` 放大精读。
     - `mode: "range"`（局部元素裁剪）：透传 `officecli view screenshot --render html --range <path>`（如 `/body/p[2]`、`/body/tbl[1]`、`Sheet1!A1:F12`、`/slide[1]/shape[2]`；若传入 `@paraId` 路径由插件自动转换为序号路径 `/body/p[N]` 以规避 `matched no rendered element`）。
2. **基于内容哈希的二级缓存**：
   - 缓存键：`sha256(当前副本文件) + backend + dpi`。
   - **一级缓存（PDF）**：`word-com` 与 `libreoffice` 首次渲染当前版本草稿时，导出整份 `doc.pdf` 并获取精确总页数 `totalPages`。只要草稿未被修改，后续 Agent 继续请求其他页码（如先看第 1–2 页，再看第 3–5 页）直接复用缓存 PDF 调 `pdftoppm -f P -l P`，省去 Word 冷启动的 3–6 秒，亚秒级出图。
   - **二级缓存（PNG）**：已栅格化的 `page-<N>.png` 与 `grid-<spec>.png` 直接命中复用。任务关闭时随工作目录/临时目录清理策略一并回收。
3. **页数上限与两端图片投递**：
   - 单次 `mode: "pages"` 默认最多返回 **8 页**（`MAX_PREVIEW_PAGES_PER_CALL = 8`）；若请求超出上限或超出总页数，对越界部分给出明确提示（告知总页数 `totalPages`，引导分批请求或先用 `mode: "grid"`）。
   - **DSH 插件端图片投递**：
     - 在工具 `execute` 阶段检查宿主 `ctx.get('attachments')`（`AttachmentStore`）及当前模型 `inputModalities` 是否包含 `'image'`，并读取部署侧 `attachments.imageLimits`（`maxImagesPerMessage`、`maxImageBytes`、`maxMessageImageBytes`）做二次裁剪或降 DPI 提示。
     - 调用 `saveImage`（运行时兼容检测批量 `saveImages`）存入 PNG 字节流获取 `ImageAttachmentRef`，**绝不把 base64 写进 DSH 会话事件**。
     - 在同步纯函数 `output.render`（或 `projectContent`）中按顺序产出 `[{ type: "text", text: <JSON元数据含页码与保真度标注> }, { type: "image", attachment: ref1 }, ...]`。若当前模型不支持视觉输入或附件准入被拒，优雅降级为清晰的中文诊断文本（含渲染出的元数据与缓存图片信息），不抛未捕获异常。
   - **标准 MCP 端图片投递**：
     - 读取对应 PNG 文件字节编码为标准 RFC 4648 base64，按 MCP 规范返回 `content: [{ type: "text", text: <JSON元数据> }, { type: "image", data: "<base64>", mimeType: "image/png" }, ...]`。

---

## 8. Agent 工具清单与契约

两端（DSH 插件与独立 MCP Server）共享同一套工具名称与参数结构，路径参数仅在 `officecli_open`（以及 `officecli_deliver` 的相对子目录）出现，其余全部通过绑定当前会话的 `taskId` 访问：

| 工具名 | 读写要求 | 核心参数 | 行为与返回契约 |
| --- | --- | --- | --- |
| `officecli_open` | 公共 | `path`（必填）、`mode?: "read" \| "edit"`（默认 `"read"`） | 校验真实文件路径与格式（`.docx/.xlsx/.pptx`）；`read` 建系统临时目录副本，`edit` 强制在源文件同级建 `dsh-...` 工作目录并复制 `draft/`；返回 `taskId`、`format`、`mode`、`workspaceDir`、`sourceSha256` 及文档概览（`.docx` 含准确的块级+行内公式总数）。 |
| `officecli_list` | 公共 | 无 | 列出当前会话已打开的任务清单、模式、工作目录、检查点数与草稿哈希是否已变更。 |
| `officecli_read` | 只读/编辑 | `task`、`scope?: "outline" \| "content" \| "node" \| "equations" \| "query"`、`path?`、`selector?`、`start?`、`limit?`、`includeFormatting?`、`includeOmml?` | `.docx` 核心增强读取器：`outline` 返回结构大纲与真实公式统计；`content` 分页返回保序混排块（段落 `segments` 保留行内公式精确位置）；`equations` 汇总全篇所有部件的公式清单；每条公式自动附带 `lossless` 标志，无损给 `latex`，有损给 `omml` + `latexPreview` + `lossyReasons`。`.xlsx/.pptx` 映射至对应大纲/节点/查询结构化输出。 |
| `officecli_edit` | 仅 `edit` | `task`、`operations: Operation[]` | 面向 `.docx`（兼顾通用 DOM 增删改移）的原子批处理编辑工具。执行前自动保存 `last-good` 回滚快照；一等支持 `add_equation`、`set_equation`（接受 `latex` 或 `omml`、支持 `mathFont`/`fontSizePt`/`align`，内置有损公式防误覆盖门禁）、`remove_equation`，以及通用 `add`/`set`/`remove`/`move`/`swap`；任一步失败整批回滚并返回精确报错与 `warnings`。 |
| `officecli_preview` | 只读/编辑 | `task`、`pages?: string \| number[]`（默认 `"1"`）、`mode?: "pages" \| "grid" \| "range"`、`range?`、`dpi?: number`（默认 `120`）、`backend?: "auto" \| "word-com" \| "libreoffice" \| "html"` | 按页渲染并返回一张或多张预览图片及元数据（`backend`、`fidelity`、`totalPages`、`renderedPages`、`degradedFrom`）。 |
| `officecli_exec` | 按动词区分 | `task`、`verb`、`args?: string[]`、`batchItems?: object[]` | 受控 CLI 兜底入口（用于 `.pptx`/`.xlsx` 原生高级操作及 `.docx` 补充命令）。插件自动将文件参数绑定到当前副本；只读任务仅放行只读动词（`get`/`query`/`view`/`validate`/`raw`/`help`），编辑任务额外放行写动词（`add`/`set`/`remove`/`move`/`swap`/`batch`/`raw-set`）；**硬拦截** `open`/`close`/`save`/`watch`/`create`/`merge`/`install`/`update`/`plugins`/`mcp` 以及任何外部路径读写标志（`-o`/`--out`/`--save`/`--input`/`--fixture`/`--data`）；对 `add` 中引用本地媒体文件的 `src=` 校验文件可读性与真实路径；显式解析退出码 `2` 与警告。 |
| `officecli_checkpoint` | 仅 `edit` | `task`、`action?: "create" \| "list" \| "restore"`（默认 `"create"`）、`version?: number`、`note?: string` | 创建不覆盖的 `checkpoints/...-v<N>.ext` 里程碑备份、列出已有检查点，或回退草稿至指定检查点版本（回退前自动保护当前草稿）。 |
| `officecli_deliver` | 仅 `edit` | `task`、`dir?: string`、`fileName?: string` | 在源文件所在目录或其子目录内以 `COPYFILE_EXCL` 独占另存新文件（同名自动加 `(2)`…`(99)`，绝不覆盖），返回最终路径、字节大小、`sha256` 与校验摘要。 |
| `officecli_replace` | 仅 `edit` | `task`、`confirm: boolean` | 将已校验草稿通过 Windows 回收站事务替换原文件。DSH 内需 `confirm: true` + 宿主二次弹窗同意；外部 MCP 默认禁用（需 `--allow-replace` 启动参数才启用）。 |
| `officecli_close` | 公共 | `task`、`discard?: boolean`、`keepWorkspace?: boolean` | 关闭任务：只读任务立即删除临时副本目录；编辑任务按 `cleanupMode` 与三道安全闸门决定清理或保留工作目录（`auto` 档位下支持 `keepWorkspace: true` 显式保留），并返回最终保留状态说明。 |

### 8.1 `officecli_read` 与 `officecli_edit` 核心子契约（实现默认约定）

为保证 DSH 插件与独立 MCP 两端工具 Schema 完全一致，两项核心读写工具的参数子结构约定如下：

1. **`officecli_read` 各 `scope` 语义与分页**：
   - `scope: "outline"`（默认）：`.docx` 返回章节标题树、顶层块总数与**准确的块级+行内公式计数**；`.xlsx` / `.pptx` 返回 `officecli view outline` 结构化大纲（工作表/幻灯片列表与规模）。
   - `scope: "content"`：针对 `.docx` 按正文顶层块（段落 `/body/p[N]`、独立公式 `/body/oMathPara[M]`、表格 `/body/tbl[T]` 等）依文档出现顺序分页读取，`start` 为 1 基起始块序号（默认 `1`），`limit` 为返回块数（默认 `30`，上限 `100`），返回 `totalBlocks`、`hasMore` 与每块的保序 `segments` 及 `annotatedPreview`；对 `.pptx` 按幻灯片序号分页，对 `.xlsx` 提示指定工作表使用 `node` 或 `query`。
   - `scope: "node"`：读取指定 `path` 单个节点及其子树（如 `/body/p[2]`、`/header[1]`、`/Sheet1/A1:D10`、`/slide[1]`）；在 `.docx` 下同样执行混排段落与双态公式增强。
   - `scope: "equations"`（`.docx` 专用）：汇总全篇（正文、表格单元格、页眉页脚、脚注尾注）全部公式节点，支持 `start`/`limit` 分页，每项含精确 `path`、所在容器与双态公式载荷。
   - `scope: "query"`：透传 `officecli query <selector> --json` 原生选择器语法（如 `p:contains("结论")`、`cell`、`picture`、`comment`、`equation`）；若在 `.docx` 中命中段落或公式节点，自动附带双态公式字段。
2. **`officecli_edit` 的 `operations: Operation[]` 联合结构**（按 `op` 字段判别，整批共享一次 `last-good` 备份，任一步失败整批回滚）：
   - **`op: "add_equation"`**：必填 `parent`（如 `"/body"` 插入块级公式，或 `"/body/p[2]"` 插入行内公式），互斥必填 `latex` 或 `omml`；可选 `mode?: "inline" | "display"`（`parent` 为段落时默认 `"inline"`，为容器时默认 `"display"`）、定位锚点 `before?: string` / `after?: string`（如 `"/body/p[2]/r[3]"` 或 `"/body/p[4]"`，用于在段落内精确 run 位置或块间插入；省略则追加在 `parent` 末尾）、`align?: "left" | "center" | "right" | "centerGroup"`、`mathFont?: string`、`fontSizePt?: number`。
   - **`op: "set_equation"`**：必填 `path`（目标公式路径，如 `"/body/oMathPara[1]"` 或 `"/body/p[2]/oMath[1]"`）；可选 `latex` 或 `omml`（二选一修改内容）、`mode`、`align`、`mathFont`、`fontSizePt`、`allowLossyOverwrite?: boolean`（默认 `false`）。
   - **`op: "remove_equation"`**：必填 `path`，移除指定块级或行内公式节点。
   - **通用 DOM 操作 `op: "add" | "set" | "remove" | "move" | "swap"`**：字段直接对齐 `officecli batch` 的标准 `BatchItem`（`add` 含 `parent`、`type`、`props`、`before`/`after`/`index`；`set` 含 `path`、`props`；`remove` 含 `path`；`move` 含 `path`、`to`/`before`/`after`/`index`；`swap` 含 `path`、`path2`）。注意：若调用方试图用通用 `op: "set"` 直接修改公式节点的 `props.formula`，核心层必须将其自动路由进 `set_equation` 的有损防覆盖门禁与基线 `<w:rPr>` 补齐逻辑，不允许绕过公式保护。

---

## 9. 界面与配置方案（遵循 DSH 官方规范与 `dsh-betteroffice` 实践）

### 9.1 DSH 插件详情页自绘配置卡片（`client.js`）

依据 DeepSeek Harness 官方 Web Client Slots 规范与首版选定的**选项 1**：

- **挂载槽位**：使用 `ctx.slots.inject('plugins.bundle.config', ...)` 注册 `key: 'dsh-officecli'`。不侵入侧边栏或对话消息节点槽位，对话内多页预览图直接由 DSH 原生工具结果图片视图渲染。
- **技术形态**：无打包器单文件 CommonJS（`window.__ModuleLoader__.load`），仅声明 `inject = ['slots']`；通过 `package.json` 的 `dsh.client.inject: ["@deepseek-ai/dsh-client-ui-primitives"]` 按需加载官方 `Button` 组件（老宿主缺失时优雅回退到同色板原生按钮），样式统一使用 `--dsw-alias-*` 全局设计 Token，DOM `<style id="dsh-officecli-style">` 单例去重。
- **宿主控制路由**：在 `webServer` 注册两条精确路由（`kind: 'exact'`）`/api/officecli/status`（`GET`）与 `/api/officecli/action`（`POST`），第一道关卡统一走 `@hyzyn/dsh-kit` 的 `admitRoute` 访问围栏。全部业务判断与中文提示文案放在宿主侧，前端只负责状态渲染、安装轮询与动作派发。
- **卡片展示与交互布局**：
  1. **OfficeCLI 运行时区**（无需 Node 版本门禁行）：显示当前生效来源（私有受管版本 / 自定义 `officecliPath`）、当前版本号与平台架构资产名、已装版本列表、正在下载安装的版本轮询状态、远端最新版本；操作按钮包括「安装最新」「检查更新」「更新」「版本下拉框 + 回退」。
  2. **预览后端状态区**：清晰展示三级后端实时探测结果（例如：`Word COM：可用（Word + Python 3.13 + pywin32 + pdftoppm）` 或 `缺少 pywin32 / pdftoppm，已自动降级`；`LibreOffice：未检测到 soffice`；`HTML 近似渲染：可用`）以及当前自动选中的默认后端，配「重新检测」按钮（同时用于重置熔断器）。
  3. **偏好设置区**（即改即存，无「是否使用工作文件夹」开关）：
     - **清理模式**下拉框：`不删除 (off)` / `自动删除 (auto，默认)` / `总是删除 (on)`。
     - **预览后端偏好**下拉框：`自动择优 (auto，默认)` / `Word COM (word-com)` / `LibreOffice (libreoffice)` / `HTML 近似 (html)`。
     - **下载源**下拉框：`默认（官方镜像优先 + GitHub 兜底）` / `官方镜像 (d.officecli.ai)` / `GitHub Releases`（同时兼容配置文件中已存的合法企业内网自定义 `http(s)://` 镜像根地址；纯离线内网可直接通过 `officecliPath` 指定本地二进制）。

### 9.2 斜杠命令、独立 CLI 与配置存储对照

- **DSH 对话斜杠命令 `/officecli`**：
  - `/officecli` 或 `/officecli 状态`：输出运行时版本与三级预览后端探测详情。
  - `/officecli 安装 [版本]`、`/officecli 检查更新`、`/officecli 更新 [版本]`、`/officecli 回退 <版本>`：与配置卡片共用同一个 `Installer` 去重实例。
  - `/officecli 检测预览`：重新探测本机 Word COM / LibreOffice / `pdftoppm` 并清除熔断状态。
- **外部客户端终端命令 `dsh-officecli runtime ...`**：提供与 `/officecli` 完全等价的子命令（`status` / `install` / `check` / `update` / `rollback` / `probe`），方便外部 MCP 用户一行命令装好私有 `officecli` 二进制。
- **配置项存储分工**：
  - 持久化在 `<dataHome>/officecli/settings.json`：`runtimeVersion`、`cleanupMode`、`previewBackend`、`binarySource`（空串 `""` 表示默认「官方镜像优先 + GitHub 兜底」，也可存预设源或合法 `http(s)://` 自定义镜像根 URL；并向宿主 `settingsEntryScope` 尽力同步）。
  - 仅在宿主 `Config`（volatile）或环境变量/MCP 启动参数中只读提供、不写入 `settings.json` 的本机可执行路径覆盖项：`officecliPath`（`--officecli-bin` / `OFFICECLI_BIN`）、`pythonPath`（`--python-bin` / `OFFICECLI_PYTHON`）、`pdftoppmPath`（`--pdftoppm-bin` / `OFFICECLI_PDFTOPPM`）、`sofficePath`（`--soffice-bin` / `OFFICECLI_SOFFICE`）。

---

## 10. 分阶段实施路线与验收标准

建议编码 Agent 按以下 5 个阶段循序推进，每阶段严格执行 TDD（先写失败单测再写最小实现）并保持独立可验证提交：

| 阶段 | 交付范围 | 核心验证点 |
| --- | --- | --- |
| **阶段 1：核心脚手架、纯 HTTP 运行时管理与无驻留 CLI 驱动** | `package.json`（单包双入口 + 可选 DSH peerDeps）、`tsconfig.json`、零 `node`/`npm` 依赖的原生二进制下载安装器（重定向版本解析、跨源跟随与代理支持、`SHA256SUMS` + 魔数硬校验、原子落盘与 `--version` 冒烟）、`StatelessCliExecutor`（环境变量隔离、退出码 `0/1/2` 与警告信封解析、`batch --input`）、路径身份校验。 | 版本号防穿越、哈希不匹配/缺清单硬拒绝与 `.part` 清理单测；Linux glibc/musl 资产映射单测；退出码 `2` 警告提取单测；未安装运行时给出清晰指引且零惰性联网。 |
| **阶段 2：强制工作目录、双层备份、另存与回收站替换** | 只读临时副本 vs 编辑强制同级工作目录、台账、自动 `last-good` 回滚快照、`checkpoint`（创建/列表/恢复）、`deliver`（`COPYFILE_EXCL` + `realpath` 边界）、Windows 回收站替换事务与崩溃恢复、三道闸门清理、`officecli_exec` 参数安全白名单。 | 只读打开不产生同级目录且源文件哈希不变；写失败自动从 `last-good` 恢复；同名交付自动编号不覆盖；替换中断各阶段确定性恢复；越权参数（`-o`/`--save`/`merge`/`open`）全部被拦截。 |
| **阶段 3：`.docx` 混排读取与 OMML/LaTeX 双态公式引擎** | 部件 XML 提取、逻辑路径与字面 XPath 映射（跳过纯 `oMathPara` 包装段落）、混排段落 `segments` 保序输出、可插拔 `FormulaConverter` 接口与首版 `OfficeCliFormulaConverter`（预留二期 `texmath-batch`）、单次 Batch 往返 + 6 条轻量 DOM 规范化比对判定器、字体包装消解与自定义字体保护、LaTeX/OMML 双态增改与基线 `<w:rPr>` 注入、有损覆盖门禁。 | 多段行内公式+红字+黄底纹混排段落顺序与属性 100% 还原；常规公式经规范化往返判无损输出 LaTeX；`m:sPre`/`m:phant`/`\int f(x)dx` 截断/非默认字体公式经往返比对判有损输出 OMML + `latexPreview`；用 LaTeX 改有损公式默认被拒，`omml` 修改与 `allowLossyOverwrite: true` 均通过 `officecli validate`。 |
| **阶段 4：多后端多页预览引擎与缓存** | 后端探测器（Word COM / LibreOffice / HTML）、`scripts/docx_preview.py`（`DispatchEx` 静默隔离 + 专属 PID 超时清理）、熔断降级、PDF+PNG 二级缓存、`pages` / `grid` / `range` 三模式。 | 缓存命中跳过重复导出；模拟 Word COM 超时/报错能精准清理自身 PID 并静默降级至下一后端且零弹窗；多页离散/连续页码输出顺序与页数上限提示正确。 |
| **阶段 5：DSH 插件适配层、配置卡片与独立 MCP 入口** | DSH 工具注册（`AttachmentStore` 图片投影与纯文本模型降级、`tools/pre-execute` 替换审批）、`/officecli` 命令、HTTP 控制路由、`client.js` 配置卡片、独立 `dsh-officecli mcp` stdio 服务与 `runtime` CLI、`README.md`。 | DSH 真机/模拟宿主下多页预览返回合法 `ImageAttachmentRef`；MCP 客户端下返回 base64 `image/png` 且默认禁 `replace`；配置卡片与命令行状态/安装/回退/预览检测一致。 |

---

## 11. 留给编码实现者的自由度

在不违背上述契约与安全边界的前提下，以下工程细节由编码实现者自行择优决定：

1. **轻量 XML 解析库选型**：核心层用于解析 `.docx` 部件 XML 与校验/修补 OMML 片段的库，可在 `@xmldom/xmldom` 等成熟零原生依赖包中选择（遵循最少依赖原则，能用同一套 DOM 接口完成树遍历与序列化即可，无需引入庞大依赖）。
2. **独立 MCP 传输层实现方式**：`src/mcp/` 的 stdio JSON-RPC 服务端可直接编写百行级标准 MCP `initialize` / `tools/list` / `tools/call` 处理器（保持包体零额外运行时依赖，正如 `dsh-betteroffice` 的 `src/mcp.ts` 客户端做法），也可视需要使用官方轻量协议包，只要不耦合任何 DSH 宿主包即可。
3. **内部错误码细粒度命名与模块文件拆分**：在 `src/core/`、`src/dsh/`、`src/mcp/` 三层边界清晰的前提下，具体子文件划分按最小文件数与高可测性原则组织；测试运行统一兼容 Windows 沙箱环境（`node --test --experimental-test-isolation=none`）。
