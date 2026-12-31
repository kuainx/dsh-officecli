# dsh-officecli 分步实施计划（Implementation Plan）

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 交付一个可独立安装的 `dsh-officecli` 包，让 DSH 与标准 MCP 客户端安全读写已有 Office 文档，准确定位 DOCX 公式、保护不可逆内容并按页返回图片。

**Architecture:** DSH 进程内调用共享核心；独立命令提供 stdio MCP 与运行时运维入口，二者不互相启动。核心持有任务、权限检查、文件事务、OfficeCLI 执行、公式转换及预览；适配层只处理宿主生命周期、审批、附件和配置。五个首版阶段各自可测试，最后独立列出不阻塞首发的二期。

**Tech Stack:** Node.js `>=22.12.0`、TypeScript 5.9 / ESM、`node:test`、OfficeCLI 原生程序、轻量 ZIP/XML 解析、DSH Cordis、MCP stdio；可选 Python + pywin32、LibreOffice、Poppler。二期才引入 Haskell/Cabal 构建。

**Spec:** [技术设计（执行前与本计划一起阅读）](../specs/2026-12-24-dsh-officecli-design.md)；[OfficeCLI 1.0.166 实测报告](../../reference/officecli-report.md)。§ 号指设计稿；报告是版本样本，不是未来版本保证。

## Global Constraints（全局约束）

- 只处理已有 `.docx`、`.xlsx`、`.pptx`。首版深度增强仅 DOCX；不做独立编辑器、图库、任务侧栏、驻留进程或官方 OfficeCLI MCP 转发。
- 整包仍是 Node/ESM；**安装 OfficeCLI 运行时**不用外部 `node`/`npm`，不调用 JS 启动包装器。安装、检查更新和升级只由用户触发，不向 Agent 暴露运维工具。
- 核心不导入 `@deepseek-ai/*`、`@hyzyn/dsh-kit` 或 MCP 适配层。两个客户端共用 §8 的 10 个工具及校验规则，不 fork 两套业务。
- CLI 仅收参数数组，不用 shell。固定 `OFFICECLI_NO_AUTO_RESIDENT=1`、`OFFICECLI_SKIP_UPDATE=1`、`OFFICECLI_NO_AUTO_INSTALL=1`，Windows 的 `TEMP` / `TMP` 用可写原生绝对路径。
- 默认 `read` 使用私有临时副本；`edit` 必须在源文件同级独占创建工作目录。子进程不接收原件路径；未授权不替换、不永久删除、不覆盖同名文件。
- 原始 OMML 是事实来源。不能证明无损就展示 OMML + 有损预览和原因；不得以转换器不报错、视觉近似或数学标签名单代替往返检查。
- DOCX 预览 `word-com → libreoffice → html`，默认 `120 DPI`，范围 `72–200 DPI`，独立页每次最多 `8`。显式选定后端不得偷偷换图；OfficeCLI 截图只用 `--render html`。
- 只在测试自建目录和合成文档上做破坏性测试。不得自动操作用户原件、结束用户 Word 进程、升级用户环境或将本地文档上传到在线转换服务。

## Review Focus（最易漏的五类输入）

1. 已交付 v1 后又改了 v2，或外部交付被删改：关闭不得把唯一新稿删掉，即使 `cleanupMode=on`（T09）。
2. 同段有两条相同 LaTeX，前一操作插入段落改变序号：只改目标，无法唯一定位则整批回滚（T10、T14）。
3. 同名 XML 元素分属不同命名空间，或普通积分丢作用域：不能靠过度规范化放行（T12）。
4. 批处理中间出现 `--save=…`、外部图片或对含公式的父段落整段重写：不可绕过路径及公式保护（T06、T14）。
5. Word 卡在打开文档，用户同时启动另一实例：只处理已证明属于本次任务的进程，且显式请求不降级（T17、T18）。

---

## 交接与文件地图

当前仓库起点为 `a5aa73f`，只有 `README.md` 与 `LICENSE` 已跟踪。设计稿、报告和本计划可能尚未入 Git；换机器或创建工作树前检查三份材料是否随任务移交，缺失时从原工作区只读取用，不夹带提交。相邻的 `D:\Github\dsh-betteroffice` 只供参考：看 `src/paths.ts`、`workspace.ts`、`replace.ts`、`recovery.ts`、`routes.ts` 与 `client.js` 的行为；不依赖其 `.scratch`、安装器、MCP 连接器或 DOCX 拦截逻辑。

| 子计划 / 依赖 | 文件归属（均相对仓库根） | 独立验收产物 |
| --- | --- | --- |
| Ⅰ T01–T04 | 包配置；`src/core/{release,download,runtime,cli,paths}.ts` | 本地可定位/受管安装原生程序，可执行受控命令 |
| Ⅱ T05–T09 ← Ⅰ | `src/core/{tasks,requests,policy,mutation,checkpoint,deliver,replace,recycle,cleanup}.ts` | 三格式副本、备份、交付与故障恢复 |
| Ⅲ T10–T14 ← Ⅱ | `src/core/docx/{index,converter,compare,write}.ts`、`src/core/{read,edit}.ts` | 结构化读写、真实往返判定与写保护 |
| Ⅳ T15–T18 ← Ⅱ，裁剪依赖 T10 | `src/core/preview/{request,html,pdf,word,render}.ts`、`scripts/docx_preview.py` | 请求页 → 本地 PNG 和可核对的元数据 |
| Ⅴ T19–T23 ← Ⅰ–Ⅳ | `src/core/{tools,control}.ts`、`src/mcp/server.ts`、`src/bin/officecli-plugin.ts`、`src/index.ts`、`src/dsh/{tools,control}.ts`、`client.js`、`cordis.patch.yml`、`README.md` | 同一 tarball 的 DSH 与独立 MCP 入口 |
| 二期 B01–B02，首版验收后另启 | `tools/texmath-batch/`、`.github/workflows/texmath-batch.yml`、`src/core/docx/texmath.ts` | 可选原生批处理器；不改变首版工具参数 |

### 执行规则与测试约定

- 顺序执行 T01→T23。若拆给不同 Agent，先交付依赖，禁止并发改同一文件；每次移交附本任务提交、测试输出、未跑平台及下一任务编号。二期不计入首版完成率。
- 下面的 `C/`、`D/`、`P/` 分别是 `src/core/`、`src/core/docx/`、`src/core/preview/`，仅在文件清单里缩写。文件未列为修改即新建。加依赖的任务同步修改 `package.json` 和 `package-lock.json`。`test/*.test.mjs` 从 `../lib/src/…js` 导入编译结果，使用 `node:test` 和 `node:assert/strict`；测试说明中 `test('名称', …)` 后的断言是最小检查，局部变量由该步列出的夹具取得。
- 每步 RED 基于上一步已编译的绿色产物；从 T02 起，全新检出先 `npm ci`、`npm run build`。缺目标模块/导出或命名断言失败才是预期红灯，依赖缺失、路径错误、超时不是。各 GREEN 的 `npm run check` 需构建成功、目标测试实际执行且 `fail 0`；只在绿灯后重构。新增独立行为逐例重复红绿循环。
- 每个提交步骤先只暂存 **Files** 列出的本任务文件，执行 `git diff --cached --check` 和 `git diff --cached`，无无关变更才按所列消息提交。不要 `git add .`；无提交权限则保留 diff 和建议消息。计划作者不执行这些提交。
- 共用记号：T04 的 `C/cli.ts` 定义 `Json`（JSON 可序列化值）、`BatchItem`（CLI 的 `command` 对象）。T06 在 `C/requests.ts` 定义 §8 的工具输入类型：`Req<'read'>` 等按去掉 `officecli_` 的名字索引，`Operation` 按 §8.1 的 `op` 联合类型。其余输入输出类型由首次生产它的模块导出，工具层只组合；错误至少含 `code`、中文 `message`、可行动建议，批量错误带索引，严禁把原始进程环境写入日志。
- 不把宿主权限检查留到最终联调：T05 起每个合成会话均注入可拒绝的 `authorize(path:string,action:'read'|'write'|'replace'):Promise<void>`，按真实目标分别授权。单测默认隔离网络、子进程、时钟和用户目录，真机证据列入 T23。CI 运行独立测试时不依赖其他测试的进程环境或执行顺序。

## Ⅰ　原生运行时和执行器（§3–4）

### T01　从空仓库跑通第一个平台选择测试

**Files:** 新建 `.gitignore`、`package.json`、`package-lock.json`、`tsconfig.json`、`C/release.ts`；测试 `test/release.test.mjs`。

**Interfaces:** 输入 `process.platform`、`process.arch`、Linux libc 探测结果；输出 `assetFor(os:string, arch:string, libc?:'glibc'|'musl'):string`、`releaseTag(version:string):string`、`detectLibc():Promise<'glibc'|'musl'>`。

- [x] **RED** 建测试 `test('8 种资产与非法版本', …)`：`assert.equal(assetFor('linux','arm64','musl'),'officecli-linux-alpine-arm64')`、`assert.equal(releaseTag('1.0.166-test.1'),'v1.0.166')`、`assert.throws(()=>releaseTag('../1.0.166'))`；表驱动覆盖 8 种组合、未知架构及畸形后缀。
- [x] **看红** `node --test --experimental-test-isolation=none test/release.test.mjs` → 找不到 `lib/src/core/release.js`。
- [x] **GREEN** 建 `dsh-officecli` ESM 包，`engines.node >=22.12.0`，开发依赖 `typescript ~5.9.3`、`@types/node ^22`；锁版本。`NodeNext`、`ES2023`、`strict`、`noUncheckedIndexedAccess`、`declaration`，`rootDir=.`、`outDir=lib`、只编译 `src/**/*.ts`。忽略 `lib/`、`node_modules/`、本地测试产物。`build=tsc -p tsconfig.json`；`test:one=node --test --experimental-test-isolation=none`；`test=node --test --experimental-test-isolation=none "test/*.test.mjs"`；`check=npm run build && npm test`。入口由 T20–T22 接入，未接齐不发布。
- [x] **实现** 按 §4.1 映射 `officecli-{win,mac,linux,linux-alpine}-{x64,arm64}`，仅 Windows 加 `.exe`。先查 `glibcVersionRuntime`，无值再核 Alpine 标记/`ldd --version`，不能确认不猜。校验完整版本再取数字三段，拒绝路径字符。
- [x] **验绿** `npm install` 后 `npm run check` → 8 项映射匹配、非法输入全拒绝、`fail 0`；此处 npm 只用于开发构建。
- [x] **提交** `git commit -m "feat: 建立构建测试基线与运行时资产映射"`。

### T02　解析版本并安全取得下载流

**Files:** 新建 `C/download.ts`，修改 `C/release.ts`；测试 `test/download.test.mjs`。

**Interfaces:** 用 T01 `releaseTag(version:string):string`；产出 `latest(source:string):Promise<string>`、`download(source:string, version:string, asset:string, dir:string, signal:AbortSignal):Promise<Download>`。`Download` 含 `tempPath,source,asset,sha256,size`，文件尚未执行。

- [x] **RED** `test('固定版本不查 latest，截断或缺摘要不落盘', …)`：注入假 HTTP 响应，`assert.equal(latestHits,0)`、`await assert.rejects(badDownload,{code:'checksum-mismatch'})`、`assert.deepEqual(await readdir(dir),[])`；再测重复清单项、空清单、体积不足、假魔数、取消、循环跳转、跨域凭据清除、代理绕行。
- [x] **看红** `npm run test:one -- test/download.test.mjs` → 缺下载器。
- [x] **GREEN** 空源依次使用 `https://d.officecli.ai`、`https://github.com/iOfficeAI/OfficeCLI`；指定源只用该源。`HEAD` 不支持则 `GET`，单次探测 8 秒；从 `/releases/latest` 最终 `/releases/tag/vX.Y.Z` 提取版本。固定版本直接读 `/releases/download/vX.Y.Z/{SHA256SUMS,资产名}`。仅网络不可达才按默认顺序重试同版本，摘要不符直接停止。支持 301/302/303/307/308，最多 10 跳，拒绝 HTTPS 降级；优先宿主代理，否则用兼容 Node 22 的代理客户端（如 `undici` 7 的环境代理，显式补 `ALL_PROXY` 回退），落实 `HTTP_PROXY/HTTPS_PROXY/NO_PROXY`，不改全局代理。
- [x] **实现校验** 精确匹配唯一资产名和 64 位十六进制摘要，支持 `*文件名`；同目录 `wx` 创建 `.part.<pid>.<rand>`，流式 SHA256，至少 1 MiB，核对 MZ/ELF/Mach-O 与目标架构。异常只清本次临时文件。自定义源须由用户配置，不能让文档或工具改源；同源哈希不能证明发布者身份。
- [x] **验绿** `npm run check` → 所有断言通过，测试不访问公网。
- [x] **提交** `git commit -m "feat: 按版本直下并校验 OfficeCLI 资产"`。

### T03　安装、激活、回退和离线查找

**Files:** 新建 `C/runtime.ts`；测试 `test/runtime.test.mjs`。

**Interfaces:** 用 T01–02 的资产、版本与 `download`；输出 `createRuntime(home:string):Runtime`，`Runtime.install(version?:string):Promise<Binary>`、`check():Promise<string>`、`rollback(version:string):Promise<Binary>`、`resolve(entry:'dsh'|'mcp', explicit?:string):Promise<Binary>`、`status():Promise<RuntimeStatus>`、`configure(patch:Partial<Settings>):Promise<Settings>`。`Binary` 为 `{path,version,asset}`；`Settings` 四键取 §9.2，`RuntimeStatus` 含设置、已装列表、当前来源、下载进度和最近一次检查结果。

- [x] **RED** `test('新版本冒烟失败，旧版本仍可执行', …)`：假下载器和进程时钟返回版本不符/超时，`assert.equal((await rt.status()).settings.runtimeVersion,'1.0.166')`、`assert.equal(spawnOptions.timeout,5000)`；测同版并发、已有文件被改、无安装时零网络、DSH 不用 PATH、MCP 不启用 npm shim。
- [x] **看红** `npm run test:one -- test/runtime.test.mjs` → 缺 `createRuntime`。
- [x] **GREEN** `home` 即插件数据根：DSH 为 `<dshHome>/officecli`，独立端先找 `DSH_HOME/officecli`、已有 `~/.dsh/officecli`，否则 `~/.dsh-officecli`。`runtime/<version>/officecli(.exe)` 平行保存；并发去重且跨进程独占安装，Unix 先 `0755`，原子改名，带三项环境开关跑 `--version`，通过才按 §4.1 写 `manifest.json` 并原子更新 `settings.json`。失败不删曾验证版本；回退重核哈希、版本和平台。新任务选新版本，旧任务持有原 `Binary`。
- [x] **实现解析** 显式路径优先于已选版本，仅 MCP 允许 PATH 兜底；显式路径无效报错。只认原生文件，拒绝脚本及重定向；状态查询不检查远端。低于 `1.0.166` 提示升级。缺运行时给卡片、`/officecli 安装` 和 `dsh-officecli runtime install` 指引。
- [x] **验绿** `npm run check` → 并发一次下载，超时后旧版本及其清单不变。
- [x] **提交** `git commit -m "feat: 管理私有版本激活和离线回退"`。

### T04　隔离进程与文件身份

**Files:** 新建 `C/cli.ts`、`C/paths.ts`、`test/fixtures/cli.mjs`；测试 `test/cli.test.mjs`、`test/paths.test.mjs`。

**Interfaces:** 用 T03 `Binary`；输出 `resolveDocument(path:string,cwd:string):Promise<Source>`（`path,dir,name,format,size,sha256`）、`sha256File(path:string):Promise<string>`；`new StatelessCliExecutor(binary:Binary, temp:string)`，`runCommand(file:string,verb:string,args:string[],signal?:AbortSignal):Promise<CliResult>`、`runBatch(file:string,items:BatchItem[],signal?:AbortSignal):Promise<CliResult>`、`flushBeforeExternalRead():Promise<void>`、`disposeTask():Promise<void>`。`CliResult` 含 `exitCode,data,warnings,items`，警告保留 `code,message,index?`。

- [x] **RED** `test('警告不重放，失败只报一次', …)`：用注入的测试进程模拟退出 0/1/2、分块 UTF-8、损坏 JSON、信号退出；`assert.equal(result.exitCode,2)`、`assert.equal(calls,1)`、`assert.equal(result.warnings[0].index,1)`。`test('真实路径拒绝重定向', …)`：`await assert.rejects(resolveDocument(link,cwd),{code:'path-redirected'})`，覆盖 junction、目录、伪扩展、中文空格。
- [x] **看红** `npm run test:one -- test/cli.test.mjs test/paths.test.mjs` → 两模块缺失。
- [x] **GREEN** 使用 `stat/lstat/realpath` 核文件身份，Windows 规范化大小写；无路径权限即拒绝。执行器用 `spawn`、`shell:false`、`windowsHide:true`，并行排空输出、限制体积、超时/取消等待退出；结构化命令加 `--json`，`help` 等按实际输出处理。1、异常终止、错误信封均抛错；2 提取顶层/子项及 `UNSUPPORTED`，不自动重试。
- [x] **实现批处理** 写私有 UTF-8 `batch-<seq>.json`，运行 `batch <副本> --input <文件> --stop-on-error --json`，不传 `--best-effort`；逐项核对结果，最后清载荷。首版 flush/dispose 不启动驻留进程；注释写清未来 `save/close` 的放锁时机。
- [x] **验绿** `npm run check` → 40 KiB 中文参数未进 argv，三项开关生效，取消不留批文件；真实进程受沙箱限制时另记录未验证项，不降低产品隔离。
- [x] **提交** `git commit -m "feat: 校验文档身份并支持无驻留批处理"`。

## Ⅱ　任务、备份与交付（§5、§8）

### T05　按会话打开副本并串行访问

**Files:** 新建 `C/tasks.ts`、`test/fixtures/task.mjs`；测试 `test/tasks.test.mjs`。

**Interfaces:** 用 T03–04 `Binary,Source,StatelessCliExecutor`；输出 `createTasks():Tasks`，`open(ctx:Context,path:string,mode?:'read'|'edit'):Promise<Task>`、`list(sessionId:string):TaskView[]`、`use<T>(ctx:Context,id:string,write:boolean,fn:(task:Task)=>Promise<T>):Promise<T>`。`Context` 持有 `sessionId,cwd,entry,home,runtime,signal,authorize(path,action)`；`Task` 持有 `taskId,sessionId,mode,source,binary,cli,workFile,workspaceDir,internal,ledger`。`TaskView` 不暴露进程句柄或私有临时路径。

- [x] **RED** `test('同文件两会话不串稿', …)`：`assert.equal(ro.workspaceDir,null)`、`assert.notEqual(ro.workFile,rw.workFile)`、`await assert.rejects(tasks.use(other,rw.taskId,false,readBytes),{code:'task-not-found'})`。覆盖只读写拒绝、同秒重名、超长中文、父目录不可写和复制中源被改。
- [x] **看红** `npm run test:one -- test/tasks.test.mjs` → 缺注册表。
- [x] **GREEN** 先按调用会话授权并求当前 cwd，再校验文件，开副本前后核对 SHA256。`read` 用 `mkdtemp`；`edit` 用 `dsh-<含扩展原名>-<YYMMDD-HHmmss>-<8位十六进制ID>`，目录名最多 200 UTF-8 字节，仅截主体，按 §5.2 清非法字符，独占冲突换 ID。创建 `draft/`、`checkpoints/`、`.internal/` 和 `wx` 台账 `.officecli-task.json`，登记身份、源哈希、检查点、交付、受管产物。首个失败只回收本次新建项。
- [x] **验绿** `npm run check` → 每任务队列串行，不阻塞其他任务；源哈希不变，读模式不创建同级目录。
- [x] **提交** `git commit -m "feat: 隔离只读临时副本和编辑工作目录"`。

### T06　把 exec 和编辑操作收敛到同一权限入口

**Files:** 新建 `C/requests.ts`、`C/policy.ts`；测试 `test/policy.test.mjs`。

**Interfaces:** 用 T05 `Context,Task`；输出 `planExec(ctx:Context,t:Task,req:Req<'exec'>):Promise<Intent[]>`、`planEdit(ctx:Context,t:Task,ops:Operation[]):Promise<Intent[]>`。`Intent` 区分只读命令、已校验 DOM 写入、公式专用操作；读写标志由解析器推导，不信任调用者。

- [x] **RED** `test('批中藏写入也整批拒绝', …)`：`await assert.rejects(planExec(ctx,ro,hiddenWrite),{code:'tool-denied'})`、`assert.equal(spawns,0)`。穷举 §8 禁用动词和路径标志，含 `--save=x`、短选项、大小写、嵌套 batch、`src=../`、URL、NUL、重定向链接及用户自填文档参数。
- [x] **看红** `npm run test:one -- test/policy.test.mjs` → 缺策略模块。
- [x] **GREEN** 仅允许 §8 的只读/编辑动词，按动词重新组装合法字段、参数和 DOM 路径；`batchItems` 必须非空且逐项复用同一策略。`src` 仅准授权可读的本地媒体，验证真实路径后复制到受管暂存，再交给 CLI。拒绝隐式外部文件、进程控制、任意输出及可开启联网的选项。`raw-set` 仅受控部件、唯一目标和受检 XML，公式或其祖先交 T14 审核；不可证明安全则拒绝。内部预览与 batch 参数只能由核心生成。
- [x] **验绿** `npm run check` → 合法 `get/query` 可读，合法 `set` 仅编辑可用，非法项不执行任何命令。
- [x] **提交** `git commit -m "feat: 统一审核工具参数与批处理子项"`。

### T07　草稿写事务与检查点恢复

**Files:** 新建 `C/mutation.ts`、`C/checkpoint.ts`；测试 `test/mutation.test.mjs`、`test/checkpoint.test.mjs`。

**Interfaces:** 用 `Task.cli.runBatch`、`sha256File`；输出 `validateDraft(t:Task):Promise<string[]>`、`mutate<T>(t:Task,fn:()=>Promise<T>):Promise<T>`、`checkpoint(t:Task,req:Req<'checkpoint'>):Promise<Checkpoint[]>`，`Checkpoint` 含 `version,path,sha256,size,note?`。调用方持有 T05 队列，内部不重入。

- [x] **RED** `test('第二步失败整批回滚', …)`：模拟先改字节再抛错，`assert.equal(await sha256File(t.workFile),before)`；`test('恢复前保护当前稿', …)`：`assert.equal(restoredHash,v1.sha256)`、`assert.equal(backupHash,beforeRestore)`；再测旧检查点被篡改、磁盘满、取消和退出 2。
- [x] **看红** `npm run test:one -- test/mutation.test.mjs test/checkpoint.test.mjs` → 缺事务/检查点。
- [x] **GREEN** 写前校验草稿，记录既有诊断，把验证过的副本原子发布为 `.internal/last-good.<ext>`，备份失败不写。执行后重新打开校验，新增损坏、未知公式命令、未应用的必需属性、未定位的批失败均恢复并核哈希；纯提示保留警告。恢复失败锁住后续写并返回备份位置。按错误位置、部件和描述区别旧告警，不能只比条数。
- [x] **实现检查点** `create` 默认按 §5.2 独占递增 `-v<N>`，校验后原子更新台账；`list` 仅返回登记项；`restore` 按正整数 `version` 核路径与摘要，先建当前稿检查点再恢复。缓存随内容哈希切换，不复用旧路径索引。
- [x] **验绿** `npm run check` → 失败后草稿字节还原、未覆盖任何历史版本。
- [x] **提交** `git commit -m "feat: 写前快照与可验证检查点恢复"`。

### T08　安全另存和 Windows 原件替换

**Files:** 新建 `C/deliver.ts`、`C/replace.ts`、`C/recycle.ts`，修改 `C/tasks.ts`、`test/fixtures/task.mjs` 的可信审批上下文；测试 `test/deliver.test.mjs`、`test/replace.test.mjs`。

**Interfaces:** 用 T05 `Context,Task`、T07 `validateDraft`；输出 `deliver(ctx:Context,t:Task,req:Req<'deliver'>):Promise<Delivery>`、`replace(ctx:Context,t:Task,confirm:boolean):Promise<Delivery>`、`recoverCommits(ctx:Context):Promise<string[]>`、`recycle(path:string):Promise<void>`。`Delivery` 含 `path,size,sha256,validationWarnings`。`Context` 增加仅适配层可提供的 `approveReplace(t:Task):Promise<boolean>`。

- [x] **RED** `test('同名抢占不覆盖', …)`：`assert.equal(basename(out.path),'报告 (2).docx')`；测 `dir` 越界、`fileName` 含分隔符/设备名/异扩展、工作区内落盘、99 个重名。`test('回收后中断不覆盖后来者', …)`：`assert.equal(await sha256File(source),thirdPartyHash)`、`assert.ok(backupRetained)`；注入每个日志阶段中断、无审批、哈希变化、锁占用、无回收站。
- [x] **看红** `npm run test:one -- test/deliver.test.mjs test/replace.test.mjs` → 缺交付与恢复模块。
- [x] **GREEN** 交付只准源目录及其真实子目录，拒绝工作目录，校验草稿并 `COPYFILE_EXCL`，`EEXIST` 依次尝试 `(2)`…`(99)`；核哈希才记账。保留历史告警，不发布新增结构错误。
- [x] **实现替换** 仅 `win32` 本地可回收盘、`confirm === true` 且可信审批通过。锁真实路径，复查身份、权限和源/候选哈希；在 `home/commits/` 核验恢复副本，日志 `.tmp → fsync → rename`。按 §5.3 经环境变量传路径给回收适配器，事前无法保证可回收即拒绝；事后核回收站记录。候选独占发布、核哈希、更新基准并记交付。不得用永久删除回退。
- [x] **实现恢复** 启动在同一锁内核 `prepared/recycled/published` 与实际文件：原件仍在则不重复回收；路径缺失且备份可信、授权有效时独占还原；候选已在则核验收尾；未知占用、可疑日志、活跃锁或权限不足均保留证据并报告，不凭日志任意写路径。
- [x] **验绿** `npm run check` → 故障矩阵全部通过；真实回收另见 T23，不用模拟结果冒充。
- [x] **提交** `git commit -m "feat: 独占交付与可恢复的 Windows 原件替换"`。

### T09　关闭、保留与清理

**Files:** 新建 `C/cleanup.ts`，修改 `C/tasks.ts`；测试 `test/cleanup.test.mjs`。

**Interfaces:** 用 `Task.ledger`、`Delivery` 和 `Settings.cleanupMode`；产出 `Tasks.close(ctx:Context,id:string,options:{discard?:boolean;keepWorkspace?:boolean}):Promise<CloseResult>`、`Tasks.closeSession(ctx:Context):Promise<CloseResult[]>`，结果含 `retained,reason,workspaceDir`。

- [x] **RED** `test('旧交付不能授权删除新稿', …)`：先交付再改稿，`assert.equal((await closeOn()).retained,true)`；同样覆盖交付丢失、未知文件、污染台账、目录联接、清理失败、未交付断线；`assert.equal(autoKeep.retained,true)`、`assert.equal(onVerified.retained,false)`。
- [x] **看红** `npm run test:one -- test/cleanup.test.mjs` → 缺关闭行为。
- [x] **GREEN** 停收新操作、等待队列、释放 CLI，再按 §5.3 核创建身份、最新草稿对应的外部交付哈希或明确放弃、无未登记文件（包括内部暂存区）。不跟随链接，不对未核验树递归删。`off` 总保留，`auto` 尊重 `keepWorkspace`，`on` 仅忽略保留偏好。断线不得合成 `discard`；只读回收本任务私有目录。
- [x] **验绿** `npm run check` → 五类保留原因可见，会话清理不涉及其他会话。
- [x] **提交** `git commit -m "feat: 按最新交付和目录归属安全收尾"`。

## Ⅲ　DOCX 混排与公式（§6、§8.1）

### T10　按部件建立保序索引，分清两种路径

**Files:** 新建 `D/index.ts`、`test/fixtures/docx.mjs`、`test/fixtures/word-math.docx`；测试 `test/docx-index.test.mjs`。最后一份为自行用桌面 Word 保存、可公开且无个人元数据的回归样本，不提交用户原件。

**Interfaces:** 用 T05 `Task`；输出 `indexDocx(t:Task):Promise<DocIndex>`、`locate(index:DocIndex,path:string):Location`。`DocIndex` 含 `sha256,blocks,equations`；`Location` 含 `part,xpath,path,parent,mode?,align?,omml?,baseline?`。公式 `id` 用本次索引的部件和字面路径，不以公式文本为键。

- [x] **RED** `test('包装段落不占逻辑 p 序号', …)`：正文顺序为普通段、块公式、含两条相同公式的混排段。`assert.equal(locate(idx,'/body/p[2]/oMath[2]').xpath,'/w:document/w:body/w:p[3]/m:oMath[2]')`；再覆盖超链接、嵌套表格、复用页眉、页脚、脚注、尾注、不同命名空间前缀及多 `oMath` 的同一块。
- [x] **看红** `npm run test:one -- test/docx-index.test.mjs` → 缺 `indexDocx`。
- [x] **GREEN** 用 `yauzl` 按需读取包内部件、`@xmldom/xmldom` 严格解析；测试用 `yazl` 造最小 OOXML 夹具。拒绝重复/越界条目、外部关系解析、DTD 和实体声明，限制解压量与深度。不把整个 ZIP 解到磁盘。按关系和部件去重；对齐 §6.1 逻辑路径和 XML 字面 XPath，保留原始子树及继承命名空间。块与内部公式不重复计数；不能唯一对齐则可读原文、拒绝猜写。
- [x] **验绿** `npm run check` → 索引路径、计数、节点顺序一致；若缺真实 Word 夹具，记录阻塞而非把程序生成件当作真机样本。
- [x] **提交** `git commit -m "feat: 索引 DOCX 公式宿主与混排节点"`。

### T11　首版 OfficeCLI 批量双向转换

**Files:** 新建 `D/converter.ts`、`assets/empty.docx`、`test/fixtures/conversion.mjs`；测试 `test/converter.test.mjs`。空模板是无宏、无外链的最小合法文档，测试直接引用随包资产，禁止原地写模板。

**Interfaces:** 用 `DocIndex`、`Task.cli`；输出 `new OfficeCliFormulaConverter(t:Task)` 满足 `FormulaConverter`：`id:string`（含版本）、`ommlToLatexBatch(items:FormulaInput[]):Promise<Conversion[]>`、`latexToOmmlBatch(items:FormulaInput[]):Promise<Conversion[]>`。每项 `{id,mode,value}`，回包 `{id,value,warnings,error?}`。`roundTrip(t:Task,index:DocIndex,converter:FormulaConverter):Promise<Map<string,RoundTrip>>` 返回原文、预览、重建文和诊断。

- [x] **RED** `test('30 个公式一次重建，不按文本配对', …)`：重复文本、空结果和某项告警混排，`assert.equal(rebuildBatchCalls,1)`、`assert.equal(rows.get('eq-2').error,'unrecognized_latex_command')`；另测 100 项、批量告警无索引、结果缺项/乱序、取消、复读和更换转换器版本。
- [x] **看红** `npm run test:one -- test/converter.test.mjs` → 缺双向适配器。
- [x] **GREEN** `get` 子节点与 `query equation` 只取反解析 LaTeX，按 T10 路径核对；不能对齐时返回有原因的失败项。将非空 LaTeX 放到独占临时空模板，用一次 `batch --input` 逐项新增公式，读回 XML 核对数量、顺序和各项身份，不向重建器提供原 OMML。**一次指 LaTeX 重建批次，不是总进程数**。清理临时副本；逐项警告隔离，不能归因则整组未证无损，不移位配对、不缓存瞬时失败。
- [x] **实现缓存** 任务内按文档 SHA256、转换器标识与规则版本复用往返结果；无公式和仅需计数的大纲不触发重建。新草稿、恢复或更换后端不能误用旧结果。
- [x] **验绿** `npm run check` → 30/100 项各一批，命中缓存不重复转换；失败不触碰当前工作副本。
- [x] **提交** `git commit -m "feat: 使用 OfficeCLI 批量往返重建公式"`。

### T12　六条规范化规则和逐式无损判定

**Files:** 新建 `D/compare.ts`、`test/fixtures/omml.mjs`；测试 `test/compare.test.mjs`。

**Interfaces:** 用 `RoundTrip` 和 `Location`；输出 `compareFormula(original:Location,rt:RoundTrip):Verdict`，`Verdict={lossless:boolean,lossyReasons:string[]}`。只比较副本树，不把规范化结果写回原 XML。

- [x] **RED** `test('词法差异可合并，语义与样式边界不可合并', …)`：`assert.equal(check(prefixOnly).lossless,true)`、`assert.equal(check(wrongNamespace).lossless,false)`、`assert.match(check(shortIntegral).lossyReasons[0],/m:nary.*m:e/)`。六条规则各准备一对正、反例，含 `m:t` 内空格、带样式的 `m:ctrlPr`、书签、非默认字体、字号、`w:color`、自定义括号、复合函数参数及分子分母边界。
- [x] **看红** `npm run test:one -- test/compare.test.mjs` → 缺比对器。
- [x] **GREEN** 按 §6.2 对两侧对称处理：① 先核命名空间 URI，再比 LocalName、无序属性和有序子节点，仅消除排版空白；② 只消解确认无语义的编辑痕迹和空包装；③ 只折叠可重建的默认 Cambria Math、语言和基线字号；④ 仅对确定的布尔类型和已证实默认值折叠；⑤ 仅对无额外属性、参数边界明确的等价正体函数归一；⑥ 仅同父、相邻、同样式纯文本 run 合并。不能证明等价时保留差异。保留 `m:oMathParaPr` 非对齐信息、修订、OLE、绘图和非空控制属性；书签即使不参与数学比较也必须能原位保留，否则阻止覆盖。
- [x] **验绿** `npm run check` → `m:sPre` 被压平、`m:phant` 可见化、`m:box` 丢失、积分主体移出 `m:e`、自定义字体丢失、空输出及转换告警均不能判无损；首差异定位到节点/属性，不按标签预判所有积分。按 §6.5 留源码注释。
- [x] **提交** `git commit -m "feat: 比对规范化 OMML 并报告首个有损差异"`。

### T13　面向 Agent 的五种阅读范围

**Files:** 新建 `C/read.ts`；测试 `test/read.test.mjs`。

**Interfaces:** 用 `indexDocx`、`roundTrip`、`compareFormula`、`Task.cli.runCommand`；输出 `read(t:Task,req:Req<'read'>):Promise<ReadResult>` 和 `overview(t:Task):Promise<Overview>`。`ReadResult` 按 `scope` 区分大纲、块列表、节点、公式列表和查询结果。

- [x] **RED** `test('若 x>0 且 y>0 则 x+y>0 保序', …)`：`assert.deepEqual(types,['text','equation','text','equation','text','equation','text'])`；`assert.equal(red.color,'#C00000')`、`assert.equal(yellow.fill,'#FFFF00')`、`assert.equal('omml' in simple,false)`、`assert.equal(lossy.omml,originalXml)`。覆盖分页末尾及 `limit=101`、`includeOmml`、`includeFormatting`、图片与批注锚点。
- [x] **看红** `npm run test:one -- test/read.test.mjs` → 缺 `read`。
- [x] **GREEN** 实现 §8.1：默认 `outline`；`content` 顶层块从 1 开始，默认 30、上限 100，返回 `totalBlocks,hasMore`；`node` 要求 `path`；`equations` 分页覆盖所有宿主；`query` 要求原生 `selector`。保序 `segments` 与 `annotatedPreview` 同源；命中段落/公式时一律按 §6.3 输出。无损默认 `latex`，有损返回 `omml,latexPreview,previewNote,lossyReasons`，预览缺失须明确原因，不虚构 LaTeX。
- [x] **验绿** `npm run check` → PPTX 按幻灯片分页，XLSX 的 `content` 引导 `node/query`，两者仅提供原生大纲、节点和查询，不误套 DOCX 公式语义。
- [x] **提交** `git commit -m "feat: 提供保序混排和可分页双态公式读取"`。

### T14　合并普通编辑、原始 OMML 和 LaTeX 写入

**Files:** 新建 `D/write.ts`、`C/edit.ts`，修改 `C/policy.ts`；测试 `test/edit.test.mjs`、`test/formula-write.test.mjs`。

**Interfaces:** 用 `planEdit/planExec`、`mutate`、`locate`、`FormulaConverter`、`compareFormula`；输出 `formulaItems(t:Task,index:DocIndex,ops:Operation[]):Promise<BatchItem[]>`、`edit(ctx:Context,t:Task,ops:Operation[]):Promise<CliResult>`、`exec(ctx:Context,t:Task,req:Req<'exec'>):Promise<CliResult>`。

- [x] **RED** `test('任何入口均不能静默覆盖有损公式', …)`：分别经 `set_equation`、`set.props.formula`、`exec batch`、父段落改写和 `raw-set` 尝试，`assert.equal(err.code,'lossy-overwrite')`、`assert.equal(await sha256File(t.workFile),before)`。测前插段后改第二个同文公式、锚点冲突、`&amp;`、错误命名空间、非法 XML、未识别 LaTeX、纯样式编辑和整批回滚。
- [x] **看红** `npm run test:one -- test/edit.test.mjs test/formula-write.test.mjs` → 缺写入器。
- [x] **GREEN** `add_equation` 必须二选一 `latex/omml`；`set_equation` 改内容时二选一，仅改样式或 mode 时直接改原树，空操作拒绝。`remove_equation` 精确删除。`before/after` 互斥且同父，支持 §8.1 的 mode、align、mathFont、fontSizePt。`lossless:false` 的 LaTeX 覆盖仅接受显式布尔 `allowLossyOverwrite:true`，拒绝时返回原 OMML 和原因；该标志不能放过转换错误。公式保护同样适用于通用 `add/set/remove/move/swap`、批项与受控 XML 写，不允许父节点隐式吞掉公式。
- [x] **落盘** LaTeX 先经当前转换器批量生成，按 §6.5 补回统一字体与字号并保留颜色；OMML 严格验根与命名空间、禁 DTD/外部引用。行内 `m:oMath`，块级 `m:oMathPara` 保留 `m:jc`；原位替换/锚点插入用精确部件 XPath，追加用 `add equation` 带必需 `formula` 占位及 `xml`，绝不用 `set xml`。注释说明只忽略默认包装、允许用户改字体。回读核对目标与未修改公式，不以 `validate` 单独判定保真。
- [x] **合批** 整批共用一个写前快照。无路径依赖的操作合并为一次 CLI batch；遇结构变化先在事务内更新索引、按原始身份重定位，无法证明唯一则拒绝并恢复，不能静默顺延到别的公式。`exec` 只读不进写事务，写入与 `edit` 同一流程。
- [x] **验绿** `npm run check` → 合法 OMML 修改、明确允许的有损替换、字体修改、三格式普通操作通过；旧告警与新损坏可区分，失败草稿哈希不变。
- [x] **提交** `git commit -m "feat: 批量编辑并保护公式作用域与字体"`。

## Ⅳ　多页预览（§7）

### T15　页码与后端选择

**Files:** 新建 `P/request.ts`；测试 `test/preview-request.test.mjs`。

**Interfaces:** 用 §8 `Req<'preview'>`；输出 `normalizePreview(req:Req<'preview'>):PreviewRequest`、`candidates(format:string,req:PreviewRequest,preference:Backend):Renderer[]`，`Renderer='word-com'|'libreoffice'|'html'`，`Backend=Renderer|'auto'`。

- [x] **RED** `test('保留请求顺序且拒绝超量展开', …)`：`assert.deepEqual(parse('3,1,3,5-6').pages,[3,1,5,6])`、`assert.equal(parse('1').dpi,120)`、`assert.throws(()=>parse('1-999999999'))`；测 0、倒序、空数组、8/9 页、DPI 71/72/200/201、`grid` 九页和 `range` 缺目标。
- [x] **看红** `npm run test:one -- test/preview-request.test.mjs` → 缺页码解析。
- [x] **GREEN** 缺省第 1 页，正整数数组或逗号/区间字符串，按首次出现去重；展开前限制数量，独立页超过 8 时明确分批建议，已知页数越界返回总数和错误页，不部分冒充成功。联系表另限单次 36 页并限制像素。`range` 仅 HTML。按 §7.1 分清自动偏好与强制后端；PPTX/XLSX 默认 HTML，可指定 LibreOffice，拒绝显式 Word。
- [x] **验绿** `npm run check` → 后端候选顺序和参数边界全匹配，显式后端最多一个候选。
- [x] **提交** `git commit -m "feat: 约束预览页码与渲染优先级"`。

### T16　HTML、LibreOffice 和 PDF 栅格化

**Files:** 新建 `P/html.ts`、`P/pdf.ts`、`test/fixtures/render.mjs`；测试 `test/renderers.test.mjs`。

**Interfaces:** 用 `Task`、`PreviewRequest`、`locate`；输出 `htmlShot(t:Task,req:PreviewRequest,out:string):Promise<void>`（每次一页或一个 range）、`librePdf(t:Task,out:string):Promise<void>`、`pageCount(pdf:string):Promise<number>`、`raster(pdf:string,page:number,dpi:number,out:string):Promise<void>`、`grid(images:PageImage[],out:string):Promise<void>`。`PageImage={page:number,path:string}`。

- [x] **RED** `test('页 1 与 3 生成两个 PNG', …)`：`assert.deepEqual(pageArgs,['1','3'])`、`assert.equal(renderArg,'html')`、`assert.notEqual(profileA,profileB)`；测 `@paraId`、表格、幻灯片形状、Excel 区域、空 PDF、伪 PNG 与页码标注。
- [x] **看红** `npm run test:one -- test/renderers.test.mjs` → 缺渲染器。
- [x] **GREEN** 只从受管快照渲染，HTML 每页独立 `--page N -o`，`range` 先将 paraId 按验证后的路径转序号。LibreOffice 按 §7.2 使用独占临时 profile 的文件 URI，带 `--headless --nologo --nofirststartwizard --norestore`，输出目录唯一；进程失败、超时、空产物都报错，清理只针对本次目录。
- [x] **实现 PDF 路径** 用 Poppler `pdfinfo` 取总页数、`pdftoppm -f N -l N -singlefile -png -r DPI` 出图，优先同目录再查 PATH；将 `pdfinfo` 作为显式探测项，缺失须报告或使用经过测试的 PDF 页数解析，不能正则猜。联系表用轻量 PNG 解码/编码（`pngjs` 及开发类型）逐页缩放合成，页码取原页号；不让 HTML 网格代替原生 PDF 网格。限制输出像素并核 PNG 头、尺寸。
- [x] **验绿** `npm run check` → 假进程断言参数与隔离；核对网格尺寸、页码与每格代表像素，HTML 无可靠总页数时返回 `null` 并注明原因。
- [x] **提交** `git commit -m "feat: 提供 HTML 截图与独立 PDF 栅格化"`。

### T17　隔离 Word COM 与超时回收

**Files:** 新建 `scripts/docx_preview.py`、`P/word.ts`；测试 `test/word.test.mjs`、`test/test_word_preview.py`。

**Interfaces:** 用 `Task`；输出 `wordPdf(t:Task,out:string,signal?:AbortSignal):Promise<void>`。脚本参数仅工作副本、独占输出、超时；标准输出一条结果 JSON，错误非零退出。

- [x] **RED** `test('超时绝不终止用户 Word', …)`：`assert.deepEqual(killed,[ownedPid])`；Python `test_unverified_pid_never_killed`：`kill.assert_not_called()`，测 PID 复用、未激活、Open/导出卡死、Close 抛错。模拟 COM 无需安装 Office。
- [x] **看红** 分别运行 `npm run test:one -- test/word.test.mjs`、`python -m unittest discover -s test -p test_word_preview.py` → 缺目标模块。
- [x] **GREEN** 由独立 Python 监护进程监督 COM worker，先验证可写 ASCII 临时路径和静默条件，再 `DispatchEx`，通过窗口句柄核对新 PID、创建时间和可执行身份，打开前回传所有权。按 §7.2 设隐藏、`DisplayAlerts=0`、`AutomationSecurity=3`、只读、不加最近列表、禁更新外部链接，`ExportAsFixedFormat(...,17)`；所有路径尝试 Close 不保存与 Quit。无可靠静默隔离或归属时禁用该后端，不把隐藏窗口等同于零弹窗保证。
- [x] **超时** 30 秒硬截止或取消时，监护者只收回已确认的自有实例；不能只杀 Python 后遗留 Word。无 PID 证明则报告清理风险，禁止按进程名批量结束。不要调用 PowerShell 导出或 OfficeCLI native。
- [x] **验绿** `npm run check` 与上述 Python 命令 → `fail 0`、`OK`；实机多实例检查另见 T23。
- [x] **提交** `git commit -m "feat: 隔离 Word 导出并限定超时回收范围"`。

### T18　渲染调度、二级缓存和熔断

**Files:** 新建 `P/render.ts`；测试 `test/preview.test.mjs`。

**Interfaces:** 用 T15–17 请求与渲染器；输出 `probe(reset:boolean):Promise<BackendStatus[]>`、`preview(t:Task,req:Req<'preview'>,preference:Backend):Promise<PreviewResult>`。结果含 `backend,fidelity,totalPages,renderedPages,degradedFrom?,reason?,images`；每图描述路径和对应页/范围，不面向客户端泄露路径。

- [x] **RED** `test('首两页再取第三页仅导 PDF 一次', …)`：`assert.equal(pdfExports,1)`、`assert.equal(rasterCalls,3)`；改草稿后计数增加。假时钟覆盖 `599999/600000` 毫秒、手动重检、显式 Word 错误、后端中途失败、相同请求并发、切换 DPI 和图集顺序。
- [x] **看红** `npm run test:one -- test/preview.test.mjs` → 缺 `preview`。
- [x] **GREEN** 先 flush 并取一致快照；探测可执行路径、Python/pywin32/Word、soffice、Poppler 及 HTML 实际截图条件。Word 异常冷却 10 分钟，`probe(true)` 重置；自动降级记录失败原因，显式不降级。同一响应不混不同分页引擎，失败整组重做。`native/libreoffice/approximate-html` 如实标注，HTML 不虚报物理 DPI。
- [x] **缓存** 任务内 PDF 键为文档 SHA256 + 实际后端及版本，PNG 再加 DPI、页号或 range，grid 再加有序页集。相同工作去重，仅原子发布完整产物；读取时校验存在性与文件身份，关闭按 T09 清理。
- [x] **验绿** `npm run check` → 复读命中，换版本无陈图，强制失败不混入 HTML。
- [x] **提交** `git commit -m "feat: 调度多页预览和按版本缓存"`。

## Ⅴ　两个入口与发布验收（§3、§8–10）

### T19　共用十个工具的校验和分发

**Files:** 新建 `C/tools.ts`、`C/control.ts`，修改 `C/requests.ts`；测试 `test/tools.test.mjs`、`test/control.test.mjs`。

**Interfaces:** 用 `Tasks`、`Runtime`、`overview/read/edit/exec/preview/checkpoint/deliver/replace/recoverCommits/probe`；输出 `createTools(tasks:Tasks):ToolSpec[]`，每项 `name,description,inputSchema,execute(ctx:Context,args:unknown):Promise<ToolResult>`；`ToolResult={data:Json,images?:ImageDescriptor[]}`，`ImageDescriptor` 由 T18 单图描述转成内存结果。`control(rt:Runtime,action:ControlAction):Promise<ControlResult>` 只给用户运维入口。

- [x] **RED** `test('两个入口只见这十个名字', …)`：`assert.deepEqual(names.sort(),['officecli_checkpoint','officecli_close','officecli_deliver','officecli_edit','officecli_exec','officecli_list','officecli_open','officecli_preview','officecli_read','officecli_replace'])`。逐工具喂 §8 正反例，含 `confirm:'true'`、伪造 `sessionId`、空数组、非法 `scope`、同时给 `latex` 和 `omml`；`assert.equal(cliCalls,0)`。`test('运维不是 Agent 工具', …)`：`assert.equal(names.includes('officecli_install'),false)`。
- [x] **看红** `npm run test:one -- test/tools.test.mjs test/control.test.mjs` → 缺共享定义。
- [x] **GREEN** 在 `C/requests.ts` 以 T06 的类型约束 §8 的 JSON Schema，拒绝额外字段、不做隐式转换，两端共享同一个校验器。`open` 返回任务 ID、格式、模式、工作目录、源哈希和概览；概览失败仅回收确认未变动的新副本。`list` 只列会话内任务与变更状态。其余请求走 `Tasks.use` 或 `close`；`exec` 先判权限再执行，禁止传入对外可伪造的审批对象。预览在任务队列内校验大小、读入图像字节，再释放文件；此时 `ImageDescriptor` 只含页/范围、尺寸与内存字节，路径不离开核心，原始字节不进 DSH 事件。
- [x] **实现控制面** `status/install/check/update/rollback/probe/settings` 共用运行时、配置和重检逻辑；`update` 未指定版本时比较数字段，避免自动降级。`settings` 只允许清理、预览偏好、下载源；显式路径按 §9.2 从宿主/启动参数读，不能由工具注入。状态不触发下载，返回中文诊断。
- [x] **验绿** `npm run check` → 十个工具全部调用过成功或预期拒绝路径，无第十一项后台管理工具。
- [x] **提交** `git commit -m "feat: 共用文档工具契约并隔离运维动作"`。

### T20　独立 MCP stdio 和运维 CLI

**Files:** 新建 `src/mcp/server.ts`、`src/bin/officecli-plugin.ts`，修改 `package.json`；测试 `test/mcp.test.mjs`、`test/bin.test.mjs`。

**Interfaces:** 用 T19 `ToolSpec[]` 和 `control`；输出 `serve(ctx:Context,tasks:Tasks):Promise<void>`、`main(argv:string[],env:NodeJS.ProcessEnv):Promise<number>`，`bin.dsh-officecli=lib/src/bin/officecli-plugin.js`。

- [x] **RED** `test('stdio 完成握手并返回两张 PNG', …)`：发 `initialize`、`notifications/initialized`、`tools/list`、`tools/call`，`assert.deepEqual(content.map(b=>b.type),['text','image','image'])`、`assert.deepEqual(Buffer.from(content[1].data,'base64'),png1)`、`assert.equal(replaceDenied.isError,true)`。测错误请求后仍能服务、EOF 关闭、stderr 不混入 stdout，及命令参数覆盖环境变量。
- [x] **看红** `npm run test:one -- test/mcp.test.mjs test/bin.test.mjs` → 缺入口。
- [x] **GREEN** 选官方 MCP SDK 的 stdio Server，使用低层 `tools/list` 与 `tools/call` 保留共享 Schema；UTF-8 标准输出仅协议，错误分协议错误和工具 `isError`。每连接独立会话，目录按启动 cwd 与客户端授权边界，启动先恢复，退出 `closeSession`。图片按页顺序用 RFC 4648 base64，`mimeType:'image/png'`。默认禁替换，仅进程显式 `--allow-replace` 或 `OFFICECLI_ALLOW_REPLACE=1` 加本次 `confirm:true` 才授权，仍经 T08。
- [x] **实现 CLI** 入口保留 Node shebang。`mcp` 与 `runtime status|install|check|update|rollback|probe` 分发，安装/更新版本可选、回退必填；支持 §9.2 四组路径参数及变量。独立入口不加载 Cordis、DSH 或客户端模块。
- [x] **验绿** `npm run check` 后 `node lib/src/bin/officecli-plugin.js runtime status` → 输出本机状态或缺失指引，不联网；握手测试含完整协议交互。
- [x] **提交** `git commit -m "feat: 提供独立 MCP 和运行时命令入口"`。

### T21　DSH 生命周期、附件和替换审批

**Files:** 新建 `src/index.ts`、`src/dsh/tools.ts`、`cordis.patch.yml`，修改 `package.json`；测试 `test/dsh.test.mjs`、`test/fixtures/host.mjs`。

**Interfaces:** 用 `createTools(tasks)`、`recoverCommits(ctx)`；输出 DSH `name='officecli'`、`Config`、`apply(ctx:Context,config:ConfigData):void`（此处 Context 为 Cordis 上下文，核心 Context 用别名 `CallContext`）、`registerTools(agent:AgentPort,specs:ToolSpec[]):()=>void`，`AgentPort` 是宿主注册、附件、会话与审批服务的最小视图。

- [x] **RED** `test('附件引用不落 base64', …)`：`assert.equal(blocks[1].attachment.attachmentId,'p1')`、`assert.ok(!JSON.stringify(event).includes(pngBase64))`；覆盖模型仅文本、存储拒绝、超出单张/总字节/数量限制、旧版仅 `saveImage`。`test('confirm 本身不是审批', …)`：`assert.equal(recycleCalls,0)`，覆盖拒绝、审批缺失、跨会话重放和批准后换稿。
- [x] **看红** `npm run test:one -- test/dsh.test.mjs` → 缺宿主适配。
- [x] **GREEN** 按实际目标 DSH 核对 `agent/created`、`agent/disposed`、`tools/pre-execute`、附件和权限接口；对照参考插件装配 Cordis patch，`main` 和 `exports['.']` 指向 `lib/src/index.js`，类型指向声明。`@deepseek-ai/cordis`、`@deepseek-ai/schemastery`、`@hyzyn/dsh-kit` 作为开发依赖和可选 peer；验证宿主能提供，不能提供时报告兼容缺口。每个 Agent 注册一次，取实时 cwd，最后一个会话使用者离开才回收；插件卸载释放监听器与任务。
- [x] **实现授权和图片** 替换必须经宿主 `ask` 并将批准绑定本次执行、源和候选哈希；不能证明已同意则拒绝。在 `execute` 检查 `inputModalities`、`maxImagesPerMessage/maxImageBytes/maxMessageImageBytes`；按宿主实际接口保存图片，`output.render` 同步返回文本及 `ImageAttachmentRef` 图片块。限制超出时明确要求分批或降 DPI，非视觉模型只给中文诊断和元数据，不能报告已看图。
- [x] **验绿** `npm run check` → 注册/销毁无重复；模拟审批同意一次只释放一次替换，附件顺序匹配请求。
- [x] **提交** `git commit -m "feat: 接入 DSH 工具审批和原生附件"`。

### T22　配置卡片与斜杠命令

**Files:** 新建 `src/dsh/control.ts`、`client.js`，修改 `src/index.ts`、`package.json`；测试 `test/card.test.mjs`。

**Interfaces:** 用 T19 `control(rt,action)`；输出 `registerControl(ctx:Context,rt:Runtime):()=>void`（Cordis）、`GET /api/officecli/status`、`POST /api/officecli/action` 与 `/officecli`。动作返回 `ok,text` 和更新后的状态或可纠正错误。

- [x] **RED** `test('卡片和命令共用运维状态', …)`：`assert.equal(slot.key,'dsh-officecli')`、`assert.equal(unauthorizedCalls,0)`、`assert.equal(installCount,1)`、`assert.equal(settings.binarySource,'')`。覆盖非法来源、路由卸载、禁写可执行路径、旧宿主无槽位、忙时重复点击和动态主题。
- [x] **看红** `npm run test:one -- test/card.test.mjs` → 缺控制路由/卡片。
- [x] **GREEN** 两条精确路由先 `admitRoute` 再验证方法、请求体、管理权限与动作；命令映射 `状态/安装/检查更新/更新/回退/检测预览`。配置持久化按 §9.2，`settingsEntryScope` 不可用仍可重启读回，避免并发覆盖。`client.js` 用 `window.__ModuleLoader__.load`，`plugins.bundle.config` 键为包名，`exports['./client']`、`dsh.client` 和 UI primitives 注入对齐 §9.1。
- [x] **实现卡片** 运行时/下载进度、三级预览依赖与重检、清理 `off/auto/on`、后端偏好、下载源三档并兼容已存自定义镜像。无 Node 门禁和工作目录开关。使用 DSH 色板、可聚焦按钮、字段标签、可读状态，轮询仅安装期间开启，卸载停止；无 UI 时命令可用。
- [x] **验绿** `npm run check` → 路由鉴权和重载测试通过；真机截图与交互在 T23 留证。
- [x] **提交** `git commit -m "feat: 管理 OfficeCLI 运行时与预览偏好"`。

### T23　打包验收与交接，不自动发布

**Files:** 新建 `test/package.test.mjs`、`test/integration/office.mjs`、`test/integration/stdio.mjs`、`docs/acceptance.md`；修改 `package.json`、`README.md:1`。

**Interfaces:** 输入 T20–22 的实际发布入口及 `assets/empty.docx`、`scripts/docx_preview.py`；产出 `npm run check`、`npm run smoke:office`、`npm run smoke:stdio` 和可重复的验收记录。冒烟脚本由环境指定测试二进制，未就绪要明确失败并列原因，不以空跑通过。

- [x] **RED** `test('发布清单包含所有运行资产且不含测试文档', …)`：用 `npm pack --dry-run --json --ignore-scripts` 的文件清单断言 `assert.ok(files.includes('scripts/docx_preview.py'))`、`assert.ok(files.includes('assets/empty.docx'))`、`assert.equal(files.some(p=>p.startsWith('test/')),false)`，同时核编译入口、声明、可执行 bin、`client.js`、patch 和无 DSH 硬依赖。测试在预先构建后运行，防止递归 prepack。
- [x] **看红** `npm run test:one -- test/package.test.mjs` → 未配置发布白名单或缺运行资源；若已齐全，用真实缺资产的隔离负例验证测试能报错。
- [x] **GREEN** `prepack` 只运行构建，锁定 `files`；补齐两条冒烟脚本和用户说明：DSH 安装、独立 stdio 配置、纯 HTTP 运行时安装/回退、离线路径、预览依赖、权限和数据可能随模型请求发送的提示。说明使用顺序 `open → read → edit → checkpoint → preview → deliver → close`，`replace` 是额外授权出口。
- [x] **洁净包** 在隔离检出执行 `npm ci`、`npm run check`、`npm pack --json`，临时消费目录 `npm install --omit=peer <本次生成的绝对tgz路径>` 后运行 `npm run smoke:stdio`（从项目根传入已安装 bin 路径 `DSH_OFFICECLI_TEST_BIN`）→ 无 DSH 依赖也能握手并列出 10 项；以实际工具调用核两页图和默认拒绝替换。
- [x] **真实文档** `npm run smoke:office` → 用 `OFFICECLI_BIN` 固定 1.0.166，另跑目标最新版；记录版本、库和平台。合成 DOCX/PPTX/XLSX，覆盖文字、表格、样式、批注、图片及原生表格/幻灯片读写；DOCX 至少 20 个真实 Word 公式，核对 OMML、无损判定和修改后回读。核原件哈希、`validate`、缓存与锁释放。输出两版本差异，不把旧版缺陷强定为未来版必然结果。
- [x] **真实渲染** Windows 上执行 `python -m unittest discover -s test -p test_word_preview.py`，再以合成 4 页样本请求 `1,3-4`、`grid`、`range`；实测 Word、LibreOffice 和 HTML，记录页号、后端、图片数、弹窗及残留进程。另用有权限的临时本地文件验证原件回收、恢复和拒绝；不支持的平台确认只准另存。（T23 实测：Word COM、HTML pages/grid、回收站替换/恢复/拒绝通过；LibreOffice 未安装与 HTML range 上游超时按「未验证」记录，详见 `docs/acceptance.md` §6）
- [ ] **真实 DSH** 在测试 profile 装同一包、重启或刷新目标宿主，验证卡片、命令、替换审批拒绝/允许、视觉与纯文本模型投递、两个会话互不可见。不能用另开的静态服务器替代 DSH。检查安装中断、回退与离线运行，完整跑一次无外部 node/npm 的桌面运行时安装。（T23 部分实测：2026-12-27 在真实 DSH Desktop 0.3.0-rc.5 的 `desktop` profile（链接本仓库、运行时 1.0.167）通过工具级三轮验收——10 项工具加载、`sample.docx` 只读/校验/清理、`formulas.docx` 24=21+3、编辑→检查点→交付、纯文本降级元数据（含第三轮 `four-pages.docx` taskId `ef6d18a8` 复核）、视觉实收 4 张页图、替换审批拒绝（原件字节/大小/mtime 不变）→允许（taskId `4d5a3efb`，返回哈希与磁盘一致、工作目录已清理）通过，详见 `docs/acceptance.md` §8.1；卡片、`/officecli` 命令、替换后复读与回收站入站、会话隔离、中断/离线与无外部 node/npm 桌面安装仍待实测，回传前不勾选）
- [x] **验收记录** `docs/acceptance.md` 每项列环境、命令、预期/实际、证据和状态。未具备 Word、平台或宿主权限的项标为「未验证」，不能宣称通过；未能证明安全替换或静默导出时对应能力保持禁用。运行 `git diff --check` → 无输出；整分支复核 §2 红线和下表后交用户决定合并、发布。
- [x] **提交** `git commit -m "test: 验收双入口发布包与真实文档工作流"`。

### 首版验收索引

| 设计要求 | 主要验证任务 | 必须看见的结果 |
| --- | --- | --- |
| §1–3 目标、隔离与分发 | T01、T19–T23 | 一个包，两种入口，核心不依赖宿主，无官方 MCP 中转 |
| §4 安装与执行 | T01–T04、T22–T23 | 缺清单拒绝、旧版可回退、打开文档不触发下载、退出 2 不重放 |
| §5 文件生命周期 | T05–T09、T21 | 原件不变或已授权且可恢复；关闭不丢新稿 |
| §6.1–6.5 公式 | T10–T14、T23 | 原位识别、往返实证、不可确认时返回原文并保护写入 |
| §7 预览 | T15–T18、T20–T21 | 页码有序、强制后端不冒充、原生附件与 MCP 图片均可见 |
| §8–9 工具和卡片 | T06、T13–T15、T19–T23 | 10 项契约一致，设置与命令共用状态、用户控制安装 |
| §10–11 阶段与技术边界 | 全部首版任务 | 五阶段各有测试与提交，真机证据独立于模拟测试 |

## 二期独立子计划（§6.6，首版交付后再启动）

**停止线：首版到 T23 结束。** 首版不下载或构建 texmath，不提供无效设置。以下任务仅在明确启动二期后执行；不先做 WASM，也不预设复杂公式一定更无损。

### B01　原生 texmath-batch 与构建矩阵

**Files:** 新建 `tools/texmath-batch/texmath-batch.cabal`、`tools/texmath-batch/app/Main.hs`、`tools/texmath-batch/test/Spec.hs`、`.github/workflows/texmath-batch.yml`。

**Interfaces:** 使用 T11 的 `FormulaInput` / `Conversion` 形状；`texmath-batch --version` 报桥接器及 texmath 版本，普通调用从 stdin 读 UTF-8 JSON 数组，逐项 `id,mode,value,direction`，`direction` 为 `omml-to-latex`、`latex-to-omml` 或 `round-trip`，最后一种另回 `rebuiltOmml`。stdout 只输出同序结果数组，stderr 不含用户正文。

- [ ] **RED** `testCase "bad item does not shift peers"`：`map resultId results @?= ["a","b","c"]`、`isFailure (results !! 1) @?= True`，覆盖中文、行内/独立公式和非法 XML。
- [ ] **看红** 在 `tools/texmath-batch` 运行 `cabal test` → 测试已注册但缺转换实现。
- [ ] **GREEN** 用 `Text.TeXMath` 的 `readTeX/readOMML/writeTeX/writeOMML` 和 `aeson`，逐项隔离失败。Actions 固定 GHC、Cabal 和依赖版本；为 `win-x64/mac-arm64/mac-x64/linux-x64` 分别构建、实机验证架构/动态依赖和 UTF-8 往返，Windows 用 `dumpbin /dependents`。成功产物统一生成 `SHA256SUMS`，经发布审批后再上传 Releases，不自动发布未经测试的平台。
- [ ] **验绿** `cabal test`、`cabal build exe:texmath-batch` → 全部测试通过，四平台各记录版本、体积、依赖与实际耗时；无法构建的平台标记不可用。
- [ ] **提交** `git commit -m "feat: 构建原生 texmath 批量转换器"`。

### B02　接入增强后端并比较实际覆盖率

**Files:** 新建 `D/texmath.ts`、`test/texmath.test.mjs`；修改 `D/converter.ts`、`C/download.ts`、`C/runtime.ts`、`C/control.ts`、`src/index.ts`、`src/bin/officecli-plugin.ts`、`src/dsh/control.ts`、`client.js`、`README.md`、`docs/acceptance.md`。

**Interfaces:** `new TexMathBatchConverter(binary:Binary)` 实现 T11 `FormulaConverter`；`selectConverter(t:Task,texmath?:Binary):FormulaConverter` 只在本次转换开始前选择后端，`roundTrip` 可复用 B01 的组合请求。

- [ ] **RED** `test('后端切换不复用旧判定', …)`：`assert.notEqual(cacheKeyA,cacheKeyB)`、`assert.equal(missing.id,office.id)`；模拟无包、哈希错误、错误 ID、半截响应、超时和原公式带复杂样式，`assert.equal(unverified.lossless,false)`。
- [ ] **看红** `npm run test:one -- test/texmath.test.mjs` → 缺增强后端。
- [ ] **GREEN** 复用 T02–03 下载、校验、回退与原子安装，但用 B01 的独立发布地址、资产清单和 `home/texmath/<version>/`；用户主动安装，支持 `texmathPath`、`OFFICECLI_TEXMATH_BIN`。未装或不支持架构时用内置转换，报告实际后端；转换中途失败不能混用两个引擎证明无损。按 T12–T14 比对和写入，已生成 OMML 不再交 `FormulaParser` 重解析。
- [ ] **验绿** `npm run check`，用 T23 同一批 Word 样本分别启用/禁用后端执行 `npm run smoke:office`，逐式比较 `m:sPre`、`m:phant`、长积分、矩阵、字体及修订；记录可证无损数、误放数、耗时和临时文件。误放必须为 0；覆盖率不足不得放宽无损标准。
- [ ] **提交** `git commit -m "feat: 按需启用 texmath 并保留安全回退"`。
