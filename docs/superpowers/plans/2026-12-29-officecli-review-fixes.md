# 七批复审后续修复实施计划（第八至十批）

> **执行方式：** 使用 `superpowers:subagent-driven-development`。DeepSeek 子代理先写失败测试、再实施；主代理独立复验并在本地 `main` 提交。按 `- [ ]` 跟踪，每批由用户单独启动。

**目标：** 解决 `ae260fc` 独立复审的 8 项问题，优先避免恢复错误原件、并发进入替换事务和误删唯一新稿。

**架构：** 仍由 DSH 与 MCP 共用 `src/core`。恢复绑定已验字节，清理绑定实际待删对象，编辑按写前结构预测并回读，截图按单次调用隔离。仅增加一次路径检查或放宽校验都不能满足要求。

**技术栈：** Node.js `>=22.12.0`、TypeScript、`node:test`、现有 ZIP/XML 解析器；不新增依赖、公共工具、配置项或台账格式。

**依据：** [首版设计](../specs/2026-12-24-dsh-officecli-design.md) §5.3、§6、预览与工具约束；[前七批实施记录](2026-12-28-officecli-fixes.md) 第 2、4、6、7 批。下文编号均为**本次复审编号**，不是前七批的原始编号。

## 全局约束（Global Constraints）

- 时间线 `tree-8a5926106c98803f`。只启动用户点名的一批；每批一次本地提交，随后暂停，不推送、不发布。旧计划保留原验收记录，不重开历史任务。
- 每批开始核对 `git status -sb`、`git log -1 --oneline` 和 `node -v`，记录实际起点。只用隔离临时根、合成文档、假回收器和受控进程；不接触用户文件、真实配置、用户进程或真实回收站。
- 每个编号独立跑 RED → GREEN：测试导入编译产物，先 `npm run build`，再跑该批专项命令；先确认新增反例在旧实现上因指定断言失败，再改源码，重新构建并复跑。控制时序用屏障或替身，不用延时碰运气；全局替身在 `finally` 还原。编译失败、权限拒绝、跳过不算反例成立。
- 每批提交前，主代理检查完整差异、调用者和可精简处，独立重现关键场景；执行 `npm run check`、`npm run lint -- --deny-warnings`、`npm run fmt:check`、`git diff --check`。预期构建成功、测试零失败、零告警、格式通过、差异无空白错误。受限项先记录，获批后才可重跑；未通过不标完成。
- 将实际命令、通过数、未验证项写入对应验收段；只暂存本批文件与本计划，执行 `git diff --cached --check` 后提交。提交哈希与剩余风险写入时间线，问题项通过复验才完成，验收项提交后才完成。

## 重点复核（Review Focus）

1. 恢复第二次授权期间备份被改，或目标被后来者占用：不得写错、覆盖或清掉证据（#2）。
2. 空锁、半截锁、两个恢复者争用陈旧锁：至多一个进入事务，旧持有者不删新锁（#3）。
3. 验交付后改稿或原路径重新出现：不能递归删除后来者或唯一新稿（#1）。
4. 交付路径拒读、重定向或台账含空项：不越权探查、不误删、不永久卡在关闭中（#4、#5）。
5. 异名锚点、书签等价序列化与父环境指定临时目录：正常操作通过，错位、丢锚点和目录泄漏有反例（#6–#8）。

---

## 第八批｜替换恢复与锁归属

**范围：** `src/core/replace.ts:76–117,373–519`、`test/replace.test.mjs`。复用 `sha256Buffer`、`commitLockPath` 和既有三阶段日志。核对 `src/index.ts`、`src/mcp/server.ts`，不扩大恢复权限：DSH 无会话授权不自动恢复，独立 MCP 仍须启用替换且限启动工作目录。

**专项：** `npm run test:one -- test/replace.test.mjs test/dsh.test.mjs test/mcp.test.mjs`

### #2 P1｜只恢复核验过的字节 · `b8-2`

- [x] RED「恢复授权期间备份变更」：沿用三阶段夹具，目标缺失，第二次 `authorize` 将备份改为 `changed`。断言 `assert.equal(existsSync(sourcePath), false)`，日志仍在且报告冲突。旧版虽然报错，源路径却已出现错误内容。另测目标被抢先创建时原字节不变。
- [x] GREEN：保持 `recoverCommits(ctx: Context): Promise<string[]>` 和 `restoreBackupExclusive(backupPath: string, sourcePath: string, expectedHash: string): Promise<boolean>`。把备份内容校验移到恢复分支第二次授权和源父目录复核之后；确认事务内常规文件，读取一次 `Buffer`，与 `journal.sourceHash` 比较，只用该缓冲区以 `wx` 写入，落盘再核验。移除不再需要的前置备份读取；创建备份仍独占复制。
- [x] 复验 `prepared / recycled / published`：校验后切换备份路径不能改变写出字节；拒权、哈希不符、占用或写入失败均保留恢复证据，正常恢复才收尾。计入一份备份大小的内存成本。

### #3 P1｜初始化和接管期间保持互斥 · `b8-3`

- [x] RED「锁已创建但尚未写入身份」：在 `open('wx')` 成功后暂停首个持有者，启动第二次恢复。断言 `assert.equal(existsSync(lockPath), true)`、源仍缺失、报告锁占用。再测截断 JSON、缺失 token、存活 PID、两个竞争者同时看到同一陈旧 PID。
- [x] GREEN：保持 `acquireLock(ctx: Context, sourcePath: string): Promise<LockHandle>`、`releaseLock(lock: LockHandle): Promise<void>`。直接替换与恢复共用同一协议；用同源短时独占守卫串行化读锁、陈旧接管、创建与释放，守卫占用时拒绝，不抢占守卫。仅完整身份且可确认 PID 已退出才允许接管；空、损坏、权限未知均返回 `source-locked`，绝不按超时猜测。仅释放自己取得且 token 匹配的锁。
- [x] 复验并发峰值 `assert.equal(maxOwners, 1)`；旧 token 释放不删新锁，正常完成无残留，异常遗留且无法确认归属时明确报告人工核查路径。用同一临时数据根的两个独立进程再核对一次，不以进程内队列替代跨进程互斥。

### 验收 · `b8-gate`

- 基线 `ae260fc`，Windows、Node.js 24.22.1。旧版在授权后写入变更的备份，陈旧锁竞争峰值为 2；初稿仍有释放时 `null` 身份抛错、不完整身份被删除和残锁无提示，返修后峰值为 1，释放异常通过 stderr 提示人工核查路径，不覆盖主事务结果。
- 主代理独立合成验证 19/19，含两个独立进程分别争用初始化中的锁和同一陈旧锁，以及三个日志阶段写出部分源文件后中断、重试。另验读备份期间重定向父目录：未写到链接外，日志保留。DSH 与 MCP 的恢复授权入口未变。
- 边界：独占创建不等于原子写完，写入中断可留下部分文件，后续报告冲突、保留备份与日志，不按路径盲删。异常残留的守卫或身份不明的锁需人工核查。最后一次父目录复核与文件创建不是单个原子操作。未接触真实回收站、用户文档或配置，未实测非 Windows 平台。

- [x] 主代理复跑上述专项 55/55。`npm run check` 沙箱内 242/248（子进程管道、目录联接和打包受限），获批在沙箱外复跑最终版 248/248，无跳过。`npm run lint -- --deny-warnings` 零告警零错误，`npm run fmt:check` 76 个文件和 `git diff --check` 通过。仅本地提交 `fix: 绑定恢复备份字节并保护替换锁归属`，随后暂停。

## 第九批｜草稿清理与台账容错

**范围：** `src/core/cleanup.ts:40–202,205–379`、`src/core/ledger.ts:63–91`、`src/core/tasks.ts:401–447,465–470`；`test/cleanup.test.mjs`、`test/tasks.test.mjs`。沿用 `closeTask(ctx: Context, t: Task, options?: CloseOptions): Promise<CloseResult>`。先修台账入口，再修交付证据，最后绑定删除对象，避免三项重复改同一闸门。

**专项：** `npm run test:one -- test/cleanup.test.mjs test/tasks.test.mjs test/deliver.test.mjs test/mutation.test.mjs`

### #5 P2｜畸形台账与关闭异常分开处理 · `b9-5`

- [x] RED「台账数组含非法元素」：分别写入 `deliveries: [null]`、`checkpoints: [null]`、错误类型的路径、哈希和版本；断言 `readLedger` 报 `ledger-invalid`，正常关闭返回 `retained: true`、目录在、任务已注销。另注入一次未预期的关闭异常，断言 `assert.equal(t.closing, false)`，消除故障后可重试。
- [x] GREEN：在 `readLedger(workspaceDir: string): Promise<Ledger>` 校验每个元素的对象形状、绝对路径、64 位十六进制 SHA-256、非负安全整数大小及检查点正整数版本。无效台账由第一道闸门保留，不静默过滤。`close` 只在异常未完成时解除 `closing`；正常保留也是关闭成功，不能复活已注销任务。
- [x] 复验合法旧台账及空数组可读，`refreshLedger` 不接受脏数据；异常重试、会话关闭、排空已排队操作与拒绝新操作均保持原语义。

### #4 P2｜交付证据先授权后读取 · `b9-4`

- [x] RED「交付件拒读」：仅允许工作区写入，拒绝候选交付件读取；记录该路径的文件系统访问，断言 `assert.deepEqual(probes, [])`、`assert.equal(result.retained, true)`。另测授权回调内切换父目录联接、第一条拒绝而第二条合法。
- [x] GREEN：`gate2` 先做纯路径与哈希筛选，再 `await ctx.authorize(absDelivery, 'read')`，之后才检查常规文件、真实路径与内容。拒绝、重定向、工作区内或内容不符的候选不能作证；继续检查其他候选。无证据则保留。显式 `discard: true` 不探查外部交付件，仍受其他闸门限制。
- [x] 复验拒绝候选零探查、重定向目标零内容读取；合法第二份交付可独立通过，全部失败时 `on` 也保留。

### #1 P1｜把交付证据绑定到待删草稿 · `b9-1`

- [x] RED「验交付后改稿」：使用 `setup('auto')`、`setup('on')`，交付 `draft-1`，在第三道闸门首次枚举工作目录时把草稿改成 `draft-2`。断言 `assert.equal(result.retained, true)`、`assert.equal(await readFile(t.workFile, 'utf8'), 'draft-2')`，交付仍是旧稿。再覆盖最终清理前原路径重建和隔离失败。
- [x] GREEN：第二道闸门传递已验草稿哈希和交付路径，显式放弃与已交付分支分开。第三道闸门后先比对草稿，已变则原地保留。未变时对同卷隔离路径单独申请写授权并核实父目录，独占创建隔离目录，原子移入待删工作目录；在隔离对象上复核目录身份、台账原路径映射、文件清单、草稿及重新授权的交付证据。禁止再对旧路径递归删除，不能只在原路径多算一次哈希。
- [x] 复验变化或检查失败时不删：可安全无覆盖还原才还原，否则报告实际保留路径，核对该路径能读出新稿；原路径后来者保持不变。隔离前已能识别的改稿直接原地保留。验证 `off`、`auto + keepWorkspace`、`on`、`discard`、未知文件、链接与正常清理；单列已打开写句柄的实测边界，不能把改名说成冻结内容，无法证明安全则保留。

### 验收 · `b9-gate`

- 基线 `a42121c`，Windows、Node.js 24.22.1。旧版会接受台账空项、关闭异常后卡在 `closing`、在未获授权时读取交付件，并在 `auto` 和 `on` 下误删验交付后写入的新稿。新实现从创建时记录工作目录身份，关闭时只对隔离后的对象发起递归清理；若原件被外部移走且无法定位，返回 `workspaceDir: null` 和最后已知位置，不把同名副本当成原件。
- 写句柄边界：本机在隔离前打开草稿写句柄，目录改名报 `EPERM`，草稿留在原位。隔离后持句柄改稿、最后一次读流关闭时等长写入且保持句柄，均从报告的位置读到 `draft-2`，交付仍为 `draft-1`。异步哈希结束后同步复核目录身份与草稿元数据，未同步读取整份文档。改名不冻结内容，复核与递归删除也不是原子操作；时间戳精度及最后检查后的并发写入仍是限制。未实测非 Windows 平台，未操作真实用户文档、配置、进程或回收站。

- 第四轮把隔离路径的授权结果与异常值分开，避免无理由的拒绝被当成成功。独立合成验证 57/57（48 个清理场景、1 个持句柄变体、8 种授权拒绝值），核对保留路径、实际字节、文件系统访问顺序和任务注销；8 种拒绝值从 1/8 改为 8/8，均未探查或创建被拒路径。
- [x] 主代理执行 `npm run build` 和上述专项 51/51。`npm run check` 沙箱内 274/279（四项子进程 `spawn EPERM` 和打包清单测试），原命令获批在沙箱外复跑 279/279，无跳过。`npm run lint -- --deny-warnings` 零告警零错误，`npm run fmt:check` 76 个文件、`git diff --check` 通过。仅本地提交 `fix: 保护清理时的新稿并校验交付权限与台账`，随后暂停。

## 第十批｜编辑校验与预览隔离

**范围：** `src/core/edit.ts:78–145,163–282,352–363`、`src/core/docx/index.ts:449–503,1241–1345`、`src/core/cli.ts:213–250`；`test/edit.test.mjs`、`test/cli.test.mjs`，必要时扩展 `test/fixtures/editor.mjs`。`src/core/docx/compare.ts:166–181` 仅作语义对照。

**专项：** `npm run test:one -- test/edit.test.mjs test/docx-index.test.mjs test/formula-write.test.mjs test/compare.test.mjs test/policy.test.mjs test/cli.test.mjs test/renderers.test.mjs`

### #6 P2｜按真实同级顺序预测异名插入 · `b10-6`

- [x] RED「末尾分节属性前插普通段」：在 `/document` 的 `/w:document/w:body/w:sectPr[1]` 前插入 `w:p`，断言 `assert.equal(res.exitCode, 0)`，已有公式 XPath 和 OMML 不变。旧版误报 `write-unverified`。再测居中异名锚点前插、后插和异名替换，仅位于插入点之后的同名兄弟位移。
- [x] GREEN：写前在 `indexDocx` 已解析的目标部件 DOM 中定位父节点和唯一锚点，不用逻辑段号或写后结果倒推。为 `predictRawSetXpath` 提供插入节点在该父节点下的同名序号（插入点前同名元素数加一）；替换分别处理移除和插入。保持 `exec` 对外接口及现有 XML 安全限制，不给每个公式重新解包。
- [x] 复验错误重定向及锚点不唯一仍拒绝，发生写入则草稿哈希回滚；核对部件、顺序、位置及完整 OMML，不降级成仅比较集合。普通文字错位但不影响任何公式不在本项承诺内。

### #7 P2｜写回校验不能忽略书签 · `b10-7`

- [x] RED「写回丢失书签」：让替身对含空书签的显式 OMML 写入返回成功但删除、改名、改 ID 或移动起止锚点；断言 `await assert.rejects(write, { code: 'write-unverified' })`，回滚后哈希等于写前值。仅确认通用比较器会忽略书签，不宣称真实 OfficeCLI 已发生丢失。
- [x] GREEN：`sameOmmlTree(expected: string, actual: string): boolean` 的写后保留校验除数学语义外，按命名空间 URI 与本地名、属性键值、父节点及相对顺序核对书签。保留相同文本快路径；区分 `present` 与删除检查，不能让仅去书签的残留公式冒充删除成功。不要改变 `compareFormula` 的 LaTeX 往返规则。
- [x] 复验命名空间前缀或属性顺序变化仍通过；结构化添加、修改、删除、批量回滚以及已有 LaTeX 覆盖限制不回退。

### #8 P3｜HTML 截图覆盖 TMPDIR · `b10-8`

- [x] RED「截图忽略父进程临时目录」：让父环境 `TMPDIR` 指向受控哨兵目录，捕获假进程环境，断言 `assert.equal(env.TMPDIR, env.TEMP)`、`assert.equal(env.TMP, env.TEMP)`，用实际捕获值核查派生文件位置。旧版仅覆盖后两项。
- [x] GREEN：在 `spawnCapture` 为 HTML 截图创建 `shotTemp` 时，子进程 `TMPDIR` 与规范化后的 `TEMP`、`TMP` 一致；不修改父环境、不改变普通命令行为，复用现有退出与清理逻辑。
- [x] 复验成功、失败和取消后的目录归属，哨兵及其他调用的文件不变。替身只能证明传参和清理，不代表非 Windows 原生截图已实测。

### 总审查追加：清理前完整核验 · `b10-bound`

用户选定单文件 16 MiB 限额，适用于编辑工作区清理，不限制文档打开与交付。范围为 `src/core/cleanup.ts`、必要时 `src/core/ledger.ts`、`test/cleanup.test.mjs` 与使用说明。

- [x] RED：固定最终元数据，交付件仅改中段一个字节、草稿读流关闭后等长改写、台账同长度失效均须保留；覆盖父目录重定向、恰好 16 MiB 及超出一字节。
- [x] GREEN：保留隔离与授权顺序。最后异步读取后，同步核对真实路径、目录清单与文件身份；草稿和交付件完整内容均须匹配已验草稿哈希，台账对应实际解析的字节。任一文件超限或无法确认内容时，保留并说明原因和位置。显式放弃仍不读取交付件。
- [x] 复验两档清理、替换后关闭、拒权、持句柄及正常交付。记录慢盘阻塞与非原子删除限制。

### 限额复审补充 · `b10-last`

- [x] 首份过期交付件超过上限时，不读取该件，继续检查下一份；全部无效则保留并说明超限。隔离后仍只接受选定证据。
- [x] 最终读取句柄关闭失败时，返回保留结果和实际路径，不重复关闭。对照普通 Windows 与沙箱创建的目录联接，在读取内容前用原生接口核对最终路径。

**编辑和预览复验：** 七文件专项 94/94，独立合成验证 35/35、7/7、3/3。两版原生 OfficeCLI（1.0.166、1.0.167）各通过插段、修改和添加书签公式。真实运行时未观察到书签丢失，破坏性写回由替身模拟。未改 LaTeX 比较规则，不保证识别不影响公式的普通文字错位。

### 验收与总审查 · `b10-gate`

- [x] 主代理复跑专项及全局检查，另跑 `python -m unittest discover -s test -p test_word_preview.py`。在有隔离运行时的环境按[验收记录](../../acceptance.md)复跑 `npm run smoke:stdio`、`npm run smoke:office`；记录实际版本、后端与跳过原因，不安装或切换用户运行时。
- [x] 用 `git diff ae260fc` 覆盖前两批提交和本批待提交差异，独立总审查逐项对照 8 个反例、正常路径与剩余风险。记录证据后本地提交 `fix: 修正异名锚点位移与书签校验并隔离截图临时目录`。
- [x] 用 `git log --reverse --oneline ae260fc..HEAD` 与 `git status -sb` 核对提交和工作树。回报每批提交、测试结果、未验证平台和需人工处理的残留风险；时间线结案，不启动二期。

**验收记录（2026-12-30，Windows x64，Node 24.22.1）：**

- `npm run check` 沙箱内 351/356，四项进程启动及一项打包受限，获准外跑同命令 356/356、零跳过；`npm run lint -- --deny-warnings` 零错误和告警，`npm run fmt:check` 76 文件通过。
- `python -m unittest discover -s test -p test_word_preview.py` 替身 26/26。`npm run smoke:stdio` 使用本地构建入口而非已安装包，10 个工具、HTML 两页、默认拒绝替换、正常退出。`npm run smoke:office` 在 1.0.166 与 1.0.167 分别通过 DOCX、PPTX、XLSX 编辑、交付、回读和关闭；原件哈希未变。
- 独立清理验证：交付失效与台账变化 14/14，替换后关闭与嵌套目录 14/14，历史 48/48 和 9/9，中段等长改写 8/8，大小边界 14/14。过期候选、关闭失败、目录联接在沙箱与普通 Windows 各 10/10。总审查及增量复审无剩余阻断。
- 未实测非 Windows、Word COM、LibreOffice 或真实回收站。最终同步核对最多读取三份各 16 MiB 的内容，慢盘可能阻塞宿主，核验与删除并非原子操作。异常残锁、部分恢复、目录身份不明或超限保留均需人工确认。超大检查点版本的安全整数限制未纳入本次修复。
