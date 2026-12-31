# OfficeCli / OfficeCli-mcp Agent 编辑能力边界测试

## 1. 测试对象

- **OfficeCli**：`@officecli/officecli@1.0.166`，Windows x64 原生 `officecli.exe`。
- **OfficeCli-mcp**：`officecli mcp` 启动的 MCP stdio 服务，只暴露一个通用工具 `officecli`，参数为 `command`（命令字符串或 argv 数组），与 CLI 使用同一二进制、同一解析与写回引擎。
- 测试范围：DOCX；两个通道按同一套步骤各执行一遍，最后用 `validate` 和包内 OOXML 交叉验证。
- 测试结果：CLI 52 次调用、MCP 51 次调用（另补测图片读取）；除下文“边界”项外全部成功，最终两个产物均 `Validation passed: no errors found.`。

## 2. 能力总览

| 功能 | 结论 | 关键读回/证据 |
| --- | --- | --- |
| 文字 | 支持增、读、改 | `set p[1] --prop text=...` 成功后原段落 `align=center / Calibri / 14pt / bold / #1F4E79` 均保留 |
| 文字格式 | 支持 | 段落与 run 级 bold、color、font、size、align 均可写可读 |
| 图片 | 支持插入、查询、读取、删除；缺文件报错清晰 | 读回 `width=2.0cm height=1.0cm alt=测试图片 relId=... wrap=inline`；包内存在 `media/image.png`、`<w:drawing>`、`<pic:pic>` |
| 公式（OMML） | 支持完整 CRUD，生成的是真正的 `m:oMath` / `m:oMathPara` | 见第 3 节；包内公式节点计数与 `query equation` 一致 |
| 表格 | 支持创建、读取、单元格修改、删除 | 3×3 表格读回 `cols=3 rows=3 style=medium2 width=80% align=center` 与四边/内框线；`<w:tblStyle w:val="medium2">` |
| 表格格式 | 支持表格级与单元格级 | 单元格读回 `fill=#D9E2F3 bold=true align=center valign=center`；包内存在 `D9E2F3` |
| 批注 | 支持增、查、改状态、删 | `author=测试者 initials=T anchoredTo=/body/p[...] done=true`；删除后 `query comment` 返回 0 条 |
| 自定义样式 | 支持新建、应用、读取 | `/styles/MyAccent` 读回 `basedOn=Normal Georgia 13pt bold #C00000`，应用段落的 `effective.size=13pt`；`styles.xml` 中存在对应 `w:style` |
| Word 主题（颜色/字体） | 支持写入与读取；主题名/方案名只读 | `set /document theme.color.accent1=#112233 theme.font.major.latin=Georgia theme.font.minor.latin=Verdana`；`get /` 回显新值，`theme1.xml` 验证为 `112233` / `Georgia` / `Verdana` |
| OOXML 合法性 | 通过 | CLI、MCP 产物 `validate` 均 0 错误 |

## 3. 公式（OMML）专项

### 3.1 CRUD 验证

| 操作 | 命令示例 | 结果 |
| --- | --- | --- |
| Create（块级） | `add file /body --type equation --prop mode=display --prop formula="\frac{a+b}{c} = \sqrt{d}"` | 成功，生成 `/body/oMathPara[1]`；`get` 返回 `text="\frac{a+b}{c} = \sqrt{d}"`、`format.mode=display` 和完整 `format.xml`（`m:f` + `m:rad`） |
| Create（行内） | `add file /body/p[2] --type equation --prop mode=inline --prop formula="x^2 + y^2 = r^2"` | 成功，生成 `/body/p[2]/oMath[1]` |
| Read | `query equation` / `get /body/oMathPara[1]` / `get /body/p[2]/oMath[1]` | 两条公式均以 `type=equation` 返回，`format.mode` 区分 `display` / `inline` |
| Update（块级） | `set /body/oMathPara[1] --prop formula="E = mc^2"` | 成功，读回 `text="E = mc^2"`，XML 变为 `m:sSup` |
| Update（行内） | `set /body/p[2]/oMath[1] --prop formula="y \ge 1"` | 成功，段落读回 `行内公式示例：y ≥ 1` |
| Delete（行内） | `remove /body/p[2]/oMath[1]` | 成功，段落回到 `行内公式示例：`，`query equation` 只剩块级公式 |
| Delete（块级） | 对副本 `remove /body/oMathPara[1]` | 成功，查询 0 条，`validate` 仍通过，包内无 `m:` 公式节点 |

包内验证：测试产物中有 1 个 `<m:oMathPara>`、1 个 `<m:oMath>`、1 个 `<w:tbl>`、1 个 `<w:drawing>`、1 个 `<pic:pic>`；主题、样式、批注相关部件与预期一致。

### 3.2 读取时能否明确表明“此处有公式”

**结论：取决于读取方式，纯文本 `view text` 对行内公式不会标记，不能依赖它发现行内公式。**

| 读取方式 | 块级公式（display） | 行内公式（inline） |
| --- | --- | --- |
| `view text` | 明确标记：`[Equation] (a+b)/(c) = √(d)`、`[Equation] E = mc²` | **无标记**，直接混入正文：`行内公式示例：x² + y² = r²` |
| `view annotated` | 明确标记：`[Equation: "E = mc^2"] ← display` | 明确标记：`[Equation: "a+b=c"] ← Normal \| inline` |
| `view outline` | 统计为 `1 equations` | **不统计**：仅含行内公式的文档输出 `1 paragraphs \| 0 tables \| 0 images`，没有 equations 计数 |
| `get 段落 --json` | 块级是独立节点 `/body/oMathPara[1]`，`type=equation`，带 `text` 与 `format.xml` | 段落 `text`/`preview` 被压平为 `行内公式示例：x2 + y2 = r2`（上标信息丢失、无标记）；但 `children` 中仍包含 `{type:"equation", text:"x^2 + y^2 = r^2", format:{mode:"inline"}}` |
| `get 公式节点 --json` | `type=equation`，含 OMML `format.xml` | `type=equation`，含 `text` 和 `mode=inline`，**不含 `format.xml`** |
| `query equation` | 返回 `type=equation`、`text`、`mode=display` | 返回 `type=equation`、`text`、`mode=inline` |

给 Agent 的实践建议：

1. 判断“这里有没有公式”优先用 `query equation`，不要只看 `view text`。
2. 需要保留位置关系时用 `view annotated` 或 `get 段落 --json` 的 `children`。
3. 行内公式的原始 OMML 需通过 `raw /document` 或 `raw-set` 读取，`get 行内节点` 不返回 XML。

## 4. 边界与注意点

1. **主题读取路径不一致**：`help docx document` 将根容器写作 `/document`，`set /document ...` 可用，但 `get /document` 返回 `Path not found: /document`；实际读取要用 `get /`，其 `format` 中带全部 `theme.*` 字段。MCP 表现相同。
2. **警告不会让 MCP 报错**：写入未知属性（如 `nonexistentProp=1`）时，CLI 退出码为 `2`、响应同时有 `success:true` 和 `warnings`，并且改动已落盘；MCP 的 `isError` 仍为 `false`。Agent 需要检查文本中的 `UNSUPPORTED props` / warnings，不能只看 `isError`。
3. **只读属性拒绝写入**：`theme.colorScheme` 属于只读项，CLI 返回退出码 2 / `No properties applied`，MCP 返回 `isError:true`；主题名、方案名、格式方案名同样只读。
4. **`view text` 是“文本骨架”而非完整文档内容**：表格只显示 `[Table: 3 rows]`，不展示单元格文字；图片只体现周边文字，不显示图片（`view annotated` 才有 `[Image: alt=...]`）；批注也不在其中。读取表格/图片/批注需用 `query cell` / `query picture` / `query comment` 或 `get`。
5. **MCP 默认返回紧凑文本**：不传 `--json` 时返回类似 `path (type) ...` 的文本；需要结构化结果时命令里显式带 `--json`，返回完整 JSON 信封。MCP 工具描述要求在首次修改前先 `load_skill`。
6. **批注删除后部件仍在**：删除批注后 `query comment` 为 0，但包内仍保留空的 `word/comments.xml` / `commentsExtended.xml`；属于合法空部件，`validate` 通过。
7. **图片路径**：本版本插入的图片包内路径为 `media/image.png`（而非通常见到的 `word/media/...`），关系解析与校验均正常。

## 5. 复现材料

- `artifacts/out/cli.docx`、`artifacts/out/mcp.docx`：两个通道的最终产物
- `artifacts/out/probe-inline.docx`：仅含行内公式的读取标注探针
- `artifacts/results.json`：52/51 步逐条命令、耗时、原始返回与解析 JSON
- `artifacts/probe.json`：行内公式标注、主题读取、MCP JSON 模式探针
- `artifacts/ooxml-evidence.json`：包内部件与 XML 计数证据
- `artifacts/run.mjs`、`artifacts/probe.mjs`、`artifacts/verify.py`：可复跑脚本
- `artifacts/mixed.mjs`、`artifacts/mixed.json`、`artifacts/out/mixed.docx`、`artifacts/out/mixed-mcp.docx`、`artifacts/out/mixed2.docx`：混合段落读取对比测试

## 6. 混合段落读取专题（行内复杂公式 + 文字颜色 + 文字底纹）

测试段落：`当 ` + 红色加粗`判别式 Δ` + ` 满足 ` + 行内公式 `\frac{-b \pm \sqrt{b^2 - 4ac}}{2a}` + 黄底`非负时` + `，方程有实根。`

| 读取方式 | 顺序 | 公式 | 颜色/加粗 | 底纹 |
| --- | --- | --- | --- | --- |
| `get /body/p[N]`（文本/`--json`） | 正确，公式位于 `r[3]` 与 `r[4]` 之间 | `oMath[1]`，`text` 为 LaTeX，`mode=inline` | `color=#C00000` | `fill=#FFFF00` |
| `view annotated` | **公式被挪到段末** | 段末单独一行 `[Equation: "..."]` | **丢失**（仅 bold/italic/underline） | **丢失**（highlight/fill 均不显示） |
| `view text` | 正确（线性化为 `(-b ± √(b² - 4ac))/(2a)`） | 可读的线性公式 | 丢失 | 丢失 |
| `view outline` | — | 不统计 | — | — |
| `view html` | 正确 | `<span class="katex-formula" data-formula="...">` | `color:#C00000` | `background-color:#FFFF00` |
| 段落聚合字段 `text`/`preview` | — | **被压平为 `-b ± b2 - 4ac2a`**，丢失分式/根号/上标 | — | — |

结论：Agent 要完整掌握该段落，必须用 `get <段落>`（`--json` 读 `children`），并逐节点读取，不能只看段落聚合 `text`、`view annotated` 或 `view outline`；`view html` 亦可完整还原。

## 7. 有损/复杂公式与原始 OMML 读写专题

### 7.1 LaTeX 还原的静默损耗

用原生复杂 OMML（矩阵、积分、极限、重音、prescript、phantom、box、样式等）测试：
`get /body/p[N] --json` 的 `equation.text` 仅由 OMML 反向生成 LaTeX，**不返回任何 lossy / warnings 标志**（顶层只有 `success` / `data`）。

| OMML 构造 | 还原结果 | 是否保真 |
| --- | --- | --- |
| `m:m` 矩阵（带括号） | `\begin{bmatrix}a & b \\ c & d\end{bmatrix}` | 保真 |
| `m:nary` 积分 | `\int_0^{\infty}` / `\oint_C` | 保真（`limLoc` 丢失） |
| `m:limLow` / `m:limUpp` | `\underset{...}{lim}` / `\overset{...}{lim}` | 保真 |
| `m:acc` / `m:bar` / `m:func` | `\hat{x}` / `\overline{z}` / `\sin\theta` | 保真 |
| `m:groupChr` | `\underbrace{a+b}` | 保真 |
| `m:eqArr` | `\begin{aligned}...\end{aligned}` | 保真 |
| `m:r` 的 `m:sty`/`m:scr` | `\mathrm{}` / `\mathbf{}` / `\mathit{}` / `\mathcal{\mathrm{}}` / `\mathbb{\mathrm{}}` | 信息在，但嵌套写法不规范 |
| `m:borderBox` | `\boxed{...}` | 保真 |
| **`m:sPre`（prescript）** | `abX`（上下标被拉平，顺序丢失） | **有损** |
| **`m:phant`（phantom）** | `PH`（隐形内容变可见文本） | **有损** |
| **`m:box`** | `b1`（box 结构消失，仅剩文字） | **有损** |

同时，`view text` 还会把矩阵线性化为 `[[a, b; c, d]]`、丢掉 `\` 命令；`get` 段落的 `text` 同样被压平。

### 7.2 原始 OMML 的读取

- **显示公式** `get /body/oMathPara[N] --json`：`format.xml` 直接带完整 `<m:oMath>`。
- **行内公式** `get /body/p[N]/oMath[M] --json`（含 `--depth 2`、段落 `children`）：**只有 `text` 与 `mode`，无 `xml`**。
- `dump <file> /body/p[N]`：返回可重放 batch，其中 equation 项带 `props.xml`（完整原始 OMML），是行内公式最合适的分段读取方式（`dump` 仅支持 `/`、`/body`、`/body/p[N]` 等，不能 dump 单个 `oMath` 或 `/body/oMathPara[N]`）。
- `raw <file> /document`：整份 document.xml，小文档 3.8 KB；MCP 同。

### 7.3 原始 OMML 的修改

- `set .../oMath[1] --prop xml=...`：**不支持**（`UNSUPPORTED props: xml`，仅接受 `formula`、`mode`）。
- `set .../oMath[1] --prop formula=...`：**整棵重建**（FormulaParser）。实测 1412 字节的矩阵/积分公式改一个 `formula` 后变成 422 字节的简单 `m:sSup`，原结构不可逆丢失。
- `raw-set <file> /document --xpath '//m:oMath[1]' --action replace --xml '<m:oMath xmlns:m="...">...</m:oMath>'`：**可用**（`//*[local-name()="oMath"][1]` 亦可；MCP 同样支持），替换后节点仍为原 `mode`，`validate` 通过。支持 replace/append/insertbefore/insertafter/remove/setattr。
- `add --type equation --prop formula=... --prop xml='<m:oMath ...>'`：`xml` 生效（`formula` 仍是必填门槛），可插入原生 OMML；`batch` 同理。
- `dump` → `batch` 往返：两份 OMML 结构内容一致，仅 XML 序列化空白/命名空间声明有差异。
- 校验器小问题：`m:t` 中含 `&amp;` 时 `validate` 报 `Malformed XML ... EntityName`，但 `query`/`get` 能正常读取。

## 8. 文档转图片预览 与 内嵌图片可读性

### 8.1 `view screenshot`（docx / pptx / xlsx 全支持）

| 场景 | 命令 | 实测 |
| --- | --- | --- |
| docx 整页 | `view f.docx screenshot -o a.png` | 794×1123，10.8KB，冷启动约 11.7s（含浏览器） |
| pptx | `view f.pptx screenshot -o a.png` | 1280×720，约 8.3s |
| xlsx | `view f.xlsx screenshot -o a.png` | 1600×1200，约 1.5s |
| 指定页 | `--page 2` | 单页一个文件；`--page 1-2 -o x.png` 只写出一个 68KB 文件，不是 2 页拼接，逐页取要用 `--page N` 循环 |
| 联系表 | `--page 1-2 --grid -o g.png` | 2 页拼成 1600×1119 一张，296KB，适合粗略浏览 |
| 局部裁剪 | `--range '/body/p[2]'`、xlsx `Sheet1!A1:F12`、`/slide[1]/shape[@id=N]` | 裁到目标包围盒（图例 1108×462）；**paraId 路径匹配不上**（`matched no rendered element`），用 `/body/p[N]` |
| pptx SVG | `view f.pptx svg` → stdout | 图片以 `data:image/png;base64` 内嵌，单个 data URI，120KB；docx 不支持（仅 pptx） |
| PDF | `view f pdf -o a.pdf` | ❌ 三种格式均报 `No exporter plugin found` |

渲染路径：`--render native` 在本机失败（Word COM `0x800A1772: Word 未能引发事件`），auto 走了 HTML 渲染→截图，视觉与版式只是近似；`--screenshot-width 1600` 对 docx 输出尺寸无影响（仍 794×1123）。

MCP 通道：`view screenshot` 返回 `content: [text "Screenshot saved to …", image/image/png base64]`，图片直接进上下文（docx 14.3KB / 第 2 页 60KB / grid 395KB / pptx 14.5KB / xlsx 18.8KB base64）。客户端若过滤 image 块，则只剩路径。

### 8.2 文档内嵌图片

- 截图会正常渲染内嵌图片（docx/pptx/xlsx 实测均可见），也可用 `--range` 裁到图片元素本身当“放大查看”。
- `get <picture 节点> --save out.png`：docx、pptx 可提取原始二进制（89,639 字节，原样）；返回 `savedTo/savedBytes/savedContentType`。MCP 里只回文本 JSON，**不回 image 块**；要看图需读磁盘文件或改用 screenshot --range。
- xlsx 的 `/Sheet1/picture[1]` 没有 relId/contentType/fileSize，`--save` 报 `unsupported_type`；图在包内 `xl/media/image.png`，需自行解包。
- 纯文本语义：`view text` 图片段落为空行；`view annotated` 给 `[Image: alt="彩色网格图", 12.0cm×6.0cm]`，pptx 无 alt 时给 `[Picture] "Picture 1" ← ⚠ no alt text`；`query picture` 给尺寸/alt/relId/fileSize。
- 无 OCR、无图像理解、无 caption：Agent 要“看懂”图必须自身具备视觉能力。
- 坑：连续 `add` 后文件被驻留进程占用，截图报 `being used by another process`，需先 `close`/`save`。

## 9. 保真预览与"不弹窗"方案（native Word 路径排查）

### 9.1 复测结论（本机 Office 16.0.20625）

- 上一轮弹窗根因：子进程 `TEMP`/`TMP` 传了 POSIX 路径（`/d/...`），`--render auto` 优先调 Word COM → Word 报"无法创建工作文件，请检查临时环境变量"。
- 修正为有效 Windows 路径（`D:/...` 或 `D:/...`）后：`officecli view ... screenshot --render native` 仍稳定失败：`COMException: Open failed (0x800A1772) Word 未能引发事件`（docx/pptx 均失败），`--render auto` 只是静默落到 HTML。
- 本机最小 Word COM 验证：`New-Object -ComObject Word.Application` → `Documents.Open` 成功、`ComputeStatistics(2)=1`；但 `ExportAsFixedFormat(pdf,17)` 与 `SaveAs2(pdf,17)` 都会使宿主进程以 `0xC000013A` 退出并留下无窗口 WINWORD 进程（已手动清理）。即"打开可以，出图不行"。
- 本机无 LibreOffice（`soffice` 不存在）；pdftoppm/pdftocairo 由 TeX Live 提供，可用。
- `--render html` 显式指定时 1.4–2.4s 完成、不触发 Word、结果与 auto 最终产物一致。

### 9.2 推荐结构

1. **渲染后端抽象**，每档带 fidelity 标注：`native-word(Word COM→PDF→PNG)` > `libreoffice-headless(soffice→PDF→PNG)` > `builtin(betteroffice layout+raster)` > `html(officecli --render html)`。
2. **禁止 auto 调 Word**：在 Agent 进程内永远显式 `--render html` 或走自建后端；native 只在独立出图服务里跑，并先做健康探针（打开→导出 1 页→关闭），失败熔断+静默降级，重试有上限。
3. **不弹窗的硬手段**：出图进程单独会话/独立 Window Station（服务或计划任务、专用用户），Word 隐藏且 `DisplayAlerts=0`、`AutomationSecurity=3`、只读打开副本、`AddToRecentFiles=False`；每次任务独立可写 TEMP，超时强杀自己拉起的 PID；Word 的任何模态框都落在不可见桌面。
4. **一致性**：用户与模型共用同一份缓存 PNG/PDF，缓存键 = 文档内容哈希 + 渲染后端与版本 + 字体集合哈希 + DPI；页级缓存；结果里带 backend 元数据，供 UI 标注"版式以 Word 为准/近似"。
5. **兜底**：Word 不可用/未激活/导出失败 → LibreOffice headless（无 GUI，不弹窗）→ 再不行用 builtin 或 html，并在结果里显式降级，不向桌面弹任何窗口。

## 10. 修正：本机 Word 导出可用，已用 Word COM + pdftoppm 修通（无 LibreOffice）

### 10.1 结论

第 9 节的"Word 出图不可用"只对 **PowerShell 驱动** 与 **officecli `--render native`** 成立，不是 Word 安装损坏：

- PowerShell 5.1 调 `ExportAsFixedFormat`/`SaveAs2` 会卡死（>120s，留下无窗口 WINWORD）；同一次调用改用 Python `pywin32` 的 `DispatchEx('Word.Application')` → `Documents.Open(..., ReadOnly=True)` → `ExportAsFixedFormat(pdf, 17)`，1 页文档 **0.8s** 完成且 Word 正常退出。
- `officecli --render native`（最新 1.0.166）仍报 `Open failed (0x800A1772) Word 未能引发事件`。其源码 `Core/WordPdfBackend.cs` 用自写 raw IDispatch 调 `Documents.Open(docx, MISSING, true, false)`；用 ctypes 复刻同样的 raw IDispatch 调用（flags=1/3、4 参/5 参/仅路径、MISSING/False 共 7 种组合）全部打开成功，且 `word.Name`、`Documents` 获取正常。说明是 officecli 进程内的 COM 初始化/事件环境问题，与 Word 授权、文档内容、文件锁无关；要修 officecli 本身需改其源码，不宜二进制打补丁。

### 10.2 Codex 的预览导出是怎么做的

- ChatGPT/Codex 桌面端在本地缓存 `codex-primary-runtime` 里打包了约 1.7GB 运行时，文档相关核心是 **LibreOffice headless（约 430MB）+ Poppler（约 188MB）**；其 Documents 技能流程为 `docx → LibreOffice headless 转 PDF → Poppler 栅格化成图片 → 作为图片交给模型看`（Simon Willison 2026-09 发现，多家媒体报道）。它是"自带一套转换器"，不依赖系统 Office 或 LibreOffice。
- 按同样架构替换转换器：**Word COM 导 PDF + Poppler `pdftoppm` 栅格化**，不装/不用 LibreOffice，且 docx 版式由 Word 自身排版，保真度高于 LibreOffice。

### 10.3 本机可用工具

`artifacts/word-preview/docx_preview.py`（依赖：Windows + 已装 Word + pywin32 + PATH 里的 `pdftoppm`，本机由 TeX Live 提供 25.02）：

```bash
python docx_preview.py in.docx -o out/in.png                 # 单页输出到文件
python docx_preview.py in.docx -o out/in --pages 2-3         # 指定页到目录
python docx_preview.py in.docx -o out/in --grid 3 --pdf out/in.pdf  # 全部页 + 拼图 + 保留 PDF
```

- 默认 120 DPI、输出 `in-p1.png…`；`--pdf` 直接当 Word→PDF 导出用；`--grid N` 生成 `in-grid.png` 联系表；退出码 1 + JSON error 表示失败。
- 流程：复制到 Windows 临时目录（不改原文件）→ 隐藏 Word、`DisplayAlerts=0`、`AutomationSecurity=3`、只读打开 → 导 PDF → `pdftoppm -png -r DPI` → 清理临时目录；失败时按 PID 只杀本次新拉起的 WINWORD。
- 实测：单页 3–6.7s，4 页 5.9s，6 页 5.8–7.5s（主要是 Word 冷启动）；样式/主题色/高亮/行内与独立 OMML 公式/表格/图片/图表/超链接均按 Word 原样渲染；`--pages` 截取、`--grid`、损坏 docx 报错退出且无残留 WINWORD 均验证通过。
- 仍是独立工具，未改动 officecli 二进制；如需在 officecli 调用处无缝替换，可再加一层同名 shim（遇到 `view *.docx screenshot --render native` 转发到本脚本）。
