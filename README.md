# dsh-officecli

面向编码 Agent 的 Office 文档安全操作插件与独立 MCP 服务：同一个 npm 包同时提供 **DSH 插件入口** 与 **零宿主依赖的标准 stdio MCP 入口**，共享核心隔离副本、`.docx` 公式双态读写（OMML / LaTeX）、多后端预览与 Windows 回收站替换事务。当前验证基线为 `officecli 1.0.166`。

## 安装与入口

### 1. DSH 插件

包内 `package.json` 的 `dsh` 字段与 `cordis.patch.yml` 声明了 DSH 插件清单，开发环境为 `>=0.1.7-rc.2`、Node `>=22.12.0`。将本包安装/链接到 DSH profile 并启用后：

- 在「设置 → 插件 → `dsh-officecli`」显示自绘配置卡片：管理私有 OfficeCLI 运行时（安装/检查/更新/回退；下载中按大小显示已下载/总大小、百分比与实时速度，可暂停、继续断点续传或取消安装，取消会清理临时文件且不触碰已装版本）、查看三级预览后端探测状态、设置清理模式/预览后端偏好/下载源；
- 对话中可使用 `/officecli` 命令：`状态`、`检查更新`、`检测预览`、`安装 [版本]`、`更新 [版本]`、`回退 <版本>`；
- 自动注册 11 项 `officecli_*` Agent 工具；视觉模型获得原生图片附件，纯文本模型收到中文诊断与元数据，不会假称已看图；
- `officecli_replace` 通过宿主审批弹窗做二次确认，拒绝或未批准时不改动原件。

### 2. 独立 stdio MCP 入口

外部 MCP 客户端直接启动 bin 入口，不加载任何 DSH / Cordis 模块：

```json
{
  "mcpServers": {
    "officecli": {
      "command": "node",
      "args": ["<安装目录>/node_modules/dsh-officecli/lib/src/bin/officecli-plugin.js", "mcp"]
    }
  }
}
```

也可使用包声明的可执行命令 `dsh-officecli mcp`。默认**禁用原件替换**（`officecli_replace` 返回明确拒绝并引导使用 `officecli_deliver`）；确需启用时在启动命令中显式传入 `--allow-replace` 或设置 `OFFICECLI_ALLOW_REPLACE=1`。打开 `.docx/.xlsx/.pptx` 时只解析已有运行时，不触发任何联网下载或自动更新。

### 3. 纯 HTTP 运行时管理（无需外部 node / npm）

```text
dsh-officecli runtime status
dsh-officecli runtime check
dsh-officecli runtime install [version]
dsh-officecli runtime update [version]
dsh-officecli runtime rollback <version>
dsh-officecli runtime probe
```

- 仅由用户主动触发联网，通过纯 HTTP 下载官方发布资产；严格校验 `SHA256SUMS`、文件体积与原生可执行魔数，同目录原子落盘并执行 `--version` 冒烟，失败自动清理临时文件且不破坏旧版本；
- 数据根默认取 `$DSH_HOME/officecli`，否则已有 `~/.dsh/officecli`，再否则 `~/.dsh-officecli`；
- 检查更新时仅将通过校验的受管版本视为当前版本。配置版本缺失或损坏时，不指定版本的更新只安装确认更高的版本；否则请检查安装或回退到可用版本。安装期间卡片读取状态失败会保留上次进度并继续轮询；
- 安装记录与偏好保存于 `<dataHome>/settings.json`（`runtimeVersion`、`cleanupMode`、`previewBackend`、`binarySource`）；`runtime probe` 与 `/officecli 检测预览` 等价，可就地重置 Word COM 熔断状态。

## 工具与推荐使用顺序

```text
officecli_open → officecli_read → officecli_edit → officecli_checkpoint
→ officecli_preview → officecli_deliver → officecli_close
```

- `officecli_open`：`read` 模式在临时目录使用私有副本；`edit` 模式强制在源文件同级创建 `dsh-...` 独占工作目录与 `draft/` 副本，源文件始终不被直接修改；
- `officecli_read`：`.docx` 支持 `outline`/`content`/`node`/`equations`/`query`/`styles`，混排段落按原始顺序返回 `segments` 与 `annotatedPreview`；公式无损时给出 `latex`，有损时给出原始 `omml`、`latexPreview` 与 `lossyReasons`；`formatDetail` 可选 `basic`/`direct`/`effective`/`full` 控制文字格式，`paragraphDetail` 独立控制段落 `w:pPr` 继承，`scope:"styles"` 读取结构化样式目录（见下文）；`view:"compact"` 提供 DOCX `content`/`node` 的紧凑概览，默认附带继承后的 `styleHints`，推荐先广读定位再用 `structured` + `effective`/`full`（或 `direct`）局部精读（见下文）；
- `officecli_styles`：列出、精读和比较 Word 样式定义，查询引用，管理自定义段落和字符样式。修改定义前先查 `usage`；只想改一段时不要改全局定义；
- `officecli_edit`：原子批处理公式 `add_equation`/`set_equation`/`remove_equation` 与通用 DOM 操作，失败自动回滚；对已判定有损的公式默认拒绝 LaTeX 覆盖（需显式 `allowLossyOverwrite: true`，或改用 `omml`）；
- `officecli_checkpoint`：`create` 校验独占副本且不覆盖历史检查点。`restore` 前即使当前草稿损坏也先保护原始字节；这类副本标记为 `validated: false`，它和缺少标记的旧版检查点在恢复前都要通过结构校验；
- `officecli_preview`：按页/联系表/范围出图并返回元数据；`officecli_deliver` 仅在源文件目录或其子目录独占另存新文件，绝不覆盖已有文件；
- `officecli_close`：只读任务立即清理临时副本；编辑任务按 `cleanupMode`（`off`/`auto`/`on`）与三道安全闸门决定清理或保留工作目录；
- `officecli_list`、`officecli_exec`（受控 CLI 兜底）同样可用；
- `officecli_replace` 是**额外的授权出口**，不在默认工作流内：需要 `confirm: true` 且宿主批准（独立 MCP 还需显式 `--allow-replace`），仅 Windows 回收站事务可用，非 Windows 或不支持回收站时返回 `recycle-unavailable`，绝不以永久删除兜底。

### DOCX 文字格式（`formatDetail`）

`officecli_read` 的 `formatDetail` 可选 `basic`（默认）、`direct`、`effective` 或 `full`。默认 `basic` 与旧输出完全一致；`includeFormatting: false` 绝对优先，即使同时传入任意显式模式，插件附加在普通文字 segment 上的格式字段（旧 `basic` 字段与 `format`）都不输出。`includeFormatting: false` 只控制这些普通文字 segment 字段，不清除原生 `query` 命中字段或段落属性（如 `style`/`align`/`headingLevel` 等）。`direct`/`effective`/`full` 仅支持 DOCX 的 `content`/`node`/`query` 文字读取：其他格式显式请求返回 `unsupported-format`，DOCX 的 `outline`/`equations` 显式请求返回 `unsupported-scope`。

`direct` 在原有顶层 `bold`/`italic`/`color`/`fill`/`highlight` 字段之外，为每个文字 segment 附加 `format`：

- `format.characterStyle`：run 的 `w:rStyle` 字符样式引用（仅引用，不展开继承）；
- `format.direct`：仅包含该 run 的 `w:rPr` 上显式声明的直接属性，未声明的键缺省；元素与属性只读取 `w` 命名空间（扩展命名空间属性如 `x:val`/`x:color` 忽略）：
  - `bold`/`italic`/`strike`/`doubleStrike`/`boldCs`/`italicCs`：显式 true 或 false，`boldCs`/`italicCs` 与 `bold`/`italic` 分离；开关省略 `val` 时为 true，接受 `1`/`true`/`on` 与 `0`/`false`/`off`，其他非法值不输出；
  - `color`：`#RRGGBB` 或 `auto`；
  - `shading`：仅当存在 `w:shd` 时才给出 `{ pattern, fill, color }`（`pattern` 为 `w:val`，`fill`/`color` 归一为 `#RRGGBB` 或 `auto`，缺失属性省略），不会由 `highlight` 伪造底纹；`highlight` 单独保留；
  - `underline`：`{ style, color }`；`style` 仅取显式 `w:u/@w:val`（不补默认 `single`），`color` 归一为 `#RRGGBB` 或 `auto`；没有任何有效属性时省略 `underline`，仅有显式颜色时输出 `{ color }`；
  - `fonts`：`{ ascii, hAnsi, eastAsia, cs }`；`fontSizePt`/`fontSizeCsPt` 由 `w:sz`/`w:szCs` 半磅换算，仅接受正十进制安全整数（`0x20`、`23.5`、`0` 等忽略）；`verticalAlign` 为 `w:vertAlign` 原值（如 `subscript`/`superscript`/`baseline`）；
  - `spacingPt`：`w:spacing/@w:val`（带符号 twips）÷20 换算为磅，仅接受安全整数（`23.5` 等忽略）；`scalePercent`：`w:w/@w:val` 十进制整数百分比，仅接受 1–600；`caps`/`smallCaps`/`hidden`：`w:caps`/`w:smallCaps`/`w:vanish` 的显式 true/false，开关取值规则同粗斜体。

`effective` 在保留旧 `basic` 字段的同时，为每个文字 segment 附加 `format: { effective, resolution, warnings? }`，按 DOCX 基础样式继承计算该 run 的有效格式：

- 继承顺序：`docDefaults` → 段落样式（继承只认 `w:pStyle` 的 `w` 命名空间 `w:val`，否则默认段落样式）的 `basedOn` 链（基→派生）→ 字符样式（`w:rStyle` 指定，否则默认字符样式）的 `basedOn` 链（基→派生）→ run 直接格式；只继承显式声明的属性，不猜测 Word 隐式默认值。段落顶层 `style`/`headingLevel` 保持旧兼容（仍读取扩展命名空间属性），但不影响继承选择。`w:style` 省略 `w:type` 时按段落样式处理；同类型存在多个 `w:default="1"` 样式时后出现者生效；
- 开关属性（`bold`/`italic`/`strike`/`boldCs`/`italicCs`/`caps`/`smallCaps`/`hidden`）在样式链中为 toggle：显式 true 反转当前值，显式 false 不切换；`docDefaults` 与直接格式为明确赋值；无基线时样式的 true 从 false 反转。`doubleStrike`（`w:dstrike`）不是 toggle，所有来源的 true/false 都直接赋值；同一 run 最终 `caps` 与 `smallCaps` 均为 true 时视为互斥冲突：`direct` 保留原始声明，`effective` 省略这两项及其 `sources`，`resolution` 为 `partial` 并告警 `caps-smallcaps-conflict`，`compact` 不提示这两项；
- 字体按 `ascii`/`hAnsi`/`eastAsia`/`cs` 分槽继承；显式 `auto`/`none`/`nil` 作为有效值保留并覆盖低优先级声明；`underline` 的 `none` 清除低优先级颜色，`shading` 的 `nil` 清除低优先级填充/前景色，其余子字段逐项合并。`w:themeColor="none"`/`w:themeFill="none"` 不是真实主题引用，不触发主题省略，对应 `w:val="auto"` 与同层 `w:color`/`w:fill` fallback 原样保留；
- 主题解析：按主文档标准关系（`.../theme`、`.../settings`）从已读 ZIP 解析主题与设置，异常有界降级且不影响正文；主题仅取 `clrScheme` 的 12 个合法颜色槽（`dk1`/`lt1`/`dk2`/`lt2`/`accent1`–`accent6`/`hlink`/`folHlink`），解析时一次性缓存颜色与未支持变换信息，后续引用不重复遍历 DOM。颜色支持 `srgbClr@val` 与 `sysClr@lastClr`（仅无命名空间的属性），角色 `dark1`/`light1`/`dark2`/`light2`/`accent1`–`accent6`/`hyperlink`/`followedHyperlink` 及 `text1`/`text2`/`background1`/`background2`（经 `w:clrSchemeMapping` 映射到 `clrScheme` 槽位；无 settings 关系或 settings 有效但未配置映射项时用 Word 标准默认映射，settings 损坏/错误根或关系存在却缺少目标部件时不猜测映射；显式空白映射按无效 → `mapping-invalid:empty` 处理）；`w:themeTint`/`w:themeShade` 按 Word HSL 语义：tint 为 `L'=1-(1-L)*byte/255`（`FF` 原色、`00` 白），shade 为 `L'=L*byte/255`，两者同时存在时只用 tint；颜色项含未支持的 DrawingML 子变换（如 `a:lumMod`）时按未解析处理。字体解析 major/minor 的 `latin`/`ea`/`cs`：四个字体槽均可引用任一合法 ST_Theme（`major`/`minor` × `HAnsi`/`Ascii`/`EastAsia`/`Bidi`）；token 种类决定取 latin/cs/eastAsia 字体，再放入声明所在槽位。eastAsia 类 token 先按 `w:themeFontLang`（`eastAsia`，缺省 `val`）映射到主题 `a:font@script`（`zh-CN`/`zh-SG`/`zh-Hans`→`Hans`、`zh-TW`/`zh-HK`/`zh-MO`/`zh-Hant`→`Hant`、`ja`→`Jpan`、`ko`→`Hang`；未知语言、settings 损坏/错误根或关系存在却缺少目标部件均不猜测），无脚本项再退回非空 `a:ea`。解析成功的主题值覆盖同层/低优先级 fallback（文字颜色、下划线颜色与样式、底纹填充/前景色、字体槽位）；无法解析时省略受影响字段，绝不把 fallback 当作有效值；显式空白的 `w:themeColor`/`w:themeFill`/字体主题引用同样按无效引用 partial（`none` 仍不是真实主题引用）；
- `resolution` 为 `complete` 或 `partial`，有 `warnings` 时为 `partial`。样式部件缺失（`styles-part-missing`）、异常或根元素错误（`styles-part-invalid`）、被命中样式链中的重复 `styleId`（`style-duplicate:<id>`，保留首个定义；未命中的重复样式不产生警告）、缺失引用（`style-not-found:<id>`）、类型不匹配（`style-invalid:<id>`）、`basedOn` 循环（`style-cycle:<id>`）、超过 32 层（`style-chain-too-deep:<id>`）均有界降级，不抛出读取错误；带 `w:tblStyle` 的表格条件格式不计算（`table-conditional-not-resolved`）并标 `partial`；`caps` 与 `smallCaps` 冲突告警 `caps-smallcaps-conflict`；未解析的主题引用在保留旧 `theme-not-resolved` 码的同时追加字段诊断 `theme-not-resolved:<field>:<reason>`（`field` 为 `color`/`underline.color`/`shading.fill`/`shading.color`/`fonts.ascii`/`fonts.hAnsi`/`fonts.eastAsia`/`fonts.cs`，`reason` 如 `theme-part-missing`、`theme-part-invalid`、`settings-part-invalid`、`color-role-missing:<ref>`、`color-invalid:<slot>`、`color-transform-unsupported:<transform>`、`tint-invalid:<v>`、`shade-invalid:<v>`、`mapping-invalid:<v>`（显式空白为 `mapping-invalid:empty`）、`font-role-missing:<ref>`、`font-script-unknown:<lang>`、`font-script-missing:<script>`、`font-lang-missing`）；更高优先级来源明确覆盖对应字段或主题解析成功后可恢复 `complete` 并清除该字段的过期诊断；
- `full` 在 `effective` 基础上额外输出 `direct`（同 `direct` 模式的显式直接属性）、`characterStyle`（有 `w:rStyle` 时）与 `sources`：按字段（开关、颜色、高亮、字号、间距、缩放、下划线/底纹子字段与 `fonts` 各槽位）标注最终值来源 `{ kind:"documentDefaults" | "paragraphStyle" | "characterStyle" | "direct", styleId?, theme? }`；经主题解析得到的值在来源上保留 `theme: { kind:"color" | "font", ref, scheme?, tint?, shade?, family?, script? }`（`ref` 为声明的主题引用，`scheme` 为映射后的 `clrScheme` 槽位，字体 `family`/`script` 为解析出的主题族与脚本）；
- 正文、超链接、表格、页眉页脚、脚注尾注共用同一解析；样式/主题/设置部件仅按主文档关系中精确匹配标准关系类型定位，复用已读取 ZIP 与安全关系解析，不二次解压、不写死路径，也不被相似后缀关系误加载。

`query` 的段落增强依赖可唯一定位的段落路径；`w:sdt` 内外可能出现同名段落，因此 `direct`/`effective`/`full` 的 `query` 仅可靠支持可唯一定位的段落，此时建议改用 `content` 按文档顺序读取。

### Word 自定义样式管理（`officecli_styles`）

**定义用 `officecli_styles`，套用用 `officecli_edit`，核对实际格式用 `officecli_read`。** 仅支持 DOCX。只读任务也能查询；写入必须打开 `edit` 任务并具有写权限。操作只改变草稿，建议大范围修改前创建检查点，交付前回读或预览。旧 `officecli_read(scope:"styles")` 仍可使用。

| `action` | 用途与参数 |
|---|---|
| `list` | 默认轻量目录；按 `type`、`name`、`customOnly` 过滤，`start`、`limit` 分页。先从结果取真实 ID，显示名不是 ID。 |
| `get` | `id` 定位样式；`detail` 可选 `direct`、`effective`、`full`。样式定义不等于段落最终呈现。 |
| `usage` | 用 `id` 查直接引用、派生关系和位置。`complete:false` 表示覆盖不完整，不能据此判断无引用。直接格式可覆盖样式，所以引用次数不等于外观变化次数。 |
| `compare` | `id` 与 `otherId` 比较，返回字段差异。 |
| `create` | 指定新 `id`、`name`、`type`（`paragraph` 或 `character`），可指定 `basedOn`；段落样式可指定 `next`。 |
| `update` | 通过 `id` 增量更新。未指定字段保留；不能通过更新更换 ID 或类型。 |
| `copy` | 指定来源 `id`、目标 `newId` 和 `name`，复制定义。与 `create` 时将来源指定为父样式不同，副本不因复制而继承来源。 |
| `remove` | 仅删除确认无引用的可写自定义样式；先移除引用，不提供强制删除。请用此操作而非通用 `edit` / `exec` 删除样式定义。 |
| `batch` | `operations` 中放多个不带 `task` 的写操作；按顺序执行，整批成功或整批不生效。 |

例：先确认当前文档有 `Normal`，再创建标题样式。`outlineLevel` 以 0 表示一级标题，9 表示正文；`sizePt` 和段前后间距以磅计。

```json
{
  "task": "<任务ID>", "action": "create", "id": "ThesisTitle", "name": "论文一级标题",
  "type": "paragraph", "basedOn": "Normal", "next": "Normal", "qFormat": true,
  "run": { "fonts": { "eastAsia": "黑体" }, "sizePt": 16, "bold": true },
  "paragraph": { "align": "center", "outlineLevel": 0, "keepNext": true,
    "spacing": { "beforePt": 12, "afterPt": 6, "lineMultiple": 1.5 } }
}
```

把它应用到某段时调用 `officecli_edit`，例如 `{"task":"<任务ID>","operations":[{"op":"set","path":"/body/p[2]","props":{"style":"ThesisTitle"}}]}`。再用 `officecli_read` 的 `paragraphDetail:"full"` 和 `formatDetail:"full"` 验证段落属性及文字属性的实际来源。

### DOCX 样式目录与段落格式（`scope:"styles"` / `paragraphDetail`）

`scope:"styles"` 仅支持 DOCX，分页返回样式目录：`{ scope, format, start, limit, totalStyles, hasMore, resolution, warnings?, docDefaults?, styles }`。可用 `styleId` 精确定位（未命中返回空列表，不报错）、`styleType`（`paragraph`/`character`/`table`/`numbering`）过滤、`styleName`（显示名大小写不敏感子串）过滤；`start`/`limit` 作用于过滤后的样式，默认 1/30、上限 100。目录按 `styles.xml` 文档顺序输出，不补写任何内建样式，不暴露 XML；`styles-part-missing`/`styles-part-invalid`、重复 `styleId`、样式链问题继续走既有有界降级，`styles` 为空时仍返回 `resolution:"partial"` 与 `warnings`；重复 `styleId` 保留首个定义并告警 `style-duplicate:<id>`。内容部件仅按精确 `R_NS` 关系类型发现，同一目标（忽略大小写）被多个关系引用时只解析一次，成功或失败均去重；缺失/损坏的页眉页脚、脚注尾注或批注部件分别记 `content-part-missing:<target>`/`content-part-invalid:<target>` 并使目录 `resolution:"partial"`。

每个样式项包含实际定义字段：`id`、`name?`、`type`（省略 `w:type` 时按 `paragraph`）、`basedOn?`、`next?`、`link?`、`isDefault`、`customStyle`、`qFormat`、`inUse`、`resolution`、`warnings?`。`isDefault`/`customStyle`/`qFormat` 反映样式上显式开关属性；`inUse` 为 `{ direct, default, indirect }`：

- `direct`：正文、页眉页脚、脚注尾注与批注中通过 `w:pStyle`/`w:rStyle`/`w:tblStyle` 直接引用（只认 `w` 命名空间 `w:val`）；
- `default`：该 `type` 实际生效的默认样式定义（同类型多个 `w:default="1"` 时后出现者生效），不是内容出现次数；
- `indirect`：既非 `direct` 也非 `default`，但被已使用样式经 `basedOn`（同类型有效继承）或 `link` 闭包引用；闭包带 visited 去重，互相 `link` 不会把直接/默认样式反向误标为 `indirect`；`next` 不计入。

`includeFormatting:false` 时省略顶层 `docDefaults` 以及每个样式的 `paragraph`/`run` 格式定义，但保留元数据、`inUse`、结构与 `resolution`/`warnings`。默认 `includeFormatting:true` 时：

- `docDefaults` 仅在样式部件实际存在 `w:pPrDefault/w:pPr` 或 `w:rPrDefault/w:rPr` 时输出 `{ paragraph?, run? }`，内容为直接读取，不补默认值；
- `paragraph` 仅当 `type` 不是 `character` 且 `basedOn` 链中出现 `w:pPr` 时输出 `{ direct?, effective, sources }`；`run` 仅当链中出现 `w:rPr` 时输出 `{ direct?, effective, sources }`。样式定义内部的 `effective` 只按该样式自身 `basedOn` 链由基到派生合并，不叠加 `docDefaults`；来源 `kind` 按样式类型使用 `paragraphStyle`/`characterStyle`/`tableStyle`/`numberingStyle`，逐字段记录 `styleId`。

`paragraphDetail` 是独立 opt-in（`direct`/`effective`/`full`），仅支持 DOCX 的 `content`/`node`/`query` 段落，与 `formatDetail` 互不影响；非 DOCX 显式请求返回 `unsupported-format`，`outline`/`equations`/`styles` 等返回 `unsupported-scope`。`includeFormatting:false` 绝对优先：即使显式传入 `paragraphDetail` 也省略段落块上的 `paragraphFormat`，且不做支持范围校验；`view:"compact"` 与显式 `paragraphDetail` 返回 `invalid-argument`。段落格式按需惰性解析：构建索引时不展开全篇，只有 `content` 当前页、`node` 目标路径或 `query` 唯一命中且被增强的段落才计算；同名路径（如 `w:sdt` 内外两个 `/body/p[1]`）在 `query` 中不增强，`paragraphDetail` 的 `node` 定位遇到歧义直接返回 `ambiguous-path`。段落块新增可选 `paragraphFormat`：

- `direct`：`{ direct }`，仅该段落 `w:pPr` 的显式直接项；
- `effective`：`{ effective, resolution, warnings? }`；
- `full`：`{ direct, effective, resolution, warnings?, sources }`，`sources` 逐字段标注来源。

继承顺序为 `docDefaults` 的 `w:pPrDefault/w:pPr` → 默认或显式 `w:pStyle` 段落样式的 `basedOn` 链（基→派生）→ 段落直接 `w:pPr`；只认 `w` 命名空间，缺失样式/循环/超深/异常有界降级并 mark `partial`。`ParagraphFormat` 字段：

- `align`：`w:jc/@w:val`；`keepNext`/`keepLines`/`pageBreakBefore`/`widowControl`：显式布尔开关（省略 `val` 为 true，接受 `1`/`true`/`on` 与 `0`/`false`/`off`）；
- `indent`：`leftPt`/`rightPt`/`firstLinePt`/`hangingPt`/`startPt`/`endPt`（twips÷20）与 `leftChars`/`rightChars`/`firstLineChars`/`hangingChars`/`startChars`/`endChars`（原值÷100，保留 `0`）；首行与悬挂在 `effective` 中互斥，同层或跨层并存时优先悬挂并清除首行，`direct` 仍完整保留两者；`left`/`start`、`right`/`end` 跨层互斥（高层声明一方会清除低层另一方）；
- `spacing`：`beforePt`/`afterPt`（twips÷20）、`beforeLines`/`afterLines`（原值÷100）、`beforeAutospacing`/`afterAutospacing`、`line`（原值）与 `lineRule`；同时按规则给出派生 `lineMultiple`（`auto` 为 `line/240`）或 `linePt`（`exact`/`atLeast` 为 `line/20`），来源记在对应派生字段；
- `outlineLevel`：`w:outlineLvl/@w:val` 0–9（`9` 为正文，关闭标题）；
- `numbering`：`numId` 可继承，0 表示取消编号。`ilvl`（0–8）在样式中仅保留于 `direct`，正文显式声明且有非零编号实例时才进入 `effective`。未解析 `numbering.xml`，有编号或孤立层级时标记 `numbering-not-resolved`/`partial`，不推断样式对应的级别或实际序号；
- `borders`：`top`/`left`/`bottom`/`right`/`between`/`bar` 各为 `{ val?, sizePt?, spacePt?, color? }`（`sizePt = sz/8`，`color` 归一为 `#RRGGBB`/`auto`）；
- `shading`：`{ pattern?, fill?, color? }`；显式 `val="nil"` 清除低优先级填充/前景色；主题填充/颜色按主文档 theme/settings 解析，无法解析时省略对应值并保留 `theme-not-resolved:<field>:<reason>` 诊断；
- `tabs`：`[{ positionPt, alignment, leader? }]`；`direct` 保留声明顺序与 `clear`，`effective` 按位置合并（`positionPt` 升序），高层 `clear` 删除低层同位置制表位且不留在结果中。

全索引标题识别（用于 `outline`、`content`/`node`/`query` 的段落 `headingLevel` 与 `compact` 的 `headingLevel`）按优先级修正为：段落直接 `w:outlineLvl`（`0–8` → +1，`9` 显式正文关闭，即使样式名为标题也关闭）→ `docDefaults` + 默认/显式段落样式链的有效 `outlineLevel`（`9` 关闭）→ 按派生→基样式链逐层用 `w:name` 再 `styleId` 匹配 `heading N`/`标题 N` 启发式（大小写不敏感）；因此数字样式 ID 不会被数字本身误判，而数字 ID 配上“标题 N”名称或自定义样式继承标题样式仍可识别；`styles` 部件缺失/样式未定义时保留 `w:pStyle` 值的旧启发式。`query` 对可唯一定位的段落以索引结果覆盖或清除原生 `headingLevel`，并在显式请求时附带 `paragraphFormat`；路径重复（如 `w:sdt` 重名）时不增强，保留原生结果。`compact` 段落块新增可选 `headingLevel`，不受 `includeFormatting` 影响，也不输出样式定义。

### 紧凑读取（`view`）

`officecli_read` 的 `view` 可选 `structured`（默认，与旧输出完全一致，不新增 `view` 字段）或 `compact`。推荐流程是**先广读、再局部精读**：先用 `view:"compact"` 以更小输出浏览全篇并定位段落/表格/公式路径，再对目标路径使用默认 `view:"structured"`（需要格式时加 `formatDetail:"direct"`/`"effective"`/`"full"`）读取原文、完整 `segments`、`annotatedPreview` 与无损公式 LaTeX。`compact` 中的占位符与短预览只用于定位与识别，**不得当作原文或写回载荷**。

- `compact` 仅支持 **DOCX 的 `content`/`node`**。其他格式返回 `unsupported-format`，DOCX 的 `outline`/`equations`/`query`/`styles` 返回 `unsupported-scope`；与任一显式 `formatDetail`（`direct`/`effective`/`full`）、`paragraphDetail` 或 `includeOmml:true` 同时使用返回 `invalid-argument`（`includeFormatting:false` 也不绕过冲突）。`compact` 默认启用继承提示：`includeFormatting:false` 时内部改用 `basic` 并跳过 `styleHints`；否则内部按 `full` 解析继承与直接格式并只投影为 `styleHints`，绝不输出完整 OMML 或完整格式载荷。
- 返回仍保留分页/定位元数据：`content` 含 `scope/format/view/start/limit/totalBlocks/hasMore/blocks`，`node` 含 `scope/format/view/path/blocks`。段落块只输出 `{ path, text, ambiguousPath?, headingLevel?, styleHints?, objectHints? }`，不再包含 `segments`、`annotatedPreview` 或 XML；表格块保留 `{ type:"table", path, rows, cols, ambiguousPath?, children }`，单元格内段落/嵌套表格继续带完整逻辑路径（如 `/body/tbl[1]/tr[1]/tc[1]/p[1]`）。全索引统计逻辑路径（正文与 parts 的同一块对象不重复计、公式按公式节点只计一次）；`w:sdt` 内外等重名路径的块按文档顺序保留并标 `ambiguousPath:true`。`content` 保序返回所有块；`node` 命中多个同名块或重复公式路径时分别返回 `ambiguous-path` / `ambiguous-equation`，拒绝静默取首个。
- `text` 按原顺序合并文字与对象占位符：公式 `[eq:<path>]`、图片 `[image:<path>]`、批注范围 `[comment:start:<id>]` / `[comment:end:<id>]`；超链接显示文本只合并进 `text`（不在 hint 中重复），`objectHints` 标出超链接路径。占位符不是文档原文，编辑/写回前必须用 `structured` 读取对应路径。
- `styleHints` 按 run 顺序累积并去重：先投影 `format.direct` 中与 `format.effective` 取值一致的显式声明（仅 `effective` 可确定的值；直接声明的显式关闭追加 `explicitOff`），再附加 `characterStyle:<id>`，最后投影 `format.effective` 的继承结果。因此主题色/主题字体/主题底纹等未能解析的直接 fallback 不会以直接格式名义泄露到提示中；解析成功的主题值按有效值投影（主题字体参与 `mixedFont` 判断）。词汇：`bold`/`italic`/`boldCs`/`italicCs`/`caps`/`smallCaps`/`hidden`（含各自 `:off`）、`spacing:<数值>pt`（保留负号，如 `spacing:-0.5pt`）、`scale:<数值>%`、`underline:<style>`、仅有下划线颜色时的 `underlineColor:<color>`（不宣称下划线已开启）、`strike`/`doubleStrike`、`highlight:<val>`、`shading:<fill|pattern>`、`superscript`、`subscript`、`color:#RRGGBB`（非 `auto` 且非黑色）、`characterStyle:<id>`；显式或继承的关闭给出 `bold:off`/`italic:off`/`boldCs:off`/`italicCs:off`/`caps:off`/`smallCaps:off`/`hidden:off`/`underline:off`/`strike:off`/`doubleStrike:off`/`highlight:off`/`shading:off`（`highlight:none`、`shading` 的 `val="nil"` 视为关闭）。`explicitOff` 仅标记直接声明中的显式关闭，继承得到的关闭不会追加该标记，也不会被误报为开启。仅当同一字体槽位或同一字号槽位出现两个及以上不同值（直接或继承）时，才追加 `mixedFont`/`mixedSize`；字体字号统一、只有单侧声明或只是不同槽位（如 `ascii` 与 `eastAsia`）都不提示。未声明的属性不提示；黑色文字不逐段提示。
- `objectHints` 去重后按首次出现顺序输出（`includeFormatting:false` 时仍保留）：
  - 公式：`{ type:"equation", path, mode, lossless, writeBack:false, ... }`。无损时 `lossless:true` 并给 `preview`（取 `latex`）；有损/缺少往返结果时 `lossless:false`、`approximate:true`，`preview` 取 `latexPreview`；缺少公式状态时 `lossless:false`、`unknown:true`，不冒充无损。重复逻辑路径的公式一律 `lossless:false`、`unknown:true`，不给可能串用的 `preview`；路径重复的块标 `ambiguousPath:true`。compact 不透传 `lossyReasons`/`previewNote` 等诊断。`preview` 按 Unicode code point 最多 80 个，超过时截为 79 个 code point 加 `…` 并标 `previewTruncated:true`，不会切坏数学字母。**compact 的 `preview` 一律 `writeBack:false`**：有损预览明确不可写回，无损也仅作识别，写公式请用 `structured` 读取完整 `latex`/`omml` 并走既有安全门。compact 响应不含完整 OMML。
  - 超链接：`{ type:"hyperlink", path, relId? }`（显示文本只在 `text`）；图片：`{ type:"image", path, alt?, widthCm?, heightCm? }`；批注：`{ type:"comment", action:"start"|"end"|"reference", id, path }`。

### 取消请求与交付结果

MCP 取消只影响对应请求。排队时取消不会执行该操作；编辑规划期间取消不会用旧快照覆盖草稿，开始写入后取消会尝试回滚。概览完成后任务才出现在列表中。正在关闭的任务拒绝重复关闭，不会沿用另一请求的丢弃选项。交付已开始独占复制、替换已开始回收原件时，取消不再打断后续校验和记账。客户端可能收不到结果，**重试前请先核对目标文件与任务台账**。

每次 SHA-256 计算遇到异常时最多尝试 **3 次**（首次加 2 次重试），成功即停止。取消或摘要不符不重试。重新计算只读取数据，不会重复编辑、下载、发布或回收原件。写后哈希仍失败时回滚草稿；无法确认回滚时锁定该任务的后续写入并保留备份。

`deliver` 和 `replace` 返回 `status: recorded` 表示已核验并记账。若返回 `written-unrecorded`，文件已写入且核验通过，但登记未完成，请按 `warnings` 和 `recovery` 核查，不要直接重试。若提示发布后校验失败，目标路径可能已有文件，不能把它当作有效交付；请先核对该路径，替换操作还应保留原件备份和事务日志。新版本启动恢复时不会自动清除已发布但记账未确认的候选文件对应的备份。

## 离线路径与配置覆盖

以下本机可执行路径只在宿主配置、启动参数或环境变量中只读提供，不写入 `settings.json`（命令行参数优先于同名环境变量）：

| 用途 | DSH 配置项 | 命令行参数 | 环境变量 |
| --- | --- | --- | --- |
| OfficeCLI 原生二进制 | `officecliPath` | `--officecli-bin` | `OFFICECLI_BIN` |
| Python（Word COM） | `pythonPath` | `--python-bin` | `OFFICECLI_PYTHON` |
| `pdftoppm`（Poppler） | `pdftoppmPath` | `--pdftoppm-bin` | `OFFICECLI_PDFTOPPM` |
| LibreOffice `soffice` | `sofficePath` | `--soffice-bin` | `OFFICECLI_SOFFICE` |

完全离线环境可直接通过 `officecliPath` / `--officecli-bin` / `OFFICECLI_BIN` 指向本地已校验的 `officecli` 二进制；DSH 入口不会自动采用系统 `PATH` 中的 officecli，独立 MCP 仅在未配置显式路径时回退 `PATH`。运行时解析、打开文档均不触发联网。

## 预览依赖与降级

- `.docx` 自动模式优先级：**Word COM**（Windows + Python 3 + `pywin32` + Poppler `pdftoppm`，保真度 `native`）→ **LibreOffice**（`soffice --headless` + Poppler，保真度 `libreoffice`）→ **HTML 近似渲染**（仅需 officecli 自身，保真度 `approximate-html`）；
- `auto` 模式下不可用后端自动降级并在结果中标注 `degradedFrom` 与 `reason`；显式指定 `backend` 不可用或失败时直接报错，不拿近似图冒充；
- Word COM 使用独立隐藏进程并禁用宏/弹窗，异常后熔断 10 分钟。Python 仅清理能确认归属的实例；若无法确认清理，即使请求已取消，也会熔断并向标准错误写入 `word-cleanup-risk` 告警，请先人工核对残留进程。正常取消不熔断，Node 不会按进程名结束 Word；
- 预览只接受非交错 PNG，须通过体积、尺寸、块校验、压缩流完整性和像素解码检查。损坏的缓存会重新生成，渲染器返回的截断图片不会当成成功结果；
- `pages` 支持 `"1"`、`"1,3-4"`、`"1-6"` 或数组，`mode: "grid"` 生成联系表，`mode: "range"` 裁剪指定元素；`dpi` 范围 72–200（默认 120）；单次预览最多 8 张、联系表最多 36 页；
- 图片只按需返回：DSH 视觉模型得到原生附件引用，纯文本模型得到元数据与诊断；独立 MCP 返回标准 `image/png` 内容块。

## 权限边界与数据提示

- **独立 MCP** 只读写启动工作目录及其子目录中的文档。请把客户端的工作目录设为项目目录，不要设为整个磁盘。`--allow-replace` 或 `OFFICECLI_ALLOW_REPLACE=1` 同时开启该目录内的原件替换与启动恢复，不会扩大目录范围；
- **DSH** 按当前会话的沙箱策略授权。只读模式请用 `mode: "read"` 打开；工作区写入模式只能在工作区或宿主明确授予的额外目录中编辑。权限收紧后，已有编辑任务也要重新检查工作目录写权限，不能清理时保留目录；
- DSH 插件启动时没有会话授权，不会自行恢复原件。若替换中断，请保留事务目录，核对备份与原件后再决定是否在同一数据目录下用已授权的 MCP 恢复；
- 所有 OfficeCLI 调用固定关闭驻留进程、自动更新与惰性安装，工作在隔离副本上；只读任务不触碰源文件目录；
- 交付只允许写入源文件所在目录或其子目录并使用独占创建，原件默认保持不变；
- 自动清理编辑工作区前会完整核对草稿、任务台账和一份有效交付件。单文件核验上限是 **16 MiB**，不限制打开、编辑或交付。超限的交付件不能作为删除依据，可以用另一份有效交付件。草稿或台账超限、缺少有效凭据时，工作区会保留。请按关闭结果找到保留目录，确认内容无误后再手动清理。显式 `discard: true` 跳过交付件检查，但仍核对草稿和台账；
- 原件替换仅在 Windows 回收站可用且获得明确授权时执行，带事务日志、文件锁与启动恢复；未能证明授权或安全回收时对应能力保持禁用；
- **数据提示**：被处理文档的文字、表格、公式、文件路径、校验摘要、预览图片及工具结果会作为工具结果随当前模型请求发送给模型提供方；请勿用于超出授权范围的敏感文档。插件自身仅在你主动执行安装/检查更新时联网下载官方运行时资产，不另行上传文档内容。

## 开发与验证

### DOCX 保存兼容性

`edit`、`exec` 和 `styles` 仍只通过 OfficeCLI 写草稿。实测 1.0.166 在首次保存时可能删除段落文字方向 `tb`、`tbV`、`lrV`、`rlV`，即使 `validate` 零错误。插件在同一写事务中用原生 `raw-set` 替换正文或样式中的相关 `pPr`，分别写成 `lrTb`、`lrTbV`、`tbLrV`、`tbRlV`，再执行用户操作。批量操作合并执行，独立命令先回读预处理结果。只有已验证版本在比较时接受段落缩进、对齐、制表位和方向的标准别名，不把表格对齐当成段落对齐。

冲突缩进、未知版本遇到需转换的方向、无法安全定位的方向或超过 1000 项 / 4 MiB 的预处理会拒绝写入。保存后复核方向、缩进、制表位、对齐以及表格边框和边距等属性；不能确认时回滚并报 `write-unverified`。复杂结构重排、直接改受保护属性可能被保守拒绝，可拆成单步定位；这不是对整个 OOXML 包的无损保证。

`npm run test:compat` 运行离线样本和故障测试。指定 `OFFICECLI_BIN` 后，`npm run test:compat:probe` 直接探测原生行为，`npm run test:compat:integration` 通过插件验证交付重开、检查点恢复和冲突拒绝。可用 `OFFICECLI_ALT_BIN` 加入另一版本；探测结果不会自动激活规则。新增版本前先比较原生差异，再更新 [版本规则](src/core/docx/compat-profile.ts) 并通过真实验收。仅在有意刷新四份固定样本时执行 `npm run fixtures:compat -- --force`。

### 常用命令

```bash
npm run check          # 构建并运行默认测试，不要求真实 OfficeCLI
npm run test:integration  # 构建并依次运行以下两项真实冒烟，需同时满足两项环境要求
npm run smoke:office   # 需要 OFFICECLI_BIN；可再加 OFFICECLI_ALT_BIN 输出双版本差异
npm run smoke:stdio    # 需要 DSH_OFFICECLI_TEST_BIN 与可用的 OFFICECLI_BIN（或 PATH）
```

默认测试包含 [DOCX 兼容快照](test/compatibility.test.mjs)：按文档和模式分别核对五份旧样本 `basic`、`direct` 的索引 `blocks` 与 `parts`（含字段顺序）。若摘要变化，先确认样本字节，再比较对应模式的索引内容；只有确认是预期兼容性变更时才人工更新摘要。生成样本不会刷新这些快照。

两项冒烟使用 [固定文档样本](test/fixtures/documents/README.md)，先校验并复制到各自的工作目录，再通过正常任务入口打开。双版本对比使用相同的输入字节。常规测试不重新生成样本，也不下载运行时。

本地验证可将 `DSH_OFFICECLI_TEST_BIN` 指向本仓库构建的 `lib/src/bin/officecli-plugin.js`；验证发布包时应改用消费目录内实际安装的入口。冒烟脚本在缺少二进制、构建产物或运行资源时会明确列出原因并退出非零，不会空跑通过。验收记录与未验证项见 [docs/acceptance.md](docs/acceptance.md)。
