# 固定集成测试样本

这些文件只包含合成内容。`smoke-formulas.docx` 含 24 条公式（含前置上下标和幻影占位），`smoke.pptx` 含两张幻灯片，`smoke.xlsx` 含公式、批注和图片。`two-pages.docx` 用显式分页符测试 MCP 两页预览。

`npm run check` 离线核对样本及复制行为。运行 `npm run test:integration` 前，设置 `OFFICECLI_BIN` 和 `DSH_OFFICECLI_TEST_BIN`，详见[项目说明](../../../README.md#开发与验证)。冒烟入口核对清单后将文档独占复制到已有的临时工作目录，再把副本当作用户原件打开。双版本 Office 测试共用一份清单快照，分别使用独立副本。样本缺失或损坏会报错，不会自动生成。

## 更新样本

1. 仅在有意更新基准时，从仓库根目录设置 `OFFICECLI_BIN` 指向已核验的 OfficeCLI，运行 `npm run fixtures:generate -- --force`。不加 `--force` 时拒绝覆盖。不要同时运行生成器或冒烟测试。
2. 检查 `manifest.json` 中的生成器摘要、二进制版本与摘要、各文档大小、SHA-256 和校验结果。文档包含时间戳，即使输入相同，重新生成也不保证字节相同。
3. 检查文档内容及元数据，复跑默认和真实集成测试，将全部固定文档和清单一并提交。若生成器提示恢复未完成，请先检查提示目录中的备份，勿提交暂存目录。

## 中文论文样式

[中文论文示例](chinese-styles.docx) 可用 Word 打开检查中文排版和自定义样式。[真实集成测试](../../integration/chinese-styles.mjs) 在独立草稿中用 `officecli_edit` 的 `rStyle` 属性给文字套用字符样式，再用 `officecli_styles` 修改定义。交付重开后核对实际格式、直接颜色覆盖和相邻文字；不改动固定输入。OfficeCLI 1.0.166 的 run 属性为 `rStyle`，不是段落用的 `style`。

样本的引文与参考文献采用 `startChars` / `endChars` 表示起止缩进。OfficeCLI 1.0.166 在写入样式时会将 `leftChars` / `rightChars` 改写为这组属性，触发插件严格回读校验并回滚。此样本不代表旧写法已兼容。

## 段落样式

`paragraph-styles.docx` 由[生成器](../../generators/paragraph-styles.mjs)构造。六个样式、七个段落覆盖默认正文、数字 ID、关联字符样式、自定义章节继承、显式正文、制表位清除和未使用样式。另用 `style-inheritance.docx` 的独立编辑草稿验证新建样式、批量套用及修改传播，不修改固定输入。

## 文字和对象样式

`text-styles.docx` 由[原生生成器](../../generators/text-styles.mjs)构造。STYLE-01–14 为单项格式，15–22 覆盖组合、相邻文字和公式，23–28 对照段落及字符样式、直接覆盖、显式关闭与未设置。离线测试核对直接格式和 XML 来源，不推算 Word 最终渲染样式。特别是 STYLE-28 对比继承与直接设置，不代表 `color=none` 会删除直接格式。

[Word 验收](../../integration/text-styles.mjs)仅允许目标文字或属性变化，逐段比较草稿、交付件和恢复后的内容。[跨格式验收](../../integration/format-styles.mjs)在修改内容前设置样式，交付后独立解析 PPT 标题、段落与形状填充，以及 Excel 单元格的字体、填充、边框、数字格式和相邻公式。

## 样式继承

`style-inheritance.docx` 由[原生生成器](../../generators/style-inheritance.mjs)构造。INHERIT-01–08 覆盖 docDefaults、Normal→Mid→Leaf 多级段落样式与 CharBase→CharLeaf 多级字符样式、中文字体的 ascii/hAnsi/eastAsia/cs 分槽、直接格式覆盖、显式关闭、同段混合多个来源的 run，以及只应用文档默认值的段落。[离线测试](../../style-inheritance.test.mjs)核对清单、生成器摘要、effective/full 逐字段值与 compact styleHints；[真实读验收](../../integration/style-inheritance.mjs)在只读任务中核对相同期望。

## 主题与高级字符样式

`theme-styles.docx` 由[原生生成器](../../generators/theme-styles.mjs)构造，内含完整独立主题与 `themeFontLang`/`clrSchemeMapping`。THEME-01–15 覆盖标准地图色 `accent1`/`accent2` 的 tint/shade（含 Python `colorsys` 参考 `4472C4` tint `99`=`8FAADC`、shade `BF`=`2F5496`）、`sysClr@lastClr`、`text1`/`background1`/`hyperlink`/`followedHyperlink` 自定义映射、major/minor 四槽主题字体与 `zh-CN`→`Hans` 脚本字体、主题下划线与底纹前景/填充色，以及 `spacingPt`/`scalePercent`/`caps`/`smallCaps`/`hidden` 的样式继承、直接覆盖与显式关闭；各主题引用的 fallback 值均与主题结果不同。[离线测试](../../theme-styles.test.mjs)核对 XML、effective/full 主题来源和 compact styleHints；[真实读验收](../../integration/theme-styles.mjs)在只读任务中核对相同期望。

## 中文与有损公式专项

`npm run smoke:office` 还会对复杂公式样本的临时副本开启独立编辑任务，运行[原生 OMML 专项](../../integration/native-omml.mjs)。新增和修改均传 `omml`，不把 LaTeX 预览当作原件。验收包括中文分式和矩阵、局部修改、删除与混合批处理、非法写入保护、交付重开及检查点恢复。读取工具仍会给出转换判定；[离线写入测试](../../formula-write.test.mjs) 单独验证增改删规划不调用 LaTeX 提取或重建。

`formulas-chinese.docx` 的 12 条中文公式和 `formulas-complex.docx` 的 15 条复杂公式按 [逐例定义](../../generators/formula-cases.mjs) 直接打包原生 OMML，不经 LaTeX 转换。生成时用 OfficeCLI 校验。离线测试核对 XML、编号和定义摘要；[真实验收](../../integration/formulas.mjs) 核对 1.0.166 的逐例判定，对每个有损项尝试覆盖并确认草稿不变，再用原生结构回写，交付重开。其他版本单独报告判定差异。

OfficeCLI 1.0.166 的 CN-07 未分组输入会把 `=` 和 `+` 与下一个 E 一起放入下标基底。测试单独记录这个已知偏差，不表示它符合原输入语义。显式写为 `{E}_{\text{总}}={E}_{\text{动}}+{E}_{\text{势}}` 时基底正确，但反向转换会丢失分组，必须保留 OMML。`lossless` 判断的是已存 OMML 能否往返，不保证首次 LaTeX 导入符合作者原意。
