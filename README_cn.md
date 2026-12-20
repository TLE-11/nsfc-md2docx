# nsfc-md2docx

**简体中文** | [English](README.md)

[![License: MIT](https://img.shields.io/badge/License-MIT-informational.svg)](LICENSE)
[![python 3+](https://img.shields.io/badge/python%203%2B-stdlib%20only-success.svg)](#依赖)
[![pandoc](https://img.shields.io/badge/pandoc-required-orange.svg)](https://pandoc.org)
[![platform](https://img.shields.io/badge/platform-macOS%20%7C%20Linux%20%7C%20Windows-60707f.svg)](#用法)

**写基金本子 / 学位论文用的 Markdown 转 Word。**

把带大量 LaTeX 公式的 Markdown 转成可编辑的 .docx；交稿前仍需检查实际排版：

- 公式是 **Word 原生公式对象**，双击可编辑。不是 LaTeX 代码，不是图片，不需要装任何插件
- **所有行间公式自动右编号**，用制表位排版（不是无边框表格，所以没有屏幕虚框）
- 正文里的「式（n）」自动跟着重编号，并做成 **Word 的 REF 域**，按 F9 联动更新
- 中文排版规范一次配好：宋体小四正文、首行缩进 2 字符、1.5 倍行距、黑体标题、五号居中题注
- 需要 MathType / AxMath 的场合有专门的中转模式

单纯的「LaTeX 转 OMML」已经有不少工具了。这个项目的重点是**中文本子的排版规范**
（公式右编号、交叉引用联动、题注样式）和**一堆会静默丢内容的坑**——后者见下面的踩坑表，
那部分比代码值钱。

依赖只有 Python 3 + pandoc。

## 用法

跨平台，逻辑都在 `md2docx.py` 里。Windows 详见 **[WINDOWS.md](WINDOWS.md)**。

```bash
python3 md2docx.py 输入.md [-o 输出.docx] [选项]     # 三个平台通用
./md2docx.sh 输入.md ...                            # macOS/Linux 薄壳
md2docx.bat 输入.md ...                             # Windows 薄壳
```

例：

```bash
python3 md2docx.py example/sample.md
python3 md2docx.py 本子.md -o 本子.docx --assets ~/Obsidian/vault/attachments
python3 md2docx.py 本子.md --number-style chapter    # 编号改成 (2-1)(3-1)
python3 md2docx.py 本子.md --math-mode latex         # 给 MathType/AxMath 用
python3 md2docx.py 本子.md --fonts macos --pdf       # 本机渲染 PDF 预览
```

### 选项

| 选项 | 说明 |
|---|---|
| `--math-mode omml\|latex` | 公式形态。默认 omml |
| `--number all\|tag\|none` | 默认给所有行间公式编号。`tag` 只给带 `\tag` 或 `\label` 的公式编号，`none` 关闭编号及公式引用转换 |
| `--number-style plain\|chapter` | `(1)(2)...` 还是 `(2-1)(3-1)...`。默认 plain |
| `--fonts windows\|macos` | 样式模板字体档位。默认 windows（出稿用） |
| `--assets 目录...` | 图片附件搜索目录（Obsidian 附件目录） |
| `--reference 文件` | 复用 DOCX 的样式与页面设置，不复制正文 |
| `--template 文件` | 保留模板固定内容，将文稿插入 `{{正文}}` 所在段落。与 `--reference` 二选一 |
| `--strict` | 交稿前检查缺图、图占位、重复编号和未解决的引用 |
| `--number-captions` | 给图、表各自连续编号，并更新正文中的图表引用 |
| `--bibliography 文件` | 用 Pandoc 内置的 citeproc 处理引文并生成参考文献，如 `refs.bib` |
| `--csl 文件` | 配合 `--bibliography` 指定引文与书目格式，如 `numeric.csl` |
| `--pdf` | 额外用 LibreOffice 渲染 PDF 便于肉眼检查 |
| `--keep-temp` | 保留中间文件便于排查 |

依赖只有 Python 3 标准库 + pandoc，不需要装任何 Python 第三方包。

输出路径与源稿、模板、文献库或 CSL 文件重合时，程序会停止。比如使用同目录的 `申请书.md` 和
`申请书.docx` 模板时，请用 `-o 申请书-成品.docx` 指定其他文件名。
已有模板样式会保留。若所需样式的类型冲突，或 LaTeX 模式下 `MathSource` 的名称
与 VBA 查找规则不符，转换会报错并保留原文件。

## 试一下

第一条命令转换带有故意悬空引用的回归样稿。第二条可直接试用交稿检查、图表编号、公式标签、图片缩放和参考文献。

```bash
python3 md2docx.py example/sample.md -o /tmp/sample.docx
python3 md2docx.py example/submission.md -o /tmp/submission.docx --strict --number-captions --bibliography example/refs.bib
```

### 准备交稿

在 [样稿](example/submission.md) 里，图 7 和图 9 变成图 1 和图 2，表 3 变成表 1。正文和表格中的引用会跟着变。

- **题注**独占一行，写成 `图 7：流程图` 或 `表 3: 参数`。开启 `--number-captions` 后，`图 7、9`、`表 5 和 6`、`图 7 至 9` 和 `图 **7**` 中的编号都会更新，题注和引用使用 Word 的 SEQ 和 REF 域。`折线图 7 张`、`数据表 5 列` 这类数量和 `图 2.1`、`表 3-2` 这类章节编号保持原样。默认保留手工编号。
- **公式**写成 `$$H = W h/w \label{eq:height} \tag{7}$$`。正文中的 `式\eqref{eq:height}` 和 `式（7）` 都指向该公式，`\ref{eq:height}` 只显示数字，不带括号。`式（__7__）` 和 `式（**7**）` 会保留加粗并同步更新编号。标签可以单独用，也可以先引用再定义。
- **换行**可以写成 `<br>`、`<br/>` 或 `<br />`。例如表格单元格中的 `5<br>10` 在 Word 里分两行显示。不同字体的行高可能不同，需要跨列对齐的记录请分行填写。代码中的标签保持原样。
- **上下标**可以写成 `10<sup>6</sup>` 和 `CO<sub>2</sub>`。标签须在同一段、同一格式范围内配对。嵌套上下标或包含公式时，请把整个表达式写成行内公式。
- **图片**用 `![[plot.png|80]]` 指定宽度并保持比例，用 `![[plot.png|120x90]]` 同时指定宽高。单位为像素。非数字别名不设置尺寸。过大的图片会等比缩小，宽度会扣除列表缩进并受单元格限制。脚注长图会为正文和脚注分隔线预留高度，交稿前仍需核对分页。图片链接可写成 `[![](plot.png)](https://example.org/data)`，PDF 预览中可点击。
- **文内链接**沿用原稿的标题标识。例如 `# 图 7 分析` 重编号为“图 1 分析”后，`[查看分析](#图-7-分析)` 仍指向该节。找不到目标书签或书签名重复时，草稿会提示，`--strict` 会停止转换。
- **文献**写 `[@size]` 或 `\cite{size,unit}`。指定 `--bibliography` 后默认按作者和年份显示，可用 `--csl` 改成数字等样式。只收录引用过的条目。文末已有独立标题时沿用该标题，否则添加“参考文献”。LaTeX 模式下文献条目内请用行内公式。

草稿模式会保留缺失的 Obsidian 图片占位和无法匹配的引用。`--strict` 遇到这些问题、`【图占位…】`、重复的公式标签或编号、缺少文献库的引文、citeproc 警告时停止转换，保留已有的 DOCX 和 PDF。

以下冲突在草稿模式会提示，严格模式会停止转换。

- **图片有多个候选文件时**，程序优先使用源稿目录下直接命中的图片。`![](curve.png)` 按相对路径查找各个 `--assets` 目录，`![[curve.png]]` 还会递归查找。匹配多个不同文件时，请指定路径，如 `![](final/curve.png)`。指向同一文件的路径只算一次。
- **脚注**可以多次引用同一条 `[^a]`，注内的公式和图表引用会逐次展开并核对。请确保恰好有一处 `[^a]: 说明`。缺少定义或重复定义都会提示。
- **同组文献**用英文分号分隔，如 `[@size; @unit]`，也可以写 `\cite{size,unit}`。使用中文逗号可能导致正文漏引。
- **一个文献键对应不同条目时**，请为 `.bib` 中的条目设置唯一的键并同步修改引用。未用到的键和 Pandoc 解析后内容一致的重复条目不阻断交稿。
- **启用 `--number-captions` 时**，程序会检查重复编号、缺少目标的引用，以及图片说明里手写的题号是否与自动编号冲突。图表引用可以在段内换行。“图 7 和 9 名专家”“图 7 与 9 ± 0.2 mg/L”“图 7 与 9,000 个样本”只更新图号。少见单位和含义不清的数字仍需核对。

### 把文稿填入现有 Word 模板

在模板正文区单独新建一段，输入唯一的 `{{正文}}`。标记须放在表格、文本框之外，所在段落不能带图片或分节符。

```bash
python3 md2docx.py 本子.md -o 成品.docx --template 申请书.docx --strict --number-captions --bibliography refs.bib
```

程序先校验文稿，再插入模板。封面、固定段落、表格和页眉页脚会保留，原模板不会被改写。要让正文另起一页，可为 `{{正文}}` 所在段落或其样式设置“段前分页”，也可以在前一段插入分页符。段落自身的设置优先于样式。交稿前请核对模板固定内容和最终分页。
若 `--template` 或 `--reference` 设置了固定行距，程序会将文稿中含图片的段落改用相同数值的最小行距，避免图片被裁切。其他段落的行距不变。

模板正文、页眉和页脚通过域引用的标题、主题和作者属性会随模板保留。模板各节的版心尺寸须一致。若模板固定内容含脚注、尾注、批注，或书签与文稿重名，程序会停止并提示原因。

## 回归测试

```bash
./example/run_tests.sh                  # 原样例及 BOM/CRLF 变体共 24 组，再跑场景回归
./example/run_tests.sh 我的本子.md        # 顺带测自己的文档
```

按转换命令退出码判断成功，随后自动发现并运行 `example/test_*.py` 中的单元测试，包含参考文献、图表、模板填充和 VBA 静态契约检查。
场景测试独立断言公式字符、REF 目标、图片数量、表格结构和脚注内容，并通过故意破坏产物验证校验器会拒绝错误。
可单独运行 `python3 example/test_regressions.py`；最小复现输入位于 `example/fixtures/`。`example/sample.md` 每个小节末尾用
HTML 注释标了它专门触发哪个陷阱，改动时请保留那些结构。

### 两种公式模式

| 模式 | 公式形态 | 适用场景 |
|---|---|---|
| `omml`（默认） | Word 原生公式对象 | WPS / Word 直接可编辑，**不需要装任何插件**。绝大多数情况用这个 |
| `latex` | 蓝色等宽的 LaTeX 源码文本 | 单位模板要求必须用 MathType / AxMath 公式时的中间产物，见下节 |

## 依赖

Python 3 + pandoc。**不需要任何 Python 第三方包**（只用标准库）。

```bash
# macOS
brew install pandoc
# Windows
winget install --id Python.Python.3.12
winget install --id JohnMacFarlane.Pandoc
# Debian/Ubuntu
sudo apt install python3 pandoc
```

`--pdf` 预览需要 LibreOffice，可选。开发时用的是 pandoc 3.11。

## 流水线

```
md ──pre.py──> 规整后的 md ──pandoc──> step1.docx ──post.py──> 成品 docx
```

### pre.py 解决的问题

行内公式支持 `$...$` 和 `\(...\)`，行间公式支持 `$$...$$`、`\[...\]` 及
`\begin{equation}...\end{equation}`（包括 `equation*`）。编号范围由 `--number` 控制。
正文文字后面的 `文献\[1\]`、`文献\[2-4\]` 会保留为文献编号。纯数字公式可将
`\[1\]` 单独写一行，或使用 `$$1$$`。正文支持 `p<α 且 z>0` 这样的比较条件，
也支持 `p<α 且 z >0` 和 `x<y 且 y-x>2`。复杂表达式建议用 `$...$` 标明数学范围。
`20~30℃，湿度40~60%` 和 `20~30℃/40~55℃` 中的波浪号会保留，`CO~2~` 仍按下标处理。含义不明确时，可用 `\~` 显式保留波浪号。
默认保留正文中的 `\cite{...}`、`\textbf{...}` 等命令。启用文献库时会解析简单的 `\cite{键1,键2}`，带可选参数的命令不在支持范围内。

| 问题 | 说明 |
|---|---|
| `\rm` 等老式字体命令 | pandoc 的 texmath **不支持** `\rm`/`\bf`/`\it`，遇到就把**整块公式退化成 LaTeX 原文**。这是"公式变成代码"的首要原因。自动转成 `\mathrm{}` 等 |
| `\tag{n}` | texmath 静默吞掉，编号完全丢失。这里摘出来交给 post.py |
| **公式块内部的空行** | markdown 里空行断段，pandoc 拿不到闭合的 `$$`，**整块公式被静默吞掉**且不报警告。空行在 LaTeX 数学里无意义，直接压掉 |
| `\boxed{}` | 保留原生 OMML `m:borderBox`，包括数学分组和上下标 |
| `---` 分隔线 | pandoc 的 `multiline_tables` 会把它当表格头分隔符，**把后面整段正文吞成表格里的纯文本**（`##` 都不解析）。入口禁用这两种表格扩展，保留 `---` 的 Setext 标题语义 |
| Obsidian `![[图片]]` | 非标准语法，pandoc 当纯文本。改写为 `![](真实路径)`，并在附件目录里递归搜文件；找不到就留醒目占位 |
| 标题层级倒挂 | 原文有 `###` 下面挂 `##` 的情况，转 Word 后大纲和自动编号会乱。按标题文字形态（`x.y` / `x.y.z` / `（n）`）归一化 |
| `【图占位N】` | 转成醒目占位段落 |

### post.py 解决的问题

| 问题 | 说明 |
|---|---|
| `aligned` 的 `&` | texmath 把对齐符当普通字符写进 OMML，公式里出现可见的 `&`。改成 OMML 正确的对齐点 `m:rPr/m:aln` |
| 公式编号排版 | 编号公式合成一个段落：`TAB 公式 TAB （n）`，制表位排版（公式居中、编号右对齐），无表格 |
| 图表题注 | `图 N：xxx` 段落套 Caption 样式（居中、五号、无缩进），可用于交叉引用 |
| 块公式段落 | 统一套 `EquationPara` 样式：居中、无首行缩进 |

### 公式右编号与交叉引用

所有行间公式默认都给右编号，用**制表位**排版：一个段落里 `TAB 公式 TAB （n）`。

早先用的是 1×3 无边框表格，已弃用——Word/WPS 会给无边框表格画屏幕**虚框**，
虽然不打印但碍眼，而且「查看虚框」是应用级开关、存不进文件，每台机器都要手动关。
制表位方案没有表格，也就没有虚框。`verify.py` 会检查文档里不该出现表格。

默认编号用 `SEQ` 域，正文引用用 `REF` 域指向编号书签，Word 里按 F9 联动更新。
`--number-style chapter` 会从 `# 2 方法`、`# 第2章 方法` 或 `# 第二章 方法`
等一级标题读取章号（中文数字支持零至九十九）。标题文字可加粗，也可在标题下一行写 `===` 标记一级标题。章内序号从 1 开始，章号和序号均为静态文本。

**重编号会打乱原有引用**，所以 pre.py 建了 `旧 \tag 号 → 新编号` 的映射，
逐项更新正文里的「式（7）、（8）和（9）」和「式（7）至（9）」等引用。旧编号也可以带点或字母后缀，如 `\tag{2.7}` 对应「式（2.7）」、`\tag{7a}` 对应「式（7a）」。
带章号的旧标签也能匹配。例如 `\tag{2-1}` 所在公式改为（2-2）时，正文里的「式（2-1）」也会改为「式（2-2）」。
只加粗名称也能更新引用，如 `**公式**（7）`、`**图** 7` 和 `**表** 9`。
旧编号缺失或重复时，相应引用保留原文并提示。识别使用文字规则，会跳过「方式（1）」
等常用词。交稿前仍需核对可能有歧义的句子。

### verify.py — 转换校验（流水线自动调用，不通过就非零退出）

必须有这一步。转换失败很多时候是**静默**的，不报错但内容没了。实测就抓到一次：
原文某个 `$$` 块内部有一个空行，markdown 里空行断段，pandoc 拿不到闭合的 `$$`，
整块公式（几十行的优化问题）凭空消失，输出里只剩两个孤立的 `$$`，而且不产生任何警告。

校验项：

- docx 包内所有 XML 格式合法
- **公式数量**：源文件数出来的块公式 / 行内公式数，与 docx 里实际数量必须一致
- **中文正文逐字比对**（由 Pandoc 文档结构提取可见正文，按阅读顺序展开脚注，排除代码、公式和链接地址），检出被吞的段落
- **数字和单位比对**会按阅读顺序检查正文、表格和脚注中的数值、正负号、指数及相邻单位，并核对数字所在的单元格和脚注。即使未启用 `--strict`，发现 `15 mg` 变为 `150 mg` 或 `5` 和 `10` 拼成 `510` 也会停止转换。代码和公式内部的数值不参与此项检查，自动编号和引用另行处理
- **图表重编号**时，先用原稿核对成品里实际显示的计量值，再根据题注顺序将编号域还原为旧号，核对其余数字。这样即使误把 `9~15 mg/L` 中的 `9` 写成一个有效的图号引用，也能检出浓度被改动
- 公式编号连续性和当前编号范围下的公式数量，开启图表编号时还会核对题注书签、引用目标和显示值
- 正文中识别出的尖括号文本、超链接和脚注引用是否缺失，文内链接能否找到书签，上下标的内容及格式是否保留，REF 域的目标、数量及显示值是否与公式编号一致
- 图片数量和 Obsidian 缺图占位的文件名及出现次数。流水线还会按图片关系核对 Obsidian 引用的 PNG、JPEG 和 GIF 与原图的 SHA-256，防止文件名中的 `%20` 等字符导致插错图
- 无残留内部标记、无泄漏的 markdown 语法、无未处理的对齐符，并检查字面量 `\&` 未丢失
- OOXML 结构：表格单元格必须含段落、相邻表格不得直接拼接

## 支持 MathType / AxMath

**不能直接生成。** 两者的公式在 docx 里都是 OLE 嵌入对象——MathType 是私有的 MTEF
二进制，AxMath 是自己的格式（[AxMath 官方文档](https://axmath.gitbooks.io/axmath-docs-en/6._equation_output_and_word_plugin.html)
明确写走 OLE）。都没有公开的写入库，还得配 EMF 预览图。而且生成出来对方没装软件也编辑不了。

**正确路径是让它们自己转。** 两条路：

### 路线 A：OMML 中转（用默认的 omml 模式产物）

Word 里 MathType 选项卡 → Convert Equations → 输入选 OMML equations、输出选
MathType equations、范围选 Whole document。官方文档写明支持整篇或选区
（[Typefi 说明](https://help.typefi.com/hc/en-us/articles/360001608675-Add-and-edit-equations-with-MathType-Writer)）。

**这条路不是无损的。** WIRIS 官方有专门的故障文档：
[OMML 转换报错](https://wiris.helpjuice.com/en_US/conversion-and-compatibility/error-message-problem-converting-omml-to-mathml)、
[符号丢失](https://docs.wiris.com/en_US/conversion-and-compatibility/symbols-missing-in-equations-converted-from-words-equation-editor-to-mathtype)
——OMML 里视觉相同的符号编码可能不同，MathType 会解释错。转完必须抽查。

### 路线 B：LaTeX 源码中转（`--math-mode latex`）

跳过 texmath，公式以 LaTeX 源码形式落进 docx（蓝色等宽的 `MathSource` 字符样式，
肉眼一眼能认出哪些还没转），再让 MathType / AxMath 自己解析。

**优势**：为 texmath 不支持的命令保留源码。两种模式均保留 `\boxed`；OMML 模式输出原生数学方框。

配套 VBA 宏在 `mathtype_axmath.bas`，操作步骤见 **[WINDOWS.md](WINDOWS.md)**。
`ProbeEquationMacros` 只报告加载项和宏名配置，不执行插件宏，也不宣称接口可用。
转换前须配置本机已确认的宏名并确认执行；未配置时使用插件 GUI。计数、高亮和转换包含脚注、尾注，失败源码保留供重试。

### 平台现实

- **AxMath 只有 Windows 版**，GitHub 上只发 .exe。macOS 装不了。
- MathType 有 Mac 版，但 Convert Equations 是 **MS Word 加载项**功能，WPS 用不了。
- 所以这两条路的最后一步都得在 **Windows + MS Word** 的机器上做。

### 先想清楚要不要走

OMML 是 Word 原生格式，WPS 和 Word 都能直接双击编辑，不需要装插件，评审专家打开也不会
缺插件缺字体。MathType / AxMath 的正当理由通常只有三个：单位模板硬性规定、要用它们的
公式编号+交叉引用体系、协作者习惯。只是想要"能编辑的公式"的话，默认 omml 模式已经够了。

### make_reference.py — 排版样式模板

生成 `reference.docx`。改 `SPEC` 字典即可适配不同单位的模板要求，
不需要手工在 Word 里调样式。当前设置：

| 元素 | 规格 |
|---|---|
| 正文 | 宋体 / Times New Roman，小四(12pt)，1.5 倍行距，首行缩进 2 字符 |
| 一级标题 | 黑体，三号(16pt)，居中 |
| 二级标题 | 黑体，四号(14pt)，左对齐 |
| 三/四级标题 | 黑体，小四(12pt)，左对齐 |
| 引用块 | 楷体，小四 |
| 图表题注 | 宋体，五号(10.5pt)，居中 |
| 页面 | A4，上下 2.54cm，左右 3.17cm |
| 公式字体 | Cambria Math（`--math-font` 可改） |

改完样式后重新生成：

```bash
python3 make_reference.py reference.docx
```

## 已验证结果

`example/sample.md` 及其 BOM/CRLF 变体在 **24 组转换**下通过 verify.py：
`omml`/`latex` × `plain`/`chapter` 编号样式 × `all`/`tag`/`none` 编号范围。

- 转换过程零 pandoc 警告
- 块公式 11/11，行内公式 18/18
- 右编号 11/11，编号连续无缺
- 可匹配的正文交叉引用回改并做成 REF 域；样例内的悬空引用仍报警
- 中文正文逐字比对 972/972，零内容丢失
- 所有 XML 通过格式合法性校验；无公式编号表格（因而无屏幕虚框）

历史版本曾在一份 1700 余行、含 350 多个公式的真实申报书上验证通过（该文档未公开，本轮未重跑）。

开发过程中 verify.py 抓到过四次**静默**内容丢失，都是不报错但东西没了：

1. `$$` 块内部有空行 → 整块公式消失，只剩两个孤立的 `$$`
2. 给所有公式编号后，「正文 + 公式同段」的段落被整段丢弃 → 正文和行内公式一起没了
3. latex 模式下同类混排段落的公式拿不到编号
4. 文档正文里用反引号写了 `` `$$` ``（在讲语法本身），被当成公式定界符，
   导致后面所有公式配对错位

前两次都是因为只比对了中文正文、没校验公式数量才漏掉的。**这就是 verify.py 存在的理由。**

## 长公式自动换行

默认 OMML 模式会按所在节的页面宽度、页边距、表格列宽和公式字号估计可用空间，
为编号预留右侧区域，在最外层的加减号、等号等运算符前分行。输出仍是一个原生公式对象，
使用 `m:eqArr` 多行结构，保留公式编号和交叉引用；不使用编号表格或图片。
短公式和行内公式不会被自动分行，分数、根式、上下标和括号分组不会被任意拆开。
已有 `aligned` 在超宽时继续分行。LaTeX 中转模式保留源码，不套用 OMML 分行。

宽度是保守估计，不是完整字体排版引擎。无法安全拆分的超宽项会报错退出，
并保留已有输出文件；这时需要手工改写 `aligned` 或调整版面，不会静默截断或缩小字号。
预计高度超过单页的公式也会拒绝；需拆成多个独立公式或调整页面高度。
字体替换仍可能影响实际宽度，正式交稿前请在目标 Word/WPS 中检查。

结构回归已包含长公式、窄页面、表格、分数及失败时保留输出的场景。
实际排版回归另需 LibreOffice 和 `pdfplumber`（均非普通转换的新增必需依赖）：

```bash
python3 example/test_layout.py --output-dir /tmp/nsfc-layout
```

该测试检查横纵版心、单元格、分页、长图可见范围、图片和文字链接、编号位置及公式列表顺序，
核对公式项数和方框公式后的文字，并验证 200 项超高公式被拒绝。输出目录保留 DOCX、PDF 和检查结果。

DOCX 仅在全部校验通过后替换目标文件。PDF 在独立目录导出；失败时保留旧 PDF，并明确提示其未更新。

## 已知限制

- 程序校验及 LibreOffice 排版回归不代替目标 Word/WPS 的视觉验收。
- OMML 模式下不支持的行内公式（如 `\ce{H2O}`）会失败退出；不会再仅告警后宣称通过。可改写为 Pandoc 支持的语法，或使用 `--math-mode latex` 中转。

- 原生 `\boxed` 已在 Pandoc 3.11 上回归验证。不支持的公式会校验失败，不再通过摘除结构兜底。
  当前测试使用的 LibreOffice 会在 PDF 预览中遗漏原生 `m:borderBox` 边框。
  DOCX XML 中的方框结构和上下标分组已验证；外观仍需在目标 Word/WPS 中确认。
- 重编号时，正文里对不上任何原有 `\tag` 的引用会**原样保留并报警**，不做猜测。
  源文档本身可能有悬空引用（比如某节公式在 md 里整节缺失），这种必须人工处理。
- `--number-style chapter` 用静态编号文本，在 Word 里按 F9 不会自动重编号
  （`plain` 样式用 SEQ 域，可以）。因为「2-1」这种带章号的格式要叠 STYLEREF，
  兼容性和可读性都更差。
- 找不到的 Obsidian 图片 `![[图.png]]` 会逐张保留醒目占位。标准 Markdown 图片
  `![](图.png)` 缺失时，图片数量校验会阻止生成不完整的成品。

## 尚未程序化验证的部分

- **OMML 在 WPS / Word 里的实际渲染。** 开发机是 macOS，LibreOffice 在上面找不到
  能绘制 CJK 的字体，栅格化时中文全空（PDF 文字层里汉字都在，是纯栅格化问题）。
  结构层面全部校验通过，但字体、字号、行距的观感需要人工打开确认。
- **本机尚未执行 Word VBA 实机回归。** `example/test_vba_contract.py` 检查探测不执行宏、
  所有源码操作共享 story 遍历等静态契约，不代替 Word 对象模型验证。
  在已允许访问 VBA 工程对象模型的 Windows + Word 上，可运行
  `powershell -File example/test_word_macros.ps1`。它在临时文档里用受控宏替身验证确认流程、
  正文/脚注/尾注、无效转换、失败重试和清理，不修改 Office 安全设置，也不代表真实插件版本兼容。

## 其他踩过的坑

- **Word 按样式「名称」匹配，不是 styleId。** `Find.Style` 和 `Styles()` 都用 name。
  把 `MathSource` 的 name 写成 `Math Source (LaTeX)` 会让整套 VBA 一个都找不到。
- **pandoc 输出的自闭合标签带空格**（`<w:pStyle w:val="X" />`），自己拼的通常不带。
  两种混在一个文档里，任何按字面写 `w:val="X"/>` 的正则都会静默漏掉一半。
  `post.normalize_xml()` 在入口统一归一化，根治这一类 bug。
- **`grep -c` 返回 0 不代表成功。** 有一次 pandoc 因 YAML 解析失败根本没产出文件，
  但 grep 计数是 0，看着像通过。**必须验证产物存在。**
- bash 里变量后紧跟全角字符要写 `${VAR}`。`"$MODE）"` 会把全角括号的 UTF-8 字节
  当成变量名的一部分，配合 `set -u` 直接报 unbound variable。

## 反馈与贡献

- **转换出问题**：附上能复现的最小 .md 片段、完整命令与控制台输出；加 `--keep-temp`
  把中间文件一并贴出来，定位会快很多。
- **Windows 用户**：`mathtype_axmath.bas` 里 `ProbeEquationMacros` 的探测报告对固化
  MathType / AxMath 宏名非常有价值，直接开 issue 贴出来即可。
- **提 PR 前**先跑 `./example/run_tests.sh`，参数组合及场景回归全过再提。
- 英文文档支持（`Eq. (n)` 引用回改、`Figure 1:` 题注识别）是范围明确的欢迎贡献，
  缺口清单见 [README.md](README.md) 的 Why "NSFC" 一节。

## 开源声明

- 代码以 **[MIT](LICENSE)** 许可。仓库不含任何 GPL 数据：自动生成的 `reference-*.docx`
  样式模板派生自 pandoc 自带模板（pandoc 为 GPL v2+），已在 `.gitignore` 排除、
  不随仓库分发，首次运行时由你本机的 pandoc 现场生成。把本项目打包成闭源产品时
  **不要附带这些生成物**。
- 本项目与国家自然科学基金委员会、Microsoft（Word）、金山（WPS）、Wiris（MathType）、
  AxMath 均无关联，相关名称仅用于描述兼容性。
- 本流水线建立在 [pandoc](https://pandoc.org) 之上，感谢 John MacFarlane
  与 texmath 的贡献者。
