---
description: "生成、读取、精确修改 Word .docx（字体/字号/标题大纲/段落排版/页眉页脚/目录/公式/表格/图片/分节）。核验优先用 PDF 文本+几何联合校验（页数/尺寸/文本/目录/页边距/对齐/行距/溢出/重叠/表格图片框），几何无法识别的视觉问题才用截图。写或改 Word 文档前先加载本技能。"
---

# Word Forge（wordx-docs）

用 `wordx_create` / `wordx_read` / `wordx_edit` / `wordx_preview` / `wordx_export_pdf` / `wordx_verify_pdf` 六个工具完成 Word 文档的编写与修改。文档由 python-docx + OOXML 直接生成，再由本机 Microsoft Word 渲染成 PDF。**核验优先级：先跑 PDF 文本+几何联合校验（最高优先级）；只有几何解析识别不了的视觉问题才用截图。**

## 工具速查

| 工具 | 用途 | 常用参数 |
|---|---|---|
| `wordx_create` | 按 JSON 规格新建 .docx | `path`、`spec`、`overwrite` |
| `wordx_read` | 读结构：JSON（含段落索引）/ Markdown / 大纲 / 纯文本 | `path`、`format`、`maxChars`、`includeStyles`、`includeRuns` |
| `wordx_edit` | 有序编辑：改字、改格式、插入、删除、表格、样式、页面、页眉页脚 | `path`、`operations`、`outputPath`、`dryRun` |
| `wordx_preview` | Word 导出 PDF + 刷新目录/页码 + 逐页 PNG 截图 | `path`、`pages`、`width`（默认 1240）、`outDir`、`pdfPath` |
| `wordx_export_pdf` | 只导出 PDF 并返回页数 | `path`、`pdfPath` |
| `wordx_verify_pdf` | **文本+几何联合校验**：页数/尺寸/文本/字体/目录页码/一致性 + 页边距/对齐/行距/溢出/重叠/表格网格/图片框；可按页 | `path`、`docx`、`pages`、`expect`、`expectScope`、`layout`（默认 true）、`includeText` |

## 必须遵循的工作流

1. **新建**：`wordx_create` 写 spec。若文件已存在，先确认是否 `overwrite: true`。
2. **导出并做联合校验（最高优先）**：`wordx_preview` 导出 PDF，然后立刻 `wordx_verify_pdf path=... docx=...`。它同时跑：
   - 文本解析：页数、页面尺寸、正文覆盖、目录页码、过期 PDF、字体名、图片数；
   - 几何解析：页边距、行首对齐、首行缩进、行距、文本越界/重叠、表格网格、图片框。
   **默认 `layout: true`，不要关掉。** 有 error 级几何问题先按提示修复，不要急着截图。
3. **仅对几何盲区看图**：只有下列内容几何解析判断不了，才 `read_image` 相关页 PNG（细节页 `width: 2400`）：
   颜色/字体形状与回退、公式外观、图片内容与清晰度、表格线样式、整体美观；或几何给出 warning 需要人眼确认。
4. **修复**：小改用 `wordx_edit`；大改可重新 `wordx_create` + `overwrite`。
5. **复验**：再导出 PDF → 先 `wordx_verify_pdf`，通过后只看受影响的几何盲区页。
6. **交付**：给出最终 `.docx`（及需要时的 PDF）；有 `present` 工具时用 `present`。

规则：
- **顺序不可反**：先 PDF 文本+几何，后截图；不要一开始就整篇截图（token 高且分辨率有限）。
- 只改一页时 `wordx_preview pages=[n]` / `wordx_verify_pdf pages=[n]`，避免整篇开销。
- 几何检查是近似：文本宽度按字符估算、表格靠边框矩形识别（无边框表/大量合并可能少检，表现为 warning），分栏/文本框的阅读顺序不可靠。
- 目录（TOC）、`PAGE`/`NUMPAGES` 域在导出时由 Word 更新；LibreOffice 回退不更新域。
- 不要仅凭 `wordx_create` 返回 ok 就断言正确；修改现有文件前先 `wordx_read` 确认索引。

## 读取文档（wordx_read）

默认 `format: "json"` 返回：

```json
{
  "ok": true, "path": "...", "bytes": 44682,
  "stats": {"paragraphs": 28, "tables": 1, "words": 368, "characters": 526, "pageCount": 4},
  "properties": {"title": "...", "author": "..."},
  "sections": [{"index": 0, "pageWidthCm": 21.0, "pageHeightCm": 29.7, "orientation": "portrait",
                "marginsCm": {"top": 2.54, "right": 3.0, "bottom": 2.54, "left": 3.0, "header": 1.5, "footer": 1.75, "gutter": 0.0},
                "columns": {"count": 1, "spaceCm": 0.8}, "startType": "newPage"}],
  "outline": [{"level": 1, "text": "一、文字与字体", "paragraph": 5}],
  "paragraphs": [{"index": 5, "style": "Heading 1", "text": "一、文字与字体", "outlineLevel": 1, "runs": [{"text": "...", "bold": true, "sizePt": 16.0}]}],
  "tables": [{"index": 0, "rows": 5, "columns": 4, "style": "Table Grid", "headerRow": true,
              "cells": [[{"text": "能力", "shading": "#1F3864", "bold": true}]]}],
  "images": [{"index": 0, "paragraph": 23, "widthCm": 12.0, "heightCm": 5.6, "filename": "image1.png"}],
  "formulaCount": 1,
  "headers": [{"section": 0, "type": "default", "linked": true}],
  "footers": [{"section": 0, "type": "default", "paragraphs": [{"text": "第 1 页 共 4 页"}], "hasPageFields": true}],
  "truncated": false
}
```

要点：
- **段落索引 `paragraph` = 正文中段落的顺序（0 起，跳过表格内段落）**，这就是 `wordx_edit` 的定位依据；表格索引 `table` 单独按正文表格顺序。
- `runs` 只列**显式设置**的格式（`bold`/`italic`/`underline`/`strike`/`color`/`sizePt`/`font`/`fontEastAsia`/`superscript`/`subscript`）；继承自样式的不列出。
- `outlineLevel` 仅对标题输出（1–9）；正文段落没有该字段。`outline` 数组是章节树，`[p:index]` 在 outline 模式中给出定位。
- `stats.pageCount` 是 Word 上次保存的缓存值，新建文档可能缺失或过时；真实页数以 `wordx_preview` 为准。
- `format: "markdown"` / `"outline"` / `"text"` 返回 `{format, content, truncated, stats}`，适合快速通读；`maxChars` 默认 40000。
- 需要样式细节（准备改样式）时加 `includeStyles: true`；不需要 run 细节时 `includeRuns: false` 可减少输出。
- 只支持 `.docx`（`.doc` 请先用 Word 另存为 docx）。

## 新建文档（wordx_create）

参数：`path`（相对会话工作目录或绝对路径，必须以 `.docx` 结尾）、`spec`（对象）、`overwrite`（默认 false）。

spec 顶层字段：

```json
{
  "theme": "chinese-report",
  "page": {...},
  "styles": {...},
  "properties": {"title": "...", "author": "...", "subject": "...", "keywords": "..."},
  "header": {...},
  "footer": {...},
  "blocks": [...]
}
```

### 主题 theme

- 预设：`chinese-report`（宋体正文/黑体标题、首行缩进 2 字符、1.5 倍行距，默认）、`academic`（小四宋体、居中页码）、`business`（微软雅黑、无首行缩进、深蓝强调）、`minimal`（等线、黑白紧凑）。
- 自定义：传对象并可用 `base` 继承预设，例如 `{"base":"academic","body":{"size":14},"headings":{"1":{"color":"#000000"}}}`。可覆盖的键：`body`（font/size/lineSpacing/spaceBefore/spaceAfter/firstLineChars/align/color）、`title`、`subtitle`、`headings`（`"1"`…`"9"`：font/size/bold/color/spaceBefore/spaceAfter/align）、`caption`、`quote`、`table`（font/size/headerFont/headerFill/headerColor/headerBold/borderColor/borderSize/zebraFill/padding/align/lineSpacing/spaceAfter）、`header`、`footer`、`styles`（按样式名细化）。

### 页面 page

```json
{"size":"A4", "orientation":"portrait",
 "margins":{"top":2.54,"right":3.18,"bottom":2.54,"left":3.18,"header":1.5,"footer":1.75,"gutter":0},
 "columns":{"count":1,"space":0.8},
 "pageNumberStart":1, "pageNumberFormat":"1",
 "differentFirstPage":false, "startType":"newPage"}
```

- `size`：`A4` / `A3` / `A5` / `B5` / `Letter` / `Legal` / `16K`，或 `{"width":21,"height":29.7}`（cm）。
- `orientation`：`portrait` / `landscape`；横向时宽高自动对调。
- 页边距单位默认 cm；页眉页脚距离用 `header`/`footer`。
- `pageNumberFormat`：`1`、`a`、`i`、`I` 等 Word 页码格式。

### 页眉页脚 header / footer

```json
{"text":"第 {page} 页 共 {pages} 页", "align":"center", "size":9, "color":"#808080",
 "font":"宋体", "borderBottom":{"style":"single","size":4,"color":"#BFBFBF"}}
```

- `{page}` → PAGE 域，`{pages}` → NUMPAGES 域；也可以给 `runs` 数组做富文本（`{page}` 放在 `text` 中有效，`runs` 里不会替换）。
- 同一对象内可用 `first` / `even` 子对象设置首页/偶数页不同页眉页脚（自动打开"首页不同"/"奇偶页不同"）。
- 设为 `null` 可去掉主题默认页脚。

### 样式覆盖 styles

按样式名覆盖或新建，键名如 `Normal`、`Title`、`Subtitle`、`Heading 1`…`Heading 9`、`Caption`、`Quote`、`TOC Heading`，或自定义名称（`{"type":"paragraph"}` / `{"type":"character"}` / `{"type":"table"}`）：

```json
{"Heading 1": {"font":{"latin":"Arial","eastAsia":"黑体"}, "size":18, "bold":true, "color":"#1F3864",
                "format":{"spaceBefore":18,"spaceAfter":10,"keepNext":true}},
 "我的强调": {"type":"character","font":"KaiTi","color":"#C00000","underline":true}}
```

样式可用字段：`font`（字符串或 `{latin,eastAsia,hAnsi,cs}`）、`eastAsiaFont`、`size`、`bold`、`italic`、`underline`、`strike`、`smallCaps`、`allCaps`、`color`、`highlight`、`basedOn`、`next`、`quick`、`format`（段落格式对象，见下）。

### 段落格式对象（format）

```json
{"align":"justify|left|center|right|distribute",
 "spaceBefore":0, "spaceAfter":6, "lineSpacing":1.5, "lineRule":"auto|exact|atLeast",
 "indent":{"left":0,"right":0,"firstLine":0,"hanging":0,"firstLineChars":2,"leftChars":0,"rightChars":0},
 "keepNext":true, "keepLines":true, "pageBreakBefore":false, "widowControl":true,
 "outline":1,
 "tabs":[{"position":8,"align":"center","leader":"dot"}],
 "shading":"#F2F2F2",
 "borders":{"bottom":{"style":"single","size":8,"color":"#1F3864","space":4}}}
```

- `lineSpacing` 数字 = 倍数；带单位的字符串 = 固定值（如 `"18pt"`），配合 `lineRule: "exact"` 或 `"atLeast"`。
- 中文字符缩进用 `firstLineChars`（2 = 首行缩进 2 字符），优先于 `firstLine`。
- `outline` 设 1–9 决定大纲级别（标题块会自动设置），设 0 表示正文（不进目录）。

### 富文本

`text` 字段支持轻量行内标记：`**加粗**`、`*斜体*`、`***加粗斜体***`、`~~删除线~~`、`` `等宽代码` ``、`[文字](https://url)`。

需要精细控制时用 `runs` 数组（每个 run 可带格式）：

```json
{"type":"paragraph","runs":[
  {"text":"红色二号字","color":"#C00000","size":"22pt"},
  {"text":"、加粗","bold":true},
  {"text":"、楷体","font":{"latin":"Times New Roman","eastAsia":"楷体"},"size":"15pt"},
  {"text":"、上标x"},{"text":"2","superscript":true},
  {"text":"、下标H"},{"text":"2","subscript":true}
]}
```

run 格式字段：`bold`、`italic`、`underline`（bool 或 `single/double/dotted/dash/wave`）、`strike`、`doubleStrike`、`color`、`size`、`font`（字符串或 `{latin,eastAsia,hAnsi,cs}`）、`highlight`（`yellow/green/cyan/red/blue/gray/...`）、`superscript`、`subscript`、`vertAlign`（`superscript`/`subscript`）、`smallCaps`、`allCaps`、`charSpacing`、`shading`。

字号可写数字（pt）或中文字号名：`初号`42、`小初`36、`一号`26、`小一`24、`二号`22、`小二`18、`三号`16、`小三`15、`四号`14、`小四`12、`五号`10.5、`小五`9、`六号`7.5、`小六`6.5。

### 块 blocks（按顺序出现）

**段落** `{"type":"paragraph","text":"…"}`（也可用 `runs`；`style` 指定样式名；`format` 段落格式；`runFormat` 基础 run 格式；块级 `bold/italic/underline/strike/color/size/font/highlight` 会应用到所有 run）。默认正文段落首行缩进 2 字符（主题 `chinese-report`/`academic`）。

**标题** `{"type":"heading","level":1,"text":"一、概述"}`，`level` 1–9（0 等同 Title）。标题块自动获得对应 `Heading N` 样式与大纲级别，目录域依赖它。

**封面标题/副标题** `{"type":"title","text":"报告标题"}`、`{"type":"subtitle","text":"副标题"}`。

**列表** `{"type":"list","ordered":false,"items":["项一",{"text":"**项二**"},{"text":"嵌套","level":2}]}`；`ordered:true` 为有序列表；`level` 1–3 控制层级。

**表格**：

```json
{"type":"table","header":true,"zebra":true,
 "caption":"表 1 能力矩阵","captionPosition":"above","align":"center",
 "columns":[{"width":3.2,"align":"center"},{"width":4.2},{"width":4.2}],
 "borders":{"style":"single","size":4,"color":"#8EA9DB"},
 "cellPadding":{"top":0.05,"bottom":0.05,"left":0.15,"right":0.15},
 "rowHeights":[0.8],
 "rows":[
   ["能力","接口","备注"],
   ["文字","runs","**重点**"],
   ["表格","table",{"text":"跨两行","rowspan":2}],
   ["公式","formula",""],
   [{"text":"跨两列","colspan":2},"合并展示"]
 ]}
```

- `header: true` → `rows` 第一行作为表头（加粗、主题色底纹、跨页重复）；`header: [ ... ]` → 单独的表头行数组；缺省无表头。
- `columns`/`widths` 为列宽（数字默认 cm），不写则等分正文宽度。
- 单元格可写字符串或对象：`text`/`runs`/`colspan`/`rowspan`/`shading`/`align`/`verticalAlign`（`top/center/bottom`）/`bold`/`italic`/`size`/`color`/`font`/`underline`/`borders`/`padding`。
- `zebra: true` 隔行底纹；表头行自动重复；`caption` 默认在表格上方（`captionPosition: "below"` 可放下方）。

**图片**：

```json
{"type":"image","path":"images/fig1.png","width":12,"align":"center",
 "caption":"图 1 系统架构","alt":"系统架构图"}
```

- `path` 相对会话工作目录或文档所在目录；`width`/`height` 默认 cm（也接受 `"厘米"/"cm"/"in"/"pt"/"px"` 字符串），只写一边时等比缩放；超过正文宽度会自动缩小。
- 仅嵌入型图片；`caption` 使用题注样式并保持与图片同页。

**公式**：

```json
{"type":"formula","latex":"\\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}","number":"1-2"}
{"type":"formula","latex":"E = mc^2","display":false}
{"type":"formula","mathml":"<math xmlns=...>...</math>"}
{"type":"formula","omml":"<m:oMath xmlns:m=...>...</m:oMath>"}
```

- `latex` / `mathml` / `omml` 三选一。`display` 默认 `true`（独立成行、可居中）；`display:false` 为行内公式段落。
- `number`：`true` 自动编号、数字或字符串（如 `"1-2"`）作为编号；`numberFormat` 默认 `"({n})"`；编号通过制表位右对齐。
- 支持的 LaTeX 子集：分式 `\frac/\dfrac/\tfrac`、根式 `\sqrt`/`\sqrt[n]{}`、上下标 `^ _`、求和/连乘/积分 `\sum \prod \int \oint`（带上下限）、`\lim_{x \to 0}`、函数名 `\sin \cos \tan \log \ln \exp \max \min \det` 等、括号 `\left( \right)` / `\left[ \right]` / `\left\{ \right\}` / `\left| \right|`、`\text{}`/`\mathrm{}`/`\mathbf{}`/`\mathit{}`、重音 `\overline \bar \vec \hat \dot \ddot \tilde`、矩阵 `\begin{matrix|pmatrix|bmatrix|vmatrix|cases}`、希腊字母与常用符号（`\pm \times \leq \geq \neq \approx \to \infty \partial \sum \alpha \beta \pi` 等）。不支持的宏会返回 `UNSUPPORTED_LATEX` 并提示可用结构；复杂公式可改用 MathML 或 OMML。
- 公式字体使用 Word 的 Cambria Math。

**目录** `{"type":"toc","title":"目录","levels":"1-3","hyperlinks":true,"pageBreakAfter":true}`：

- 插入 TOC 域，Word 打开/预览导出时自动生成；`levels` 控制收录的标题级别；`title` 使用 `TOC Heading` 样式且不计入目录。
- 常与封面搭配：封面块 → `{"type":"pageBreak"}` → 目录块 → `{"type":"pageBreak"}`。

**分页** `{"type":"pageBreak"}`。

**分节** `{"type":"section","page":{...},"header":{...},"footer":{...}}`：

- 在当前位置开始新节（新页），可设置不同页面方向/页边距/栏数/页眉页脚；未提供的属性继承上一节。用于正文中插入横向页（如宽表格）。

**其他**：`{"type":"caption","text":"…"}` 题注样式；`{"type":"quote","text":"…"}` 引用样式；`{"type":"hr","size":6,"color":"#BFBFBF"}` 分隔线；`{"type":"spacer","points":12}` 空白。

顶层 `blocks` 也允许直接写字符串（等价普通段落）。

### 单位与颜色

- 长度：数字默认按字段语义取单位（字号 pt；页边距/缩进/图片/列宽 cm；`spaceBefore/spaceAfter` pt；`lineSpacing` 数字为倍数）；也可写带单位字符串：`"2.54cm"`、`"18pt"`、`"1in"`、`"120px"`。
- 颜色：`"#RRGGBB"` 或常用名称 `red/blue/green/gray/...`；`"auto"` 表示自动。

### 常用主题推荐

- **中文正式报告 / 论文**：`chinese-report` 或 `academic`，A4，页脚 `第 {page} 页 共 {pages} 页`。
- **商务方案 / PPT 式文档**：`business`，标题左对齐、强调色 #1F4E79。
- **简洁文档 / 内部说明**：`minimal`。

## 编辑文档（wordx_edit）

参数：`path`、`operations`（有序数组）、`outputPath`（另存，默认原地修改并原子替换）、`dryRun`（只验证不写盘）。

定位 `target`：

- `{"paragraph": 5}`（`wordx_read` 的正文段落索引）或直接写 `5`；
- `{"find": "要定位的文字", "occurrence": 1}` 按文字找段落（`ignoreCase` 可选）；
- 表格操作单独用 `table` 索引；`insert_blocks` 的 target 也可用 `{"table": 0, "position": "after"}`。

| op | 字段 | 说明 |
|---|---|---|
| `set_text` | `target`, `text`/`runs`, `preserveFormat`(默认 true), `style`, `format` | 替换整段文字；默认保留首个 run 的格式 |
| `replace` | `find`, `replace`, `all`(默认 true), `regex`, `caseSensitive`, `scope`（`all`/`body`） | 跨 run 搜索替换并尽量保留格式；域（目录/页码）段落会跳过 |
| `set_paragraph_format` | `target`, `format`, `style`? | 改对齐/缩进/间距/边框/大纲等 |
| `set_run_format` | `target`, `run`（`"all"`/索引/数组）, `format` | 改指定 run 的字体/字号/颜色/加粗等 |
| `set_paragraph_style` | `target`, `style` | 换段落样式（如把正文改成 `Heading 2`） |
| `insert_blocks` | `target`（段落/表格或 `{"position":"start"/"end"}`）, `position`（`after`/`before`）, `blocks` | 在目标位置插入任意 create 块（标题/段落/表格/图片/公式/目录/分页…）；分节块不可插入 |
| `append_blocks` | `blocks` | 追加到文档末尾 |
| `delete` | `target` 或 `{"from":a,"to":b}` | 删除段落或段落区间（区间内的表格也一并删除） |
| `set_style` / `add_style` | `name`, `type`, 样式字段（同 create 的 styles 覆盖） | 修改或新建样式 |
| `set_page` | `section`, `page` | 改页面设置（尺寸/方向/页边距/分栏/页码格式） |
| `set_header` / `set_footer` | `section`, `header`/`footer` 对象 | 改页眉页脚，支持 `{page}`/`{pages}` |
| `set_cell` | `table`, `row`, `col`, `cell`（单元格对象） | 改单元格文字/底纹/对齐/合并… |
| `merge_cells` | `table`, `from:{row,col}`, `to:{row,col}` | 合并矩形区域 |
| `set_table_format` | `table`, `borders`/`cellPadding`/`align`/`style` | 改整表外观 |
| `set_properties` | `properties` | 改标题/作者等文档属性 |
| `update_fields` | 无 | 占位（域在 Word 打开/预览时刷新） |

注意：
- **索引是快照**：插入或删除块后，后续段落/表格索引会变化。同一批 operations 按顺序执行且都基于编辑前的索引；结构性改动较大时，分批执行并在每批后重新 `wordx_read`。
- 同一段落内多个格式不同的 run，`replace` 跨 run 时会保留被替换文字首段的格式，可能合并末尾 run 的格式——复杂场景优先用 `set_text` + 显式 `runs`。
- 修改现成文档时先 `wordx_read`，不要凭猜测用索引。
- 默认原地保存（原子替换）；想保留原稿就传 `outputPath`。

## 预览与核验（wordx_preview / wordx_export_pdf）

```text
wordx_preview path="report.docx"                  # 全部页，宽 1240
wordx_preview path="report.docx" pages=[1,3] width=1600 outDir="preview"
wordx_export_pdf path="report.docx" pdfPath="out/report.pdf"
```

返回：`PDF` 路径、`Pages` 页数、每页 PNG 路径（含宽高像素）。随后用 `read_image` 打开 PNG 检查：
- 页面尺寸/方向、页边距、分栏；
- 标题字体字号与颜色、正文行距/首行缩进/两端对齐；
- 分页位置、孤行、表格跨页与表头重复、图片比例与题注；
- 公式形态（分式/根式/上下限/矩阵）、编号对齐；
- 页眉页脚、页码、目录条目与页码。

PDF 供最终交付或用户查看。`engine` 为 `libreoffice` 时说明本机没有 Word，版式可能与 Word 有差异；为 `word` 时即真实 Word 渲染。

**PDF 与截图的精度差别（重要）**：
- PDF 与 PNG 同源：PNG 是由同一个 Word 导出的 PDF 栅格化而来，**分页、字体、字号、表格和公式位置完全一致**；两者不是两次独立验证。
- PDF 是矢量、可无限放大的最终版式依据；截图是固定分辨率位图，会损失细节。实测：A4 页宽 600px≈73dpi、1200px≈145dpi、2400px≈290dpi（渲染宽度上限 3000≈363dpi）；0.25/0.5/0.75pt 三种细线在 600–2400px 截图里都表现为 1–2px 浅灰线，肉眼无法区分线宽；5pt 小字在 600px 下发糊、1200px 可读、2400px 才清晰。
- 因此：**布局/分页/字体字号/表格/公式结构**用默认 1200px 截图核验即可；**细线线宽、极小字号、字距、上下标位置**等需要 `width: 2400`（必要时对该页单独重渲染并裁切）或直接请用户看 PDF。
- 内容/结构类检查优先用 `wordx_verify_pdf`：它直接解析 PDF，比截图省约 7–28 倍 token，并且能按页返回详情。

## PDF 直接校验（wordx_verify_pdf）

前提：先用 `wordx_preview` 或 `wordx_export_pdf` 把 .docx 导出为 PDF（Word 会刷新目录与页码域）。然后：

```text
# 全文结构校验（最常用）：页数/尺寸/目录页码/正文覆盖/过期 PDF
wordx_verify_pdf path="report.pdf" docx="report.docx" expect=["第一章 概述"] expectPageCount=6

# 只校验第 3 页详情（内容/字体/尺寸），但交叉检查仍针对整篇
wordx_verify_pdf path="report.pdf" docx="report.docx" pages=[3] expect=["三、公式"]

# 只要结论、不返回文本（最省 token）
wordx_verify_pdf path="report.pdf" docx="report.docx" includeText=false

# 检查某页是否包含某段文字（expect 默认页作用域；全文找加 expectScope:"all"）
wordx_verify_pdf path="report.pdf" pages=[3] expect=["目标文字"]
```

| 检查 | 返回内容 |
|---|---|
| 页数 | `pageCount`；可传 `expectPageCount` 断言 |
| 页面尺寸/方向 | 每个尺寸对应的页码（含横向分节页），可与 DOCX 各节比对 |
| 每页文本 | 每页抽取文本、字符数、`textPreview`（可截断） |
| 字体 | 每页 `fonts`（含子集名，如 `SimSun`），可发现字体回退 |
| 图片 | 每页 `imageCount` |
| 期望文本 | `expect` → 命中页 `found` / 缺失 `missing` |
| 目录页码 | 用 DOCX 大纲标题匹配 PDF 目录点线，校验「标题→页码」指向正确页 |
| DOCX 文本覆盖 | DOCX 正文段落是否都出现在 PDF 中 → **可发现导出后又改了 DOCX 的过期 PDF** |
| 页面尺寸一致性 | DOCX 各节页面尺寸 vs PDF 实际页面 |
| **几何：页边距/越界** | 正文实际左右边界 vs DOCX 页边距；文本/图片越出页面；表格超出页边距（warning） |
| **几何：对齐/缩进/行距** | 每行左/中/右/满行分类、首行缩进检测、段内行距中位数与段落间距 |
| **几何：重叠** | 多行文本块相互重叠（行距/段距异常） |
| **几何：表格/图片** | 从边框矩形识别表格网格（行/列数，近似）与图片包围盒；与 DOCX 表格/图片数量比对（warning） |

行为与参数：
- **`layout` 默认 `true`**：文本与几何同时校验，这是版式核验的最高优先级入口；`layoutTolerancePt` 控制边距/越界容差（默认 3pt）。
- `pages: [3]` 只决定「返回哪些页的详情」；页数、页面尺寸、DOCX 文本覆盖、目录页码、**表格/图片计数与几何问题汇总**始终对整篇 PDF 校验，不会因为只看一页而误报。
- `expect` 默认在选中页里找；`expectScope: "all"` 全文查找并返回命中页。
- `includeText:false` 只返回检查结论（最小输出）；`maxCharsPerPage` 默认 800。
- 返回 `detailPages`（详情页）、`checkedPages`（参与校验的页）、`failedChecks`（失败项）、`checks.layout`（issues/summary）。

几何解析**能**自动发现：正文越过页边距、表格比正文区宽（warning）、行距/段距异常导致文本块重叠、表格网格与图片框位置。**不能**判断：颜色、字体形状/回退、公式外观、图片内容、表格线样式、整体美观——这些才用 `wordx_preview` + `read_image`（必要时 2400px）。

Token 对比（6 页演示文档实测估算）：**文本+几何全量（includeText:false）≈1.8k**、单页详情+全局校验 ≈0.9k；同样内容看全页 1200px 截图 ≈15.7k、2400px ≈63k。几何检查本身几乎不增加 token，却覆盖了大部分硬版式问题。

限制：PDF 文本抽取对分栏/文本框/复杂表格可能乱序，公式通常抽不出可读文本（校验时跳过公式段落）；几何宽度按字符估算（±几 pt），无边框/大量合并的表格可能少检（只报 warning）；分栏/文本框的阅读顺序不可靠。


**失败排查**：
- `NO_RENDERER`：本机没有 Word 和 LibreOffice，无法导出 PDF/截图；create/read/edit 仍可用，明确告知用户视觉验证未完成。
- `RENDER_TIMEOUT`：Word 无响应或文档过大；可减少页数、重试。
- `PDF_INVALID` / `NOT_PDF`：路径不是有效 PDF；重新导出。
- `BAD_PAGES`：`pages` 全部越界；先用 `wordx_preview` 确认页数。
- `PDF_PARSER_UNAVAILABLE`：PDF 解析依赖缺失（正常安装包已内置 pypdf；出现时报告环境异常）。
- `UNSUPPORTED_LATEX` / `MATHML_UNAVAILABLE`：公式写法超出子集；改用受支持语法或 MathML/OMML（MathML 需要本机 Office 的 MML2OMML.XSL）。
- `FILE_EXISTS`：create 目标已存在；确认后 `overwrite: true`。
- `TARGET_NOT_FOUND`：索引/文字定位失败；重新 `wordx_read` 确认。
- `FILE_NOT_FOUND` / `NOT_DOCX`：路径错误或为 `.doc`；先转换为 `.docx`。

## 配方：中文正式报告（可直接改造）

```json
{
  "theme": "chinese-report",
  "properties": {"title": "2026 年度技术报告", "author": "技术部", "keywords": "报告, 技术"},
  "footer": {"text": "第 {page} 页 共 {pages} 页", "align": "center", "size": 9, "color": "#808080"},
  "blocks": [
    {"type": "spacer", "points": 60},
    {"type": "title", "text": "2026 年度技术报告"},
    {"type": "subtitle", "text": "技术部 · 2026 年 12 月"},
    {"type": "pageBreak"},
    {"type": "toc", "title": "目录", "levels": "1-2"},
    {"type": "pageBreak"},
    {"type": "heading", "level": 1, "text": "一、年度概述"},
    {"type": "paragraph", "text": "本年度完成了 **Word Forge** 插件研发，支持文字、排版、公式、表格、图片等能力。"},
    {"type": "heading", "level": 2, "text": "1.1 关键指标"},
    {"type": "table", "header": true, "zebra": true, "caption": "表 1 关键指标", "columns": [{"width": 4},{"width": 4},{"width": 5}],
     "rows": [["指标","目标","完成情况"],["文档生成","100%","**已完成**"],["排版核验","PDF+截图","按要求交付"]]},
    {"type": "heading", "level": 1, "text": "二、结论"},
    {"type": "list", "ordered": true, "items": ["能力覆盖满足要求", "排版通过实际渲染核验", "插件与技能已交付"]}
  ]
}
```

## 配方：公式与编号

```json
{"type": "formula", "latex": "\\sum_{i=1}^{n} i^2 = \\frac{n(n+1)(2n+1)}{6}", "number": "2-1"}
{"type": "formula", "latex": "f(x) = \\begin{cases} x^2 & x \\geq 0 \\\\ -x & x < 0 \\end{cases}", "number": "2-2"}
```

## 配方：修改现有文档

1. `wordx_read path="报告.docx" format="json"` → 找目标段落 `index`。
2. `wordx_edit path="报告.docx" operations=[{"op":"replace","find":"初稿","replace":"正式稿"},{"op":"set_paragraph_format","target":{"paragraph":6},"format":{"align":"justify"}}]`
3. 重新导出 PDF：`wordx_preview path="报告.docx"`（或 `wordx_export_pdf`）。
4. **按页核验**：结构用 `wordx_verify_pdf path="报告.pdf" docx="报告.docx" pages=[改动页]`；版式则 `read_image` 看该页 PNG（必要时 `width: 2400`）。改动跨多页或改了目录/样式时，再跑一次全文 `wordx_verify_pdf`。
5. 如需恢复原稿，编辑前先复制或使用 `outputPath`。

## 限制

- 仅 Windows 上能通过 Word 导出 PDF/截图（需要 Microsoft Office；无 Word 时用 LibreOffice 导 PDF 但截图仍是 Windows 原生渲染）。
- 图片仅支持嵌入型（不支持四周环绕/浮动），不处理 SmartArt、图表、文本框、艺术字。
- 不解析/不生成脚注、尾注、批注、修订、内容控件、书签交叉引用、图表题注自动编号。
- 表格不支持嵌套表格写入；单元格内可用富文本但块结构有限。
- 公式为 LaTeX 子集 + MathML/OMML；不支持 align 等 LaTeX 环境，复杂公式用 MathML/OMML。
- 阅读不解释修订和批注；`stats.pageCount` 可能过时，以预览页数为准。
- `wordx_verify_pdf` 只证明内容/结构正确：分栏、文本框、复杂表格的 PDF 文本可能乱序，公式通常抽不出文本；它看不到重叠、裁切、行距、字体形状等视觉问题，也不能判断线宽/字距。
