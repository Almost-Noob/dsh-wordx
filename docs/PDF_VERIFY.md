# PDF 直接校验（wordx_verify_pdf）

先用 `wordx_preview` / `wordx_export_pdf` 让 Word 导出 PDF，再**直接解析这个 PDF**（不转图片）做低成本、可自动化的内容/结构核验。插件工具是 `wordx_verify_pdf`，引擎侧命令是 `word_engine.py verify`。

## 能核验什么

| 检查项 | 说明 |
|---|---|
| 页数 | 实际 PDF 页数，可与 `expectPageCount` 比较 |
| 页面尺寸/方向 | 每页 pt → cm，能识别 A4 竖版、横向分节页，并与 DOCX 各节比对 |
| 每页文本 | 抽取文本、字符数；默认每页保留 800 字符预览 |
| 字体 | 每页使用的字体（含子集名，如 `SimSun`），可发现字体回退/替换 |
| 图片 | 每页 Image XObject 数量 |
| 期望字符串 | `expect: [...]`，返回命中页与缺失项 |
| 目录页码 | 用 DOCX 大纲标题匹配 PDF 中的点线目录，校验「标题→页码」是否指向正确页面 |
| DOCX 文本一致性 | DOCX 正文段落是否都能在 PDF 文本中找到 → 可发现**过期 PDF**（导出后又改了 DOCX） |
| 页面尺寸一致性 | DOCX 各节页面尺寸 vs PDF 实际页面尺寸 |
| token 估算 | 对比「读 PDF 文本」与「看 1200/2400px 截图」的粗略 token 消耗 |

**不能**替代截图/人眼：字体形状、行距、缩进、换行位置、表格线、公式外观、重叠/裁切、图片位置等视觉问题。

## 工具参数

| 参数 | 说明 |
|---|---|
| `path` | 必填，导出的 `.pdf` 路径 |
| `docx` | 可选，源 `.docx`；启用 DOCX 文本覆盖、目录页码、页面尺寸一致性检查 |
| `pages` | 可选，只返回这些页的详情（文本/字体/图片/尺寸）；页数、尺寸、DOCX 交叉检查仍针对整篇 |
| `expect` | 可选，必须出现的字符串数组；返回命中页 |
| `expectScope` | `selected`（默认：有 `pages` 时只查选中页）/ `all`（全文查找） |
| `expectPageCount` | 可选，断言总页数 |
| `includeText` | 默认 `true`；设 `false` 只返回检查结论（最小输出） |
| `maxCharsPerPage` | 每页文本预览字符数，默认 800 |

返回：`ok`、`failedChecks`、`pageCount`、`detailPages`、`checkedPages`、`pageSizes`、`pages`、`checks`、`tokenEstimate`。

## 用法

工具形式（模型直接调用）：

```text
wordx_verify_pdf path="report.pdf" docx="report.docx" expect=["第一章 概述"] expectPageCount=6
wordx_verify_pdf path="report.pdf" docx="report.docx" pages=[3]
wordx_verify_pdf path="report.pdf" docx="report.docx" includeText=false
wordx_verify_pdf path="report.pdf" pages=[3] expect=["三、公式"] expectScope="all"
```

引擎 CLI 形式：

```powershell
$py = "C:\Users\<user>\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
$env:PYTHONUTF8 = "1"
$request = @'
{"baseDir":"D:\\...\\word生成工具",
 "path":"examples/Word-Forge-能力演示.pdf",
 "docx":"examples/Word-Forge-能力演示.docx",
 "expect":["Word Forge 能力演示","三、公式"],
 "expectPageCount":6,
 "maxCharsPerPage":800}
'@
$request | & $py engine\word_engine.py verify
```

## 按页校验语义

- `pages: [3]` 只决定「返回哪些页的详情」，**页数、页面尺寸、DOCX 文本覆盖、目录页码始终对整篇 PDF 校验**，不会因为只看一页而误报；`pageSizes` 仍展示全文所有页面尺寸（含横向页）。
- `expect` 默认页作用域（传了 `pages` 时只在选中页找）；`expectScope: "all"` 全文查找并返回命中页。
- `detailPages` = 返回详情的页，`checkedPages` = 参与校验的页。

## 实测（本机，能力演示文档 6 页，1937 个 PDF 文本字符）

| 方式 | 结果大小 / token 估算 |
|---|---|
| `verify` 仅检查（`includeText:false`） | 3,617 字符 ≈ **1.1k token** |
| `verify` 默认（每页 800 字预览） | 5,557 字符 ≈ **2.2k token** |
| `pages:[3]` 仅 PDF | ≈ **0.6k token** |
| `pages:[3]` + DOCX 交叉检查 | ≈ **1.0k token** |
| `pages:[3,6]` + DOCX 交叉检查 | ≈ 1.2k token |
| 1200px 全 6 页截图（28px patch 估算） | ≈ **15.7k token** |
| 2400px 全 6 页截图 | ≈ **63k token** |
| 单页 1200px / 2400px 截图 | ≈ 2.6k / 10.5k token |

内容/分页/目录/字体/尺寸类核验，PDF 文本比截图便宜约 **7×（对比 1200px）～28×（对比 2400px）**；仅需结论时约 14×～58×。截图仍然是唯一能看排版的方式。

## 几何版式校验（默认开启）

`layout: true`（默认）时，在文本检查之外同时解析 PDF 内容流：

- 文本坐标与字号（`x/y/size`）→ 正文实际页边距、行首对齐（左/中/右/满行）、首行缩进、行距中位数；
- 文本越出页面/页边距、多行文本块重叠；
- 表格边框是细填充矩形 → 聚类出表格网格（行/列数，近似）与表格包围盒；
- 图片 `Do` 操作符 + CTM → 图片包围盒与数量；
- 与 DOCX 比对表格/图片数量（warning），表格超出页边距（warning）。

`layoutTolerancePt` 控制边距/越界容差（默认 3pt）。几何检查是**近似**：文本宽度按字符估算（±几 pt），无边框表或大量合并单元格会少检（warning），分栏/文本框的阅读顺序不可靠。它**不能**判断颜色、字体形状、公式外观、图片内容、表格线样式和整体美观。

实测（演示文档）：`includeText:false` + 几何全量 ≈1.8k token；单页详情+全量交叉检查 ≈0.9k；几何本身几乎不增加输出。

## 依赖与限制

- `pypdf` 7.3.1 已随插件 vendored 在 `engine/_vendor`（BSD-3-Clause，保留 LICENSE），离线可用，无需安装。
- 复杂排版（分栏、文本框、表格）文本抽取可能乱序；公式通常抽不出可读文本；加密/扫描 PDF 不适用。
- `docxText` 是全文包含判断，不校验每页位置；目录校验依赖 DOCX 大纲标题与 PDF 文本可匹配。
- 测试见 `tests/test_pdf_verify.py`（8 项）；返回字段与错误码见 `engine/pdf_verify.py`。
