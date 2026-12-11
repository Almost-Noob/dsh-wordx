# PDF 直接校验原型（分支 `feat/pdf-verify`）

不经截图，直接用 `pypdf` 解析 Word 导出的 PDF，做低成本、可自动化的内容/结构核验。

## 能核验什么

| 检查项 | 说明 |
|---|---|
| 页数 | 实际 PDF 页数，可与期望值比较 |
| 页面尺寸/方向 | 每页 pt → cm，能识别 A4 竖版、横向分节页 |
| 每页文本 | 抽取文本、字符数；默认每页保留 800 字符预览 |
| 字体 | 每页使用的字体（含子集名，如 `SimSun`），可发现字体回退/替换 |
| 图片 | 每页 Image XObject 数量 |
| 期望字符串 | `expect: [...]`，返回命中页与缺失项 |
| 目录页码 | 用 DOCX 大纲标题匹配 PDF 中的点线目录，校验「标题→页码」是否指向正确页面 |
| DOCX 文本一致性 | DOCX 正文段落是否都能在 PDF 文本中找到 → 可发现**过期 PDF**（导出后又改了 DOCX） |
| 页面尺寸一致性 | DOCX 各节页面尺寸 vs PDF 实际页面尺寸 |
| token 估算 | 对比「读 PDF 文本」与「看 1200/2400px 截图」的粗略 token 消耗 |

**不能**替代截图/人眼：字体形状、行距、缩进、换行位置、表格线、公式外观、重叠/裁切、图片位置等视觉问题。

## 用法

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

参数：`includeText:false` 只返回检查结果（最小输出）；`maxCharsPerPage` 控制预览长度；`pages` 限定**返回详情**的页；`expect`/`expectPageCount` 为断言；`tokenWidths` 控制截图 token 估算宽度。

### 按页校验（2026-12 补充）

- `pages: [3]`：只返回第 3 页的详情（文本/字体/图片/尺寸），**token 只按这些页计算**；`pageCount`、`pageSizes` 仍是整篇 PDF 的事实（能看到第 6 页横向页），不会因为只看一页而丢失。
- 带 `docx` 的交叉检查（DOCX 文本覆盖、目录页码、页面尺寸一致性）**始终对整篇 PDF 做校验**，只是不返回其他页的详情，所以"单页详情 + 全局校验"不会误报。
- `expect` 默认页面作用域：传了 `pages` 时只在选中页里找（适合"确认第 3 页包含 X"）；加 `expectScope:"all"` 则全文查找并返回命中页。
- 返回字段：`detailPages`（返回详情的页）、`checkedPages`（参与校验的页）、`pages`（详情数组）。

实测（能力演示 PDF）：

| 请求 | token 估算（结果 JSON） |
|---|---|
| `pages:[3]`，仅 PDF | ≈0.6k |
| `pages:[3]` + DOCX 交叉检查 | ≈1.0k |
| `pages:[3,6]` + DOCX 交叉检查 | ≈1.2k |
| 全 6 页 + DOCX 交叉检查 | ≈2.2k |
| 单页 1200px 截图 | ≈2.6k（28px patch 估算） |
| 单页 2400px 截图 | ≈10.5k |


## 实测（本机，能力演示文档 6 页，1937 个 PDF 文本字符）

| 方式 | 结果大小 / token 估算 |
|---|---|
| `verify`（仅检查，`includeText:false`） | 3,617 字符 ≈ **1.1k token** |
| `verify`（默认 800 字符/页） | 5,557 字符 ≈ **2.2k token** |
| 1200px 全 6 页截图（28px patch 估算） | ≈ **15.7k token** |
| 2400px 全 6 页截图 | ≈ **63k token** |

内容/分页/目录/字体/尺寸类核验，PDF 文本比截图便宜约 **7×（默认）～28×（2400px）**；仅需检查结论时约 **14×～58×**。
截图仍然是唯一能看排版的方式。

## 依赖与限制

- 需要 `pypdf`（BSD-3-Clause，纯 Python，约 0.5MB）。原型把它装在 `engine/_vendor/`（已 gitignore）；正式集成需决定 vendoring 还是可选依赖。
- 复杂排版（分栏、文本框、表格）文本抽取可能乱序；公式通常抽不出可读文本；加密/扫描 PDF 不适用。
- `docxText` 是全文包含判断，不校验每页位置；目录校验依赖 DOCX 大纲标题与 PDF 文本可匹配。
- 原型只接到引擎 CLI（`word_engine.py verify`），尚未注册为 `wordx_*` 插件工具；测试见 `tests/test_pdf_verify.py`（6 项全通过）。
