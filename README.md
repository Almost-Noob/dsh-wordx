# Word Forge

Word Forge gives DeepSeek Harness precise, code-level control over Microsoft Word `.docx` documents and a real feedback loop for checking the result.

## What it adds

| Tool | Purpose |
|---|---|
| `wordx_create` | Build a document from a declarative spec: theme, page setup, styles, headers/footers with `{page}`/`{pages}` fields, and typed blocks (paragraph, heading, list, table, image, formula, TOC, section, page break). |
| `wordx_read` | Read structure back as JSON (paragraph indices, styles, outline levels, explicit run formatting, tables with merges, sections, headers/footers, images, formulas), or as Markdown / outline / plain text. |
| `wordx_edit` | Apply ordered edits: set/replace text, paragraph and run formatting, insert blocks, delete, table cells and merges, styles, page setup, headers/footers. |
| `wordx_preview` | Export through Microsoft Word (LibreOffice fallback), refresh fields including the TOC, rasterize selected pages to PNG screenshots. |
| `wordx_export_pdf` | PDF export only, with page count. |
| `wordx_verify_pdf` | Verify the exported PDF directly, without screenshots: page count/sizes, per-page text/fonts/images, expected strings, TOC page numbers against the DOCX outline, DOCX text coverage (stale-PDF detection), section page sizes, **plus geometry checks by default** (body margins, alignment, line gaps, text overlap/overflow, table grids, image boxes). Details can be limited to selected pages; costs far fewer tokens than images. |

Loading the bundled `wordx-docs` skill gives the agent the complete field reference and the recommended authoring/verification workflow.

## Requirements

- DeepSeek Harness `^0.4.0-rc.2` (verified on DSH 0.4.0-rc.2). This range is declared in `engines.dsh`; Plugin Manager refuses to load the plugin on incompatible DSH versions and shows the required range instead of crashing.
- Windows with Microsoft Word 2016 or newer for faithful PDF export (the only renderer guaranteed to match Word layout). LibreOffice is used as a fallback for PDF export when Word is missing, but page breaks and fonts can differ.
- A Python 3.10+ interpreter with `python-docx`, `lxml` and `Pillow`. By default the plugin uses the Python interpreter bundled with the DeepSeek Harness runtime and finds it through `DSH_HOME`; set the `pythonPath` plugin option to override.
- PowerShell 5.1 (`C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe`) for the Word COM export and the built-in Windows PDF rasterizer.
- `pypdf` 7.3.1 is vendored under `engine/_vendor` (BSD-3-Clause, license retained) so direct PDF verification works offline with nothing to install.

## Repository layout

```
index.js                 Host plugin: registers tools, finds Python, invokes the engine
cordis.patch.yml         Loader rows
engine/word_engine.py    JSON stdin/stdout CLI (create/read/edit/export/preview/verify)
engine/create.py         document builder (themes, styles, blocks)
engine/read.py           structured reader (JSON/markdown/outline/text)
engine/edit.py           targeted editor
engine/formula.py        LaTeX/MathML → OMML
engine/render.py         Word/LibreOffice → PDF, PDF → PNG
engine/pdf_verify.py     direct PDF verification (pypdf)
engine/scripts/*.ps1     Word COM export and Windows.Data.Pdf rasterizer
engine/_vendor/pypdf     vendored PDF parser (BSD-3-Clause)
skill/SKILL.md           the wordx-docs agent skill
docs/DETAIL.md           Plugin Manager detail page
docs/PDF_VERIFY.md       PDF verification checks, parameters and measurements
tests/                   engine tests and fixtures
```

## Example

`examples/demo_spec.json` is a complete document specification covering typography, inline formatting, lists, a merged/shaded table, images, numbered LaTeX equations, a table of contents, page-number fields and a landscape section. `examples/make_example.py` rebuilds it through the same engine the tools use:

```powershell
$py = "C:\Users\<user>\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
& $py examples\make_example.py
```

The checked-in `examples/Word-Forge-能力演示.docx` and its `.pdf` were produced this way and verified page by page from Word-rendered screenshots.

## Tests

All suites are plain `unittest` and run with the bundled interpreter:

```powershell
$py = "C:\Users\<user>\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
$env:PYTHONUTF8 = "1"
& $py tests\test_engine.py      # create/read/edit CLI contract (5 tests)
& $py tests\test_read.py        # structured reader (26 tests)
& $py tests\test_formula.py     # LaTeX/MathML/OMML conversion (61 tests)
& $py tests\test_render.py      # Word → PDF → PNG pipeline (13 tests, 1 skipped without LibreOffice)
& $py tests\test_pdf_verify.py  # direct PDF verification (8 tests)
```

PDF/screenshot tests need Microsoft Word on the machine; the render tests skip those assertions when no renderer is available.

## Install (local development)

From the DSH Web UI: **Plugins → Add plugin → local directory** and pick this folder, or use the `plugin_manager` agent tool with `action: install_bundle` and this directory as the target.

## Known limitations

- PDF and screenshots require Microsoft Word (recommended) or LibreOffice; the engine reports a structured error when neither exists.
- Direct PDF verification checks content and structure only. It cannot judge spacing, clipping, line breaks, glyph shapes or line weights; column layouts and complex tables may extract in a different order, and equations usually do not extract as readable text.
- Word COM is a single-instance automation server: concurrent previews are serialized by Word, and the exporter never quits a Word instance it did not start.
- Formula support covers a practical LaTeX subset and MathML through the Office `MML2OMML.XSL` stylesheet; exotic LaTeX packages are not supported.
- Reading does not interpret tracked changes, comments, footnotes or content controls; it reports the visible story.
- Paragraph indices are a snapshot: structural edits shift later indices, so read again after inserting or deleting blocks.

## License

MIT. Vendored `pypdf` is BSD-3-Clause; see `engine/_vendor/pypdf/LICENSE`. See [LICENSE](LICENSE) for this project.

## Install from GitHub / npm

Once the repository is public it can be installed straight from GitHub (no npm registry needed):

- In the Plugins page choose "Add plugin" and enter `github:Almost-Noob/dsh-wordx`, or
- use the `plugin_manager` tool with `action: install_bundle` and `target: "github:Almost-Noob/dsh-wordx"`.

The package is also prepared for the npm registry: `package.json` has a `dsh.bundle.patch`
manifest, `files`, and `publishConfig.access: "public"`. After `npm login`, publish with
`npm publish`, then users can install `dsh-wordx` (or `@scope/dsh-wordx`) through the same
plugin manager / Plugins page. If the npm name is taken, publish under your npm scope.

Word Forge is not affiliated with or endorsed by Microsoft or DeepSeek.

---

# Word Forge（中文说明）

Word Forge 是 DeepSeek Harness 的 Word 文档插件：让 agent 直接生成、读取、修改 `.docx`，并通过 Word 渲染的 PDF 做**文本 + 几何联合校验**，只有几何解析识别不了的视觉问题才用截图。

## 工具

| 工具 | 作用 |
|---|---|
| `wordx_create` | 按 JSON 规格生成文档：主题、页面、样式、页眉页脚、段落/标题/列表/表格/图片/公式/目录/分节 |
| `wordx_read` | 读结构：段落索引、样式、大纲、run 格式、表格合并、节、页眉页脚、图片、公式；或 Markdown/大纲/纯文本 |
| `wordx_edit` | 按索引有序编辑：改文字/格式、插入块、删除、表格单元格/合并、样式、页面、页眉页脚 |
| `wordx_preview` | Word 导出 PDF、刷新目录/页码域，按页渲染 PNG 截图 |
| `wordx_export_pdf` | 只导出 PDF 并返回页数 |
| `wordx_verify_pdf` | 直接解析 PDF：页数/尺寸/文本/字体/目录页码/一致性 + 页边距/对齐/行距/溢出/重叠/表格图片框；默认文本+几何一起跑，可按页 |

## 核验优先级（插件自带技能 `wordx-docs` 强制规则）

1. 先跑 `wordx_verify_pdf`（默认 `layout: true`）——文本与几何同时校验，最高优先级；
2. 有几何 error 先修复，不要急着截图；
3. 只有几何盲区（颜色、字体形状、公式外观、图片内容、整体美观）才 `wordx_preview` + `read_image`，细节页用 `width: 2400`。

## 安装

- DSH **Plugins → Add plugin** 输入 `dsh-wordx`（或 `@almost_noob/dsh-wordx`）；
- 或 `plugin_manager`：`action: install_bundle`、`target: "dsh-wordx"`；
- 也可从 GitHub：`target: "github:Almost-Noob/dsh-wordx"`。

## 环境要求

- DeepSeek Harness `^0.4.0-rc.2`（已在 DSH 0.4.0-rc.2 实测）。版本范围声明在 `package.json` 的 `engines.dsh` 中；在不兼容的 DSH 版本上，插件管理器会拒绝加载并显示所需版本范围（类似“此插件与当前 DSH 版本不兼容”提示），而不是运行后崩溃。
- Windows + Microsoft Word 2016+（PDF/截图用 Word COM；无 Word 时 LibreOffice 回退导出 PDF）；需要用户自己授权的 Office，不随插件分发。
- Python 3.10+，含 `python-docx`、`lxml`、`Pillow`；默认使用 DSH 自带运行时。
- `pypdf` 已 vendored 在 `engine/_vendor`（BSD-3-Clause），无需安装。

## 测试

```powershell
$py = "C:\Users\<user>\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
$env:PYTHONUTF8 = "1"
& $py tests\test_engine.py      # 5
& $py tests\test_read.py        # 26
& $py tests\test_formula.py     # 61
& $py tests\test_render.py      # 13（1 跳过）
& $py tests\test_pdf_verify.py  # 8
& $py tests\test_pdf_layout.py  # 7
```

## 许可证与声明

MIT。第三方组件与许可证见 `THIRD_PARTY_NOTICES.md`；本项目与 Microsoft、DeepSeek 无隶属或背书关系。

English documentation: [README.md](README.md)
## DSH Plugin listing / 收录声明

This project authorizes DSH Plugin (https://dsh-plugin.org/) to list this repository and display plugin information on that site.

本项目授权 [DSH Plugin](https://dsh-plugin.org/) 收录本仓库，并在该站展示插件信息。

Install from npm:

```powershell
dsh plugin --profile web add dsh-wordx
```

Install from source:

```powershell
dsh plugin --profile web add github:Almost-Noob/dsh-wordx
```
