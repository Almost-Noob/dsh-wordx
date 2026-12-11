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
