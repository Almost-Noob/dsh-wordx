# Word Forge

Word Forge is a DeepSeek Harness plugin for authoring, reading and editing Microsoft Word documents with real typographic control — and for checking the rendered result instead of trusting the source XML.

## Capabilities

**Create (`wordx_create`)** — documents are described as JSON with a theme, page setup, style overrides and a body of typed blocks:

- themes `chinese-report`, `academic`, `business`, `minimal` (or a custom theme object) with sensible Chinese/Latin font pairing, heading hierarchy with outline levels, captions, quote and table styles.
- page size (A4/A3/A5/B5/Letter/Legal/16K or explicit size), orientation, margins, columns, page-number format, mirrored/different first page, per-section page setup.
- paragraphs with inline rich text (`**bold**`, `*italic*`, `~~strike~~`, `` `code` ``, `[link](url)` or explicit runs), alignment, line spacing, space before/after, first-line/left/right indentation (including Chinese character units), keep-with-next, page-break-before, outline level, tabs, shading and borders.
- headings 1–9 and Title/Subtitle that produce a real Word heading outline (the table of contents field picks them up).
- bullet and numbered lists, nested levels.
- tables with header rows, repeated header rows, zebra shading, per-column widths and alignment, cell shading, cell borders and padding, horizontal/vertical merges, vertical alignment and captions.
- images with width/height, aspect-ratio preservation, automatic content-width scaling, alignment, captions and alt text.
- equations from a LaTeX subset, MathML (through Office's `MML2OMML.XSL`) or raw OMML, displayed centered or numbered with `(n)` alignment.
- automatic table of contents field, page numbers via `{page}` / `{pages}` field templates in header and footer, section breaks, page breaks, horizontal rules and spacers.
- document properties (title, subject, author, keywords).

**Read (`wordx_read`)** — structure-aware JSON: body paragraph indices with style, outline level, text and explicit run formatting; tables with grid spans, vertical merges, shading and alignment; sections and page setup; headers/footers with field detection; images with sizes; formula count; cached page/word counts. Also Markdown, heading outline and plain-text views.

**Edit (`wordx_edit`)** — ordered operations against the indices `wordx_read` reports: replace text across runs while keeping formatting, set or re-style paragraph text, apply paragraph/run formatting, insert new blocks before/after any paragraph, delete paragraphs or ranges, edit table cells, merge cells, add or change styles, change page setup and headers/footers, and set document properties. Saves in place atomically, or to another path.

**Verify (`wordx_preview`, `wordx_export_pdf`, `wordx_verify_pdf`)** — the engine exports through Microsoft Word automation: it refreshes fields (so the TOC and page numbers are final), computes the page count and writes a PDF. `wordx_preview` rasterizes requested pages to PNG; the agent inspects those images only for what geometry cannot judge. `wordx_verify_pdf` parses the same PDF directly and runs text checks (page count, text coverage, expected strings, TOC page numbers, stale PDF) **and geometry checks together by default**: body margins, alignment, line gaps, text overlap/overflow, table grids and image boxes, plus DOCX table/image counts. It is the primary layout gate and costs a fraction of screenshot tokens; page details can be limited to selected pages while cross-checks stay whole-document.

## Usage sketch

```text
wordx_create   path="report.docx" spec={theme:"chinese-report", blocks:[...]}
wordx_preview  path="report.docx"              → PDF + page PNGs
wordx_verify_pdf path="report.pdf" docx="report.docx" pages=[3] expect=["三、公式"]
read_image     report.docx page-003.png …      → visual inspection
wordx_edit     path="report.docx" operations=[{op:"replace", find:"初稿", replace:"正式稿"}]
wordx_preview  path="report.docx" pages=[3]    → confirm the change
```

Loading the bundled `wordx-docs` skill gives the model the complete field reference, edit-operation shapes and this workflow.

## Requirements and behavior

- **PDF and screenshots:** Microsoft Word 2016+ on Windows gives Word-faithful output. When Word is not installed the engine falls back to LibreOffice for PDF export and says so in the result; screenshots still use the built-in Windows PDF rasterizer.
- **Python:** the plugin uses the Python interpreter bundled with the DeepSeek Harness runtime (`DSH_HOME/dsh-runtimes/.../python`). A custom interpreter can be configured with the `pythonPath` plugin option; it needs `python-docx`, `lxml` and `Pillow`.
- **Direct PDF verification:** `pypdf` 7.3.1 is vendored in the package (BSD-3-Clause), so no extra installation is required.
- **No network access and no package installation** happens at runtime.
- Word automation is used read-only: documents are opened read-only, Word is hidden, and the exporter only closes Word instances it started itself.
- Paragraph indices are a snapshot. Inserting or deleting blocks shifts later indices, so read the document again after structural edits.
- Reading covers the main story, headers, footers and tables; tracked changes, comments, footnotes and content controls are not interpreted.
- Equation support covers a practical LaTeX subset plus MathML/OMML; arbitrary LaTeX packages and macros are not supported.
- Direct PDF verification checks content and structure only; it cannot judge spacing, clipping, line breaks, glyph shapes or line weights, and column/complex-table text may extract out of order.

## Verification

The plugin was exercised end to end on this machine: created documents with Chinese/English typography, tables with merged cells and shading, images, equations, TOC and page numbers; exported them through Microsoft Word; rasterized the pages and compared them against the intended layout; and parsed the exported PDFs to verify page count/sizes, text coverage, font embedding, TOC page numbers and stale-PDF detection. Engine tests cover create/read/edit/render, formula conversion and direct PDF verification (113 tests total).
