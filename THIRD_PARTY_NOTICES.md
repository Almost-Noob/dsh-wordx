# Third-party notices

Word Forge is MIT-licensed. It depends on these permissively licensed components:

- python-docx (MIT) - https://github.com/python-openxml/python-docx
- lxml (BSD-3-Clause) - https://lxml.de/
- Pillow (HPND/MIT-style) - https://python-pillow.org/
- pypdf (BSD-3-Clause) - https://github.com/py-pdf/pypdf ; vendored at engine/_vendor/pypdf with its LICENSE file.

At runtime on Windows it may use Microsoft Word through COM to export PDFs, and the
Office installation's MML2OMML.XSL stylesheet to convert MathML. Neither is bundled
or redistributed; users need their own licensed Microsoft Office installation.

The example PDF was removed from the repository because Word embeds subsets of
locally installed Microsoft fonts into exported PDFs. Regenerate it locally with
`python examples/make_example.py` if needed.

Word Forge is not affiliated with or endorsed by Microsoft or DeepSeek.
