"""Rebuild the Word Forge demo document and its PDF from ``demo_spec.json``.

Run it with the interpreter that has python-docx, lxml and Pillow installed
(the DeepSeek Harness bundled runtime works):

    python examples/make_example.py

It drives the same engine the ``wordx_*`` tools use, so the result is
identical to an agent calling ``wordx_create`` and ``wordx_preview``.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO / "engine"))

from create import create_document  # noqa: E402
from render import preview_command  # noqa: E402

DOCX = "examples/Word-Forge-能力演示.docx"


def main() -> int:
    spec = json.loads((REPO / "examples" / "demo_spec.json").read_text(encoding="utf-8"))
    created = create_document({
        "baseDir": str(REPO),
        "path": DOCX,
        "overwrite": True,
        "spec": spec,
    })
    print(json.dumps(created, ensure_ascii=False, indent=2))
    preview = preview_command({
        "baseDir": str(REPO),
        "path": DOCX,
        "width": 1200,
    })
    print(json.dumps(preview, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
