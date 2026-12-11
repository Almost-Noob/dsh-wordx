"""Word Forge engine command line.

Every command reads one JSON object from stdin and writes one JSON object to
stdout.  Diagnostics go to stderr.  The plugin always invokes this module
through the Python interpreter that has ``python-docx`` and ``lxml``
installed; see ``doctor`` for what the environment provides.
"""

from __future__ import annotations

import argparse
import platform
import sys
import traceback
from pathlib import Path

from common import EngineError, emit, read_request

ENGINE_DIR = Path(__file__).resolve().parent


def run_doctor(request: dict) -> dict:
    import json
    import shutil
    import zipfile

    info: dict = {
        "ok": True,
        "python": sys.version,
        "executable": sys.executable,
        "platform": platform.platform(),
        "engineDir": str(ENGINE_DIR),
        "packages": {},
        "render": {},
    }
    for module_name, package in (("docx", "python-docx"), ("lxml", "lxml"), ("PIL", "Pillow")):
        try:
            module = __import__(module_name)
            info["packages"][package] = getattr(module, "__version__", "installed")
        except ImportError:
            info["packages"][package] = None

    word_candidates = [
        Path(r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"),
        Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE"),
        Path(r"C:\Program Files\Microsoft Office\Office16\WINWORD.EXE"),
    ]
    word = next((str(path) for path in word_candidates if path.is_file()), None)
    if word is None:
        try:
            import winreg

            with winreg.OpenKey(
                winreg.HKEY_LOCAL_MACHINE,
                r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE",
            ) as key:
                word = winreg.QueryValueEx(key, None)[0]
        except OSError:
            word = None
    info["render"]["wordPath"] = word
    info["render"]["libreOffice"] = shutil.which("soffice") or shutil.which("soffice.exe")
    info["render"]["powershell"] = (
        str(Path(r"C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe"))
        if Path(r"C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe").is_file()
        else shutil.which("powershell")
    )
    xsl_candidates = [
        Path(r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL"),
        Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL"),
        Path(r"C:\Program Files\Microsoft Office\Office16\MML2OMML.XSL"),
    ]
    info["render"]["mml2omml"] = next((str(path) for path in xsl_candidates if path.is_file()), None)
    info["ok"] = bool(info["packages"].get("python-docx") and info["packages"].get("lxml"))
    return info


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="word_engine")
    parser.add_argument(
        "command",
        choices=["create", "read", "edit", "export", "preview", "verify", "doctor"],
        help="engine operation",
    )
    args = parser.parse_args(argv)
    try:
        request = read_request()
        request.setdefault("command", args.command)
        if args.command == "doctor":
            result = run_doctor(request)
        elif args.command == "create":
            from create import create_document

            result = create_document(request)
        elif args.command == "read":
            from read import read_document

            result = read_document(request)
        elif args.command == "edit":
            from edit import edit_document

            result = edit_document(request)
        elif args.command == "export":
            from render import export_pdf_command

            result = export_pdf_command(request)
        elif args.command == "preview":
            from render import preview_command

            result = preview_command(request)
        elif args.command == "verify":
            from pdf_verify import verify_pdf

            result = verify_pdf(request)
        else:  # pragma: no cover - argparse already restricts the choices
            raise EngineError(f"unknown command {args.command}", "BAD_COMMAND")
        emit(result)
        return 0
    except EngineError as error:
        emit({"ok": False, "error": error.to_dict()})
        return 1
    except FileNotFoundError as error:
        emit({"ok": False, "error": {"code": "FILE_NOT_FOUND", "message": str(error)}})
        return 1
    except PermissionError as error:
        emit({"ok": False, "error": {"code": "PERMISSION_DENIED", "message": str(error)}})
        return 1
    except Exception as error:  # noqa: BLE001 - the CLI must always answer in JSON
        traceback.print_exc(file=sys.stderr)
        emit({"ok": False, "error": {"code": "ENGINE_CRASH", "message": str(error)}})
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
