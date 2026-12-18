"""Read-only dependency and renderer discovery for Deck Forge."""
from __future__ import annotations

import argparse
import importlib
import importlib.metadata
import json
import os
import shutil
import sys

from fg_common import utc_now


def _version(mod: str) -> str | None:
    try:
        return importlib.metadata.version(mod)
    except Exception:
        try:
            m = importlib.import_module(mod)
            return getattr(m, "__version__", None)
        except Exception:
            return None


def doctor_report() -> dict:
    mods = {}
    for label, mod, dist in [
        ("python-pptx", "pptx", "python-pptx"), ("Pillow", "PIL", "Pillow"), ("lxml", "lxml", "lxml"),
        ("pypdf", "pypdf", "pypdf"), ("python-docx", "docx", "python-docx"),
        ("openpyxl", "openpyxl", "openpyxl"), ("XlsxWriter", "xlsxwriter", "XlsxWriter"),
        ("PyMuPDF", "fitz", "PyMuPDF"), ("pypdfium2", "pypdfium2", "pypdfium2"),
    ]:
        try:
            importlib.import_module(mod)
            mods[label] = {"available": True, "version": _version(dist)}
        except Exception as e:
            mods[label] = {"available": False, "error": type(e).__name__}
    try:
        from fg_render import _discover_libreoffice, _discover_rasterizers
        lo = _discover_libreoffice()
        raster = _discover_rasterizers()
    except Exception as e:
        lo, raster = [], {"error": str(e)}
    powershell = shutil.which("powershell.exe") or shutil.which("powershell") or shutil.which("pwsh")
    office = [p for p in (r"C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE",
                          r"C:\Program Files (x86)\Microsoft Office\root\Office16\POWERPNT.EXE",
                          r"C:\Program Files\Microsoft Office\Office16\POWERPNT.EXE") if os.path.isfile(p)]
    return {
        "schema_version": "deck-forge-doctor/v1", "checked_at": utc_now(),
        "python": sys.version.split()[0], "executable": sys.executable, "platform": sys.platform,
        "modules": mods,
        "libreoffice_candidates": lo,
        "powerpoint": {"platform_windows": os.name == "nt", "powershell": powershell, "office_exe": office,
                       "note": "PowerPoint COM export is attempted only on Windows when powershell is present."},
        "rasterizers": raster,
        "recommended_backend": ("powerpoint-com" if os.name == "nt" and powershell else
                                ("libreoffice" if lo else "none found")),
        "notes": [
            "Generation/editing needs python-pptx, Pillow and lxml. Rendering additionally needs LibreOffice/PowerPoint and a PDF rasterizer unless the Windows PowerPoint backend exports PNGs directly.",
            "If a renderer is missing, record the concrete blocker as partial; never fabricate a PDF or preview PNG.",
        ],
    }


def cmd_doctor(args) -> int:
    print(json.dumps(doctor_report(), ensure_ascii=False, indent=2))
    return 0


def add_doctor_parser(sub):
    p = sub.add_parser("doctor", help="report dependency and renderer availability (read-only)")
    p.set_defaults(func=cmd_doctor)
    return p
