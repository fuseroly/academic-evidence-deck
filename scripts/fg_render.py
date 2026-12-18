"""Real PPTX → PDF → per-slide PNG export with backend discovery and verification."""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

from fg_common import (EMU_PER_INCH, ForgeError, atomic_write_json, atomic_write_text, read_json,
                       sha256_file, tail, utc_now)
from fg_inspect import inspect_pptx

PNG_SIG = b"\x89PNG\r\n\x1a\n"

THEME_TOKEN_RE = re.compile(r"^\+[a-zA-Z]+-[a-zA-Z0-9]+$")


def _installed_font_names_windows():
    try:
        import winreg
        names = set()
        for root, path in ((winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
                           (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts")):
            try:
                with winreg.OpenKey(root, path) as k:
                    i = 0
                    while True:
                        try:
                            name, value, _typ = winreg.EnumValue(k, i)
                        except OSError:
                            break
                        base = re.sub(r"\s*\((TrueType|OpenType|All res|Type 1|Vector|Raster|ATM|TrueType Collection)\)\s*$", "", name, flags=re.I).strip()
                        if base:
                            names.add(base)
                        i += 1
            except OSError:
                pass
        return sorted(names), "windows-registry"
    except Exception:
        return [], None


def _font_availability(fonts: list[str]) -> tuple[dict, str | None]:
    result = {}
    if not fonts:
        return result, None
    if os.name == "nt":
        installed, method = _installed_font_names_windows()
        if installed:
            low = {x.lower(): x for x in installed}
            for f in fonts:
                hit = low.get(f.strip().lower())
                result[f] = {"available": bool(hit), "installed_family": hit, "method": method}
            return result, method
    fc_match = shutil.which("fc-match")
    if fc_match:
        for f in fonts:
            run = _run_subprocess([fc_match, "-f", "%{family}|%{file}", f], timeout=12)
            out = (run.get("stdout_tail") or "").strip()
            matched, path = (out.split("|", 1) + [""])[:2] if "|" in out else (out, "")
            fams = [x.strip().lower() for x in matched.split(",") if x.strip()]
            exact = f.strip().lower() in fams
            result[f] = {"available": True if exact else None, "match_exact": exact,
                         "matched_family": matched, "matched_file": path, "method": "fc-match"}
        return result, "fc-match"
    for f in fonts:
        result[f] = {"available": None, "method": "unavailable"}
    return result, None


def font_record_for_pptx(pptx_path: str | Path, renderer: dict | None = None) -> dict:
    """Inspect requested/theme/embedded fonts and record availability without inventing substitution facts."""
    import zipfile
    from xml.etree import ElementTree as ET
    from fg_inspect import _theme_from_zip
    p = Path(pptx_path).resolve()
    theme = _theme_from_zip(p)
    literal = set()
    embedded_files = []
    with zipfile.ZipFile(p) as z:
        for n in z.namelist():
            if n.startswith("ppt/fonts/") and not n.endswith("/"):
                embedded_files.append(n)
            if (n.startswith("ppt/slides/slide") or n.startswith("ppt/charts/chart") or n.startswith("ppt/notesSlides/notesSlide")) and n.endswith(".xml"):
                try:
                    txt = z.read(n).decode("utf-8", errors="ignore")
                    for m in re.finditer(r'typeface="([^"]+)"', txt):
                        tf = m.group(1).strip()
                        if tf and not THEME_TOKEN_RE.match(tf):
                            literal.add(tf)
                except Exception:
                    pass
    theme_fonts = {k: v for k, v in theme.get("fonts", {}).items() if v}
    requested = sorted(set(literal) | set(theme_fonts.values()))
    avail, method = _font_availability(requested)
    missing = [f for f in requested if avail.get(f, {}).get("available") is False]
    unverified = [f for f in requested if avail.get(f, {}).get("available") is None]
    likely_substitution = [f for f in requested if avail.get(f, {}).get("match_exact") is False]
    rec = {
        "schema_version": "deck-forge-font-record/v1", "checked_at": utc_now(),
        "pptx": str(p), "pptx_sha256": sha256_file(p),
        "theme_fonts": theme_fonts,
        "literal_fonts_referenced_in_slides_charts_notes": sorted(literal),
        "requested_fonts_all": requested,
        "embedded_font_files": embedded_files,
        "font_embedding_status": "embedded_files_present" if embedded_files else "no_embedded_font_files_found_in_ppt/fonts",
        "availability_method": method,
        "availability": avail,
        "confirmed_missing_by_local_font_database": missing,
        "unverified_availability": unverified,
        "likely_substitution_by_fontconfig": likely_substitution,
        "renderer": renderer or {},
        "substitution_observed": "not automatically certified; inspect rendered PNGs for glyph/substitution defects",
        "limitations": [
            "Theme font names may be cloud or application-provided and need not appear in the OS font registry.",
            "fc-match availability is exact-family matching against the first fontconfig result; it is a discovery aid, not proof of PowerPoint glyph rendering.",
            "Absence from local font databases does not prove the renderer failed to substitute an acceptable font; visual review of the actual PNGs remains required.",
        ],
    }
    return rec


def _cmd_version(cmd: list[str], timeout=12) -> str:
    try:
        p = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=timeout,
                           text=True, encoding="utf-8", errors="replace")
        first = next((ln.strip() for ln in (p.stdout or "").splitlines() if ln.strip()), "")
        return first[:240]
    except Exception:
        return ""


def _discover_libreoffice() -> list[str]:
    cands = []
    for env in ("SOFFICE", "LIBREOFFICE"):
        v = os.environ.get(env)
        if v:
            cands.append(v)
    for name in ("soffice", "libreoffice", "soffice.bin"):
        p = shutil.which(name)
        if p:
            cands.append(p)
    cands += [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/bin/libreoffice", "/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice",
        "/usr/local/bin/libreoffice", "/opt/libreoffice/program/soffice", "/snap/bin/libreoffice",
    ]
    out = []
    for c in cands:
        p = Path(c)
        if p.is_file() and str(p.resolve()) not in out:
            out.append(str(p.resolve()))
    return out


def _discover_rasterizers():
    res = {"fitz": None, "pypdfium2": None, "pdftoppm": [], "mutool": [], "magick": []}
    for mod in ("fitz", "pypdfium2"):
        try:
            __import__(mod)
            res[mod] = mod
        except Exception:
            pass
    for name, key in (("pdftoppm", "pdftoppm"), ("mutool", "mutool"), ("magick", "magick")):
        p = shutil.which(name)
        if p:
            res[key].append(p)
        for env in (name.upper(), name.upper().replace("PDFTOPPPM", "PDFTOPPM")):
            pass
    for env, key in (("PDFTOPPM", "pdftoppm"), ("MUTOOL", "mutool")):
        v = os.environ.get(env)
        if v and Path(v).is_file() and v not in res[key]:
            res[key].append(v)
    cands = {
        "pdftoppm": [r"C:\Program Files\poppler\Library\bin\pdftoppm.exe",
                     r"C:\Program Files\Poppler\bin\pdftoppm.exe", "/usr/local/bin/pdftoppm",
                     "/opt/homebrew/bin/pdftoppm"],
        "mutool": ["/usr/local/bin/mutool", "/opt/homebrew/bin/mutool"],
    }
    for key, arr in cands.items():
        for c in arr:
            if Path(c).is_file() and c not in res[key]:
                res[key].append(c)
    return res


def _clean_old_previews(preview_dir: Path):
    preview_dir.mkdir(parents=True, exist_ok=True)
    for pat in ("slide-*.png", "contact_sheet.png"):
        for f in preview_dir.glob(pat):
            try:
                f.unlink()
            except Exception:
                pass


def _run_subprocess(cmd: list[str], *, timeout=300, cwd=None) -> dict:
    t0 = time.time()
    try:
        p = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=timeout,
                           cwd=cwd, text=True, encoding="utf-8", errors="replace")
        return {"command": cmd, "returncode": p.returncode, "elapsed_s": round(time.time() - t0, 3),
                "stdout_tail": tail(p.stdout), "stderr_tail": tail(p.stderr), "timed_out": False}
    except subprocess.TimeoutExpired as e:
        return {"command": cmd, "returncode": None, "elapsed_s": round(time.time() - t0, 3),
                "stdout_tail": tail(e.stdout), "stderr_tail": tail(e.stderr), "timed_out": True,
                "error": f"timed out after {timeout}s"}
    except Exception as e:
        return {"command": cmd, "returncode": None, "elapsed_s": round(time.time() - t0, 3),
                "stdout_tail": "", "stderr_tail": "", "timed_out": False, "error": str(e)}


def _libreoffice_export(exe: str, pptx: Path, pdf_out: Path, timeout=240) -> tuple[dict, dict]:
    tmp = Path(tempfile.mkdtemp(prefix="forge_lo_"))
    profile = tmp / "profile"
    outdir = tmp / "out"
    outdir.mkdir(parents=True, exist_ok=True)
    try:
        uri = profile.resolve().as_uri()
        cmd = [exe, "--headless", "--nologo", "--nodefault", "--nolockcheck", "--norestore",
               "--nofirststartwizard", f"-env:UserInstallation={uri}", "--convert-to", "pdf",
               "--outdir", str(outdir), str(pptx)]
        run = _run_subprocess(cmd, timeout=timeout)
        pdfs = sorted(outdir.glob("*.pdf"), key=lambda p: p.stat().st_mtime, reverse=True)
        if run.get("returncode") == 0 and pdfs and pdfs[0].stat().st_size > 500:
            pdf_out.parent.mkdir(parents=True, exist_ok=True)
            tmp_out = pdf_out.with_name(pdf_out.name + f".tmp-{os.getpid()}")
            shutil.copy2(pdfs[0], tmp_out)
            os.replace(tmp_out, pdf_out)
            run["produced_pdf"] = str(pdf_out)
            return run, {"backend": "libreoffice", "exe": exe, "version": _cmd_version([exe, "--version"])}
        run["error"] = run.get("error") or "LibreOffice exited without a usable PDF"
        return run, {"backend": "libreoffice", "exe": exe, "version": _cmd_version([exe, "--version"])}
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _ps_quote(s: str) -> str:
    return "'" + str(s).replace("'", "''") + "'"


def _powerpoint_export(pptx: Path, pdf_out: Path, preview_dir: Path, slide_count: int,
                       width_in: float, height_in: float, dpi: int, timeout=300) -> tuple[dict, dict]:
    """Export through the installed Microsoft PowerPoint COM automation object."""
    if os.name != "nt":
        return {"error": "PowerPoint COM is only available on Windows"}, {"backend": "powerpoint"}
    powershell = shutil.which("powershell.exe") or shutil.which("powershell") or shutil.which("pwsh")
    if not powershell:
        return {"error": "PowerShell executable not found"}, {"backend": "powerpoint"}
    tmp = Path(tempfile.mkdtemp(prefix="forge_ppt_"))
    script = tmp / "export.ps1"
    pdf_tmp = tmp / "rendered.pdf"
    wpx = max(320, int(round(width_in * dpi)))
    hpx = max(200, int(round(height_in * dpi)))
    lines = [
        "$ErrorActionPreference='Stop'",
        "$app=$null; $pres=$null",
        "try {",
        "  $app=New-Object -ComObject PowerPoint.Application",
        f"  Write-Output ('POWERPOINT_VERSION=' + $app.Version)",
        f"  $pres=$app.Presentations.Open({_ps_quote(str(pptx))},$true,$true,$false)",
        f"  $pres.SaveAs({_ps_quote(str(pdf_tmp))},32)",
    ]
    for i in range(1, slide_count + 1):
        target = preview_dir / f"slide-{i:03d}.png"
        lines.append(f"  $pres.Slides.Item({i}).Export({_ps_quote(str(target))},'PNG',{wpx},{hpx})")
    lines += [
        "  $pres.Close(); $pres=$null",
        "  Write-Output 'POWERPOINT_EXPORT_OK'",
        "} finally {",
        "  if ($pres -ne $null) { try { $pres.Close() } catch {} }",
        "  if ($app -ne $null) { try { $app.Quit() } catch {}; try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch {} }",
        "}",
    ]
    script.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    run = _run_subprocess([powershell, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                           "-File", str(script)], timeout=timeout)
    version = ""
    if run.get("stdout_tail"):
        m = re.search(r"POWERPOINT_VERSION=([^\r\n]+)", run["stdout_tail"])
        if m:
            version = "Microsoft PowerPoint " + m.group(1).strip()
    try:
        if run.get("returncode") == 0 and pdf_tmp.is_file() and pdf_tmp.stat().st_size > 500:
            pdf_out.parent.mkdir(parents=True, exist_ok=True)
            tmp_out = pdf_out.with_name(pdf_out.name + f".tmp-{os.getpid()}")
            shutil.copy2(pdf_tmp, tmp_out)
            os.replace(tmp_out, pdf_out)
            run["produced_pdf"] = str(pdf_out)
        else:
            run["error"] = run.get("error") or "PowerPoint COM exited without a usable PDF"
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return run, {"backend": "powerpoint-com", "exe": powershell, "version": version}


def _normalize_pdftoppm_outputs(files: list[Path], preview_dir: Path, slide_count: int) -> list[Path]:
    """Rename pdftoppm/mutool outputs to slide-NNN.png in numeric page order."""
    def key(p):
        m = re.search(r"(\d+)(?=\.[^.]+$)", p.name)
        return (int(m.group(1)) if m else 10**9, p.name)
    files = sorted(files, key=key)
    out = []
    # Move through temporary names first to avoid collisions (slide-1 → slide-001).
    staged = []
    for i, f in enumerate(files, 1):
        t = preview_dir / f".stage-{i:03d}.png"
        shutil.copy2(f, t)
        staged.append((t, preview_dir / f"slide-{i:03d}.png"))
    for t, dest in staged:
        os.replace(t, dest)
        out.append(dest)
    return out


def _rasterize_pdf(pdf: Path, preview_dir: Path, dpi: int, slide_count: int) -> dict:
    preview_dir.mkdir(parents=True, exist_ok=True)
    raster = _discover_rasterizers()
    attempts = []
    # 1) PyMuPDF
    if raster["fitz"]:
        try:
            import fitz
            doc = fitz.open(str(pdf))
            if doc.page_count != slide_count:
                attempts.append({"backend": "pymupdf", "error": f"PDF page_count {doc.page_count} != {slide_count}"})
            else:
                zoom = dpi / 72.0
                for i, page in enumerate(doc):
                    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                    out = preview_dir / f"slide-{i + 1:03d}.png"
                    pix.save(str(out))
                doc.close()
                return {"ok": True, "backend": "pymupdf", "attempts": attempts + [{"backend": "pymupdf", "ok": True}]}
        except Exception as e:
            attempts.append({"backend": "pymupdf", "error": f"{type(e).__name__}: {e}"})
    # 2) pypdfium2
    if raster["pypdfium2"]:
        try:
            import pypdfium2 as pdfium
            doc = pdfium.PdfDocument(str(pdf))
            if len(doc) != slide_count:
                attempts.append({"backend": "pypdfium2", "error": f"PDF pages {len(doc)} != {slide_count}"})
            else:
                scale = dpi / 72.0
                for i in range(len(doc)):
                    page = doc[i]
                    bitmap = page.render(scale=scale)
                    image = bitmap.to_pil()
                    image.save(preview_dir / f"slide-{i + 1:03d}.png")
                doc.close()
                return {"ok": True, "backend": "pypdfium2", "attempts": attempts + [{"backend": "pypdfium2", "ok": True}]}
        except Exception as e:
            attempts.append({"backend": "pypdfium2", "error": f"{type(e).__name__}: {e}"})
    # 3) pdftoppm
    for exe in raster["pdftoppm"]:
        tmp = Path(tempfile.mkdtemp(prefix="forge_ppm_"))
        try:
            prefix = tmp / "page"
            run = _run_subprocess([exe, "-png", "-r", str(dpi), str(pdf), str(prefix)], timeout=180)
            files = sorted(tmp.glob("page-*.png"))
            if run.get("returncode") == 0 and len(files) == slide_count:
                _normalize_pdftoppm_outputs(files, preview_dir, slide_count)
                return {"ok": True, "backend": "pdftoppm", "exe": exe, "attempts": attempts + [
                    {"backend": "pdftoppm", "ok": True, "stderr_tail": run.get("stderr_tail", "")[:500]}]}
            attempts.append({"backend": "pdftoppm", "exe": exe, "error": run.get("error") or
                             f"returncode={run.get('returncode')} files={len(files)} expected={slide_count}",
                             "stderr_tail": run.get("stderr_tail", "")[:500]})
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    # 4) mutool
    for exe in raster["mutool"]:
        tmp = Path(tempfile.mkdtemp(prefix="forge_mutool_"))
        try:
            run = _run_subprocess([exe, "draw", "-o", str(tmp / "page-%d.png"), "-r", str(dpi), str(pdf)], timeout=180)
            files = sorted(tmp.glob("page-*.png"))
            if run.get("returncode") == 0 and len(files) == slide_count:
                _normalize_pdftoppm_outputs(files, preview_dir, slide_count)
                return {"ok": True, "backend": "mutool", "exe": exe, "attempts": attempts + [{"backend": "mutool", "ok": True}]}
            attempts.append({"backend": "mutool", "exe": exe, "error": run.get("error") or f"returncode={run.get('returncode')} files={len(files)}"})
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    return {"ok": False, "error": "no PDF rasterizer succeeded (need PyMuPDF, pypdfium2, pdftoppm or mutool)",
            "attempts": attempts, "available": {k: v for k, v in raster.items() if v}}


def _pdf_page_count(pdf: Path) -> int | None:
    try:
        from pypdf import PdfReader
        return len(PdfReader(str(pdf)).pages)
    except Exception:
        pass
    try:
        import fitz
        d = fitz.open(str(pdf)); n = d.page_count; d.close(); return n
    except Exception:
        pass
    try:
        data = pdf.read_bytes()
        n = len(re.findall(rb"/Type\s*/Page\b", data))
        return n or None
    except Exception:
        return None


def _make_contact_sheet(previews: list[Path], out_path: Path):
    from PIL import Image, ImageDraw, ImageFont, ImageStat
    if not previews:
        return None
    thumbs = []
    for i, p in enumerate(previews, 1):
        try:
            with Image.open(p) as im:
                im = im.convert("RGB")
                w, h = im.size
                tw = 480
                th = max(1, int(round(h * tw / w)))
                thumbs.append((i, im.resize((tw, th), Image.Resampling.LANCZOS)))
        except Exception:
            continue
    if not thumbs:
        return None
    cols = 3 if len(thumbs) >= 3 else len(thumbs)
    rows = (len(thumbs) + cols - 1) // cols
    tw, th = thumbs[0][1].size
    pad, label_h = 16, 24
    W = cols * tw + (cols + 1) * pad
    H = rows * (th + label_h) + (rows + 1) * pad
    sheet = Image.new("RGB", (W, H), (233, 236, 241))
    dr = ImageDraw.Draw(sheet)
    try:
        font = ImageFont.truetype("DejaVuSans.ttf", 15)
    except Exception:
        font = ImageFont.load_default()
    for idx, (num, im) in enumerate(thumbs):
        r, c = divmod(idx, cols)
        x = pad + c * (tw + pad)
        y = pad + r * (th + label_h + pad)
        sheet.paste(im, (x, y + label_h))
        dr.text((x + 2, y + 2), f"Slide {num}", fill=(35, 45, 60), font=font)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out_path, "PNG", optimize=True)
    return {"path": str(out_path.resolve()), "width": W, "height": H, "thumbnails": len(thumbs)}


def render_deck(pptx_path: str | Path, pdf_path: str | Path | None = None, preview_dir: str | Path | None = None,
                *, dpi: int = 144, report_path: str | Path | None = None,
                backend: str = "auto", make_contact_sheet: bool = True,
                font_record_path: str | Path | None = None) -> dict:
    pptx = Path(pptx_path).resolve()
    if not pptx.is_file():
        raise ForgeError(f"PPTX not found: {pptx}")
    pdf = Path(pdf_path).resolve() if pdf_path else pptx.with_suffix(".pdf")
    pdir = Path(preview_dir).resolve() if preview_dir else pptx.parent / "previews"
    pdf.parent.mkdir(parents=True, exist_ok=True)
    _clean_old_previews(pdir)
    info = inspect_pptx(pptx)
    slide_count = int(info["slide_count"])
    if slide_count <= 0:
        raise ForgeError("cannot render a deck with zero slides")
    pdf_before_sha = sha256_file(pdf) if pdf.exists() else None
    if pdf.exists():
        try:
            pdf.unlink()
        except Exception:
            pass
    started = utc_now()
    t0 = time.time()
    attempts = []
    chosen = None
    report = {"schema_version": "deck-forge-render/v1", "started_at": started,
              "pptx": str(pptx), "pptx_sha256": info["sha256"], "pptx_bytes": pptx.stat().st_size,
              "expected_slide_count": slide_count, "dpi": int(dpi), "pdf": str(pdf),
              "preview_dir": str(pdir), "attempts": attempts, "ok": False, "warnings": []}
    lo_list = _discover_libreoffice()
    prefer = backend.lower()
    if prefer == "auto":
        order = (["powerpoint"] if os.name == "nt" else []) + ["libreoffice"]
    else:
        order = [prefer]
    for name in order:
        if name in ("powerpoint", "powerpoint-com", "com"):
            if os.name != "nt":
                attempts.append({"backend": "powerpoint-com", "skipped": "not Windows"})
                continue
            run, meta = _powerpoint_export(pptx, pdf, pdir, slide_count, info["slide_width_in"],
                                            info["slide_height_in"], int(dpi))
            attempts.append({"backend": "powerpoint-com", **run})
            if run.get("returncode") == 0 and pdf.is_file() and pdf.stat().st_size > 500:
                chosen = dict(meta); chosen["command"] = run.get("command"); chosen["elapsed_s"] = run.get("elapsed_s")
                break
        elif name in ("libreoffice", "lo", "soffice"):
            if not lo_list:
                attempts.append({"backend": "libreoffice", "error": "LibreOffice executable not found (set SOFFICE)"})
                continue
            last_err = None
            for exe in lo_list:
                run, meta = _libreoffice_export(exe, pptx, pdf)
                attempts.append({"backend": "libreoffice", **run})
                if run.get("returncode") == 0 and pdf.is_file() and pdf.stat().st_size > 500:
                    chosen = dict(meta); chosen["command"] = run.get("command"); chosen["elapsed_s"] = run.get("elapsed_s")
                    break
                last_err = run.get("error")
            if chosen:
                break
        else:
            raise ForgeError(f"unknown render backend {backend!r}; use auto, powerpoint or libreoffice")

    if not chosen:
        report["error"] = "no PDF backend produced a PDF"
        report["finished_at"] = utc_now(); report["elapsed_s"] = round(time.time() - t0, 3)
        if report_path:
            atomic_write_json(report_path, report)
        return report

    # Verify PDF signature and page count.
    pdf_bytes = pdf.read_bytes()
    if not pdf_bytes.startswith(b"%PDF-"):
        report["error"] = "exported file lacks %PDF- signature"
    pages = _pdf_page_count(pdf)
    report["pdf_sha256"] = sha256_file(pdf)
    report["pdf_bytes"] = len(pdf_bytes)
    report["pdf_pages"] = pages
    if pages is not None and pages != slide_count:
        report["error"] = f"PDF page count {pages} != slide count {slide_count}"
    report["pdf_page_count_verified"] = pages == slide_count
    if pages is None:
        report["warnings"].append("PDF page count could not be read mechanically; inspect manually")

    # If the backend exported PNGs directly, keep them. Otherwise rasterize PDF.
    existing = sorted(pdir.glob("slide-*.png"))
    if len(existing) == slide_count and chosen["backend"] == "powerpoint-com":
        raster_info = {"ok": True, "backend": "powerpoint-slide-export"}
    else:
        raster_info = _rasterize_pdf(pdf, pdir, int(dpi), slide_count)
    report["rasterizer"] = raster_info
    if not raster_info.get("ok"):
        report["warnings"].append("real PDF exists but PNG preview generation failed: " + str(raster_info.get("error")))

    # Validate PNG previews.
    from PIL import Image, ImageStat
    pngs = []
    warnings = report["warnings"]
    for i in range(1, slide_count + 1):
        p = pdir / f"slide-{i:03d}.png"
        if not p.is_file():
            warnings.append(f"missing preview slide-{i:03d}.png")
            continue
        raw = p.read_bytes()
        if not raw.startswith(PNG_SIG):
            warnings.append(f"{p.name} is not a valid PNG")
            continue
        try:
            with Image.open(p) as im:
                im.load()
                w, h = im.size
                stat = ImageStat.Stat(im.convert("RGB"))
                std = sum(stat.stddev) / len(stat.stddev)
                pngs.append({"file": p.name, "relative_path": "previews/" + p.name, "bytes": len(raw),
                             "width": w, "height": h, "stddev_rgb": round(std, 3),
                             "sha256": sha256_file(p)})
                if std < 0.15:
                    warnings.append(f"{p.name} looks blank (pixel stddev {std:.3f})")
                if w < 320 or h < 180:
                    warnings.append(f"{p.name} preview is unusually small ({w}x{h})")
        except Exception as e:
            warnings.append(f"{p.name} failed to open: {e}")
    report["previews"] = pngs
    report["preview_count"] = len(pngs)
    report["previews_verified"] = len(pngs) == slide_count and all(x["bytes"] > 1000 for x in pngs)
    if make_contact_sheet and pngs:
        try:
            report["contact_sheet"] = _make_contact_sheet([pdir / x["file"] for x in pngs], pdir / "contact_sheet.png")
        except Exception as e:
            report["warnings"].append("contact sheet failed: " + str(e))
    after_sha = sha256_file(pptx)
    report["pptx_sha256_after"] = after_sha
    report["input_unmodified"] = after_sha == info["sha256"]
    if not report["input_unmodified"]:
        report["warnings"].append("input PPTX hash changed during export")
    report["renderer"] = chosen
    if font_record_path:
        try:
            fr = font_record_for_pptx(pptx, chosen)
            atomic_write_json(font_record_path, fr)
            report["font_record"] = {"path": str(Path(font_record_path).resolve()),
                                     "requested_fonts": len(fr.get("requested_fonts_all", [])),
                                     "embedded_font_files": len(fr.get("embedded_font_files", [])),
                                     "confirmed_missing": fr.get("confirmed_missing_by_local_font_database", []),
                                     "unverified": fr.get("unverified_availability", [])}
        except Exception as e:
            report["warnings"].append("font record failed: " + str(e))
    report["finished_at"] = utc_now()
    report["elapsed_s"] = round(time.time() - t0, 3)
    report["ok"] = bool(report.get("pdf_page_count_verified") and report.get("previews_verified") and report["input_unmodified"])
    if report.get("pdf_page_count_verified") and report.get("previews_verified"):
        report["status"] = "success"
    elif pdf.is_file():
        report["status"] = "partial_pdf_only"
    else:
        report["status"] = "failed"
    if report_path:
        atomic_write_json(report_path, report)
    return report


def cmd_render(args) -> int:
    report = render_deck(args.pptx, args.pdf, args.preview_dir, dpi=args.dpi, report_path=args.report,
                         backend=args.backend, make_contact_sheet=not args.no_contact_sheet,
                         font_record_path=args.font_record)
    summary = {"ok": report.get("ok"), "status": report.get("status"), "pdf": report.get("pdf"),
               "pdf_pages": report.get("pdf_pages"), "pdf_bytes": report.get("pdf_bytes"),
               "previews": report.get("preview_count"), "expected": report.get("expected_slide_count"),
               "rasterizer": (report.get("rasterizer") or {}).get("backend") if isinstance(report.get("rasterizer"), dict) else None,
               "renderer": (report.get("renderer") or {}).get("backend") if isinstance(report.get("renderer"), dict) else None,
               "contact_sheet": (report.get("contact_sheet") or {}).get("path") if isinstance(report.get("contact_sheet"), dict) else None,
               "font_record": args.font_record,
               "warnings": report.get("warnings"), "error": report.get("error"), "report": args.report}
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if report.get("ok") else 1


def add_render_parser(sub):
    p = sub.add_parser("render", help="export PPTX to real PDF and one PNG per slide")
    p.add_argument("--pptx", required=True)
    p.add_argument("--pdf", default=None, help="PDF destination (default sibling of pptx)")
    p.add_argument("--preview-dir", default=None, help="directory for slide-NNN.png (default <pptx-dir>/previews)")
    p.add_argument("--dpi", type=int, default=144)
    p.add_argument("--report", default=None, help="export_record.json path")
    p.add_argument("--font-record", default=None, help="font_record.json path (theme/requested/embedded/availability)")
    p.add_argument("--backend", default="auto", help="auto | powerpoint | libreoffice")
    p.add_argument("--no-contact-sheet", action="store_true")
    p.set_defaults(func=cmd_render)
    return p
