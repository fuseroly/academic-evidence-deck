"""Inspect real PPTX packages: theme, layouts, placeholders, slides and objects."""
from __future__ import annotations

import argparse
import json
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from fg_common import (EMU_PER_INCH, ForgeError, atomic_write_json, atomic_write_text,
                       first_nonempty, read_json, sha256_file)

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"a": A_NS}

DEFAULT_THEME = {
    "fonts": {"major_latin": "Aptos Display", "major_ea": "", "minor_latin": "Aptos", "minor_ea": ""},
    "colors": {
        "dk1": "172033", "lt1": "FFFFFF", "dk2": "344563", "lt2": "E7E9F0",
        "accent1": "1F5A92", "accent2": "C55A11", "accent3": "2E7D6B",
        "accent4": "7C4D9E", "accent5": "B8860B", "accent6": "4472C4",
        "hlink": "0563C1", "folHlink": "954F72",
    },
}


def _theme_from_zip(pptx_path: Path) -> dict:
    theme = {"fonts": dict(DEFAULT_THEME["fonts"]), "colors": dict(DEFAULT_THEME["colors"]),
             "part": None, "sha256": None, "scheme_name": None, "sources": "defaults"}
    try:
        with zipfile.ZipFile(pptx_path) as z:
            names = sorted(n for n in z.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
            if not names:
                return theme
            raw = z.read(names[0])
            root = ET.fromstring(raw)
            theme["part"] = names[0]
            theme["sha256"] = sha256_file_from_bytes(raw)
            theme["sources"] = "package"
            cs = root.find("a:themeElements/a:clrScheme", NS)
            if cs is not None:
                theme["scheme_name"] = cs.get("name")
                for child in list(cs):
                    key = child.tag.split("}")[-1]
                    if key not in DEFAULT_THEME["colors"]:
                        continue
                    node = list(child)[0] if list(child) else None
                    if node is None:
                        continue
                    val = node.get("lastClr") or node.get("val")
                    if val and len(val) == 6:
                        theme["colors"][key] = val.upper()
            fs = root.find("a:themeElements/a:fontScheme", NS)
            if fs is not None:
                for kind, prefix in (("majorFont", "major"), ("minorFont", "minor")):
                    f = fs.find(f"a:{kind}", NS)
                    if f is None:
                        continue
                    lat = f.find("a:latin", NS)
                    ea = f.find("a:ea", NS)
                    if lat is not None and lat.get("typeface") is not None:
                        theme["fonts"][prefix + "_latin"] = lat.get("typeface")
                    if ea is not None and ea.get("typeface") is not None:
                        theme["fonts"][prefix + "_ea"] = ea.get("typeface")
    except Exception as e:
        theme["error"] = str(e)
    return theme


def sha256_file_from_bytes(data: bytes) -> str:
    import hashlib
    return hashlib.sha256(data).hexdigest()


def _in(emu) -> float | None:
    if emu is None:
        return None
    try:
        return round(int(emu) / EMU_PER_INCH, 4)
    except Exception:
        return None


def _name(value) -> str:
    try:
        return value.name
    except Exception:
        return str(value)


def _placeholder_info(ph) -> dict:
    try:
        pf = ph.placeholder_format
        idx = int(pf.idx)
        typ = _name(pf.type)
    except Exception:
        idx, typ = None, None
    d = {
        "idx": idx, "type": typ, "name": ph.name,
        "left_in": _in(ph.left), "top_in": _in(ph.top),
        "width_in": _in(ph.width), "height_in": _in(ph.height),
    }
    return d


def _inspect_text_frame(tf) -> dict:
    out_paras = []
    sizes = []
    for p in tf.paragraphs:
        runs = []
        for r in p.runs:
            sz = None
            if r.font.size is not None:
                sz = round(float(r.font.size.pt), 2)
                sizes.append(sz)
            col = None
            try:
                if r.font.color and r.font.color.type is not None:
                    col = str(r.font.color.rgb) if r.font.color.type is not None else None
            except Exception:
                col = None
            rp = r._r.find("a:rPr", NS)
            if rp is not None and sz is None and rp.get("sz"):
                try:
                    sz = round(int(rp.get("sz")) / 100.0, 2)
                    sizes.append(sz)
                except Exception:
                    pass
            runs.append({"text": r.text, "size_pt": sz, "bold": r.font.bold, "color": col})
        out_paras.append({"level": int(p.level), "text": "".join(r["text"] for r in runs), "runs": runs})
    return {
        "text": tf.text,
        "paragraphs": out_paras,
        "explicit_font_sizes_pt": sizes,
        "word_wrap": tf.word_wrap,
        "auto_size": _name(tf.auto_size) if tf.auto_size is not None else None,
    }


def _inspect_chart(chart) -> dict:
    d = {"chart_type": _name(chart.chart_type), "has_title": bool(chart.has_title),
         "title": "", "has_legend": bool(chart.has_legend), "plots": []}
    try:
        if chart.has_title:
            d["title"] = chart.chart_title.text_frame.text
    except Exception:
        pass
    for plot in chart.plots:
        pd = {"categories": [], "series": []}
        try:
            if hasattr(plot, "categories"):
                cats = list(plot.categories)
                for c in cats:
                    try:
                        pd["categories"].append(str(c.label))
                    except Exception:
                        pd["categories"].append(str(c))
        except Exception:
            pass
        for s in plot.series:
            sd = {"name": getattr(s, "name", "")}
            try:
                sd["values"] = [None if v is None else float(v) for v in s.values]
            except Exception:
                vals = []
                try:
                    for v in s.iter_values():
                        vals.append(v)
                except Exception:
                    pass
                sd["values"] = vals
            pd["series"].append(sd)
        d["plots"].append(pd)
    if d["plots"]:
        d["categories"] = d["plots"][0]["categories"]
        d["series"] = d["plots"][0]["series"]
    return d


def _inspect_picture(shape) -> dict:
    d = {"ext": None, "pixel_size": None, "crop": [0.0, 0.0, 0.0, 0.0],
         "display_aspect": None, "content_aspect": None, "distortion": None}
    try:
        img = shape.image
        nw, nh = img.size
        cl = float(shape.crop_left or 0.0)
        ct = float(shape.crop_top or 0.0)
        cr = float(shape.crop_right or 0.0)
        cb = float(shape.crop_bottom or 0.0)
        d.update({"ext": img.ext, "pixel_size": [int(nw), int(nh)], "crop": [cl, ct, cr, cb]})
        wf = max(1e-6, 1.0 - cl - cr)
        hf = max(1e-6, 1.0 - ct - cb)
        content_aspect = (nw * wf) / (nh * hf) if nw and nh and hf else None
        disp = (shape.width / shape.height) if shape.width and shape.height else None
        d["display_aspect"] = round(disp, 4) if disp else None
        d["content_aspect"] = round(content_aspect, 4) if content_aspect else None
        if disp and content_aspect:
            d["distortion"] = round(abs(disp / content_aspect - 1.0), 4)
    except Exception as e:
        d["error"] = str(e)
    try:
        nv = shape._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
        if nv is not None:
            d["alt_text"] = nv.get("descr")
    except Exception:
        pass
    return d


def _inspect_shape(shape) -> dict:
    d = {
        "id": int(shape.shape_id), "name": shape.name, "shape_type": _name(shape.shape_type),
        "left_in": _in(shape.left), "top_in": _in(shape.top),
        "width_in": _in(shape.width), "height_in": _in(shape.height),
        "rotation": float(shape.rotation) if getattr(shape, "rotation", None) else 0.0,
        "is_placeholder": bool(getattr(shape, "is_placeholder", False)),
    }
    if d["is_placeholder"]:
        try:
            pf = shape.placeholder_format
            d["placeholder_idx"] = int(pf.idx)
            d["placeholder_type"] = _name(pf.type)
        except Exception:
            pass
    if getattr(shape, "has_text_frame", False):
        d["text_frame"] = _inspect_text_frame(shape.text_frame)
    if getattr(shape, "has_table", False):
        tbl = shape.table
        d["table"] = {
            "rows": len(tbl.rows), "cols": len(tbl.columns),
            "col_widths_in": [_in(c.width) for c in tbl.columns],
            "row_heights_in": [_in(r.height) for r in tbl.rows],
            "cells": [[cell.text for cell in row.cells] for row in tbl.rows],
        }
    if getattr(shape, "has_chart", False):
        try:
            d["chart"] = _inspect_chart(shape.chart)
        except Exception as e:
            d["chart_error"] = str(e)
    if d["shape_type"].upper().startswith("PICTURE") or d["shape_type"].upper().startswith("LINKED_PICTURE"):
        d["picture"] = _inspect_picture(shape)
    try:
        if shape.shape_type is not None and hasattr(shape, "shapes"):
            d["group_shape_count"] = len(shape.shapes)
    except Exception:
        pass
    return d


def inspect_pptx(path: str | Path) -> dict:
    p = Path(path)
    if not p.is_file():
        raise ForgeError(f"PPTX not found: {p}")
    try:
        from pptx import Presentation
    except Exception as e:
        raise ForgeError("python-pptx is required for inspection: " + str(e)) from e
    try:
        prs = Presentation(str(p))
    except Exception as e:
        raise ForgeError(f"Cannot open PPTX {p}: {e}") from e

    W, H = int(prs.slide_width), int(prs.slide_height)
    info = {
        "file": str(p.resolve()), "sha256": sha256_file(p), "bytes": p.stat().st_size,
        "slide_width_emu": W, "slide_height_emu": H,
        "slide_width_in": round(W / EMU_PER_INCH, 3), "slide_height_in": round(H / EMU_PER_INCH, 3),
        "aspect": round(W / H, 4) if H else None,
        "slide_count": len(prs.slides._sldIdLst),
        "master_count": len(prs.slide_masters),
        "theme": _theme_from_zip(p),
        "masters": [], "slides": [],
    }
    gi = 0
    for mi, master in enumerate(prs.slide_masters):
        md = {"index": mi, "name": master.name if hasattr(master, "name") else f"master-{mi}", "layouts": []}
        for li, layout in enumerate(master.slide_layouts):
            phs = []
            for ph in layout.placeholders:
                phs.append(_placeholder_info(ph))
            ld = {"global_index": gi, "master_index": mi, "layout_index": li,
                  "name": layout.name, "placeholders": phs}
            md["layouts"].append(ld)
            gi += 1
        info["masters"].append(md)

    for i, slide in enumerate(prs.slides, 1):
        layout = slide.slide_layout
        lay_name = layout.name
        lay_global = None
        for m in info["masters"]:
            for l in m["layouts"]:
                if l["name"] == lay_name:
                    # exact object matching impossible by name alone across masters; resolve below
                    pass
        # find matching layout partname within masters
        try:
            target_part = str(layout.part.partname)
            for mi, master in enumerate(prs.slide_masters):
                for li, l in enumerate(master.slide_layouts):
                    if str(l.part.partname) == target_part:
                        for m in info["masters"]:
                            for g in m["layouts"]:
                                if g["master_index"] == mi and g["layout_index"] == li:
                                    lay_global = g["global_index"]
        except Exception:
            pass
        sd = {"index": i, "slide_id": int(slide.slide_id), "partname": str(slide.part.partname),
              "layout_name": lay_name, "layout_global_index": lay_global,
              "hidden": slide._element.get("show") == "0", "shapes": []}
        try:
            sd["notes"] = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        except Exception:
            sd["notes"] = ""
        for sh in slide.shapes:
            try:
                sd["shapes"].append(_inspect_shape(sh))
            except Exception as e:
                sd["shapes"].append({"id": int(getattr(sh, "shape_id", 0)), "name": getattr(sh, "name", "?"),
                                     "inspection_error": str(e)})
        sd["has_title_placeholder"] = any(
            s.get("is_placeholder") and s.get("placeholder_type") in ("TITLE", "CENTER_TITLE") for s in sd["shapes"])
        info["slides"].append(sd)
    return info


def _fmt_box(ph):
    if ph.get("left_in") is None:
        return "inherited/unpositioned"
    return f"[{ph['left_in']:.2f}, {ph['top_in']:.2f}, {ph['width_in']:.2f}, {ph['height_in']:.2f}] in"


def inventory_markdown(info: dict) -> str:
    L = []
    L.append(f"# PPTX inventory — {Path(info['file']).name}")
    L.append("")
    L.append(f"- SHA-256: `{info['sha256']}`")
    L.append(f"- Size: **{info['slide_count']} slides**, {info['slide_width_in']} × {info['slide_height_in']} in "
             f"(aspect {info['aspect']}); {info['master_count']} master(s)")
    th = info["theme"]
    L.append("- Theme fonts: major `%s` / `%s`; minor `%s` / `%s`" % (
        th["fonts"].get("major_latin"), th["fonts"].get("major_ea"),
        th["fonts"].get("minor_latin"), th["fonts"].get("minor_ea")))
    L.append("- Theme colours: " + ", ".join(f"{k}=#{v}" for k, v in th["colors"].items() if k in
                                             ("dk1", "lt1", "accent1", "accent2", "accent3", "accent4")))
    L.append("")
    L.append("## Layouts (0-based global_index)")
    for m in info["masters"]:
        L.append(f"### Master {m['index']} — {m['name']}")
        for l in m["layouts"]:
            phs = "; ".join(f"idx={p['idx']} {p['type']} {_fmt_box(p)}" for p in l["placeholders"]) or "no placeholders"
            L.append(f"- **{l['global_index']} · {l['name']}** — {phs}")
    L.append("")
    L.append("## Slides (1-based)")
    if not info["slides"]:
        L.append("_No slides in file._")
    for s in info["slides"]:
        L.append(f"### Slide {s['index']} · id={s['slide_id']} · layout={s['layout_name']} ({s['layout_global_index']})")
        for sh in s["shapes"]:
            tags = []
            if sh.get("is_placeholder"):
                tags.append(f"placeholder idx={sh.get('placeholder_idx')} {sh.get('placeholder_type')}")
            geo = f"[{sh.get('left_in')}, {sh.get('top_in')}, {sh.get('width_in')}, {sh.get('height_in')}] in"
            if "text_frame" in sh:
                txt = sh["text_frame"]["text"]
                shown = txt if len(txt) <= 360 else txt[:360] + " …"
                shown = shown.replace("\n", " ⏎ ")
                tags.append(f"text={shown!r}")
                if sh["text_frame"]["explicit_font_sizes_pt"]:
                    tags.append("sizes=" + ",".join(str(x) for x in sh["text_frame"]["explicit_font_sizes_pt"][:8]))
            if "table" in sh:
                tags.append(f"table {sh['table']['rows']}×{sh['table']['cols']} cells={sh['table']['cells']}")
            if "chart" in sh:
                tags.append(f"chart {sh['chart'].get('chart_type')} categories={sh['chart'].get('categories')} "
                            f"series={sh['chart'].get('series')}")
            if "picture" in sh:
                p = sh["picture"]
                tags.append(f"picture {p.get('pixel_size')} {p.get('ext')} distortion={p.get('distortion')}")
            L.append(f"- shape **id={sh.get('id')}** `{sh.get('name')}` ({sh.get('shape_type')}) {geo}: " + "; ".join(tags))
        if s.get("notes"):
            n = s["notes"].replace("\n", " ⏎ ")
            L.append(f"- notes: {n[:500]!r}" + (" …" if len(n) > 500 else ""))
        else:
            L.append("- notes: _(empty)_")
        L.append("")
    return "\n".join(L).rstrip() + "\n"


def cmd_inspect(args) -> int:
    info = inspect_pptx(args.pptx)
    md = inventory_markdown(info)
    if args.out:
        atomic_write_json(args.out, info)
    if args.md_out:
        atomic_write_text(args.md_out, md)
    if args.json:
        print(json.dumps(info, ensure_ascii=False))
    else:
        # concise terminal output; details live in --out / --md-out
        print(f"PPTX: {info['file']} | {info['slide_count']} slides | "
              f"{info['slide_width_in']}x{info['slide_height_in']} in | {info['master_count']} master(s)")
        print("Layouts: " + " | ".join(
            f"{l['global_index']}:{l['name']}" for m in info["masters"] for l in m["layouts"]))
        for s in info["slides"]:
            title = ""
            for sh in s["shapes"]:
                if sh.get("is_placeholder") and sh.get("placeholder_type") in ("TITLE", "CENTER_TITLE"):
                    title = sh.get("text_frame", {}).get("text", "")
                    break
            if not title:
                title = next((sh.get("text_frame", {}).get("text", "") for sh in s["shapes"] if sh.get("text_frame", {}).get("text")), "")
            print(f"  {s['index']:>2} [id={s['slide_id']}, {s['layout_name']}] {title[:96]!r} | "
                  f"{len(s['shapes'])} objects | notes {len(s.get('notes', ''))} chars")
        if args.out:
            print(f"Inventory JSON: {args.out}")
        if args.md_out:
            print(f"Human-readable inventory: {args.md_out}")
    return 0


def add_inspect_parser(sub):
    p = sub.add_parser("inspect", help="inspect a PPTX template/starting deck")
    p.add_argument("pptx")
    p.add_argument("--out", help="write full JSON inventory")
    p.add_argument("--md-out", help="write readable Markdown inventory")
    p.add_argument("--json", action="store_true", help="print full JSON to stdout")
    p.set_defaults(func=cmd_inspect)
    return p
