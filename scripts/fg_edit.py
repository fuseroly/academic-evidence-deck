"""Guarded, object-scoped editing of a starting PPTX with package-level diff proof."""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import os
import re
import sys
import time
from collections import Counter
from pathlib import Path

from fg_common import (EMU_PER_INCH, ForgeError, as_list, atomic_write_json, coerce_text, first_nonempty,
                       numeric_tokens, read_json, sha256_file, sha256_text, utc_now)
from fg_draw import (I, IN, MSO_ANCHOR, Emu, Inches, Pt, add_chart, add_picture_contain, add_rect, add_table,
                     add_textbox, add_takeaway, format_notes, make_context, normalize_paragraph_specs,
                     write_text_frame)
from fg_history import record_version
from fg_inspect import inspect_pptx

try:
    from lxml import etree
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.chart.data import CategoryChartData, XyChartData
except Exception:
    raise


def _enum_name(v):
    return getattr(v, "name", None) or str(v).split("(")[0].strip()


def _ph_type(sh):
    try:
        return _enum_name(sh.placeholder_format.type)
    except Exception:
        return None


def _ph_idx(sh):
    try:
        return int(sh.placeholder_format.idx)
    except Exception:
        return None


def _shape_summary(sh) -> dict:
    d = {"name": sh.name, "type": _enum_name(sh.shape_type)}
    if getattr(sh, "is_placeholder", False):
        d["placeholder_type"] = _ph_type(sh)
        d["placeholder_idx"] = _ph_idx(sh)
    text = ""
    if getattr(sh, "has_text_frame", False):
        text = sh.text_frame.text
    elif getattr(sh, "has_table", False):
        text = " | ".join(" / ".join(c.text for c in r.cells) for r in sh.table.rows)
    elif getattr(sh, "has_chart", False):
        try:
            text = "CHART " + _enum_name(sh.chart.chart_type)
        except Exception:
            text = "CHART"
    elif _enum_name(sh.shape_type).upper().startswith("PICTURE"):
        text = "PICTURE"
    d["text"] = text[:600]
    d["text_sha256"] = sha256_text(text)
    return d


def snapshot_presentation(pptx_path: str | Path) -> dict:
    path = Path(pptx_path).resolve()
    prs = Presentation(str(path))
    slides = []
    for idx, slide in enumerate(prs.slides, 1):
        shapes = {}
        order = []
        for sh in slide.shapes:
            sid = int(sh.shape_id)
            xml = etree.tostring(sh._element, method="c14n")
            rec = {"id": sid, **_shape_summary(sh), "xml_sha256": hashlib.sha256(xml).hexdigest()}
            # Chart data/styles live in a related chart part, not in the graphicFrame XML.
            if getattr(sh, "has_chart", False):
                try:
                    rec["chart_part_sha256"] = hashlib.sha256(sh.chart.part.blob).hexdigest()
                except Exception:
                    pass
            shapes[str(sid)] = rec
            order.append(sid)
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        try:
            layout_part = str(slide.slide_layout.part.partname)
            layout_name = slide.slide_layout.name
        except Exception:
            layout_part, layout_name = None, None
        slides.append({"index": idx, "slide_id": int(slide.slide_id), "partname": str(slide.part.partname),
                       "layout_partname": layout_part, "layout_name": layout_name,
                       "shape_order": order, "shapes": shapes,
                       "notes_sha256": sha256_text(notes), "notes_preview": notes[:800]})
    return {"path": str(path), "sha256": sha256_file(path), "bytes": path.stat().st_size,
            "slide_count": len(slides), "slide_size_emu": [int(prs.slide_width), int(prs.slide_height)],
            "masters": len(prs.slide_masters),
            "layouts": sum(len(m.slide_layouts) for m in prs.slide_masters),
            "slides": slides}


def _text_diff(old: str, new: str, limit=320) -> dict:
    return {"before": old[:limit], "after": new[:limit], "changed": old != new}


def diff_snapshots(before: dict, after: dict) -> dict:
    b_by = {s["slide_id"]: s for s in before["slides"]}
    a_by = {s["slide_id"]: s for s in after["slides"]}
    common_b = [s["slide_id"] for s in before["slides"] if s["slide_id"] in a_by]
    common_a = [s["slide_id"] for s in after["slides"] if s["slide_id"] in b_by]
    order_changed = common_b != common_a
    slides = []
    for s in after["slides"]:
        sid = s["slide_id"]
        ent = {"after_index": s["index"], "slide_id": sid, "before_index": None, "status": "unchanged",
               "changed_shapes": [], "added_shapes": [], "removed_shapes": [], "notes_changed": False}
        if sid not in b_by:
            ent.update(status="added", added_shapes=[{"id": int(i), **{k: s["shapes"][str(i)][k] for k in ("name", "type", "text")}}
                                                     for i in s["shape_order"]])
            slides.append(ent)
            continue
        b = b_by[sid]
        ent["before_index"] = b["index"]
        for shid in s["shape_order"]:
            sh = s["shapes"][str(shid)]
            if str(shid) not in b["shapes"]:
                ent["added_shapes"].append({"id": shid, "name": sh["name"], "type": sh["type"], "text": sh["text"]})
            elif (b["shapes"][str(shid)]["xml_sha256"] != sh["xml_sha256"] or
                  b["shapes"][str(shid)].get("chart_part_sha256") != sh.get("chart_part_sha256")):
                bs = b["shapes"][str(shid)]
                rec = {"id": shid, "name": sh["name"], "type": sh["type"],
                       "text_diff": _text_diff(bs["text"], sh["text"]),
                       "before_summary": {k: bs[k] for k in ("name", "type", "text")}}
                # Include geometry summaries when present in both snapshots.
                if "_geom" in bs and "_geom" in sh and bs["_geom"] != sh["_geom"]:
                    rec["geometry"] = {"before": bs["_geom"], "after": sh["_geom"]}
                ent["changed_shapes"].append(rec)
        for shid in b["shape_order"]:
            if str(shid) not in s["shapes"]:
                bs = b["shapes"][str(shid)]
                ent["removed_shapes"].append({"id": shid, "name": bs["name"], "type": bs["type"], "text": bs["text"]})
        ent["notes_changed"] = b["notes_sha256"] != s["notes_sha256"]
        if ent["notes_changed"]:
            ent["notes_diff"] = _text_diff(b.get("notes_preview", ""), s.get("notes_preview", ""))
        ent["reordered"] = ent["before_index"] != ent["after_index"]
        if ent["changed_shapes"] or ent["added_shapes"] or ent["removed_shapes"] or ent["notes_changed"]:
            ent["status"] = "modified"
        elif ent["reordered"]:
            ent["status"] = "reordered-only"
        slides.append(ent)
    removed = []
    for s in before["slides"]:
        if s["slide_id"] not in a_by:
            removed.append({"before_index": s["index"], "slide_id": s["slide_id"],
                            "title": next((x["text"] for x in s["shapes"].values() if x.get("placeholder_type") in ("TITLE", "CENTER_TITLE")), "")})
    # count categories
    changed_ids = [s["slide_id"] for s in slides if s["status"] in ("modified", "reordered-only")]
    return {"before_sha256": before["sha256"], "after_sha256": after["sha256"],
            "before_slide_count": before["slide_count"], "after_slide_count": after["slide_count"],
            "slide_order_before": [s["slide_id"] for s in before["slides"]],
            "slide_order_after": [s["slide_id"] for s in after["slides"]],
            "common_slide_order_changed": order_changed, "slides": slides, "removed_slides": removed,
            "summary": {"changed_slide_ids": changed_ids, "removed_slide_ids": [x["slide_id"] for x in removed],
                        "added_slide_ids": [s["slide_id"] for s in slides if s["status"] == "added"],
                        "unchanged_slides": sum(1 for s in slides if s["status"] == "unchanged"),
                        "modified_slides": sum(1 for s in slides if s["status"] == "modified"),
                        "reordered_only_slides": sum(1 for s in slides if s["status"] == "reordered-only"),
                        "added_slides": sum(1 for s in slides if s["status"] == "added"),
                        "removed_slides": len(removed)}}


# ---------------------------------------------------------------------------
# text editing helpers
# ---------------------------------------------------------------------------

def _snapshot_geom(sh):
    try:
        return {"left_in": round(int(sh.left) / IN, 4), "top_in": round(int(sh.top) / IN, 4),
                "width_in": round(int(sh.width) / IN, 4), "height_in": round(int(sh.height) / IN, 4)}
    except Exception:
        return {}


def snapshot_with_geom(pptx_path: str | Path) -> dict:
    snap = snapshot_presentation(pptx_path)
    prs = Presentation(str(pptx_path))
    for s, slide in zip(snap["slides"], prs.slides):
        for sh in slide.shapes:
            g = _snapshot_geom(sh)
            if g:
                s["shapes"][str(int(sh.shape_id))]["_geom"] = g
    return snap


def _first_run(tf):
    for p in tf.paragraphs:
        if p.runs:
            return p.runs[0]
    return None


def _capture_run_style(tf) -> dict:
    r = _first_run(tf)
    if r is None:
        return {}
    style = {}
    try:
        if r.font.size is not None:
            style["size"] = float(r.font.size.pt)
        if r.font.bold is not None:
            style["bold"] = bool(r.font.bold)
        if r.font.italic is not None:
            style["italic"] = bool(r.font.italic)
        if r.font.underline is not None:
            style["underline"] = bool(r.font.underline)
    except Exception:
        pass
    try:
        if r.font.color and r.font.color.type is not None:
            style["color"] = str(r.font.color.rgb)
    except Exception:
        pass
    rPr = r._r.find("{http://schemas.openxmlformats.org/drawingml/2006/main}rPr")
    if rPr is not None:
        for tag, key in (("latin", "latin"), ("ea", "ea")):
            el = rPr.find(f"{{http://schemas.openxmlformats.org/drawingml/2006/main}}{tag}")
            if el is not None and el.get("typeface"):
                style[key] = el.get("typeface")
    return style


def _set_cell_text_preserve(cell, text: str):
    tf = cell.text_frame
    style = _capture_run_style(tf)
    try:
        align = tf.paragraphs[0].alignment
    except Exception:
        align = None
    write_text_frame(tf, [{"text": line} for line in str(text).split("\n")], default_size=style.get("size"),
                     default_bold=style.get("bold"), default_italic=style.get("italic"),
                     default_color=style.get("color"), latin=style.get("latin"), ea=style.get("ea"),
                     default_align=align, word_wrap=True, line_spacing=1.0)


def _rewrite_shape_text(shape, text: str):
    tf = shape.text_frame
    style = _capture_run_style(tf)
    p0 = tf.paragraphs[0]
    try:
        align = p0.alignment
        level = p0.level
    except Exception:
        align, level = None, 0
    # Keep paragraph/bullet properties on the first paragraph; copy them to added paragraphs.
    pPr = p0._p.find("{http://schemas.openxmlformats.org/drawingml/2006/main}pPr")
    pPr_copy = copy.deepcopy(pPr) if pPr is not None else None
    lines = str(text).split("\n")
    write_text_frame(tf, [{"text": line, "level": level} for line in lines], default_size=style.get("size"),
                     default_bold=style.get("bold"), default_italic=style.get("italic"),
                     default_color=style.get("color"), latin=style.get("latin"), ea=style.get("ea"),
                     default_align=align, word_wrap=True, inherited_bullets=True, bullet_default=None)
    if pPr_copy is not None:
        for p in tf.paragraphs[1:]:
            existing = p._p.find("{http://schemas.openxmlformats.org/drawingml/2006/main}pPr")
            if existing is not None:
                p._p.remove(existing)
            p._p.insert(0, copy.deepcopy(pPr_copy))


def _replace_paragraph(p, old: str, new: str, replace_all: bool = False) -> int:
    runs = list(p.runs)
    if not runs or not old:
        return 0
    texts = [r.text or "" for r in runs]
    full = "".join(texts)
    positions = []
    start = 0
    while True:
        i = full.find(old, start)
        if i < 0:
            break
        positions.append(i)
        start = i + len(old)
    if not positions:
        return 0
    if len(positions) > 1 and not replace_all:
        raise ForgeError(f"'old' occurs {len(positions)} times in one paragraph; provide a longer unique anchor or set all=true")
    # owner[i] = original run index for character i
    owner = []
    for ri, t in enumerate(texts):
        owner.extend([ri] * len(t))
    new_owner_chars = []
    cursor = 0
    for pos in positions:
        new_owner_chars.extend((owner[k], full[k]) for k in range(cursor, pos))
        ri = owner[pos]
        new_owner_chars.extend((ri, ch) for ch in new)
        cursor = pos + len(old)
    new_owner_chars.extend((owner[k], full[k]) for k in range(cursor, len(full)))
    rebuilt = [[] for _ in runs]
    for ri, ch in new_owner_chars:
        rebuilt[ri].append(ch)
    for r, chars in zip(runs, rebuilt):
        r.text = "".join(chars)
    return len(positions)


def _replace_in_shape(shape, old: str, new: str, replace_all: bool = False) -> int:
    if not getattr(shape, "has_text_frame", False):
        raise ForgeError(f"shape id={shape.shape_id} has no editable text frame")
    tf = shape.text_frame
    total = 0
    for p in tf.paragraphs:
        ptxt = "".join(r.text or "" for r in p.runs)
        if old in ptxt:
            total += ptxt.count(old)
    if total == 0:
        raise ForgeError(f"'old' text not found in shape id={shape.shape_id}: {old!r}")
    if total > 1 and not replace_all:
        raise ForgeError(f"'old' occurs {total} times in shape id={shape.shape_id}; use a longer unique anchor or all=true")
    count = 0
    for p in tf.paragraphs:
        # after earlier replacements, counts can shift; each paragraph replacement is independent
        try:
            count += _replace_paragraph(p, old, new, replace_all=replace_all)
        except ForgeError:
            raise
    if count != total and not replace_all:
        # A cross-run count matched exactly once; this should not happen, but fail loudly if it did.
        raise ForgeError("internal anchor count changed during replacement; no partial edit accepted")
    return count


def _normalize_ops(ops_obj) -> dict:
    if isinstance(ops_obj, list):
        return {"operations": ops_obj}
    if not isinstance(ops_obj, dict):
        raise ForgeError("operations file must be a JSON object or list")
    ops = first_nonempty(ops_obj.get("operations"), ops_obj.get("ops"))
    if not isinstance(ops, list) or not ops:
        raise ForgeError("operations file needs a nonempty 'operations' (or 'ops') list")
    return ops_obj


def _evidence_valid(evs) -> list:
    arr = as_list(evs)
    out = []
    for e in arr:
        if isinstance(e, str) and e.strip():
            out.append({"note": e.strip()})
        elif isinstance(e, dict) and any(str(e.get(k, "")).strip() for k in ("quote", "verbatim", "locator", "value", "note", "source")):
            out.append(e)
    return out


def _numbers_changed(old: str | None, new: str | None) -> bool:
    a = Counter(numeric_tokens(old or ""))
    b = Counter(numeric_tokens(new or ""))
    return a != b


def _require_evidence(op: dict, why: str) -> list:
    evs = _evidence_valid(op.get("evidence"))
    if not evs:
        raise ForgeError(f"{op.get('op')}: {why} requires a nonempty 'evidence' entry with a source locator/quote/value")
    return evs


def _find_shape(slide, op: dict):
    if op.get("shape_id") is not None or op.get("id") is not None:
        sid = int(first_nonempty(op.get("shape_id"), op.get("id")))
        for sh in slide.shapes:
            if int(sh.shape_id) == sid:
                return sh
        raise ForgeError(f"shape id={sid} not found on slide {op.get('_slide_index')}; available: " +
                         ", ".join(f"{s.shape_id}:{s.name}" for s in slide.shapes))
    if op.get("placeholder_idx") is not None:
        idx = int(op["placeholder_idx"])
        for sh in slide.shapes:
            if getattr(sh, "is_placeholder", False) and _ph_idx(sh) == idx:
                return sh
        raise ForgeError(f"placeholder idx={idx} not found on slide {op.get('_slide_index')}")
    if op.get("placeholder_type"):
        want = str(op["placeholder_type"]).upper()
        aliases = {"TITLE": {"TITLE", "CENTER_TITLE"}, "BODY": {"BODY", "OBJECT", "CONTENT"},
                   "SUBTITLE": {"SUBTITLE"}, "OBJECT": {"OBJECT", "BODY"}}
        allowed = aliases.get(want, {want})
        for sh in slide.shapes:
            if getattr(sh, "is_placeholder", False) and _ph_type(sh) in allowed:
                return sh
        raise ForgeError(f"placeholder type {want} not found on slide {op.get('_slide_index')}")
    raise ForgeError(f"{op.get('op')}: target needs shape_id (or placeholder_idx/placeholder_type)")


def _to_emu(value, units="in") -> int:
    v = float(value)
    u = str(units or "in").lower()
    if u in ("in", "inch", "inches"):
        return int(round(v * IN))
    if u in ("emu",):
        return int(round(v))
    if u in ("pt", "points"):
        return int(round(v * 12700))
    raise ForgeError(f"unsupported geometry unit {units!r}")


def _find_title(slide):
    try:
        t = slide.shapes.title
        if t is not None:
            return t
    except Exception:
        pass
    for sh in slide.shapes:
        if getattr(sh, "is_placeholder", False) and _ph_type(sh) in ("TITLE", "CENTER_TITLE"):
            return sh
    return None


def _find_body(slide):
    for sh in slide.shapes:
        if getattr(sh, "is_placeholder", False) and _ph_type(sh) in ("BODY", "OBJECT", "VERTICAL_BODY", "VERTICAL_OBJECT"):
            return sh
    return None


def _replace_shape_rel(prs, slide, shape, new_shape):
    """Move a newly-added picture back to the old picture's z-order slot."""
    spTree = slide.shapes._spTree
    try:
        old_idx = list(spTree).index(shape._element)
        spTree.remove(new_shape._element)
        spTree.insert(old_idx, new_shape._element)
    except Exception:
        pass


def _resolve_asset(raw, ops_path: Path, input_dir: Path | None, work_dir: Path | None):
    if raw is None or not str(raw).strip():
        raise ForgeError("asset path is empty")
    raw_s = str(raw).strip()
    p = Path(raw_s)
    bases = [ops_path.parent, Path.cwd()]
    if input_dir:
        bases.insert(0, Path(input_dir).resolve())
    if work_dir:
        bases.append(Path(work_dir).resolve())
    tried = []
    if p.is_absolute():
        tried.append(p)
    else:
        if raw_s.startswith("/input/") and input_dir:
            tried.append(Path(input_dir) / raw_s[len("/input/"):])
        for b in bases:
            tried.append(b / p)
    for t in tried:
        if t.is_file():
            return t.resolve()
    raise ForgeError(f"asset not found: {raw_s!r}; tried: " + ", ".join(str(x) for x in tried[:5]))


def _apply_operations(prs, ops: list, ctx: dict, ops_path: Path, input_dir, work_dir, resolver_ctx):
    applied = []
    allowed = {"modified_slides": {}, "removed_slides": set(), "added_slides": set(), "order_change": False}

    def current_slide(op):
        num = first_nonempty(op.get("slide"), op.get("slide_number"), op.get("page"))
        if num is None:
            raise ForgeError(f"{op.get('op')}: missing 'slide' (1-based slide number)")
        num = int(num)
        if num < 1 or num > len(prs.slides):
            raise ForgeError(f"{op.get('op')}: slide {num} out of range 1..{len(prs.slides)}")
        return num, prs.slides[num - 1]

    def allow_shape(slide_id, shape_id):
        allowed["modified_slides"].setdefault(int(slide_id), set()).add(int(shape_id))

    for oi, raw_op in enumerate(ops, 1):
        if not isinstance(raw_op, dict):
            raise ForgeError(f"operation {oi} must be a JSON object")
        op = dict(raw_op)
        op["_index"] = oi
        kind = str(first_nonempty(op.get("op"), op.get("operation"), op.get("type"), "")).strip().lower()
        op["op"] = kind
        rec = {"operation_index": oi, "op": kind, "status": "applied", "evidence": _evidence_valid(op.get("evidence"))}
        if kind in {"replace_text", "replace", "text_replace"}:
            num, slide = current_slide(op)
            op["_slide_index"] = num
            sh = _find_shape(slide, op)
            old = first_nonempty(op.get("old"), op.get("before"), op.get("find"))
            new = coerce_text(first_nonempty(op.get("new"), op.get("after"), op.get("replace", "")))
            if old is None or str(old) == "":
                raise ForgeError(f"operation {oi}: replace_text requires nonempty 'old'")
            old = coerce_text(old)
            if _numbers_changed(old, new):
                _require_evidence(op, "a numeric change")
            before_summary = _shape_summary(sh)
            count = _replace_in_shape(sh, old, new, replace_all=bool(op.get("all", op.get("replace_all", False))))
            allow_shape(slide.slide_id, sh.shape_id)
            rec.update(slide=num, slide_id=int(slide.slide_id), shape_id=int(sh.shape_id), shape_name=sh.name,
                       old=old, new=new, occurrences=count, numeric_change=_numbers_changed(old, new),
                       before=before_summary["text"], after=_shape_summary(sh)["text"])
        elif kind in {"set_text", "rewrite_text"}:
            num, slide = current_slide(op); op["_slide_index"] = num
            sh = _find_shape(slide, op)
            if not getattr(sh, "has_text_frame", False):
                raise ForgeError(f"operation {oi}: target shape has no text frame")
            cur = sh.text_frame.text
            expect = first_nonempty(op.get("expect"), op.get("old"), op.get("old_text"))
            if expect is not None and coerce_text(expect) != cur:
                raise ForgeError(f"operation {oi}: expect/old text mismatch. actual={cur!r}")
            new = coerce_text(first_nonempty(op.get("text"), op.get("new"), op.get("after"), ""))
            numeric = _numbers_changed(cur, new)
            if numeric:
                _require_evidence(op, "a numeric change")
            _rewrite_shape_text(sh, new)
            allow_shape(slide.slide_id, sh.shape_id)
            rec.update(slide=num, slide_id=int(slide.slide_id), shape_id=int(sh.shape_id), shape_name=sh.name,
                       before=cur, after=new, numeric_change=numeric)
        elif kind in {"set_title", "replace_title"}:
            num, slide = current_slide(op); op["_slide_index"] = num
            sh = _find_shape(slide, op) if any(op.get(k) is not None for k in ("shape_id", "id", "placeholder_idx", "placeholder_type")) else _find_title(slide)
            if sh is None:
                raise ForgeError(f"operation {oi}: no title placeholder on slide {num}; specify shape_id and add_text if needed")
            cur = sh.text_frame.text
            expect = first_nonempty(op.get("expect"), op.get("old"), op.get("old_text"))
            if expect is not None and coerce_text(expect) != cur:
                raise ForgeError(f"operation {oi}: title expect/old mismatch. actual={cur!r}")
            new = coerce_text(first_nonempty(op.get("text"), op.get("new"), op.get("after"), op.get("title"), ""))
            numeric = _numbers_changed(cur, new)
            if numeric:
                _require_evidence(op, "a numeric title change")
            _rewrite_shape_text(sh, new)
            allow_shape(slide.slide_id, sh.shape_id)
            rec.update(slide=num, slide_id=int(slide.slide_id), shape_id=int(sh.shape_id), shape_name=sh.name,
                       before=cur, after=new, numeric_change=numeric)
        elif kind in {"set_body", "replace_body", "set_bullets"}:
            num, slide = current_slide(op); op["_slide_index"] = num
            sh = _find_shape(slide, op) if op.get("shape_id") is not None or op.get("placeholder_idx") is not None else _find_body(slide)
            if sh is None:
                raise ForgeError(f"operation {oi}: no body placeholder on slide {num}; target a textbox by shape_id or use add_text")
            cur = sh.text_frame.text if getattr(sh, "has_text_frame", False) else ""
            raw_items = first_nonempty(op.get("bullets"), op.get("paragraphs"), op.get("body"), op.get("text"))
            if raw_items is None:
                raise ForgeError(f"operation {oi}: set_body needs bullets/paragraphs/body/text")
            specs = normalize_paragraph_specs(raw_items)
            new_flat = "\n".join(coerce_text(s.get("text", "")) for s in specs if isinstance(s, dict))
            numeric = _numbers_changed(cur, new_flat)
            if numeric:
                _require_evidence(op, "a numeric change")
            style = _capture_run_style(sh.text_frame)
            try:
                align0 = sh.text_frame.paragraphs[0].alignment
            except Exception:
                align0 = None
            is_ph = bool(getattr(sh, "is_placeholder", False))
            write_text_frame(sh.text_frame, specs,
                             default_size=first_nonempty(op.get("size"), style.get("size")),
                             default_bold=first_nonempty(op.get("bold"), style.get("bold")),
                             default_italic=first_nonempty(op.get("italic"), style.get("italic")),
                             default_color=first_nonempty(op.get("color"), style.get("color")),
                             latin=style.get("latin"), ea=style.get("ea"), default_align=align0,
                             space_after_pt=first_nonempty(op.get("space_after_pt"), 8.0),
                             line_spacing=first_nonempty(op.get("line_spacing"), 1.08),
                             inherited_bullets=is_ph,
                             bullet_default=(None if is_ph else True),
                             bullet_char=op.get("bullet_char", "•"), bullet_color=ctx["colors"]["accent"],
                             word_wrap=True)
            allow_shape(slide.slide_id, sh.shape_id)
            rec.update(slide=num, slide_id=int(slide.slide_id), shape_id=int(sh.shape_id), shape_name=sh.name,
                       before=cur, after=new_flat, numeric_change=numeric, paragraphs=len(specs))
        elif kind in {"set_notes", "edit_notes", "replace_notes"}:
            num, slide = current_slide(op)
            cur = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
            expect = first_nonempty(op.get("expect"), op.get("old"), op.get("old_notes"))
            if expect is not None and coerce_text(expect) != cur:
                raise ForgeError(f"operation {oi}: notes expect/old mismatch. actual={cur!r}")
            new_raw = first_nonempty(op.get("notes"), op.get("text"), op.get("new"), op.get("after"))
            if new_raw is None:
                new = ""
            else:
                new = format_notes(new_raw)
            if bool(op.get("append", False)):
                new = (cur.rstrip() + "\n" + new).strip() if cur.strip() else new
            numeric = _numbers_changed(cur, new)
            if numeric:
                _require_evidence(op, "a numeric speaker-note change")
            if new:
                slide.notes_slide.notes_text_frame.text = new
            elif slide.has_notes_slide:
                slide.notes_slide.notes_text_frame.text = ""
            allowed["modified_slides"].setdefault(int(slide.slide_id), set())
            rec.update(slide=num, slide_id=int(slide.slide_id), before=cur[:800], after=new[:800],
                       numeric_change=numeric, target="notes")
        elif kind in {"set_cell", "replace_cell", "edit_cell"}:
            num, slide = current_slide(op); op["_slide_index"] = num
            sh = _find_shape(slide, op)
            if not getattr(sh, "has_table", False):
                raise ForgeError(f"operation {oi}: shape id={sh.shape_id} is not a table")
            if op.get("row") is None or op.get("col", op.get("column")) is None:
                raise ForgeError(f"operation {oi}: set_cell needs zero-based 'row' and 'col'")
            r, c = int(op["row"]), int(first_nonempty(op.get("col"), op.get("column")))
            tbl = sh.table
            if r < 0 or r >= len(tbl.rows) or c < 0 or c >= len(tbl.columns):
                raise ForgeError(f"operation {oi}: cell ({r},{c}) out of range {len(tbl.rows)}x{len(tbl.columns)}")
            cell = tbl.cell(r, c)
            cur = cell.text
            old = first_nonempty(op.get("old"), op.get("before"))
            new = coerce_text(first_nonempty(op.get("new"), op.get("after"), op.get("text"), ""))
            if kind == "replace_cell" or op.get("substring") is True:
                anchor = coerce_text(old) if old is not None else coerce_text(op.get("find", ""))
                if not anchor:
                    raise ForgeError(f"operation {oi}: replace_cell needs old/find")
                if anchor not in cur:
                    raise ForgeError(f"operation {oi}: old substring not found in cell ({r},{c}); actual={cur!r}")
                new_full = cur.replace(anchor, new, -1 if op.get("all") else 1)
                numeric = _numbers_changed(cur, new_full)
                if numeric:
                    _require_evidence(op, "a numeric cell change")
                # replace within paragraphs preserves local formatting
                done = 0
                for p in cell.text_frame.paragraphs:
                    ptxt = "".join(x.text or "" for x in p.runs)
                    if anchor in ptxt:
                        done += _replace_paragraph(p, anchor, new, replace_all=bool(op.get("all", False)))
                if done == 0:
                    _set_cell_text_preserve(cell, new_full)
                new = new_full
            else:
                if old is not None and coerce_text(old) != cur:
                    raise ForgeError(f"operation {oi}: cell ({r},{c}) old mismatch. actual={cur!r}")
                numeric = _numbers_changed(cur, new)
                if numeric:
                    _require_evidence(op, "a numeric cell change")
                _set_cell_text_preserve(cell, new)
            allow_shape(slide.slide_id, sh.shape_id)
            rec.update(slide=num, slide_id=int(slide.slide_id), shape_id=int(sh.shape_id), row=r, col=c,
                       before=cur, after=new, numeric_change=numeric)
        elif kind == "set_table":
            num, slide = current_slide(op); op["_slide_index"] = num
            sh = _find_shape(slide, op)
            if not getattr(sh, "has_table", False):
                raise ForgeError(f"operation {oi}: shape id={sh.shape_id} is not a table")
            rows = op.get("rows") or op.get("data")
            if not isinstance(rows, list):
                raise ForgeError(f"operation {oi}: set_table requires rows matrix (same dimensions)")
            tbl = sh.table
            if len(rows) != len(tbl.rows) or any(len(r) != len(tbl.columns) for r in rows):
                raise ForgeError(f"operation {oi}: set_table requires existing {len(tbl.rows)}x{len(tbl.columns)} dimensions")
            old_flat = "\n".join(cell.text for row in tbl.rows for cell in row.cells)
            new_flat = "\n".join(coerce_text(v) for row in rows for v in row)
            numeric = _numbers_changed(old_flat, new_flat)
            if numeric:
                _require_evidence(op, "numeric table changes")
            changes = []
            for ri, row in enumerate(rows):
                for ci, val in enumerate(row):
                    cell = tbl.cell(ri, ci)
                    if cell.text != coerce_text(val):
                        changes.append({"row": ri, "col": ci, "before": cell.text, "after": coerce_text(val)})
                        _set_cell_text_preserve(cell, coerce_text(val))
            allow_shape(slide.slide_id, sh.shape_id)
            rec.update(slide=num, slide_id=int(slide.slide_id), shape_id=int(sh.shape_id),
                       cells_changed=changes, numeric_change=numeric)
        elif kind in {"replace_image", "swap_image", "replace_picture"}:
            num, slide = current_slide(op); op["_slide_index"] = num
            sh = _find_shape(slide, op)
            if not _enum_name(sh.shape_type).upper().startswith("PICTURE"):
                raise ForgeError(f"operation {oi}: target shape id={sh.shape_id} is not a picture")
            raw = first_nonempty(op.get("path"), op.get("image"), op.get("asset_path"), op.get("file"))
            if not raw:
                raise ForgeError(f"operation {oi}: replace_image needs path")
            _require_evidence(op, "replacing a figure/image")
            from PIL import Image
            try:
                g = _geom_in_shape(sh)
            except Exception:
                g = None
            if g is None:
                raise ForgeError(f"operation {oi}: cannot read geometry of picture id={sh.shape_id}")
            l, t, w, h = g
            img_path = _resolve_asset(raw, ops_path, input_dir, work_dir)
            old_sid = int(sh.shape_id)
            old_text = _shape_summary(sh)["text"]
            alt = coerce_text(first_nonempty(op.get("alt"), op.get("alt_text"), op.get("caption"), img_path.name))
            # Place with contain-fit inside the old box, preserving z-order slot.
            info = add_picture_contain(slide, img_path, (l, t, w, h), name=first_nonempty(op.get("name"), f"DF_Image_{old_sid}"),
                                       alt=alt, caption=None, ctx=ctx)
            new_shape = None
            for candidate in slide.shapes:
                if int(candidate.shape_id) == int(info["shape_id"]):
                    new_shape = candidate
                    break
            if new_shape is None:
                raise ForgeError("new picture was not found after insertion")
            _replace_shape_rel(prs, slide, sh, new_shape)
            sp = sh._element.getparent()
            if sp is not None:
                sp.remove(sh._element)
            allow_shape(slide.slide_id, old_sid)
            allow_shape(slide.slide_id, new_shape.shape_id)
            rec.update(slide=num, slide_id=int(slide.slide_id), old_shape_id=old_sid, new_shape_id=int(new_shape.shape_id),
                       path=str(img_path), before=old_text, after="PICTURE", numeric_change=False,
                       evidence=_evidence_valid(op.get("evidence")))
        elif kind in {"update_chart", "replace_chart_data", "set_chart_data"}:
            num, slide = current_slide(op); op["_slide_index"] = num
            sh = _find_shape(slide, op)
            if not getattr(sh, "has_chart", False):
                raise ForgeError(f"operation {oi}: shape id={sh.shape_id} is not a native chart")
            _require_evidence(op, "changing chart data")
            chart = sh.chart
            cats = first_nonempty(op.get("categories"), op.get("new_categories"))
            series = first_nonempty(op.get("series"), op.get("new_series"))
            if not isinstance(series, list) or not series:
                raise ForgeError(f"operation {oi}: update_chart needs series list")
            ctype_name = _enum_name(chart.chart_type)
            old_desc = {"chart_type": ctype_name}
            try:
                old_desc["categories"] = [str(c.label) for c in chart.plots[0].categories]
                old_desc["series"] = [{"name": s.name, "values": list(s.values)} for s in chart.plots[0].series]
            except Exception:
                pass
            if "SCATTER" in ctype_name.upper():
                data = XyChartData()
                for si, s in enumerate(series):
                    ser = data.add_series(coerce_text(s.get("name", f"Series {si + 1}")))
                    if "points" in s:
                        for p in s["points"]:
                            if isinstance(p, dict):
                                ser.add_data_point(float(p["x"]), float(p["y"]))
                            else:
                                ser.add_data_point(float(p[0]), float(p[1]))
                    else:
                        xs = s.get("x_values", s.get("x")) or []
                        ys = s.get("y_values", s.get("y")) or []
                        if len(xs) != len(ys):
                            raise ForgeError(f"operation {oi}: scatter x/y length mismatch")
                        for x, y in zip(xs, ys):
                            ser.add_data_point(float(x), float(y))
                chart.replace_data(data)
                norm_series = [{"name": s.get("name", f"Series {i + 1}"),
                                "x_values": s.get("x_values", s.get("x")) or [p.get("x") if isinstance(p, dict) else p[0] for p in s.get("points", [])],
                                "y_values": s.get("y_values", s.get("y")) or [p.get("y") if isinstance(p, dict) else p[1] for p in s.get("points", [])]}
                               for i, s in enumerate(series)]
                norm_cats = None
            else:
                if not isinstance(cats, list) or not cats:
                    raise ForgeError(f"operation {oi}: update_chart needs categories for this chart type")
                data = CategoryChartData(); data.categories = cats
                norm_series = []
                for si, s in enumerate(series):
                    vals = s.get("values", s.get("y_values", s.get("y")))
                    if not isinstance(vals, list) or len(vals) != len(cats):
                        raise ForgeError(f"operation {oi}: series {s.get('name', si + 1)!r} values length must match categories ({len(cats)})")
                    cleaned = [None if v is None or v == "" else float(v) for v in vals]
                    data.add_series(coerce_text(s.get("name", f"Series {si + 1}")), cleaned)
                    norm_series.append({"name": coerce_text(s.get("name", f"Series {si + 1}")), "values": cleaned})
                chart.replace_data(data)
                norm_cats = cats
            allow_shape(slide.slide_id, sh.shape_id)
            rec.update(slide=num, slide_id=int(slide.slide_id), shape_id=int(sh.shape_id), chart_type=ctype_name,
                       before=old_desc, after={"categories": norm_cats, "series": norm_series}, numeric_change=True)
        elif kind == "set_chart_title":
            num, slide = current_slide(op); op["_slide_index"] = num
            sh = _find_shape(slide, op)
            if not getattr(sh, "has_chart", False):
                raise ForgeError(f"operation {oi}: target shape is not a chart")
            chart = sh.chart
            title = coerce_text(first_nonempty(op.get("text"), op.get("title"), op.get("new"), ""))
            old_title = ""
            try:
                old_title = chart.chart_title.text_frame.text if chart.has_title else ""
            except Exception:
                pass
            if _numbers_changed(old_title, title):
                _require_evidence(op, "a numeric chart-title change")
            if title:
                chart.has_title = True
                chart.chart_title.text_frame.text = title
            else:
                chart.has_title = False
            for key, axis_name in (("x_title", "category_axis"), ("y_title", "value_axis")):
                if op.get(key) is not None:
                    try:
                        axis = getattr(chart, axis_name)
                        if op[key]:
                            axis.has_title = True
                            axis.axis_title.text_frame.text = coerce_text(op[key])
                        else:
                            axis.has_title = False
                    except Exception:
                        pass
            allow_shape(slide.slide_id, sh.shape_id)
            rec.update(slide=num, slide_id=int(slide.slide_id), shape_id=int(sh.shape_id), before=old_title, after=title)
        elif kind in {"move", "resize", "move_shape"}:
            num, slide = current_slide(op); op["_slide_index"] = num
            sh = _find_shape(slide, op)
            units = op.get("units", "in")
            before = _snapshot_geom(sh)
            vals = {"left": first_nonempty(op.get("x"), op.get("left"), op.get("left_in")),
                    "top": first_nonempty(op.get("y"), op.get("top"), op.get("top_in")),
                    "width": first_nonempty(op.get("w"), op.get("width"), op.get("width_in")),
                    "height": first_nonempty(op.get("h"), op.get("height"), op.get("height_in"))}
            if all(v is None for v in vals.values()):
                raise ForgeError(f"operation {oi}: move needs at least one of x/y/w/h")
            if vals["left"] is not None:
                sh.left = Emu(_to_emu(vals["left"], units))
            if vals["top"] is not None:
                sh.top = Emu(_to_emu(vals["top"], units))
            if vals["width"] is not None:
                sh.width = Emu(_to_emu(vals["width"], units))
            if vals["height"] is not None:
                sh.height = Emu(_to_emu(vals["height"], units))
            allow_shape(slide.slide_id, sh.shape_id)
            rec.update(slide=num, slide_id=int(slide.slide_id), shape_id=int(sh.shape_id),
                       before=before, after=_snapshot_geom(sh))
        elif kind in {"delete_shape", "remove_shape"}:
            num, slide = current_slide(op); op["_slide_index"] = num
            sh = _find_shape(slide, op)
            if _ph_type(sh) in ("TITLE", "CENTER_TITLE") and not op.get("force"):
                raise ForgeError(f"operation {oi}: refusing to delete title placeholder without force=true")
            sid = int(sh.shape_id)
            before_summary = _shape_summary(sh)
            sh._element.getparent().remove(sh._element)
            allow_shape(slide.slide_id, sid)
            rec.update(slide=num, slide_id=int(slide.slide_id), shape_id=sid, before=before_summary)
        elif kind in {"add_text", "add_textbox"}:
            num, slide = current_slide(op); op["_slide_index"] = num
            box = first_nonempty(op.get("box_in"), op.get("box"))
            if not isinstance(box, (list, tuple)) or len(box) != 4:
                if all(k in op for k in ("x", "y", "w", "h")):
                    box = [op["x"], op["y"], op["w"], op["h"]]
                else:
                    raise ForgeError(f"operation {oi}: add_text needs box_in [l,t,w,h] or x/y/w/h")
            raw = first_nonempty(op.get("paragraphs"), op.get("bullets"), op.get("text"), op.get("body"))
            if raw is None:
                raise ForgeError(f"operation {oi}: add_text needs text/paragraphs")
            specs = normalize_paragraph_specs(raw)
            new_flat = "\n".join(coerce_text(s.get("text", "")) for s in specs if isinstance(s, dict))
            numeric = bool(numeric_tokens(new_flat))
            if numeric:
                _require_evidence(op, "adding text that contains numbers")
            tb = add_textbox(slide, [float(x) for x in box], specs, ctx,
                             name=coerce_text(first_nonempty(op.get("name"), f"DF_AddedText_{oi}")),
                             default_size=float(first_nonempty(op.get("size"), op.get("font_size"), 18.0)),
                             color=first_nonempty(op.get("color"), "text"), bold=op.get("bold"),
                             align=op.get("align", "left"), anchor=op.get("anchor", "top"),
                             margins=tuple(op.get("margins", [0.02, 0.02, 0.02, 0.02])),
                             bullet_default=bool(op.get("bullets") is not None),
                             bullet_char=op.get("bullet_char", "•"),
                             space_after_pt=first_nonempty(op.get("space_after_pt"), 6),
                             line_spacing=first_nonempty(op.get("line_spacing"), 1.08))
            allow_shape(slide.slide_id, tb.shape_id)
            rec.update(slide=num, slide_id=int(slide.slide_id), shape_id=int(tb.shape_id), after=new_flat,
                       numeric_change=numeric)
        elif kind in {"add_image", "add_picture"}:
            num, slide = current_slide(op); op["_slide_index"] = num
            raw = first_nonempty(op.get("path"), op.get("image"), op.get("file"))
            box = first_nonempty(op.get("box_in"), op.get("box"))
            if raw is None or not isinstance(box, (list, tuple)) or len(box) != 4:
                raise ForgeError(f"operation {oi}: add_image needs path and box_in [l,t,w,h]")
            if not bool(op.get("decorative", False)):
                _require_evidence(op, "adding an image/figure")
            img = _resolve_asset(raw, ops_path, input_dir, work_dir)
            info = add_picture_contain(slide, img, [float(x) for x in box],
                                       name=coerce_text(first_nonempty(op.get("name"), f"DF_AddedImage_{oi}")),
                                       alt=coerce_text(first_nonempty(op.get("alt"), op.get("caption"), img.name)),
                                       caption=op.get("caption") or None, ctx=ctx)
            # picture caption is a separate textbox; allow both
            for s in slide.shapes:
                if s.name in (f"DF_AddedImage_{oi}",) or (s.name.startswith("DF_AddedImage_") and s.name.endswith("_caption")):
                    allow_shape(slide.slide_id, s.shape_id)
            allow_shape(slide.slide_id, info["shape_id"])
            rec.update(slide=num, slide_id=int(slide.slide_id), shape_id=int(info["shape_id"]), after=str(img),
                       box_in=info)
        elif kind in {"add_table", "add_chart"}:
            num, slide = current_slide(op); op["_slide_index"] = num
            box = first_nonempty(op.get("box_in"), op.get("box"))
            if not isinstance(box, (list, tuple)) or len(box) != 4:
                raise ForgeError(f"operation {oi}: {kind} needs box_in [l,t,w,h]")
            if kind == "add_table":
                rows = first_nonempty(op.get("rows"), op.get("data"))
                if not rows:
                    raise ForgeError(f"operation {oi}: add_table needs rows")
                new_flat = "\n".join(coerce_text(v) for row in rows for v in row)
                numeric = bool(numeric_tokens(new_flat))
                if numeric:
                    _require_evidence(op, "adding a table containing numbers")
                info = add_table(slide, [float(x) for x in box], rows, ctx, header=bool(op.get("header", True)),
                                 col_widths=op.get("col_widths"), caption=op.get("caption") or None,
                                 name=coerce_text(first_nonempty(op.get("name"), f"DF_AddedTable_{oi}")))
            else:
                _require_evidence(op, "adding a data chart")
                info = add_chart(slide, [float(x) for x in box], op, ctx,
                                 name=coerce_text(first_nonempty(op.get("name"), f"DF_AddedChart_{oi}")))
            allow_shape(slide.slide_id, info["shape_id"])
            for s in slide.shapes:
                if s.name.startswith(f"DF_AddedTable_{oi}") or s.name.startswith(f"DF_AddedChart_{oi}"):
                    allow_shape(slide.slide_id, s.shape_id)
            rec.update(slide=num, slide_id=int(slide.slide_id), shape_id=int(info["shape_id"]), after=info)
        elif kind == "move_slide":
            src = first_nonempty(op.get("slide"), op.get("slide_number"), op.get("from"))
            dst = first_nonempty(op.get("to"), op.get("position"), op.get("target"))
            if src is None or dst is None:
                raise ForgeError(f"operation {oi}: move_slide needs slide and to (both 1-based)")
            src, dst = int(src), int(dst)
            n = len(prs.slides)
            if src < 1 or src > n or dst < 1 or dst > n:
                raise ForgeError(f"operation {oi}: move_slide positions {src}->{dst} out of range 1..{n}")
            sldIdLst = prs.slides._sldIdLst
            el = sldIdLst[src - 1]
            sid = int(prs.slides[src - 1].slide_id)
            sldIdLst.remove(el); sldIdLst.insert(dst - 1, el)
            allowed["order_change"] = True
            rec.update(slide=src, to=dst, slide_id=sid)
        elif kind == "delete_slide":
            num, slide = current_slide(op)
            if len(prs.slides) <= 1:
                raise ForgeError(f"operation {oi}: cannot delete the only slide")
            sid = int(slide.slide_id)
            sldId = prs.slides._sldIdLst[num - 1]
            rId = sldId.rId
            prs.part.drop_rel(rId)
            prs.slides._sldIdLst.remove(sldId)
            allowed["removed_slides"].add(sid)
            rec.update(slide=num, slide_id=sid)
        elif kind == "add_slide":
            spec = first_nonempty(op.get("slide_spec"), op.get("spec"), op.get("data"))
            if not isinstance(spec, dict):
                raise ForgeError(f"operation {oi}: add_slide needs slide_spec object")
            from fg_build import render_slide
            resolver = lambda raw: _resolve_asset(raw, ops_path, input_dir, work_dir)
            _, sr = render_slide(prs, spec, len(prs.slides) + 1, len(prs.slides) + 1, ctx, resolver)
            new_slide = prs.slides[len(prs.slides) - 1]
            new_id = int(new_slide.slide_id)
            for sh in new_slide.shapes:
                allow_shape(new_id, sh.shape_id)
            allowed["added_slides"].add(new_id)
            pos = first_nonempty(op.get("to"), op.get("position"))
            if pos is not None:
                p = int(pos)
                if p < 1 or p > len(prs.slides):
                    raise ForgeError(f"operation {oi}: add_slide position {p} out of range 1..{len(prs.slides)}")
                lst = prs.slides._sldIdLst
                el = lst[len(lst) - 1]; lst.remove(el); lst.insert(p - 1, el)
                allowed["order_change"] = True
            rec.update(new_slide_id=new_id, slide_report=sr, to=pos)
        else:
            raise ForgeError(f"operation {oi}: unsupported op {kind!r}; see references/edit-operations.md")
        rec["applied_at"] = utc_now()
        applied.append(rec)
    # Keep Deck-Forge page numbers truthful after structural edits. Template-native
    # slide-number fields are left to PowerPoint's own field machinery.
    for idx, sl in enumerate(prs.slides, 1):
        for sh in sl.shapes:
            try:
                if sh.name == "DF_PageNumber" and getattr(sh, "has_text_frame", False):
                    if sh.text_frame.text.strip() != str(idx):
                        sh.text_frame.text = str(idx)
                        allowed["modified_slides"].setdefault(int(sl.slide_id), set()).add(int(sh.shape_id))
            except Exception:
                pass
    return applied, allowed


def _geom_in_shape(sh):
    l, t, w, h = sh.left, sh.top, sh.width, sh.height
    if any(v is None for v in (l, t, w, h)):
        return None
    return [int(l) / IN, int(t) / IN, int(w) / IN, int(h) / IN]


def _scope_violations(diff: dict, allowed: dict) -> list[str]:
    violations = []
    allowed_mod = {int(k): {int(x) for x in v} for k, v in allowed.get("modified_slides", {}).items()}
    for s in diff["slides"]:
        sid = int(s["slide_id"])
        if s["status"] == "added":
            if sid not in allowed["added_slides"]:
                violations.append(f"slide {s['after_index']} (id={sid}) was added without an add_slide operation")
            continue
        if s["status"] == "reordered-only":
            continue
        if s["status"] == "modified":
            if sid not in allowed_mod:
                violations.append(f"slide {s['after_index']} (id={sid}) changed but was not an edit target")
                continue
            allowed_ids = allowed_mod[sid]
            for c in s.get("changed_shapes", []):
                if int(c["id"]) not in allowed_ids:
                    violations.append(f"slide {s['after_index']}: shape id={c['id']} changed without being targeted")
            for c in s.get("added_shapes", []):
                if int(c["id"]) not in allowed_ids:
                    violations.append(f"slide {s['after_index']}: shape id={c['id']} was added without being allowed")
            for c in s.get("removed_shapes", []):
                if int(c["id"]) not in allowed_ids:
                    violations.append(f"slide {s['after_index']}: shape id={c['id']} was removed without being targeted")
            if s.get("notes_changed") and len(allowed_ids) == 0 and sid in allowed_mod:
                pass  # notes-only target explicitly recorded as slide entry
            elif s.get("notes_changed") and sid not in allowed_mod:
                violations.append(f"slide {s['after_index']}: notes changed without being targeted")
    for r in diff["removed_slides"]:
        if int(r["slide_id"]) not in allowed["removed_slides"]:
            violations.append(f"slide id={r['slide_id']} was removed without delete_slide")
    if diff["common_slide_order_changed"] and not allowed.get("order_change"):
        violations.append("relative order of surviving slides changed without move_slide")
    return violations


def edit_deck(base_path: str | Path, ops_path: str | Path, out_path: str | Path, *,
              report_path=None, diff_path=None, history_path=None, work_dir=None, label=None, reason="",
              strict=True, input_dir=None, expected_slides=None) -> dict:
    t0 = time.time()
    base = Path(base_path).resolve()
    opath = Path(ops_path).resolve()
    out = Path(out_path).resolve()
    if not base.is_file():
        raise ForgeError(f"baseline deck not found: {base}")
    ops_obj = _normalize_ops(read_json(opath))
    before = snapshot_with_geom(base)
    if ops_obj.get("base_sha256") and str(ops_obj["base_sha256"]).lower() != before["sha256"].lower():
        raise ForgeError("base_sha256 does not match the starting deck; refusing to apply edits to an unexpected version")
    prs = Presentation(str(base))
    theme_info = inspect_pptx(base)["theme"]
    ctx = make_context(theme_info)
    ctx.update({"slide_w_in": int(prs.slide_width) / IN, "slide_h_in": int(prs.slide_height) / IN,
                "margin_in": 0.55, "title_pt": 30.0, "bullet_char": "•"})
    reason_text = str(first_nonempty(ops_obj.get("reason"), reason, ""))
    applied, allowed = _apply_operations(prs, ops_obj["operations"], ctx, opath, input_dir, work_dir, None)
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(out.stem + f".tmp-{os.getpid()}.pptx")
    try:
        prs.save(str(tmp))
        os.replace(tmp, out)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except Exception:
                pass
    after = snapshot_with_geom(out)
    diff = diff_snapshots(before, after)
    # after snapshot includes geometry under private key; remove from output where not needed
    for s in after["slides"]:
        for sh in s["shapes"].values():
            sh.pop("_geom", None)
    violations = _scope_violations(diff, allowed)
    expected_n = first_nonempty(expected_slides, ops_obj.get("expected_slide_count"))
    if expected_n is not None and int(expected_n) != diff["after_slide_count"]:
        violations.append(f"final slide count {diff['after_slide_count']} != required {int(expected_n)}")
    report = {
        "schema_version": "deck-forge-edit/v1", "case_id": ops_obj.get("case_id"),
        "started_at": before.get("created_at") if before.get("created_at") else utc_now(),
        "completed_at": utc_now(), "elapsed_s": round(time.time() - t0, 3),
        "baseline_path": str(base), "baseline_sha256": before["sha256"],
        "operations_path": str(opath), "operations_sha256": sha256_file(opath),
        "output_path": str(out), "output_sha256": sha256_file(out), "output_bytes": out.stat().st_size,
        "reason": reason_text, "version_label": label or ops_obj.get("version") or ops_obj.get("label"),
        "scope_strict": bool(strict), "ok": len(violations) == 0,
        "scope_violations": violations, "operations": applied,
        "slide_count_before": diff["before_slide_count"], "slide_count_after": diff["after_slide_count"],
        "summary": diff["summary"], "input_base_unmodified": before["sha256"] == sha256_file(base),
        "applied_operation_count": len(applied), "masters": after["masters"], "layouts": after["layouts"],
    }
    if diff_path:
        atomic_write_json(diff_path, {"schema_version": "deck-forge-diff/v1", **diff})
    if report_path:
        atomic_write_json(report_path, report)
    if history_path:
        try:
            entry = record_version(history_path, out, label=label or ops_obj.get("version") or ops_obj.get("label"),
                                   reason=reason_text or "scoped edit", report_path=report_path, work_dir=work_dir,
                                   extra={"operation": "edit", "baseline_sha256": before["sha256"],
                                          "slide_count": diff["after_slide_count"], "scope_ok": report["ok"]})
            report["history_entry"] = entry
            if report_path:
                atomic_write_json(report_path, report)
        except Exception as e:
            report.setdefault("warnings", []).append("version history failed: " + str(e))
    if strict and violations:
        raise ForgeError("scoped edit verification failed: " + "; ".join(violations[:6]))
    return report


def cmd_edit(args) -> int:
    try:
        rep = edit_deck(args.base, args.operations, args.out, report_path=args.report, diff_path=args.diff_out,
                        history_path=args.history, work_dir=args.work_dir, label=args.label, reason=args.reason or "",
                        strict=not args.allow_out_of_scope, input_dir=args.input_dir,
                        expected_slides=args.expected_slides)
    except ForgeError as e:
        # Report is written before the strict failure is raised; surface where it is.
        print(f"deck-forge: ERROR: {e}", file=sys.stderr)
        return 1
    summary = {"ok": rep["ok"], "output": rep["output_path"], "sha256": rep["output_sha256"],
               "baseline_sha256": rep["baseline_sha256"],
               "operations_applied": rep["applied_operation_count"],
               "slides_before": rep["slide_count_before"], "slides_after": rep["slide_count_after"],
               "scope_violations": rep["scope_violations"], "summary": rep["summary"],
               "report": args.report, "diff": args.diff_out, "history_entry": rep.get("history_entry")}
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if rep["ok"] else 1


def add_edit_parser(sub):
    p = sub.add_parser("edit", help="apply guarded, object-scoped edits to a starting PPTX")
    p.add_argument("--base", required=True, help="starting deck PPTX (never modified)")
    p.add_argument("--operations", required=True, help="operations JSON (or bare list)")
    p.add_argument("--out", required=True, help="candidate PPTX path")
    p.add_argument("--report", default=None, help="edit_report.json path")
    p.add_argument("--diff-out", default=None, help="deck_diff.json path")
    p.add_argument("--history", default=None, help="version_index.json path")
    p.add_argument("--work-dir", default="/app/work")
    p.add_argument("--label", default=None)
    p.add_argument("--reason", default=None)
    p.add_argument("--input-dir", default="/input")
    p.add_argument("--expected-slides", type=int, default=None)
    p.add_argument("--allow-out-of-scope", action="store_true", help="record scope violations without failing (not recommended)")
    p.set_defaults(func=cmd_edit)
    return p
