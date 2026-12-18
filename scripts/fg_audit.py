"""Mechanical quality gate for a generated/edited PPTX (geometry, density, provenance, freshness)."""
from __future__ import annotations

import argparse
import json
import math
import re
from pathlib import Path

from fg_common import (EMU_PER_INCH, ForgeError, as_list, atomic_write_json, coerce_text, display_width_em,
                       estimate_lines, first_nonempty, numeric_tokens, read_json, sha256_file, utc_now)
from fg_inspect import inspect_pptx

HARD_MIN_PT = 8.0
DESIRED_BODY_MIN_PT = 12.0
MAX_IMAGE_DISTORTION = 0.05
PLACEHOLDER_PATTERNS = [r"click to add", r"lorem ipsum", r"click to edit", r"在此处添加", r"单击此处添加"]


def _inter_area(a, b):
    ax1, ay1, aw, ah = a
    bx1, by1, bw, bh = b
    ax2, ay2 = ax1 + aw, ay1 + ah
    bx2, by2 = bx1 + bw, by1 + bh
    ix = max(0.0, min(ax2, bx2) - max(ax1, bx1))
    iy = max(0.0, min(ay2, by2) - max(ay1, by1))
    return ix * iy


def _shape_box(sh):
    vals = [sh.get("left_in"), sh.get("top_in"), sh.get("width_in"), sh.get("height_in")]
    if any(v is None for v in vals):
        return None
    return [float(x) for x in vals]


def _text_density_text(s):
    if "text_frame" in s:
        return s["text_frame"].get("text", "")
    return ""


def _estimate_text_overflow(shape: dict) -> dict | None:
    if "text_frame" not in shape:
        return None
    tf = shape["text_frame"]
    paras = tf.get("paragraphs", [])
    text = tf.get("text", "")
    if not text.strip():
        return None
    box = _shape_box(shape)
    if not box:
        return None
    w_in, h_in = box[2], box[3]
    # textbox margins are usually 0.1 in L/R and 0.05 in T/B by default; use conservative usable area.
    usable_w_pt = max(20.0, (w_in - 0.12) * 72.0)
    usable_h_pt = max(12.0, (h_in - 0.08) * 72.0)
    is_title = shape.get("placeholder_type") in ("TITLE", "CENTER_TITLE")
    explicit_sizes = tf.get("explicit_font_sizes_pt") or []
    default_sz = None
    if explicit_sizes:
        default_sz = max(explicit_sizes)
    elif is_title:
        default_sz = 32.0
    else:
        # Inherited body sizes are unknown; 18pt is a neutral estimate for a warning-only check.
        default_sz = 18.0
    needed = 0.0
    for p in paras:
        ptxt = p.get("text", "")
        sizes = [r.get("size_pt") for r in p.get("runs", []) if r.get("size_pt")]
        sz = max(sizes) if sizes else default_sz
        if not ptxt:
            needed += sz * 0.8
            continue
        # 1 em is roughly one wide char or ~1.9 Latin chars; display_width_em is more accurate.
        lines = estimate_lines(ptxt, usable_w_pt, sz)
        needed += lines * sz * 1.22
        # Include modest default paragraph spacing where python-pptx exposes it; inspection does not,
        # so use a small allowance only for multi-paragraph frames.
        if len(paras) > 1:
            needed += 4.0
    ratio = needed / usable_h_pt if usable_h_pt else 1.0
    return {"estimated_needed_pt": round(needed, 1), "available_pt": round(usable_h_pt, 1),
            "ratio": round(ratio, 3), "assumed_font_pt": default_sz}


def audit_deck(pptx_path: str | Path, *, template_path=None, plan_path=None, case_path=None,
               pdf_path=None, preview_dir=None, render_record_path=None, edit_report_path=None,
               evidence_audit_path=None, expected_slides=None, expected_minutes=None,
               font_record_path=None, rendered_scope_path=None) -> dict:
    pptx = Path(pptx_path).resolve()
    if not pptx.is_file():
        raise ForgeError(f"PPTX not found: {pptx}")
    info = inspect_pptx(pptx)
    hard, warnings, checks = [], [], {}
    W, H = info["slide_width_in"], info["slide_height_in"]
    slides = info["slides"]
    checks["slide_count"] = len(slides)
    checks["canvas_in"] = [W, H]
    checks["masters"] = info["master_count"]
    checks["layouts"] = sum(len(m["layouts"]) for m in info["masters"])
    if not slides:
        hard.append("deck has no slides")
    if W > H and abs(W / H - 16 / 9) > 0.08:
        warnings.append(f"non-standard widescreen aspect {W:.3f}:{H:.3f}")

    # Template fidelity (theme + master/layout inventory).
    if template_path:
        tp = Path(template_path).resolve()
        if not tp.is_file():
            raise ForgeError(f"template not found: {tp}")
        ti = inspect_pptx(tp)
        theme_equal = bool(info["theme"].get("sha256") and info["theme"].get("sha256") == ti["theme"].get("sha256"))
        checks["template_theme_preserved"] = theme_equal
        checks["template_master_count"] = ti["master_count"]
        checks["template_layout_count"] = sum(len(m["layouts"]) for m in ti["masters"])
        if not theme_equal:
            warnings.append("output theme XML differs from template theme (check whether a different master/theme was required)")
        if info["master_count"] != ti["master_count"]:
            warnings.append(f"master count changed: output {info['master_count']} vs template {ti['master_count']}")
        if checks["layouts"] != checks["template_layout_count"]:
            warnings.append(f"layout count changed: output {checks['layouts']} vs template {checks['template_layout_count']}")
        out_layouts = {(l["global_index"], l["name"]) for m in info["masters"] for l in m["layouts"]}
        tpl_layouts = {(l["global_index"], l["name"]) for m in ti["masters"] for l in m["layouts"]}
        checks["template_layout_inventory_preserved"] = out_layouts == tpl_layouts
        if out_layouts != tpl_layouts:
            warnings.append("layout inventory (index/name) differs from template")
    else:
        checks["template_checked"] = False

    # Plan-driven checks.
    plan = None
    plan_slides = []
    if plan_path:
        plan = read_json(plan_path)
        plan_slides = first_nonempty(plan.get("slides"), plan.get("pages")) or []
        if isinstance(plan_slides, list):
            if len(plan_slides) != len(slides):
                hard.append(f"slide count mismatch: deck {len(slides)} vs plan {len(plan_slides)}")
            checks["plan_slide_count"] = len(plan_slides)
            missing_ev = [i for i, s in enumerate(plan_slides, 1)
                          if not as_list((s or {}).get("evidence") if isinstance(s, dict) else None)]
            checks["plan_slides_without_evidence"] = missing_ev
            if missing_ev:
                warnings.append("plan slides without structured evidence: " + ", ".join(map(str, missing_ev)))
            missing_notes = []
            for i, s in enumerate(plan_slides, 1):
                if isinstance(s, dict):
                    n = first_nonempty(s.get("notes"), s.get("speaker_notes"), s.get("narration"))
                    if not n:
                        missing_notes.append(i)
            if missing_notes:
                warnings.append("plan slides without planned speaker notes: " + ", ".join(map(str, missing_notes)))
            # timing
            secs = []
            for s in plan_slides:
                if isinstance(s, dict) and isinstance(s.get("seconds"), (int, float)):
                    secs.append(float(s["seconds"]))
            exp_min = first_nonempty(expected_minutes, plan.get("duration_minutes"), plan.get("talk_minutes"))
            checks["planned_seconds_sum"] = sum(secs) if secs else None
            if exp_min is not None:
                try:
                    exp_sec = float(exp_min) * 60.0
                    checks["expected_talk_seconds"] = exp_sec
                    if len(secs) == len(plan_slides):
                        if abs(sum(secs) - exp_sec) > 0.51:
                            warnings.append(f"talk timing: planned {sum(secs):g}s vs required {exp_sec:g}s")
                    else:
                        warnings.append(f"talk timing is incomplete: {len(secs)}/{len(plan_slides)} slides declare seconds")
                except Exception:
                    warnings.append("expected duration is not numeric")
    if expected_slides is None and case_path:
        try:
            case = read_json(case_path)
            for k in ("slide_count", "required_slides", "num_slides", "target_slides"):
                if isinstance(case.get(k), int):
                    expected_slides = case[k]; break
        except Exception:
            pass
    if expected_slides is not None:
        checks["expected_slide_count"] = int(expected_slides)
        if len(slides) != int(expected_slides):
            hard.append(f"slide count {len(slides)} != required {int(expected_slides)}")

    # Render/evidence freshness records.
    if render_record_path:
        rr = read_json(render_record_path)
        checks["render_record_ok"] = bool(rr.get("ok"))
        checks["render_record_sha_matches"] = rr.get("pptx_sha256") == info["sha256"]
        if not rr.get("ok"):
            hard.append("render record reports unsuccessful export")
        if rr.get("pptx_sha256") != info["sha256"]:
            hard.append("render record refers to a different PPTX hash (stale PDF/previews)")
        if rr.get("preview_count", 0) != len(slides):
            hard.append(f"render record preview count {rr.get('preview_count')} != slide count {len(slides)}")
        pdfp = Path(rr.get("pdf", "")) if rr.get("pdf") else None
        if pdfp and not pdfp.is_file():
            hard.append("render record PDF is missing")
        elif pdfp and rr.get("pdf_sha256") and sha256_file(pdfp) != rr.get("pdf_sha256"):
            hard.append("PDF on disk no longer matches the render record")
    else:
        checks["render_record_checked"] = False
    if evidence_audit_path:
        ea = read_json(evidence_audit_path)
        counts = ea.get("counts", {})
        checks["evidence_audit_counts"] = counts
        bad = counts.get("unverified", 0) + counts.get("missing", 0)
        if bad:
            warnings.append(f"evidence audit: {bad} missing/unverified entries (inspect OCR/extraction before accepting)")
    if edit_report_path:
        er = read_json(edit_report_path)
        checks["edit_scope_ok"] = bool(er.get("ok"))
        checks["edit_output_sha_matches"] = er.get("output_sha256") == info["sha256"]
        if er.get("ok") is False:
            hard.append("edit report records scope violations")
        if er.get("output_sha256") != info["sha256"]:
            warnings.append("edit report output hash differs from audited deck (later generation may explain this)")
    if font_record_path:
        fr = read_json(font_record_path)
        checks["font_record_sha_matches"] = fr.get("pptx_sha256") == info["sha256"]
        if fr.get("pptx_sha256") != info["sha256"]:
            hard.append("font record refers to a different PPTX hash")
        checks["font_record_requested"] = len(fr.get("requested_fonts_all", []))
        checks["font_record_embedded_files"] = len(fr.get("embedded_font_files", []))
        checks["font_record_confirmed_missing"] = fr.get("confirmed_missing_by_local_font_database", [])
        checks["font_record_unverified"] = fr.get("unverified_availability", [])
        if checks["font_record_confirmed_missing"]:
            warnings.append("font record reports locally missing fonts (renderer may substitute): " + ", ".join(checks["font_record_confirmed_missing"][:8]))
        if checks["font_record_unverified"]:
            warnings.append("font availability could not be verified locally for: " + ", ".join(checks["font_record_unverified"][:8]))
    if rendered_scope_path:
        rs = read_json(rendered_scope_path)
        checks["rendered_scope_ok"] = bool(rs.get("ok"))
        checks["rendered_scope_summary"] = rs.get("summary")
        checks["rendered_scope_after_sha_matches"] = (rs.get("after_pptx_sha256") in (None, info["sha256"]))
        if not rs.get("ok"):
            hard.append("rendered pixel scope check reports violations")
        if rs.get("after_pptx_sha256") not in (None, info["sha256"]):
            hard.append("rendered pixel scope report refers to a different candidate PPTX hash")

    per_slide = []
    total_notes = 0
    page_numbers = 0
    for sl in slides:
        num = sl["index"]
        issues = {"hard": [], "warnings": []}
        role = "title" if num == 1 else "content"
        if plan and num <= len(plan_slides) and isinstance(plan_slides[num - 1], dict):
            role = str(plan_slides[num - 1].get("role", role)).lower()
        title_text = ""
        text_chars = 0
        content_boxes = []
        for sh in sl["shapes"]:
            sid = sh.get("id")
            sname = f"id={sid} '{sh.get('name')}'"
            box = _shape_box(sh)
            stype = str(sh.get("shape_type", "")).upper()
            if box:
                l, t, w, h = box
                outside = l < -0.03 or t < -0.03 or l + w > W + 0.03 or t + h > H + 0.03
                has_content = ("text_frame" in sh and sh["text_frame"].get("text", "").strip()) or any(k in sh for k in ("picture", "table", "chart"))
                if outside and has_content:
                    issues["hard"].append(f"content shape {sname} extends outside canvas: {[round(x, 2) for x in box]} vs {W}x{H}")
                elif outside:
                    issues["warnings"].append(f"decorative shape {sname} extends outside canvas")
            if sh.get("is_placeholder") and sh.get("placeholder_type") in ("TITLE", "CENTER_TITLE"):
                title_text = sh.get("text_frame", {}).get("text", "").strip()
                if not title_text:
                    issues["warnings"].append(f"empty title placeholder {sname}")
            elif not title_text and sh.get("text_frame", {}).get("text", "").strip():
                title_text = sh["text_frame"]["text"].strip()
            tf = sh.get("text_frame")
            if tf and tf.get("text", "").strip():
                txt = tf["text"].strip()
                text_chars += len(txt)
                if len(txt) <= 4 and txt.isdigit():
                    page_numbers += 1
                low = txt.lower()
                for pat in PLACEHOLDER_PATTERNS:
                    if re.search(pat, low):
                        issues["hard"].append(f"placeholder prompt text remains in {sname}: {txt[:70]!r}")
                        break
                if re.search(r"\b(TODO|TBD|FIXME)\b|\[\s*(citation|cite|reference)\s*\]", txt, re.I):
                    issues["warnings"].append(f"unresolved marker in {sname}: {txt[:80]!r}")
                sizes = tf.get("explicit_font_sizes_pt") or []
                if sizes:
                    mn = min(sizes)
                    if mn < HARD_MIN_PT:
                        issues["hard"].append(f"text below {HARD_MIN_PT:g} pt in {sname}: {mn:g} pt")
                    elif mn < DESIRED_BODY_MIN_PT and len(txt) >= 24 and not (sh.get("placeholder_type") in ("FOOTER", "SLIDE_NUMBER", "DATE") or "caption" in sh.get("name", "").lower() or "footer" in sh.get("name", "").lower() or "page" in sh.get("name", "").lower()):
                        issues["warnings"].append(f"small body text {mn:g} pt in {sname} (desired ≥{DESIRED_BODY_MIN_PT:g} pt)")
                ov = _estimate_text_overflow(sh)
                if ov and ov["ratio"] > 1.10:
                    (issues["warnings"]).append(f"possible text overflow in {sname}: estimate {ov['ratio']:.2f}× box height (assumed {ov['assumed_font_pt']:g} pt; confirm in rendered PNG)")
                # content box for overlap analysis
                if box:
                    content_boxes.append({"id": sid, "name": sh.get("name"), "kind": "text", "box": box})
                # density for non-title body-like boxes
                if sh.get("placeholder_type") not in ("TITLE", "CENTER_TITLE") and "caption" not in sh.get("name", "").lower():
                    if len(txt) > 700:
                        issues["warnings"].append(f"dense text frame {sname}: {len(txt)} characters — consider moving detail to notes")
                # explicit title lone-line check
                if sh.get("placeholder_type") in ("TITLE", "CENTER_TITLE") and box:
                    sizes_for_title = sizes or [32.0]
                    sz = max(sizes_for_title)
                    lines = estimate_lines(txt, max(40.0, (box[2] - 0.12) * 72), sz)
                    if lines > 2:
                        issues["warnings"].append(f"title wraps to ~{lines} lines in {sname}; shorten claim")
            if "table" in sh:
                tbl = sh["table"]
                if box:
                    content_boxes.append({"id": sid, "name": sh.get("name"), "kind": "table", "box": box})
                if tbl["rows"] > 8 or tbl["cols"] > 6:
                    issues["warnings"].append(f"dense table {sname}: {tbl['rows']}×{tbl['cols']} (target ≤8×6, ideally ≤6×5)")
                rh = tbl.get("row_heights_in") or []
                cw = tbl.get("col_widths_in") or []
                if box and rh and sum(x for x in rh if x) > box[3] + 0.12:
                    issues["warnings"].append(f"table {sname} rows request {sum(rh):.2f} in > box height {box[3]:.2f} in")
                if box and rh and cw:
                    # rough cell overflow; only for explicit 11pt+ readable tables
                    for ri, row in enumerate(tbl.get("cells", [])):
                        for ci, val in enumerate(row):
                            if ri >= len(rh) or ci >= len(cw) or not val:
                                continue
                            col_w = max(0.3, cw[ci] - 0.12)
                            row_h = max(0.18, rh[ri] - 0.06)
                            fs = 15.0 if tbl["rows"] <= 4 else (14.0 if tbl["rows"] <= 6 else 12.0)
                            needed_lines = estimate_lines(str(val), col_w * 72, fs)
                            if needed_lines * fs * 1.2 / 72 > row_h * 1.20:
                                issues["warnings"].append(f"table cell ({ri},{ci}) may wrap/overflow: {str(val)[:60]!r}")
            if "chart" in sh:
                ch = sh["chart"]
                if box:
                    content_boxes.append({"id": sid, "name": sh.get("name"), "kind": "chart", "box": box})
                for si, ser in enumerate(ch.get("series", [])):
                    vals = ser.get("values", [])
                    if any(v is None for v in vals):
                        issues["warnings"].append(f"chart {sname} series {si + 1} contains blanks")
                if not ch.get("series"):
                    issues["hard"].append(f"chart {sname} has no readable series")
                if ch.get("chart_type", "").upper().startswith(("COLUMN", "BAR")) and box:
                    # Read the axis minimum from the live chart in a separate pass below.
                    pass
            if "picture" in sh:
                pic = sh["picture"]
                if box:
                    content_boxes.append({"id": sid, "name": sh.get("name"), "kind": "picture", "box": box})
                d = pic.get("distortion")
                if d is not None and d > MAX_IMAGE_DISTORTION:
                    issues["hard"].append(f"picture {sname} stretched {d:.1%} (limit {MAX_IMAGE_DISTORTION:.0%})")
                px = pic.get("pixel_size")
                if px and box and box[2] > 0:
                    eff_dpi = px[0] / box[2]
                    if eff_dpi < 72:
                        issues["warnings"].append(f"low-resolution picture {sname}: ~{eff_dpi:.0f} dpi at display size")
                if not pic.get("alt_text"):
                    issues["warnings"].append(f"picture {sname} has no alt text")
        # overlap warnings (intentional card backgrounds with no content are excluded)
        for i in range(len(content_boxes)):
            for j in range(i + 1, len(content_boxes)):
                a, b = content_boxes[i], content_boxes[j]
                area = _inter_area(a["box"], b["box"])
                if area <= 0:
                    continue
                min_area = min(a["box"][2] * a["box"][3], b["box"][2] * b["box"][3])
                if min_area > 0 and area / min_area > 0.16:
                    issues["warnings"].append(f"possible overlap {area / min_area:.0%} between {a['kind']} id={a['id']} and {b['kind']} id={b['id']} (confirm visually)")
        # notes
        notes = sl.get("notes", "")
        if notes.strip():
            total_notes += 1
        else:
            issues["warnings"].append("speaker notes are missing")
        if role not in ("title", "cover", "section", "divider") and not sl.get("has_title_placeholder"):
            issues["warnings"].append("content slide has no title placeholder")
        # plan cross-check
        if plan and num <= len(plan_slides) and isinstance(plan_slides[num - 1], dict):
            ps = plan_slides[num - 1]
            planned_title = coerce_text(first_nonempty(ps.get("title"), ps.get("claim"), "")).strip()
            if planned_title and title_text and planned_title != title_text:
                issues["warnings"].append(f"plan title differs from deck title: plan={planned_title[:70]!r}, deck={title_text[:70]!r}")
        per_slide.append({"slide": num, "role": role, "title": title_text[:200], "notes_chars": len(notes),
                          "text_chars": text_chars, "shape_count": len(sl["shapes"]), **issues})

    if total_notes < len(slides):
        warnings.append(f"speaker notes present on {total_notes}/{len(slides)} slides")
    checks["notes_present_slides"] = total_notes
    if len(slides) >= 3 and page_numbers < len(slides) - 1:
        warnings.append(f"page numbers found on {page_numbers}/{len(slides)} slides")
    checks["page_number_slides"] = page_numbers

    # Live chart axis check (bar/column only) using python-pptx.
    try:
        from pptx import Presentation
        prs = Presentation(str(pptx))
        for i, slide in enumerate(prs.slides, 1):
            for sh in slide.shapes:
                if getattr(sh, "has_chart", False):
                    try:
                        ctype = getattr(sh.chart.chart_type, "name", str(sh.chart.chart_type)).upper()
                        if ctype.startswith(("COLUMN", "BAR")):
                            vals = []
                            for s in sh.chart.plots[0].series:
                                try:
                                    vals.extend(float(v) for v in s.values if v is not None)
                                except Exception:
                                    pass
                            if vals and all(v >= 0 for v in vals):
                                mn = sh.chart.value_axis.minimum_scale
                                if mn is not None and mn > 0:
                                    warnings.append(f"slide {i}: {ctype} value axis starts at {mn:g} rather than 0; bar length may exaggerate differences")
                    except Exception:
                        pass
    except Exception as e:
        warnings.append("live chart-axis check skipped: " + str(e))

    report = {
        "schema_version": "deck-forge-audit/v1", "checked_at": utc_now(),
        "deck": str(pptx), "deck_sha256": info["sha256"], "slide_count": len(slides),
        "checks": checks, "hard_defects": hard, "warnings": warnings, "ok": len(hard) == 0,
        "per_slide": per_slide,
        "manual_review_required": [
            "Every number, unit, comparison condition, figure/table identity and citation matches the actual source page.",
            "Each title is a defensible claim supported by the visible evidence on that slide.",
            "Speaker notes add interpretation, transitions, limitations or backup rather than reading the slide.",
            "Rendered PNGs were visually inspected at readable resolution for clipping, overlap, missing glyphs and template consistency.",
            "Template-specific brand rules not representable as geometry checks are respected.",
        ],
        "limitations": [
            "Text-overflow and overlap checks are conservative heuristics; rendered PNG inspection remains authoritative.",
            "This audit cannot certify scientific correctness, significance claims or narrative quality.",
            "A clean audit of a draft does not make an unverified scientific claim true.",
        ],
    }
    return report


def cmd_audit(args) -> int:
    rep = audit_deck(args.pptx, template_path=args.template, plan_path=args.plan, case_path=args.case,
                     render_record_path=args.render_record, edit_report_path=args.edit_report,
                     evidence_audit_path=args.evidence_audit, expected_slides=args.expected_slides,
                     expected_minutes=args.expected_minutes, font_record_path=args.font_record,
                     rendered_scope_path=args.rendered_scope)
    if args.out:
        atomic_write_json(args.out, rep)
    summary = {"ok": rep["ok"], "slide_count": rep["slide_count"], "hard_defects": rep["hard_defects"],
               "warnings": rep["warnings"], "checks": rep["checks"], "report": args.out,
               "manual_review_required": rep["manual_review_required"]}
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if rep["ok"] else 1


def add_audit_parser(sub):
    p = sub.add_parser("audit", help="run mechanical quality gate on the actual PPTX")
    p.add_argument("--pptx", required=True)
    p.add_argument("--out", default=None)
    p.add_argument("--template", default=None)
    p.add_argument("--plan", default=None)
    p.add_argument("--case", default=None)
    p.add_argument("--render-record", default=None)
    p.add_argument("--edit-report", default=None)
    p.add_argument("--evidence-audit", default=None)
    p.add_argument("--font-record", default=None)
    p.add_argument("--rendered-scope", default=None)
    p.add_argument("--expected-slides", type=int, default=None)
    p.add_argument("--expected-minutes", type=float, default=None)
    p.set_defaults(func=cmd_audit)
    return p
