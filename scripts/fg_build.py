"""Template-aware generation of an editable academic deck from a JSON plan."""
from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import sys
from pathlib import Path

from fg_common import (EMU_PER_INCH, ForgeError, as_list, atomic_write_json, blend, coerce_text,
                       contrast_ratio, display_width_em, estimate_lines, first_nonempty, read_json,
                       safe_rel, sha256_file, utc_now)
from fg_draw import (I, IN, MSO_ANCHOR, MSO_SHAPE, PP_ALIGN, Emu, Inches, Pt, add_chart, add_picture_contain,
                     add_rect, add_table, add_takeaway, add_textbox, fit_font_size, format_notes,
                     make_context, normalize_paragraph_specs, resolve_color, style_run, write_text_frame)
from fg_history import record_version
from fg_inspect import DEFAULT_THEME, inspect_pptx

TITLE_ROLES = {"title", "cover", "opening", "closing", "thankyou", "thanks", "closing_remarks"}
SECTION_ROLES = {"section", "divider", "section_divider", "part"}
TITLE_PH_TYPES = {"TITLE", "CENTER_TITLE"}
SUBTITLE_PH_TYPES = {"SUBTITLE"}
NON_BODY_PH_TYPES = {"TITLE", "CENTER_TITLE", "SUBTITLE", "DATE", "FOOTER", "SLIDE_NUMBER", "HEADER"}
BODY_PH_TYPES = {"BODY", "OBJECT", "VERTICAL_BODY", "VERTICAL_OBJECT", "TABLE", "CHART", "PICTURE",
                 "MEDIA_CLIP", "VERTICAL_TITLE"}


def ptype(shape) -> str | None:
    try:
        v = shape.placeholder_format.type
        return getattr(v, "name", None) or str(v).split("(")[0].strip()
    except Exception:
        return None


def pidx(shape):
    try:
        return int(shape.placeholder_format.idx)
    except Exception:
        return None


def shape_title(slide):
    try:
        t = slide.shapes.title
        if t is not None:
            return t
    except Exception:
        pass
    for sh in slide.shapes:
        if getattr(sh, "is_placeholder", False) and ptype(sh) in TITLE_PH_TYPES:
            return sh
    return None


def all_layouts(prs) -> list:
    out = []
    for mi, master in enumerate(prs.slide_masters):
        for li, layout in enumerate(master.slide_layouts):
            out.append({"global_index": len(out), "master_index": mi, "layout_index": li,
                        "layout": layout, "name": layout.name})
    return out


def layout_phs(layout) -> list[dict]:
    out = []
    for ph in layout.placeholders:
        out.append({"idx": pidx(ph), "type": ptype(ph), "shape": ph,
                    "area_in2": ((ph.width or 0) / IN) * ((ph.height or 0) / IN)})
    return out


def _resolve_layout(prs, slide_plan: dict):
    info = all_layouts(prs)
    hint = first_nonempty(slide_plan.get("layout_index"), slide_plan.get("layout"),
                          slide_plan.get("layout_name"))
    if hint is None and isinstance(slide_plan.get("layout_hint"), dict):
        hint = first_nonempty(slide_plan["layout_hint"].get("index"), slide_plan["layout_hint"].get("name"))
    if hint is not None:
        if isinstance(hint, (int, float)) and not isinstance(hint, bool):
            idx = int(hint)
            if 0 <= idx < len(info):
                return info[idx]
            raise ForgeError(f"layout index {idx} out of range 0..{len(info) - 1}")
        if isinstance(hint, str):
            h = hint.strip()
            if h.isdigit():
                idx = int(h)
                if 0 <= idx < len(info):
                    return info[idx]
                raise ForgeError(f"layout index {idx} out of range 0..{len(info) - 1}")
            exact = [x for x in info if x["name"].lower() == h.lower()]
            if len(exact) == 1:
                return exact[0]
            if len(exact) > 1:
                for x in exact:
                    if x["master_index"] == 0:
                        return x
            part = [x for x in info if h.lower() in x["name"].lower()]
            if len(part) == 1:
                return part[0]
            if len(part) > 1:
                for x in part:
                    if x["name"].lower() == h.lower():
                        return x
                raise ForgeError(f"layout hint {hint!r} is ambiguous: " + ", ".join(
                    f"{x['global_index']}:{x['name']}" for x in part))
            raise ForgeError(f"layout {hint!r} not found; available: " + ", ".join(
                f"{x['global_index']}:{x['name']}" for x in info))
    return None


def choose_layout(prs, slide_plan: dict, role: str, *, custom: bool):
    explicit = _resolve_layout(prs, slide_plan)
    if explicit is not None:
        return explicit
    layouts = all_layouts(prs)
    if not layouts:
        raise ForgeError("template contains no slide layouts")

    def score(item):
        phs = layout_phs(item["layout"])
        types = [p["type"] for p in phs]
        name = item["name"].lower()
        has_title = any(t in TITLE_PH_TYPES for t in types)
        has_sub = any(t in SUBTITLE_PH_TYPES for t in types)
        bodies = [p for p in phs if p["type"] not in NON_BODY_PH_TYPES]
        s = 0.0
        if role in TITLE_ROLES:
            s += 6 if has_title else -10
            s += 4 if has_sub else 0
            if any(w in name for w in ("title slide", "cover", "title page", "封面", "标题幻灯片")): s += 4
            if any(w in name for w in ("section", "divider", "章节", "过渡")): s -= 4
            if len(bodies) > 1: s -= 1
        elif role in SECTION_ROLES:
            s += 6 if has_title else -10
            s += 3 if has_sub else 0
            if any(w in name for w in ("section", "divider", "章节", "过渡")): s += 5
            if any(w in name for w in ("title slide", "cover", "封面")): s -= 2
        elif not custom:
            s += 6 if has_title else -12
            s += 5 if bodies else -3
            if any(w in name for w in ("content", "正文", "标题和内容", "bullet")): s += 2
            if any(w in name for w in ("two content", "两栏", "comparison", "比较")): s -= 2
            if any(w in name for w in ("section", "title slide", "cover", "封面", "章节")): s -= 3
            if len(bodies) > 1: s -= 0.7 * (len(bodies) - 1)
        else:
            s += 7 if has_title else -12
            if not bodies: s += 3
            if any(w in name for w in ("title only", "仅标题", "blank", "空白")): s += 2.5
            if has_sub: s -= 1.5
            if any(w in name for w in ("section", "title slide", "cover", "章节", "封面")): s -= 4
            if any(w in name for w in ("two content", "comparison", "两栏", "比较")): s -= 2
            # Keep layout search stable within master 0 on ties.
            if item["master_index"] == 0: s += 0.25
        return (-s, item["global_index"])

    return sorted(layouts, key=score)[0]


def remove_existing_slides(prs):
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.rId
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)


def scale_default_template_to_widescreen(prs, old_width_emu: int, new_width_emu: int):
    """When no template is supplied, widen python-pptx's 4:3 sample layouts to 16:9.

    Only master/layout decoration and placeholder geometry are scaled; text sizes and
    the theme remain unchanged. This avoids leaving generated content in the left 75%
    of a widescreen canvas when a real template is absent.
    """
    if not old_width_emu:
        return
    factor = float(new_width_emu) / float(old_width_emu)
    shapes = []
    for master in prs.slide_masters:
        shapes.extend(list(master.shapes))
        for layout in master.slide_layouts:
            shapes.extend(list(layout.shapes))
    # Capture every original coordinate before mutating anything: placeholders without
    # an explicit xfrm inherit from the master, so reading them after the master is
    # scaled would apply the factor twice.
    captured = []
    for sh in shapes:
        try:
            vals = [sh.left, sh.top, sh.width, sh.height]
            if all(v is not None for v in vals):
                captured.append((sh, int(vals[0]), int(vals[1]), int(vals[2]), int(vals[3])))
        except Exception:
            pass
    for sh, old_left, old_top, old_width, old_height in captured:
        try:
            # Assign all four coordinates: partial assignment on inherited placeholders
            # would create an incomplete xfrm and zero the untouched dimensions.
            sh.left = Emu(int(round(old_left * factor)))
            sh.top = Emu(old_top)
            sh.width = Emu(int(round(old_width * factor)))
            sh.height = Emu(old_height)
        except Exception:
            pass


def remove_placeholders(slide, keep=()):
    keep_ids = {id(x) for x in keep if x is not None}
    keep_elements = {x._element for x in keep if x is not None}
    for sh in list(slide.shapes):
        if getattr(sh, "is_placeholder", False) and sh._element not in keep_elements:
            el = sh._element
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)


def _geom_in(shape):
    try:
        vals = [shape.left, shape.top, shape.width, shape.height]
        if any(v is None for v in vals):
            return None
        l, t, w, h = [float(v) / IN for v in vals]
        if w <= 0.05 or h <= 0.05:
            return None
        return [l, t, w, h]
    except Exception:
        return None


def inherited_placeholder_pt(layout, slide_ph=None, *, kind: str = "body"):
    """Best-effort effective level-1 font size from layout placeholder → master text style.

    Returns None if the template does not declare one. Used only for template body/title
    placeholders; standalone added shapes keep explicit hierarchy sizes.
    """
    idx = None
    typ = None
    if slide_ph is not None:
        try:
            idx = int(slide_ph.placeholder_format.idx)
            typ = ptype(slide_ph)
        except Exception:
            pass
    if layout is not None:
        # Layout-level lstStyle override for the matching placeholder.
        try:
            for ph in layout.placeholders:
                same_idx = idx is not None and pidx(ph) == idx
                same_type = typ is not None and ptype(ph) == typ and idx is None
                if not (same_idx or same_type):
                    continue
                for xp in (".//a:lstStyle/a:lvl1pPr/a:defRPr/@sz", ".//a:lstStyle/a:lvl2pPr/a:defRPr/@sz"):
                    vals = ph._element.xpath(xp)
                    if vals:
                        try:
                            return int(vals[0]) / 100.0
                        except Exception:
                            pass
        except Exception:
            pass
        try:
            master = layout.slide_master
            t = typ or ("TITLE" if kind == "title" else "BODY")
            style_name = "titleStyle" if t in {"TITLE", "CENTER_TITLE"} or kind == "title" else "bodyStyle"
            vals = master._element.xpath(f".//p:txStyles/p:{style_name}/a:lvl1pPr/a:defRPr/@sz")
            if not vals and style_name == "bodyStyle":
                vals = master._element.xpath(".//p:txStyles/p:otherStyle/a:lvl1pPr/a:defRPr/@sz")
            if vals:
                return int(vals[0]) / 100.0
        except Exception:
            pass
    return None


def content_box(slide, ctx, layout=None, title=None, fallback_placeholder=None):
    """Find the body area: existing body placeholder → layout body placeholder → title-derived."""
    title = title or shape_title(slide)
    phs = []
    for sh in slide.shapes:
        if getattr(sh, "is_placeholder", False) and ptype(sh) not in NON_BODY_PH_TYPES:
            g = _geom_in(sh)
            if g:
                phs.append((g[2] * g[3], g, sh))
    if phs:
        phs.sort(key=lambda x: -x[0])
        return phs[0][1]
    if fallback_placeholder is not None:
        g = _geom_in(fallback_placeholder)
        if g:
            return g
    if layout is not None:
        cands = []
        for ph in layout.placeholders:
            if getattr(ph, "placeholder_format", None) is not None and ptype(ph) not in NON_BODY_PH_TYPES:
                g = _geom_in(ph)
                if g:
                    cands.append((g[2] * g[3], g))
        if cands:
            cands.sort(key=lambda x: -x[0])
            return cands[0][1]
    W, H = ctx["slide_w_in"], ctx["slide_h_in"]
    m = ctx["margin_in"]
    tg = _geom_in(title) if title is not None else None
    if tg:
        l = max(0.25, min(tg[0], W * 0.2))
        w = min(W - 2 * l, max(W * 0.55, tg[2]))
        top = tg[1] + tg[3] + 0.14
    else:
        l, w, top = m, W - 2 * m, max(1.3, H * 0.20)
    bottom = H - max(0.42, H * 0.065)
    if bottom - top < 1.2:
        top = max(1.15, H * 0.18)
        bottom = H - 0.35
    return [round(l, 4), round(top, 4), round(w, 4), round(max(0.5, bottom - top), 4)]


def _default_title_box(ctx):
    W, H = ctx["slide_w_in"], ctx["slide_h_in"]
    m = ctx["margin_in"]
    return [m, max(0.30, H * 0.075), W - 2 * m, max(0.70, H * 0.125)]


def fill_title(slide, title_text, role, ctx, slide_plan, report):
    sh = shape_title(slide)
    title_text = coerce_text(title_text).strip()
    if sh is not None:
        sz = None
        if role not in TITLE_ROLES and role not in SECTION_ROLES:
            inherited = inherited_placeholder_pt(slide.slide_layout, sh, kind="title")
            target_pt = float(inherited) if inherited else float(ctx["title_pt"])
            g = _geom_in(sh)
            # Keep the template's title size exactly when the claim fits on the title line(s).
            if g:
                usable_w = max(60.0, (g[2] - 0.12) * 72)
                max_em = max(8.0, usable_w / target_pt)
                if display_width_em(title_text) > max_em:
                    # Long titles: reduce only as much as needed (floor 24pt), never below template floor.
                    sz = max(24.0, usable_w / max(display_width_em(title_text), 1.0) * 0.98)
                    sz = round(sz * 2) / 2.0
                    sz = min(sz, round(target_pt * 2) / 2.0)
                elif inherited and inherited <= 40.0:
                    # Template size already fits: inherit it without a run-level override.
                    sz = None
                else:
                    sz = min(target_pt, 36.0)
        write_text_frame(sh.text_frame, [{"text": title_text}], default_size=sz,
                         default_bold=True if sz is not None else None,
                         word_wrap=True, margins_in=(0.0, 0.0, 0.0, 0.0))
        report["title_shape_id"] = int(sh.shape_id)
        report["title_size_pt"] = sz or "inherited"
        if sh.text_frame.text.strip() != title_text:
            report["warnings"].append("title readback differs from requested text after whitespace normalization")
        return sh
    # No title placeholder in layout: create a styled textbox and remove empty placeholders later.
    box = _default_title_box(ctx)
    tb = add_textbox(slide, box, [{"text": title_text, "bold": True}], ctx, name="DF_Title",
                     default_size=ctx["title_pt"], color="text", bold=True, align="left",
                     anchor="middle", margins=(0.02, 0.0, 0.02, 0.0), line_spacing=1.0)
    for p in tb.text_frame.paragraphs:
        for r in p.runs:
            style_run(r, latin=ctx["fonts"].get("major_latin"), ea=ctx["fonts"].get("major_ea") or ctx["fonts"].get("major_latin"))
    report["title_shape_id"] = int(tb.shape_id)
    report["title_size_pt"] = ctx["title_pt"]
    return tb


def set_notes(slide, notes_text: str):
    txt = format_notes(notes_text)
    if txt:
        slide.notes_slide.notes_text_frame.text = txt
    return len(txt)


def add_footer(slide, ctx, page_num: int, total: int, footer_text=None, *, title_slide=False):
    """Add a restrained page number/footer only when the template did not already provide one."""
    W, H = ctx["slide_w_in"], ctx["slide_h_in"]
    # Did the layout/slide already supply a text footer/slide number?
    has_num = False
    for sh in slide.shapes:
        if getattr(sh, "is_placeholder", False):
            t = ptype(sh)
            if t == "SLIDE_NUMBER":
                # Prefer a real textbox we control; an empty inherited field can disappear on export.
                continue
            if t == "FOOTER" and footer_text:
                try:
                    write_text_frame(sh.text_frame, [{"text": coerce_text(footer_text)}], default_size=9.5,
                                     default_color=ctx["colors"]["muted"], align="left",
                                     margins_in=(0.02, 0.0, 0.02, 0.0))
                except Exception:
                    pass
        elif getattr(sh, "has_text_frame", False):
            txt = sh.text_frame.text.strip()
            if len(txt) <= 3 and txt.isdigit():
                has_num = True
    if not title_slide and not has_num:
        box = (W - 0.72, H - 0.34, 0.46, 0.23)
        add_textbox(slide, box, [{"text": str(page_num)}], ctx, name="DF_PageNumber", default_size=9.5,
                    color="muted", align="right", anchor="middle", margins=(0.0, 0.0, 0.0, 0.0))
    if footer_text:
        box = (ctx["margin_in"], H - 0.34, max(1.5, W - ctx["margin_in"] - 1.0), 0.23)
        # Skip if a template footer placeholder was already populated above.
        already = False
        for sh in slide.shapes:
            if getattr(sh, "is_placeholder", False) and ptype(sh) == "FOOTER" and sh.text_frame.text.strip():
                already = True
                break
        if not already:
            add_textbox(slide, box, [{"text": coerce_text(footer_text)}], ctx, name="DF_Footer",
                        default_size=9.5, color="muted", align="left", anchor="middle",
                        margins=(0.0, 0.0, 0.0, 0.0))


def _fit_cover_subtitle(slide, plan_slide, opts: dict):
    items = []
    sub = first_nonempty(plan_slide.get("subtitle"), plan_slide.get("takeaway"), plan_slide.get("tagline"))
    if sub is not None:
        items.append({"text": coerce_text(sub), "size": opts.get("subtitle_size"), "bold": opts.get("subtitle_bold")})
    meta_bits = []
    for key in ("authors", "presenter", "speaker", "affiliation", "organization", "date", "contact", "email"):
        v = plan_slide.get(key)
        if v:
            meta_bits.append(coerce_text(v).strip())
    if plan_slide.get("meta_lines"):
        meta_bits.extend(coerce_text(x).strip() for x in as_list(plan_slide["meta_lines"]) if coerce_text(x).strip())
    if meta_bits:
        for j, m in enumerate(meta_bits):
            items.append({"text": m, "size": opts.get("meta_size", 15.5 if j == 0 else 14.0),
                          "color": opts.get("meta_color", "muted"), "bold": False,
                          "space_before": 4 if j == 0 else 1})
    extra = plan_slide.get("bullets") or plan_slide.get("body")
    if extra:
        for x in normalize_paragraph_specs(extra):
            if "size" not in x:
                x = dict(x); x["size"] = opts.get("extra_size", 15.0)
            items.append(x)
    return items


def _fill_title_role(slide, plan_slide, role, ctx, report, layout=None):
    title = coerce_text(first_nonempty(plan_slide.get("title"), plan_slide.get("deck_title"), "")).strip()
    if not title:
        raise ForgeError("title slide has no title")
    fill_title(slide, title, role, ctx, plan_slide, report)
    sub_ph = None
    for sh in slide.shapes:
        if getattr(sh, "is_placeholder", False) and ptype(sh) in SUBTITLE_PH_TYPES and sh is not shape_title(slide):
            sub_ph = sh
            break
    if role in TITLE_ROLES and role not in {"closing", "thankyou", "thanks"}:
        opts = {"subtitle_size": None, "subtitle_bold": None, "meta_size": 15.5, "extra_size": 15.0}
    else:
        opts = {"subtitle_size": 22.0, "subtitle_bold": False, "meta_size": 15.0, "extra_size": 15.0,
                "meta_color": "muted"}
    items = _fit_cover_subtitle(slide, plan_slide, opts)
    # Closing slides should carry their closing line as subtitle even without explicit subtitle.
    if role in {"closing", "thankyou", "thanks"} and not items:
        items = [{"text": coerce_text(plan_slide.get("takeaway") or "Questions & discussion"), "size": 22}]
    if sub_ph is not None and items:
        # Cover subtitle normally inherits template styling for the first paragraph;
        # subsequent metadata lines use explicit smaller sizes.
        write_text_frame(sub_ph.text_frame, items, default_size=opts.get("subtitle_size"),
                         default_bold=opts.get("subtitle_bold"), word_wrap=True, line_spacing=1.05,
                         margins_in=(0.02, 0.01, 0.02, 0.01))
        report["filled_placeholders"].append("subtitle")
    elif items:
        W, H = ctx["slide_w_in"], ctx["slide_h_in"]
        g = _geom_in(shape_title(slide))
        top = (g[1] + g[3] + 0.22) if g else H * 0.48
        box = [ctx["margin_in"] * 1.5, top, W - 3 * ctx["margin_in"], max(0.8, H - top - 0.8)]
        add_textbox(slide, box, items, ctx, name="DF_Subtitle", default_size=20.0, color="muted",
                    align="left", anchor="top", margins=(0.02, 0.02, 0.02, 0.02), line_spacing=1.05)
    # Remove any remaining unused placeholders (empty object boxes etc.).
    keep = [shape_title(slide)]
    if sub_ph is not None and items:
        keep.append(sub_ph)
    remove_placeholders(slide, keep=keep)
    report["body_mode"] = "title-layout"
    return report


def _fill_section_role(slide, plan_slide, role, ctx, report):
    title = coerce_text(first_nonempty(plan_slide.get("title"), "")).strip()
    if not title:
        raise ForgeError("section slide has no title")
    fill_title(slide, title, role, ctx, plan_slide, report)
    sub_ph = None
    for sh in slide.shapes:
        if getattr(sh, "is_placeholder", False) and ptype(sh) in SUBTITLE_PH_TYPES:
            sub_ph = sh
            break
    if sub_ph is None:
        # Many Office section-header layouts use a BODY placeholder for the
        # section subtitle/description rather than a SUBTITLE placeholder.
        for sh in slide.shapes:
            if getattr(sh, "is_placeholder", False) and ptype(sh) not in TITLE_PH_TYPES:
                sub_ph = sh
                break
    items = []
    sub = first_nonempty(plan_slide.get("subtitle"), plan_slide.get("takeaway"))
    if sub:
        items.append({"text": coerce_text(sub), "size": 20.0, "bold": False})
    extra = plan_slide.get("bullets") or plan_slide.get("body")
    if extra:
        for x in normalize_paragraph_specs(extra):
            if "size" not in x:
                x = dict(x); x["size"] = 16.0
            items.append(x)
    if sub_ph is not None and items:
        write_text_frame(sub_ph.text_frame, items, word_wrap=True, line_spacing=1.1)
        report["filled_placeholders"].append("subtitle")
    elif items:
        # derive area under title
        box = content_box(slide, ctx, fallback_placeholder=sub_ph)
        add_textbox(slide, box, items, ctx, name="DF_SectionBody", default_size=18.0, color="muted",
                    align="left", anchor="top", margins=(0.02, 0.02, 0.02, 0.02))
    remove_placeholders(slide, keep=[shape_title(slide)] + ([sub_ph] if sub_ph is not None and items else []))
    report["body_mode"] = "section-layout"
    return report


def _fill_bullets_placeholder(slide, plan_slide, ctx, report, body_box):
    body_phs = []
    for sh in slide.shapes:
        if getattr(sh, "is_placeholder", False) and ptype(sh) not in NON_BODY_PH_TYPES:
            g = _geom_in(sh)
            body_phs.append((g[2] * g[3] if g else 0, g, sh))
    body_phs.sort(key=lambda x: -x[0])
    body = body_phs[0][2] if body_phs else None
    items_raw = first_nonempty(plan_slide.get("bullets"), plan_slide.get("body"), plan_slide.get("paragraphs"))
    specs = normalize_paragraph_specs(items_raw)
    if not specs:
        return None
    if body is None:
        return None
    g = _geom_in(body) or body_box
    box = list(g)
    take = coerce_text(plan_slide.get("takeaway", "")).strip()
    tbox = None
    if take:
        th = 0.60 if display_width_em(take) <= 76 else 0.82
        if box[3] > th + 1.45:
            tbox = [box[0], box[1] + box[3] - th, box[2], th]
            box[3] = box[3] - th - 0.12
            # A placeholder's geometry is inherited until any property is assigned.
            # Assign all four coordinates so python-pptx writes a complete xfrm.
            body.left = Emu(I(box[0]))
            body.top = Emu(I(box[1]))
            body.width = Emu(I(box[2]))
            body.height = Emu(I(box[3]))
    inherited = inherited_placeholder_pt(slide.slide_layout, body, kind="body")
    upper = min(float(inherited), 36.0) if inherited else 28.0
    base = {32.0, 30.0, 28.0, 26.0, 24.0, 23.0, 22.0, 21.0, 20.0, 19.0, 18.0, 17.0, 16.0, 15.0, 14.0}
    base = {x for x in base if x <= upper} | {round(upper * 2) / 2.0}
    sz = fit_font_size(specs, box, candidates=tuple(sorted(base, reverse=True)),
                       bullet_indent_em=0.28, line_factor=1.23, padding=0.22, min_pt=14.0)
    inherit_size = bool(inherited and abs(sz - float(inherited)) < 0.01 and inherited <= 40.0)
    # Placeholder inheritance supplies the template font and colour; we set only
    # the measured size and spacing so theme/master styling stays in charge.
    write_text_frame(body.text_frame, specs, default_size=None if inherit_size else sz, default_align=None,
                     space_after_pt=first_nonempty(plan_slide.get("space_after_pt"), 8.0),
                     line_spacing=first_nonempty(plan_slide.get("line_spacing"), 1.08),
                     inherited_bullets=True, bullet_default=None, word_wrap=True)
    report["filled_placeholders"].append("body")
    report["body_font_size_pt"] = sz
    report["body_size_inherited_from_template"] = inherit_size
    keep = [shape_title(slide), body]
    # Keep only used title+body; other content placeholders are removed.
    remove_placeholders(slide, keep=keep)
    if tbox is not None:
        report["takeaway"] = add_takeaway(slide, tbox, take, ctx, label=plan_slide.get("takeaway_label"))
    return body


def _caption_text(plan_slide: dict, visual: dict) -> str:
    cap = coerce_text(first_nonempty(visual.get("caption"), visual.get("note"), "")).strip()
    src = first_nonempty(visual.get("source"), visual.get("source_line"), plan_slide.get("source_line"),
                         plan_slide.get("source_label"))
    if not src:
        evs = as_list(plan_slide.get("evidence"))
        locs = []
        for ev in evs:
            if isinstance(ev, dict):
                loc = first_nonempty(ev.get("locator"), ev.get("location"))
                if loc and str(loc) not in locs:
                    locs.append(str(loc))
        if locs:
            src = "; ".join(locs[:3])
    src = coerce_text(src).strip() if src else ""
    if cap and src:
        if src.lower().startswith(("source", "fig", "figure", "table", "supp", "图", "表", "来源")):
            return f"{cap} · {src}"
        return f"{cap} · Source: {src}"
    if cap:
        return cap
    if src:
        if src.lower().startswith(("source", "fig", "figure", "table", "supp", "图", "表", "来源")):
            return src
        return f"Source: {src}"
    return ""


def _box_el(el, default_box):
    if isinstance(el.get("box_in"), (list, tuple)) and len(el["box_in"]) == 4:
        return [float(x) for x in el["box_in"]]
    if all(k in el for k in ("x", "y", "w", "h")):
        return [float(el["x"]), float(el["y"]), float(el["w"]), float(el["h"])]
    return list(default_box)


def _resolver(plan_path: Path, template_path: Path | None, input_dir: Path | None, work_dir: Path | None):
    bases = [plan_path.parent]
    if template_path:
        bases.append(Path(template_path).resolve().parent)
    if input_dir:
        bases.append(Path(input_dir).resolve())
    if work_dir:
        bases.append(Path(work_dir).resolve())
    bases.append(Path.cwd())

    def resolve(raw):
        if raw is None or not str(raw).strip():
            raise ForgeError("asset path is empty")
        raw_s = str(raw).strip()
        p = Path(raw_s)
        tried = []
        if p.is_absolute():
            tried.append(p)
        else:
            for b in bases:
                tried.append(b / p)
        # Convenience for runtime absolute paths when a local test re-roots inputs.
        if raw_s.startswith("/input/") and input_dir:
            tried.insert(0, Path(input_dir) / raw_s[len("/input/"):])
        for t in tried:
            if t.is_file():
                return t.resolve()
        raise ForgeError(f"asset not found: {raw_s!r}; tried: " + ", ".join(str(x) for x in tried[:5]))
    return resolve


def _render_kpi(slide, box, items_raw, ctx, *, name="DF_KPI", report=None):
    if isinstance(items_raw, dict):
        items = items_raw.get("items") or items_raw.get("metrics") or items_raw.get("values") or []
    else:
        items = items_raw or []
    if not isinstance(items, list) or not items:
        raise ForgeError("KPI block has no items")
    norm = []
    for it in items:
        if isinstance(it, dict):
            val = first_nonempty(it.get("value"), it.get("number"), it.get("metric"), "")
            lab = first_nonempty(it.get("label"), it.get("name"), it.get("title"), "")
            det = first_nonempty(it.get("detail"), it.get("note"), it.get("description"), "")
            norm.append((coerce_text(val), coerce_text(lab), coerce_text(det)))
        elif isinstance(it, (list, tuple)):
            norm.append((coerce_text(it[0]) if len(it) > 0 else "", coerce_text(it[1]) if len(it) > 1 else "",
                         coerce_text(it[2]) if len(it) > 2 else ""))
        else:
            norm.append((coerce_text(it), "", ""))
    n = len(norm)
    l, t, w, h = [float(x) for x in box]
    cols = n if n <= 4 else (3 if n in (5, 6) else 4)
    rows = int(math.ceil(n / cols))
    gap = 0.22 if w >= 8 else 0.16
    cw = (w - gap * (cols - 1)) / cols
    chh = (h - gap * (rows - 1)) / rows
    cards = []
    for i, (val, lab, det) in enumerate(norm):
        r, c = divmod(i, cols)
        x = l + c * (cw + gap)
        y = t + r * (chh + gap)
        card_fill = ctx["colors"]["card"]
        accent = ctx["colors"]["accent1"]
        add_rect(slide, (x, y, cw, chh), fill=card_fill, line=ctx["colors"]["border"], rounded=True,
                 name=f"{name}_Card{i + 1}")
        add_rect(slide, (x + 0.035, y + 0.12, 0.07, max(0.12, chh - 0.24)), fill=accent, line=None,
                 rounded=False, name=f"{name}_Accent{i + 1}")
        inner_w = max(0.45, cw - 0.36)
        inner_h = max(0.35, chh - 0.20)
        # Large numbers must stay readable at the back of a room.
        if chh >= 2.0:
            vsz = 40.0 if len(val) <= 6 else (32.0 if len(val) <= 10 else 26.0)
        elif chh >= 1.35:
            vsz = 34.0 if len(val) <= 6 else (28.0 if len(val) <= 10 else 22.0)
        else:
            vsz = 27.0 if len(val) <= 6 else 21.0
        lsz = 16.5 if cw >= 2.6 else 14.5
        dsz = 12.5 if chh >= 1.2 else 11.0
        if len(det) > 110:
            dsz = 11.0
        val_color = accent if contrast_ratio(accent, card_fill) >= 3.0 else ctx["colors"]["text"]
        paras = [{"text": val, "size": vsz, "bold": True, "color": val_color, "space_after": 2}]
        if lab:
            paras.append({"text": lab, "size": lsz, "bold": True, "color": ctx["colors"]["text"], "space_after": 2})
        if det:
            paras.append({"text": det, "size": dsz, "bold": False, "color": ctx["colors"]["muted"], "space_after": 0})
        add_textbox(slide, (x + 0.20, y + 0.12, inner_w, inner_h), paras, ctx,
                    name=f"{name}_Text{i + 1}", default_size=lsz, anchor="middle",
                    margins=(0.01, 0.01, 0.01, 0.01), line_spacing=1.02)
        cards.append({"box_in": [x, y, cw, chh], "value": val, "label": lab})
    if report is not None:
        report["kpi_cards"] = cards
    return cards


def _render_two_columns(slide, box, cols, ctx, resolver, report):
    if not isinstance(cols, list) or not cols:
        raise ForgeError("two_columns must be a nonempty list")
    if len(cols) > 3:
        raise ForgeError("two_columns supports 2–3 columns; use elements for more")
    n = len(cols)
    l, t, w, h = [float(x) for x in box]
    gap = 0.28 if n == 2 else 0.20
    cw = (w - gap * (n - 1)) / n
    out = []
    for i, col in enumerate(cols):
        if not isinstance(col, dict):
            col = {"body": as_list(col)}
        x = l + i * (cw + gap)
        add_rect(slide, (x, t, cw, h), fill=ctx["colors"]["card"], line=ctx["colors"]["border"], rounded=True,
                 name=f"DF_Column{i + 1}_bg")
        add_rect(slide, (x + 0.16, t + 0.04, cw - 0.32, 0.065), fill=ctx["colors"]["accent1"], line=None,
                 rounded=False, name=f"DF_Column{i + 1}_accent")
        inner = [x + 0.18, t + 0.16, cw - 0.36, h - 0.30]
        heading = first_nonempty(col.get("heading"), col.get("title"), col.get("label"))
        body_raw = first_nonempty(col.get("bullets"), col.get("body"), col.get("paragraphs"), col.get("text"))
        has_pic = bool(col.get("image") or col.get("path") or col.get("figure"))
        if has_pic:
            raw_img = first_nonempty(col.get("image"), col.get("path"), col.get("figure"))
            if isinstance(raw_img, dict):
                raw_img = first_nonempty(raw_img.get("path"), raw_img.get("file"))
            pic_box = [inner[0], inner[1], inner[2], inner[3] * 0.50]
            add_picture_contain(slide, resolver(raw_img), pic_box, name=f"DF_Column{i + 1}_image",
                                caption=coerce_text(col.get("caption") or "") or None, ctx=ctx,
                                caption_size=10.5, alt=coerce_text(heading or raw_img))
            inner = [inner[0], inner[1] + inner[3] * 0.52, inner[2], inner[3] * 0.48]
        specs = []
        if heading:
            specs.append({"text": coerce_text(heading), "size": 20.0 if n == 2 else 18.0, "bold": True,
                          "color": ctx["colors"]["accent1"], "space_after": 8, "bullet": False})
        if body_raw is not None:
            for s in normalize_paragraph_specs(body_raw):
                s = dict(s)
                s.setdefault("bullet", True)
                s.setdefault("space_after", 7)
                specs.append(s)
        if not specs:
            continue
        # Leave the fixed heading size; fit the remaining body.
        body_specs = specs[1:] if heading else specs
        if heading:
            inner_body = [inner[0], inner[1] + 0.52, inner[2], max(0.4, inner[3] - 0.52)]
            bsz = fit_font_size(body_specs, inner_body, candidates=(20, 19, 18, 17, 16, 15, 14, 13),
                                bullet_indent_em=0.30, line_factor=1.23, padding=0.03, min_pt=13.0)
            for s in body_specs:
                s.setdefault("size", bsz)
            heading_spec = specs[0]
            # Use one textbox so vertical flow remains natural; explicit heading/body sizes control hierarchy.
            full_box = inner
        else:
            bsz = fit_font_size(body_specs, inner, candidates=(20, 19, 18, 17, 16, 15, 14, 13),
                                bullet_indent_em=0.30, line_factor=1.23, padding=0.03, min_pt=13.0)
            for s in body_specs:
                s.setdefault("size", bsz)
            heading_spec = None
            full_box = inner
        tb = add_textbox(slide, full_box, specs, ctx, name=f"DF_Column{i + 1}_text",
                         default_size=bsz, color="text", align="left", anchor="top",
                         margins=(0.01, 0.01, 0.01, 0.01), bullet_default=True,
                         bullet_char=ctx.get("bullet_char", "•"), space_after_pt=7, line_spacing=1.08)
        # add_textbox uses accent bullet colour and theme minor font; body specs with explicit size keep it.
        out.append({"column": i + 1, "heading": heading, "body_font_size_pt": bsz})
        report.setdefault("columns", []).append(out[-1])
    return out


def _render_visual(slide, box, visual, plan_slide, ctx, resolver, report, *, prefix="DF_Visual"):
    if not isinstance(visual, dict):
        raise ForgeError("visual must be an object with a type")
    vtype = str(visual.get("type", visual.get("kind", "image"))).lower()
    caption = _caption_text(plan_slide, visual)
    if vtype in {"image", "figure", "picture", "panels", "image_grid"}:
        panels = visual.get("panels") or visual.get("images")
        if panels:
            if not isinstance(panels, list):
                raise ForgeError("visual.panels must be a list")
            n = len(panels)
            l, t, w, h = [float(x) for x in box]
            cols = 1 if n == 1 else (2 if n in (2, 4) else 3)
            rows = int(math.ceil(n / cols))
            gap = 0.16
            cw = (w - gap * (cols - 1)) / cols
            chh = (h - gap * (rows - 1)) / rows
            placed = []
            for i, p in enumerate(panels):
                if not isinstance(p, dict):
                    p = {"path": p}
                r, c = divmod(i, cols)
                pb = [l + c * (cw + gap), t + r * (chh + gap), cw, chh]
                raw = first_nonempty(p.get("path"), p.get("file"), p.get("image"))
                lab = coerce_text(first_nonempty(p.get("label"), p.get("panel"), "")).strip()
                cap = coerce_text(p.get("caption") or "").strip()
                parts = []
                if lab:
                    parts.append(lab)
                if cap:
                    parts.append(cap)
                panel_cap = " — ".join(parts)
                info = add_picture_contain(slide, resolver(raw), pb, name=f"{prefix}_Panel{i + 1}",
                                           alt=coerce_text(p.get("alt") or panel_cap or raw), caption=panel_cap or None,
                                           ctx=ctx, caption_size=10.5)
                placed.append(info)
            # Optional overall source/caption below/inside is omitted when space is fully used; record it.
            if caption and cap not in caption:
                report["warnings"].append("panel visual has an overall caption/source; put source locators in panel captions for visible citation")
            report["visual"] = {"type": "panels", "panels": placed, "caption": caption}
            return report["visual"]
        raw = first_nonempty(visual.get("path"), visual.get("file"), visual.get("image"), visual.get("src"))
        if not raw:
            raise ForgeError("image visual has no path")
        info = add_picture_contain(slide, resolver(raw), box, name=prefix + "_Image",
                                   alt=coerce_text(visual.get("alt") or visual.get("caption") or raw),
                                   caption=caption or None, ctx=ctx,
                                   caption_color=ctx["colors"]["muted"],
                                   caption_size=float(visual.get("caption_size", 11.5)))
        report["visual"] = {"type": "image", **info}
        return report["visual"]
    if vtype == "table":
        rows = first_nonempty(visual.get("rows"), visual.get("data"), visual.get("values"))
        if not rows:
            raise ForgeError("table visual has no rows")
        info = add_table(slide, box, rows, ctx, header=bool(visual.get("header", True)),
                         col_widths=visual.get("col_widths"), caption=caption or None,
                         name=prefix + "_Table", font_size=visual.get("font_size"),
                         align_numeric=bool(visual.get("align_numeric", True)),
                         first_col_bold=bool(visual.get("first_col_bold", False)))
        report["visual"] = {"type": "table", **info}
        return report["visual"]
    if vtype in {"chart", "bar", "column", "line", "pie", "doughnut", "area", "radar", "scatter", "xy", "plot"}:
        spec = dict(visual)
        if vtype != "chart" and "chart_type" not in spec:
            spec["chart_type"] = vtype
        l, t, w, h = [float(x) for x in box]
        cap_h = 0.0
        if caption:
            cap_h = min(0.55, max(0.26, estimate_lines(caption, max(120, (w - 0.1) * 72), 11.0) * 0.20 + 0.08))
        cbox = [l, t, w, max(0.6, h - cap_h - (0.04 if caption else 0))]
        info = add_chart(slide, cbox, spec, ctx, name=prefix + "_Chart")
        if caption:
            add_textbox(slide, (l, t + cbox[3] + 0.03, w, max(0.22, cap_h)), [{"text": caption}], ctx,
                        name=prefix + "_Chart_caption", default_size=11.0, color="muted", align="center",
                        margins=(0.01, 0.0, 0.01, 0.0), line_spacing=1.0)
        report["visual"] = {"type": "chart", **info, "caption": caption}
        return report["visual"]
    if vtype in {"kpi", "metrics", "numbers"}:
        items = first_nonempty(visual.get("items"), visual.get("metrics"), visual.get("values"), visual)
        _render_kpi(slide, box, items, ctx, name=prefix + "_KPI", report=report)
        report["visual"] = {"type": "kpi", "count": len(report.get("kpi_cards", [])), "caption": caption}
        return report["visual"]
    if vtype in {"none", "null", ""}:
        return None
    raise ForgeError(f"unsupported visual type {vtype!r}")


def _render_quote(slide, box, quote, attribution, ctx, *, name="DF_Quote"):
    l, t, w, h = [float(x) for x in box]
    paras = []
    if isinstance(quote, list):
        for q in quote:
            paras.append({"text": coerce_text(q), "size": 26.0, "bold": False, "italic": True, "space_after": 12})
    else:
        paras.append({"text": coerce_text(quote), "size": 28.0, "bold": False, "italic": True, "space_after": 10})
    if attribution:
        paras.append({"text": "— " + coerce_text(attribution), "size": 16.0, "color": "muted", "bold": False, "align": "right"})
    add_rect(slide, (l + 0.02, t + 0.08, 0.07, max(0.2, h - 0.16)), fill=ctx["colors"]["accent1"], line=None,
             name=name + "_Bar")
    add_textbox(slide, (l + 0.28, t + 0.05, w - 0.4, h - 0.10), paras, ctx, name=name,
                default_size=26.0, color=ctx["colors"]["text"], align="left", anchor="middle",
                margins=(0.04, 0.02, 0.04, 0.02), line_spacing=1.12)


def _render_elements(slide, plan_slide, ctx, default_box, resolver, report):
    els = plan_slide.get("elements")
    if not isinstance(els, list):
        raise ForgeError("elements must be a list")
    out = []
    for i, el in enumerate(els, 1):
        if not isinstance(el, dict):
            raise ForgeError(f"element {i} must be an object")
        et = str(el.get("type", el.get("kind", "text"))).lower()
        box = _box_el(el, default_box)
        name = coerce_text(el.get("name") or f"DF_Element{i}_{et}")
        if et in {"text", "textbox", "paragraph"}:
            if el.get("fill") or el.get("outline"):
                add_rect(slide, box, fill=resolve_color(el.get("fill"), ctx, None), line=resolve_color(el.get("outline"), ctx, None),
                         rounded=bool(el.get("rounded", False)), name=name + "_bg")
            raw = first_nonempty(el.get("paragraphs"), el.get("text"), el.get("body"), el.get("bullets"), "")
            specs = normalize_paragraph_specs(raw)
            if specs and all("size" not in s for s in specs if isinstance(s, dict)):
                sz = fit_font_size(specs, box, candidates=(22, 21, 20, 19, 18, 17, 16, 15, 14, 13, 12),
                                   bullet_indent_em=0.30, line_factor=1.23, padding=0.06, min_pt=12.0)
                for s in specs:
                    if isinstance(s, dict):
                        s.setdefault("size", sz)
            add_textbox(slide, box, specs, ctx, name=name, default_size=el.get("font_size", 18.0),
                        color=resolve_color(el.get("color", "text"), ctx), bold=el.get("bold"),
                        align=el.get("align", "left"), anchor=el.get("anchor", "top"),
                        margins=(0.02, 0.02, 0.02, 0.02), bullet_default=el.get("bullet_default", False),
                        bullet_char=el.get("bullet_char", "•"), space_after_pt=el.get("space_after_pt", 6),
                        line_spacing=el.get("line_spacing", 1.08))
        elif et in {"rect", "rectangle", "shape", "line", "rule"}:
            fill = resolve_color(first_nonempty(el.get("fill"), el.get("color"), "accent"), ctx, ctx["colors"]["accent1"])
            line = resolve_color(el.get("line"), ctx, None)
            shape = None
            low = str(el.get("shape", "")).lower()
            if low == "oval": shape = MSO_SHAPE.OVAL
            elif low == "arrow": shape = MSO_SHAPE.RIGHT_ARROW
            elif low == "chevron": shape = MSO_SHAPE.CHEVRON
            elif low == "triangle": shape = MSO_SHAPE.ISOSCELES_TRIANGLE
            add_rect(slide, box, fill=fill, line=line, rounded=bool(el.get("rounded", et in {"shape"}) and low not in {"oval", "arrow", "chevron", "triangle"}),
                     line_width=float(el.get("line_width", 0.8)), shape=shape, name=name)
        elif et in {"card", "panel", "box", "callout"}:
            fill = resolve_color(first_nonempty(el.get("fill"), "card"), ctx, ctx["colors"]["card"])
            line = resolve_color(first_nonempty(el.get("line"), el.get("outline"), "border"), ctx, ctx["colors"]["border"])
            if el.get("fill") is False or str(el.get("fill", "")).lower() == "none":
                fill = None
            add_rect(slide, box, fill=fill, line=line, rounded=bool(el.get("rounded", True)),
                     name=name + "_bg")
            if el.get("accent_bar", True):
                ab_color = resolve_color(first_nonempty(el.get("accent_color"), "accent"), ctx, ctx["colors"]["accent1"])
                from fg_draw import add_rect as _ar
                _ar(slide, (box[0] + 0.03, box[1] + 0.10, 0.065, max(0.08, box[3] - 0.20)), fill=ab_color,
                    line=None, name=name + "_accent")
            pad = float(el.get("padding", 0.17))
            inner = (box[0] + pad + 0.04, box[1] + max(0.08, pad - 0.05), max(0.2, box[2] - 2 * pad - 0.04),
                     max(0.2, box[3] - 2 * max(0.08, pad - 0.05)))
            specs = []
            heading = first_nonempty(el.get("heading"), el.get("title"))
            if heading:
                hsz = float(first_nonempty(el.get("heading_size"), 18.0 if box[2] < 4.5 else 19.0))
                specs.append({"text": coerce_text(heading), "size": hsz, "bold": True,
                              "color": resolve_color(first_nonempty(el.get("heading_color"), "accent"), ctx, ctx["colors"]["accent1"]),
                              "space_after": 6})
            raw = first_nonempty(el.get("paragraphs"), el.get("bullets"), el.get("body"), el.get("text"), "")
            body_specs = normalize_paragraph_specs(raw)
            if body_specs:
                has_bul = bool(el.get("bullets") is not None)
                for s in body_specs:
                    if isinstance(s, dict):
                        if has_bul and "bullet" not in s:
                            s["bullet"] = True
                        s.setdefault("space_after", 5)
                # Fit body into the area below the heading.
                body_box = inner
                if heading:
                    hlines = estimate_lines(coerce_text(heading), inner[2] * 72, float(specs[0]["size"]))
                    hh = hlines * float(specs[0]["size"]) * 1.22 / 72 + 0.10
                    body_box = (inner[0], inner[1] + hh, inner[2], max(0.2, inner[3] - hh))
                bsz = fit_font_size(body_specs, body_box, candidates=(20, 19, 18, 17, 16, 15, 14, 13, 12),
                                    bullet_indent_em=0.28, line_factor=1.22, padding=0.0, min_pt=12.0)
                for s in body_specs:
                    if isinstance(s, dict):
                        s.setdefault("size", bsz)
                specs.extend(body_specs)
            if specs:
                add_textbox(slide, inner, specs, ctx, name=name + "_text", default_size=16.0,
                            color=ctx["colors"]["text"], align="left", anchor="top",
                            margins=(0.01, 0.01, 0.01, 0.01), bullet_default=bool(el.get("bullets") is not None),
                            bullet_char=el.get("bullet_char", "•"), space_after_pt=5, line_spacing=1.08)
        elif et in {"image", "picture", "figure"}:
            raw = first_nonempty(el.get("path"), el.get("file"), el.get("image"))
            if not raw:
                raise ForgeError(f"image element {i} has no path")
            info = add_picture_contain(slide, resolver(raw), box, name=name,
                                       alt=coerce_text(el.get("alt") or el.get("caption") or raw),
                                       caption=el.get("caption") or None, ctx=ctx,
                                       caption_size=float(el.get("caption_size", 11.0)))
            out.append({"type": "image", **info})
        elif et == "table":
            info = add_table(slide, box, first_nonempty(el.get("rows"), el.get("data")), ctx,
                             header=bool(el.get("header", True)), col_widths=el.get("col_widths"),
                             caption=el.get("caption") or None, name=name, font_size=el.get("font_size"))
            out.append({"type": "table", **info})
        elif et in {"chart", "plot"}:
            spec = dict(el)
            info = add_chart(slide, box, spec, ctx, name=name)
            out.append({"type": "chart", **info})
        elif et in {"kpi", "metrics"}:
            cards = _render_kpi(slide, box, first_nonempty(el.get("items"), el.get("metrics"), el), ctx, name=name)
            out.append({"type": "kpi", "count": len(cards)})
        else:
            raise ForgeError(f"unsupported element type {et!r} at element {i}")
    report["elements"] = out
    return out


def _reserve_takeaway(box, plan_slide):
    take = coerce_text(plan_slide.get("takeaway", "")).strip()
    if not take:
        return list(box), None
    th = 0.62 if display_width_em(take) <= 82 else 0.84
    l, t, w, h = box
    if h < th + 1.35:
        return list(box), None
    main = [l, t, w, h - th - 0.14]
    tb = [l, t + h - th, w, th]
    return main, tb


def _render_custom_body(slide, plan_slide, ctx, box, resolver, report):
    main_box, take_box = _reserve_takeaway(box, plan_slide)
    visual = first_nonempty(plan_slide.get("visual"), plan_slide.get("figure"))
    if plan_slide.get("elements") is not None:
        _render_elements(slide, plan_slide, ctx, main_box, resolver, report)
    elif first_nonempty(plan_slide.get("kpi"), plan_slide.get("metrics")):
        _render_kpi(slide, main_box, first_nonempty(plan_slide.get("kpi"), plan_slide.get("metrics")), ctx, report=report)
        report["body_mode"] = "kpi"
    elif first_nonempty(plan_slide.get("two_columns"), plan_slide.get("columns")):
        report["body_mode"] = "columns"
        _render_two_columns(slide, main_box, first_nonempty(plan_slide.get("two_columns"), plan_slide.get("columns")), ctx, resolver, report)
    else:
        raw_items = first_nonempty(plan_slide.get("bullets"), plan_slide.get("body"), plan_slide.get("paragraphs"))
        specs = normalize_paragraph_specs(raw_items)
        quote = first_nonempty(plan_slide.get("quote"), visual.get("quote") if isinstance(visual, dict) else None)
        if quote is not None and not specs and not visual:
            _render_quote(slide, main_box, quote, plan_slide.get("quote_attribution") or plan_slide.get("attribution"), ctx)
            report["body_mode"] = "quote"
        elif visual and specs:
            l, t, w, h = main_box
            left_w = max(3.4, min(w * 0.40, 5.4)) if w >= 9.0 else w * 0.42
            gap = 0.28
            left = [l, t, left_w, h]
            right = [l + left_w + gap, t, w - left_w - gap, h]
            bsz = fit_font_size(specs, left, candidates=(22, 21, 20, 19, 18, 17, 16, 15, 14), bullet_indent_em=0.30,
                                line_factor=1.23, padding=0.05, min_pt=14.0)
            add_textbox(slide, left, specs, ctx, name="DF_BodyText", default_size=bsz, color="text",
                        align="left", anchor="top", margins=(0.02, 0.04, 0.02, 0.02), bullet_default=True,
                        bullet_char=ctx.get("bullet_char", "•"), space_after_pt=8, line_spacing=1.1)
            report["body_font_size_pt"] = bsz
            report["body_mode"] = "text+visual"
            _render_visual(slide, right, visual, plan_slide, ctx, resolver, report)
        elif visual:
            report["body_mode"] = "visual"
            _render_visual(slide, main_box, visual, plan_slide, ctx, resolver, report)
        elif specs:
            bsz = fit_font_size(specs, main_box, candidates=(24, 23, 22, 21, 20, 19, 18, 17, 16, 15, 14), bullet_indent_em=0.30,
                                line_factor=1.23, padding=0.10, min_pt=14.0)
            # If many body items and width is large, use two balanced text columns.
            add_textbox(slide, main_box, specs, ctx, name="DF_BodyText", default_size=bsz, color="text",
                        align="left", anchor="top", margins=(0.04, 0.04, 0.04, 0.04), bullet_default=True,
                        bullet_char=ctx.get("bullet_char", "•"), space_after_pt=8, line_spacing=1.1)
            report["body_font_size_pt"] = bsz
            report["body_mode"] = "custom-text"
        elif isinstance(visual, dict) and visual.get("type") in {"quote", "statement"}:
            _render_quote(slide, main_box, visual.get("text"), visual.get("attribution"), ctx)
            report["body_mode"] = "quote"
    if take_box:
        report["takeaway"] = add_takeaway(slide, take_box, plan_slide.get("takeaway"), ctx,
                                          label=plan_slide.get("takeaway_label"))
    return report


def render_slide(prs, plan_slide, index, total, ctx, resolver, *, default_role=None):
    if isinstance(plan_slide, str):
        plan_slide = {"title": plan_slide}
    if not isinstance(plan_slide, dict):
        raise ForgeError(f"slide {index} plan must be an object")
    plan_slide = dict(plan_slide)
    role = str(first_nonempty(plan_slide.get("role"), plan_slide.get("type"), default_role or "content")).strip().lower()
    if role in {"title-slide", "title_slide", "封面"}:
        role = "title"
    elif role in {"closing-slide", "conclusion-slide"}:
        role = "closing"
    title = first_nonempty(plan_slide.get("title"), plan_slide.get("claim"))
    if index == 1 and role == "title" and not title:
        title = plan_slide.get("deck_title")
    if not title and role not in SECTION_ROLES:
        raise ForgeError(f"slide {index} is missing a title/claim")
    plan_slide["title"] = coerce_text(title or "")
    report = {"index": index, "role": role, "title": plan_slide["title"],
              "claim": coerce_text(first_nonempty(plan_slide.get("claim"), plan_slide.get("title"))),
              "layout": None, "layout_global_index": None, "layout_name": None,
              "filled_placeholders": [], "warnings": [], "evidence": as_list(plan_slide.get("evidence")),
              "seconds": plan_slide.get("seconds"), "audience_question": plan_slide.get("audience_question")}
    if role in TITLE_ROLES:
        chosen = choose_layout(prs, plan_slide, "closing" if role in {"closing", "thankyou", "thanks"} else "title", custom=True)
        slide = prs.slides.add_slide(chosen["layout"])
        report.update(layout_global_index=chosen["global_index"], layout_name=chosen["name"],
                      layout_used=chosen["name"], layout_index=chosen["layout_index"], master_index=chosen["master_index"])
        _fill_title_role(slide, plan_slide, role, ctx, report, layout=chosen["layout"])
        add_footer(slide, ctx, index, total, plan_slide.get("footer"), title_slide=role not in {"closing", "thankyou", "thanks"})
    elif role in SECTION_ROLES:
        chosen = choose_layout(prs, plan_slide, "section", custom=True)
        slide = prs.slides.add_slide(chosen["layout"])
        report.update(layout_global_index=chosen["global_index"], layout_name=chosen["name"],
                      layout_used=chosen["name"], layout_index=chosen["layout_index"], master_index=chosen["master_index"])
        _fill_section_role(slide, plan_slide, role, ctx, report)
        add_footer(slide, ctx, index, total, plan_slide.get("footer"))
    else:
        visual = first_nonempty(plan_slide.get("visual"), plan_slide.get("figure"))
        has_blocks = any(first_nonempty(plan_slide.get(k)) is not None for k in
                         ("two_columns", "columns", "kpi", "metrics", "elements", "quote"))
        raw_items = first_nonempty(plan_slide.get("bullets"), plan_slide.get("body"), plan_slide.get("paragraphs"))
        specs = normalize_paragraph_specs(raw_items)
        custom = bool(visual or has_blocks or plan_slide.get("layout_mode") == "custom" or
                      (not specs and plan_slide.get("layout_mode") != "placeholder") or
                      isinstance(visual, dict) and visual.get("type") in {"kpi", "table", "chart"})
        # Force custom when a visual block exists; otherwise use the template's body placeholder.
        if specs and not visual and not has_blocks and plan_slide.get("layout_mode") != "custom":
            chosen = choose_layout(prs, plan_slide, "content", custom=False)
            slide = prs.slides.add_slide(chosen["layout"])
            report.update(layout_global_index=chosen["global_index"], layout_name=chosen["name"],
                          layout_used=chosen["name"], layout_index=chosen["layout_index"], master_index=chosen["master_index"])
            fill_title(slide, plan_slide["title"], role, ctx, plan_slide, report)
            fallback_box = content_box(slide, ctx, layout=chosen["layout"], title=shape_title(slide))
            body = _fill_bullets_placeholder(slide, plan_slide, ctx, report, fallback_box)
            if body is None:
                # Layout lacks a usable body placeholder → remove extras and draw a custom text box.
                keep = [shape_title(slide)]
                remove_placeholders(slide, keep=keep)
                report["body_mode"] = "custom-text-fallback"
                _render_custom_body(slide, plan_slide, ctx, fallback_box, resolver, report)
            else:
                report["body_mode"] = "template-placeholder"
            add_footer(slide, ctx, index, total, plan_slide.get("footer"))
        else:
            chosen = choose_layout(prs, plan_slide, "content", custom=True)
            slide = prs.slides.add_slide(chosen["layout"])
            report.update(layout_global_index=chosen["global_index"], layout_name=chosen["name"],
                          layout_used=chosen["name"], layout_index=chosen["layout_index"], master_index=chosen["master_index"])
            fill_title(slide, plan_slide["title"], role, ctx, plan_slide, report)
            box = content_box(slide, ctx, layout=chosen["layout"], title=shape_title(slide))
            if isinstance(plan_slide.get("body_box_in"), list) and len(plan_slide["body_box_in"]) == 4:
                box = [float(x) for x in plan_slide["body_box_in"]]
            # Capture before removing placeholders.
            remove_placeholders(slide, keep=[shape_title(slide)])
            _render_custom_body(slide, plan_slide, ctx, box, resolver, report)
            add_footer(slide, ctx, index, total, plan_slide.get("footer"))
    n = set_notes(slide, plan_slide.get("notes") or plan_slide.get("speaker_notes") or plan_slide.get("narration"))
    report["notes_chars"] = n
    if n == 0:
        report["warnings"].append("speaker notes are empty")
    # Record a compact text fingerprint for evidence map and audits.
    try:
        report["slide_id"] = int(slide.slide_id)
        report["slide_partname"] = str(slide.part.partname)
    except Exception:
        pass
    return slide, report


def _evidence_map(plan: dict, build_report: dict) -> dict:
    slides = []
    for i, (s, r) in enumerate(zip(plan.get("slides") or plan.get("pages") or [], build_report["slides"]), 1):
        if isinstance(s, str):
            s = {"title": s}
        slides.append({
            "slide": i, "role": r.get("role"), "title": r.get("title"), "claim": r.get("claim"),
            "audience_question": s.get("audience_question"), "seconds": s.get("seconds"),
            "layout": r.get("layout_name"), "body_mode": r.get("body_mode"),
            "evidence": as_list(s.get("evidence")), "sources": as_list(s.get("sources")),
            "source_line": first_nonempty(s.get("source_line"), s.get("source_label")),
            "uncertainty": first_nonempty(s.get("uncertainty"), s.get("uncertainties"), s.get("limitations")),
            "notes_summary": coerce_text(format_notes(s.get("notes") or s.get("speaker_notes") or s.get("narration")))[:900],
            "visual": r.get("visual"),
        })
    return {"schema_version": "deck-forge-evidence-map/v1", "generated_at": utc_now(),
            "case_id": plan.get("case_id") or build_report.get("case_id"), "deck_title": build_report.get("deck_title"),
            "audience": plan.get("audience"), "language": plan.get("language"),
            "duration_minutes": plan.get("duration_minutes"), "template": build_report.get("template"),
            "sources": plan.get("sources") or [], "slides": slides}


def _number_or_none(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    m = __import__("re").search(r"-?\d+(?:\.\d+)?", str(v))
    return float(m.group(0)) if m else None


def build_deck(plan_path: str | Path, out_path: str | Path, *, template_path=None, report_path=None,
               evidence_path=None, history_path=None, work_dir=None, label=None, reason="",
               input_dir=None, expected_slides=None, expected_minutes=None, strict_time=False) -> dict:
    import re
    pp = Path(plan_path).resolve()
    plan = read_json(pp)
    if not isinstance(plan, dict):
        raise ForgeError("plan must be a JSON object")
    slides = first_nonempty(plan.get("slides"), plan.get("pages"))
    if not isinstance(slides, list) or not slides:
        raise ForgeError("plan.slides must be a nonempty list")
    if expected_slides is None:
        c = plan.get("constraints") if isinstance(plan.get("constraints"), dict) else {}
        expected_slides = first_nonempty(c.get("slide_count"), c.get("slides"), plan.get("slide_count"),
                                         plan.get("required_slide_count"))
    exp_n = _number_or_none(expected_slides)
    if exp_n is not None and int(round(exp_n)) != len(slides):
        raise ForgeError(f"slide count mismatch: plan has {len(slides)} slides, required {int(round(exp_n))}")
    if expected_minutes is None:
        expected_minutes = first_nonempty(plan.get("duration_minutes"), plan.get("talk_minutes"),
                                          (plan.get("constraints") or {}).get("duration_minutes") if isinstance(plan.get("constraints"), dict) else None)
    exp_sec = _number_or_none(expected_minutes)
    if exp_sec is not None:
        exp_sec *= 60.0
    secs = [s.get("seconds") if isinstance(s, dict) else None for s in slides]
    declared = [float(x) for x in secs if isinstance(x, (int, float)) and not isinstance(x, bool)]
    seconds_sum = sum(declared) if declared else None
    time_warning = None
    if exp_sec is not None and seconds_sum is not None and len(declared) != len(slides):
        time_warning = f"seconds declared on {len(declared)}/{len(slides)} slides; timing is incomplete"
    elif exp_sec is not None and seconds_sum is not None and abs(seconds_sum - exp_sec) > 0.51:
        time_warning = f"planned seconds {seconds_sum:g} != expected {exp_sec:g} (duration {exp_sec / 60:g} min)"
        if strict_time:
            raise ForgeError("talk timing mismatch: " + time_warning)
    elif exp_sec is not None and seconds_sum is None:
        time_warning = "no per-slide seconds declared; cannot verify timing budget mechanically"

    template_raw = first_nonempty(template_path, plan.get("template"), plan.get("template_path"))
    resolver = _resolver(pp, None, Path(input_dir) if input_dir else None, Path(work_dir) if work_dir else None)
    template_used = None
    if template_raw:
        template_used = resolver(template_raw)
    if template_used:
        tinspect = inspect_pptx(template_used)
        prs = __import__("pptx").Presentation(str(template_used))
        remove_existing_slides(prs)
        theme = tinspect["theme"]
        template_info = {"path": str(template_used), "sha256": tinspect["sha256"],
                         "masters_before": tinspect["master_count"],
                         "layouts_before": sum(len(m["layouts"]) for m in tinspect["masters"]),
                         "theme_sha256": tinspect["theme"]["sha256"],
                         "existing_slides_removed": tinspect["slide_count"]}
    else:
        from pptx import Presentation
        prs = Presentation()
        old_w = int(prs.slide_width)
        W_in, H_in = 13.333, 7.5
        new_w = I(W_in)
        scale_default_template_to_widescreen(prs, old_w, new_w)
        prs.slide_width = Emu(new_w)
        prs.slide_height = Emu(I(H_in))
        theme = {"fonts": dict(DEFAULT_THEME["fonts"]), "colors": dict(DEFAULT_THEME["colors"])}
        template_info = {"path": None, "sha256": None, "masters_before": None, "layouts_before": None,
                         "existing_slides_removed": 0, "note": "no template supplied; python-pptx default master with 16:9 canvas"}
    ctx = make_context(theme)
    W_in, H_in = prs.slide_width / IN, prs.slide_height / IN
    ctx.update({"slide_w_in": W_in, "slide_h_in": H_in,
                "margin_in": round(min(W_in, H_in) * 0.075, 3) if W_in < H_in * 1.5 else round(W_in * 0.065, 3),
                "title_pt": 30.0 if W_in >= 12 else 27.0,
                "bullet_char": "•"})
    out_p = Path(out_path).resolve()
    out_p.parent.mkdir(parents=True, exist_ok=True)
    report = {"schema_version": "deck-forge-build/v1", "case_id": plan.get("case_id"),
              "mode": "generate", "started_at": utc_now(), "plan_path": str(pp), "plan_sha256": sha256_file(pp),
              "deck_title": plan.get("deck_title") or (slides[0].get("title") if isinstance(slides[0], dict) else None),
              "audience": plan.get("audience"), "language": plan.get("language"),
              "canvas_in": [round(W_in, 3), round(H_in, 3)], "theme": {"fonts": ctx["fonts"], "colors": ctx["colors"],
                                                                      "scheme_name": theme.get("scheme_name")},
              "template": template_info, "output_path": str(out_p),
              "expected_slides": int(round(exp_n)) if exp_n is not None else None,
              "planned_seconds": seconds_sum, "expected_seconds": exp_sec,
              "slides": [], "warnings": []}
    if time_warning:
        report["warnings"].append(time_warning)
    for i, s in enumerate(slides, 1):
        _, sr = render_slide(prs, s, i, len(slides), ctx, resolver)
        report["slides"].append(sr)
    # Actual masters/layouts should be preserved from template.
    report["masters_after"] = len(prs.slide_masters)
    report["layouts_after"] = sum(len(m.slide_layouts) for m in prs.slide_masters)
    if template_info.get("masters_before") is not None and report["masters_after"] != template_info["masters_before"]:
        report["warnings"].append("master count differs from template after generation")
    if template_info.get("layouts_before") is not None and report["layouts_after"] != template_info["layouts_before"]:
        report["warnings"].append("layout count differs from template after generation")
    # Save atomically through a sibling temp file with a .pptx suffix.
    tmp = out_p.with_name(out_p.stem + f".tmp-{os.getpid()}.pptx")
    try:
        prs.save(str(tmp))
        os.replace(tmp, out_p)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except Exception:
                pass
    report["completed_at"] = utc_now()
    report["output_sha256"] = sha256_file(out_p)
    report["output_bytes"] = out_p.stat().st_size
    report["slide_count"] = len(slides)
    report["evidence_slides_missing"] = [r["index"] for r in report["slides"] if not r.get("evidence")]
    if report["evidence_slides_missing"]:
        report["warnings"].append("slides without structured evidence entries: " + ", ".join(map(str, report["evidence_slides_missing"])))
    if report_path:
        atomic_write_json(report_path, report)
    if evidence_path:
        ev = _evidence_map(plan, report)
        ev["build_output_sha256"] = report["output_sha256"]
        atomic_write_json(evidence_path, ev)
    if history_path:
        try:
            entry = record_version(history_path, out_p, label=label, reason=reason or "generate deck from plan",
                                   report_path=report_path, work_dir=work_dir,
                                   extra={"operation": "generate", "slide_count": len(slides)})
            report["history_entry"] = entry
            if report_path:
                atomic_write_json(report_path, report)
        except Exception as e:
            report.setdefault("warnings", []).append("version history failed: " + str(e))
    return report


def cmd_build(args) -> int:
    rep = build_deck(args.plan, args.out, template_path=args.template, report_path=args.report,
                     evidence_path=args.evidence_out, history_path=args.history, work_dir=args.work_dir,
                     label=args.label, reason=args.reason or "generate deck from plan", input_dir=args.input_dir,
                     expected_slides=args.expected_slides, expected_minutes=args.expected_minutes,
                     strict_time=args.strict_time)
    print(json.dumps({"ok": True, "output": rep["output_path"], "sha256": rep["output_sha256"],
                      "slide_count": rep["slide_count"], "seconds_planned": rep["planned_seconds"],
                      "warnings": rep["warnings"], "report": args.report,
                      "history_entry": rep.get("history_entry")}, ensure_ascii=False, indent=2))
    return 0


def add_build_parser(sub):
    p = sub.add_parser("build", help="generate a native editable PPTX from a JSON plan")
    p.add_argument("--plan", required=True)
    p.add_argument("--out", required=True, help="output .pptx path")
    p.add_argument("--template", default=None, help="actual editable template .pptx")
    p.add_argument("--report", default=None, help="build_report.json path")
    p.add_argument("--evidence-out", default=None, help="slide-level evidence_map.json output")
    p.add_argument("--history", default=None, help="version_index.json path")
    p.add_argument("--work-dir", default="/app/work")
    p.add_argument("--label", default=None, help="version label, e.g. v001")
    p.add_argument("--reason", default=None)
    p.add_argument("--input-dir", default="/input", help="for resolving relative asset paths")
    p.add_argument("--expected-slides", type=int, default=None)
    p.add_argument("--expected-minutes", type=float, default=None)
    p.add_argument("--strict-time", action="store_true")
    p.set_defaults(func=cmd_build)
    return p
