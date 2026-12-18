"""Template-aware native PowerPoint drawing helpers (all objects remain editable)."""
from __future__ import annotations

import math
from pathlib import Path

from fg_common import (EMU_PER_INCH, ForgeError, as_list, best_ink, blend, coerce_text,
                       contrast_ratio, display_width_em, estimate_lines, first_nonempty, hex_to_rgb,
                       relative_luminance, safe_rel)
from fg_inspect import DEFAULT_THEME

try:
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE, XL_TICK_MARK
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
    from pptx.oxml.ns import qn
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.chart.data import CategoryChartData, XyChartData
    from pptx.util import Emu, Inches, Pt
except Exception as _e:  # pragma: no cover
    raise

IN = EMU_PER_INCH


def I(value: float) -> int:
    return int(round(float(value) * IN))


def rgb(value: str) -> RGBColor:
    return RGBColor.from_string(str(value).lstrip("#").upper())


def enum_name(value) -> str:
    try:
        return value.name
    except Exception:
        return str(value)


def resolve_color(token: str | None, ctx: dict, default: str | None = None) -> str | None:
    if token is None:
        return default
    s = str(token).strip()
    if not s:
        return default
    if s.startswith("#"):
        s = s[1:]
    aliases = {
        "text": ctx["colors"]["text"], "dark": ctx["colors"]["text"], "dk1": ctx["colors"]["dk1"],
        "bg": ctx["colors"]["bg"], "background": ctx["colors"]["bg"], "white": "FFFFFF", "black": "000000",
        "accent": ctx["colors"]["accent"], "accent1": ctx["colors"]["accent1"], "accent2": ctx["colors"]["accent2"],
        "accent3": ctx["colors"]["accent3"], "accent4": ctx["colors"]["accent4"], "accent5": ctx["colors"]["accent5"],
        "accent6": ctx["colors"]["accent6"], "muted": ctx["colors"]["muted"], "light": ctx["colors"]["light"],
        "card": ctx["colors"]["card"], "border": ctx["colors"]["border"], "ink_on_accent": ctx["colors"]["ink_on_accent"],
    }
    low = s.lower()
    if low in aliases:
        return aliases[low]
    if len(s) in (3, 6, 8) and all(c in "0123456789abcdefABCDEF" for c in s):
        return s[:6].upper()
    return default


def make_context(theme: dict | None = None) -> dict:
    th = theme or {"fonts": dict(DEFAULT_THEME["fonts"]), "colors": dict(DEFAULT_THEME["colors"])}
    cols = dict(DEFAULT_THEME["colors"])
    cols.update(th.get("colors", {}))
    bg = cols.get("lt1", "FFFFFF")
    dk = cols.get("dk1", "172033")
    # Very dark themes: keep readable default text while retaining theme accents.
    text = dk if relative_luminance(dk) < 0.45 else "172033"
    accent = cols.get("accent1", "1F5A92")
    colors = dict(cols)
    colors.update({
        "accent": accent, "bg": bg, "text": text, "muted": blend(text, bg, 0.42), "light": blend(bg, accent, 0.10),
        "card": blend(bg, accent, 0.065), "border": blend(bg, accent, 0.22),
        "ink_on_accent": best_ink(accent, text, "FFFFFF"), "text_on_bg": best_ink(bg, text, "FFFFFF"),
    })
    return {"theme": th, "fonts": th.get("fonts", {}), "colors": colors}


def _set_rpr_typeface(run, tag: str):
    rPr = run._r.get_or_add_rPr()
    el = rPr.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        rPr.append(el)
    el.set("typeface", run._forge_latin if tag == "a:latin" else run._forge_ea)


def style_run(run, *, size=None, bold=None, italic=None, color=None, latin=None, ea=None, underline=None):
    if size is not None:
        try:
            run.font.size = Pt(float(size))
        except Exception:
            pass
    if bold is not None:
        run.font.bold = bool(bold)
    if italic is not None:
        run.font.italic = bool(italic)
    if underline is not None:
        run.font.underline = bool(underline)
    if color:
        try:
            run.font.color.rgb = rgb(color)
        except Exception:
            pass
    if latin:
        run.font.name = latin
        run._forge_latin = latin
        # python-pptx's font.name writes a:latin; mirror it explicitly for safety.
        rPr = run._r.get_or_add_rPr()
        lat = rPr.find(qn("a:latin"))
        if lat is None:
            lat = OxmlElement("a:latin")
            rPr.append(lat)
        lat.set("typeface", latin)
    if ea:
        run._forge_ea = ea
        run._forge_latin = latin or ""
        rPr = run._r.get_or_add_rPr()
        el = rPr.find(qn("a:ea"))
        if el is None:
            el = OxmlElement("a:ea")
            rPr.append(el)
        el.set("typeface", ea)


def _remove_bullet_nodes(pPr):
    for child in list(pPr):
        if child.tag in {qn("a:buNone"), qn("a:buChar"), qn("a:buAutoNum"), qn("a:buBlip")}:
            pPr.remove(child)


def set_bullet(paragraph, char: str | None = "•", indent_in: float = 0.24, color: str | None = None):
    pPr = paragraph._p.get_or_add_pPr()
    _remove_bullet_nodes(pPr)
    if char is None:
        pPr.append(OxmlElement("a:buNone"))
        return
    # hanging indent in EMU
    pPr.set("marL", str(I(indent_in)))
    pPr.set("indent", str(-I(indent_in)))
    buClr = OxmlElement("a:buClr")
    srgb = OxmlElement("a:srgbClr")
    srgb.set("val", color or "666666")
    buClr.append(srgb)
    pPr.append(buClr)
    buFont = OxmlElement("a:buFont")
    buFont.set("typeface", "Arial")
    pPr.append(buFont)
    buChar = OxmlElement("a:buChar")
    buChar.set("char", char)
    pPr.append(buChar)


def normalize_paragraph_specs(items) -> list[dict]:
    if items is None:
        return []
    if isinstance(items, str):
        return [{"text": line} for line in items.splitlines()] or [{"text": ""}]
    if isinstance(items, dict):
        # A single paragraph dict, unless it wraps a paragraphs list.
        if isinstance(items.get("paragraphs"), list) and not any(k in items for k in ("text", "runs")):
            return normalize_paragraph_specs(items["paragraphs"])
        return [items]
    out = []
    for item in as_list(items):
        if isinstance(item, str):
            # Preserve intentional multi-line strings as separate paragraphs.
            for line in item.split("\n"):
                out.append({"text": line})
        elif isinstance(item, dict):
            if isinstance(item.get("paragraphs"), list) and "text" not in item and "runs" not in item:
                out.extend(normalize_paragraph_specs(item["paragraphs"]))
            else:
                out.append(item)
        elif item is not None:
            out.append({"text": coerce_text(item)})
    return out


def _map_align(value):
    if value is None:
        return None
    if not isinstance(value, str):
        return value
    return {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "centre": PP_ALIGN.CENTER,
            "right": PP_ALIGN.RIGHT, "justify": PP_ALIGN.JUSTIFY}.get(value.lower())


def write_text_frame(tf, items, *, default_size=None, default_color=None, default_bold=None,
                     default_italic=None, latin=None, ea=None, default_align=None,
                     space_after_pt=None, space_before_pt=None, line_spacing=None,
                     inherited_bullets=False, bullet_default=None, bullet_char="•",
                     bullet_color=None, margins_in=None, vertical_anchor=None,
                     word_wrap=True, auto_size=False):
    """Replace a text frame's content with structured, editable paragraphs."""
    specs = normalize_paragraph_specs(items)
    if not specs:
        specs = [{"text": ""}]
    tf.clear()
    tf.word_wrap = bool(word_wrap)
    if auto_size is False:
        try:
            tf.auto_size = MSO_AUTO_SIZE.NONE
        except Exception:
            pass
    if margins_in is not None:
        m = margins_in
        tf.margin_left = Inches(m[0])
        tf.margin_top = Inches(m[1])
        tf.margin_right = Inches(m[2])
        tf.margin_bottom = Inches(m[3])
    if vertical_anchor:
        va = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "center": MSO_ANCHOR.MIDDLE,
              "bottom": MSO_ANCHOR.BOTTOM}.get(str(vertical_anchor).lower())
        if va is not None:
            tf.vertical_anchor = va
    for idx, spec in enumerate(specs):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        if isinstance(spec, str):
            spec = {"text": spec}
        level = int(spec.get("level", 0) or 0)
        try:
            p.level = max(0, min(8, level))
        except Exception:
            pass
        align = _map_align(first_nonempty(spec.get("align"), default_align))
        if align is not None:
            p.alignment = align
        # reset direct paragraph spacing if provided, otherwise keep template values
        sa = first_nonempty(spec.get("space_after"), spec.get("space_after_pt"), space_after_pt)
        sb = first_nonempty(spec.get("space_before"), spec.get("space_before_pt"), space_before_pt)
        ls = first_nonempty(spec.get("line_spacing"), line_spacing)
        if sa is not None:
            p.space_after = Pt(float(sa))
        if sb is not None:
            p.space_before = Pt(float(sb))
        if ls is not None:
            p.line_spacing = float(ls)
        b = spec.get("bullet", bullet_default)
        if b is True:
            set_bullet(p, spec.get("bullet_char", bullet_char), color=spec.get("bullet_color", bullet_color))
        elif b is False:
            set_bullet(p, None)
        # bullet None: inherit template paragraph properties
        runs_spec = spec.get("runs")
        if not isinstance(runs_spec, list) or not runs_spec:
            runs_spec = [{"text": first_nonempty(spec.get("text"), spec.get("content"), "")}]
        for rs in runs_spec:
            if isinstance(rs, str):
                rs = {"text": rs}
            text = coerce_text(rs.get("text", rs.get("content", "")))
            # Keep newlines out of a run; they should have been separate paragraph specs.
            text = text.replace("\r", "")
            if "\n" in text:
                text = text.replace("\n", " ")
            run = p.add_run()
            run.text = text
            size = first_nonempty(rs.get("size"), rs.get("font_size"), spec.get("size"), spec.get("font_size"), default_size)
            color = first_nonempty(rs.get("color"), spec.get("color"), default_color)
            bold = first_nonempty(rs.get("bold"), spec.get("bold"), default_bold)
            italic = first_nonempty(rs.get("italic"), spec.get("italic"), default_italic)
            style_run(run, size=size, bold=bold, italic=italic,
                      color=color if color and not isinstance(color, RGBColor) else None,
                      latin=first_nonempty(rs.get("font"), spec.get("font"), latin),
                      ea=first_nonempty(rs.get("font_ea"), spec.get("font_ea"), ea))
            if isinstance(color, RGBColor):
                run.font.color.rgb = color
    return tf


def add_textbox(slide, box_in, items, ctx, *, name=None, default_size=18, color=None, bold=None,
                align=None, anchor="top", margins=(0.02, 0.02, 0.02, 0.02), bullet_default=False,
                bullet_char="•", wrap=True, space_after_pt=None, line_spacing=None, fill=None, line=None,
                rounded=False):
    l, t, w, h = box_in
    if fill or line:
        shp = add_rect(slide, box_in, fill=fill or ctx["colors"]["bg"], line=line or None, rounded=rounded)
        if fill == ctx["colors"]["bg"] and not line:
            shp.fill.background()
    else:
        shp = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    if name:
        shp.name = name
    tf = shp.text_frame
    tf.clear()
    write_text_frame(tf, items, default_size=default_size,
                     default_color=resolve_color(color or "text", ctx),
                     default_bold=bold, latin=ctx["fonts"].get("minor_latin") or None,
                     ea=ctx["fonts"].get("minor_ea") or ctx["fonts"].get("minor_latin") or None,
                     default_align=align or "left", space_after_pt=space_after_pt,
                     line_spacing=line_spacing, inherited_bullets=False, bullet_default=bullet_default,
                     bullet_char=bullet_char, bullet_color=ctx["colors"]["accent"],
                     margins_in=margins, vertical_anchor=anchor)
    tf.margin_left = Inches(margins[0])
    tf.margin_top = Inches(margins[1])
    tf.margin_right = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
    return shp


def add_rect(slide, box_in, fill=None, line=None, rounded=False, line_width=0.75, shape=None, name=None):
    l, t, w, h = box_in
    if shape is None:
        shape = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape, Inches(l), Inches(t), Inches(w), Inches(h))
    if name:
        shp.name = name
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(fill)
    if line:
        shp.line.color.rgb = rgb(line)
        shp.line.width = Pt(line_width)
    else:
        shp.line.fill.background()
    try:
        shp.shadow.inherit = False
    except Exception:
        pass
    if rounded:
        try:
            shp.adjustments[0] = 0.08
        except Exception:
            pass
    # Shape text is unused; keep it empty.
    return shp


def add_picture_contain(slide, path: Path, box_in, *, name=None, alt=None, caption=None,
                        ctx=None, caption_color=None, caption_size=11.5, max_mask=False):
    """Place a picture inside box without distortion, centred; optional caption below."""
    from PIL import Image
    l, t, w, h = [float(x) for x in box_in]
    if w <= 0.2 or h <= 0.2:
        raise ForgeError(f"image box too small: {box_in}")
    cap_text = coerce_text(caption).strip() if caption else ""
    cap_h = 0.0
    if cap_text:
        cap_lines = estimate_lines(cap_text, max(120, (w - 0.1) * 72), caption_size)
        cap_h = min(max(0.28, cap_lines * caption_size * 1.22 / 72 + 0.04), max(0.34, h * 0.30))
    avail_h = max(0.2, h - cap_h - (0.06 if cap_text else 0.0))
    with Image.open(path) as im:
        iw, ih = im.size
    if not iw or not ih:
        raise ForgeError(f"image has invalid dimensions: {path}")
    native = iw / ih
    box_ratio = w / avail_h
    if native > box_ratio:
        disp_w, disp_h = w, w / native
    else:
        disp_h, disp_w = avail_h, avail_h * native
    left = l + (w - disp_w) / 2.0
    top = t + (avail_h - disp_h) / 2.0
    pic = slide.shapes.add_picture(str(path), Inches(left), Inches(top), Inches(disp_w), Inches(disp_h))
    if name:
        pic.name = name
    desc = coerce_text(alt or cap_text or path.name)
    try:
        pic._element.nvPicPr.cNvPr.set("descr", desc)
        pic._element.nvPicPr.cNvPr.set("title", path.stem)
    except Exception:
        pass
    if cap_text:
        ctop = t + avail_h + 0.04
        cap_box = (l, ctop, w, max(0.24, h - avail_h - 0.04))
        tb = slide.shapes.add_textbox(Inches(cap_box[0]), Inches(cap_box[1]), Inches(cap_box[2]), Inches(cap_box[3]))
        tb.name = (name or "DF_Image") + "_caption"
        cc = caption_color or (ctx["colors"]["muted"] if ctx else "5A6673")
        la = ctx["fonts"].get("minor_latin") if ctx else None
        ea = ctx["fonts"].get("minor_ea") if ctx else None
        write_text_frame(tb.text_frame, [{"text": cap_text}], default_size=caption_size, default_color=cc,
                         latin=la, ea=ea, default_align="center", margins_in=(0.01, 0.0, 0.01, 0.0),
                         word_wrap=True, line_spacing=1.0)
    return {"left": left, "top": top, "width": disp_w, "height": disp_h, "shape_id": int(pic.shape_id),
            "pixel_size": [iw, ih], "caption": cap_text}


def _set_cell_border(cell, color: str, width_pt: float = 0.75):
    tcPr = cell._tc.get_or_add_tcPr()
    for offset, tag in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
        ln = OxmlElement(tag)
        ln.set("w", str(int(width_pt * 12700)))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        sf = OxmlElement("a:solidFill")
        srgb = OxmlElement("a:srgbClr")
        srgb.set("val", color.lstrip("#").upper())
        sf.append(srgb)
        ln.append(sf)
        dash = OxmlElement("a:prstDash")
        dash.set("val", "solid")
        ln.append(dash)
        # borders must precede fill elements in tcPr; preserve schema order L,R,T,B
        tcPr.insert(offset, ln)


def add_table(slide, box_in, rows, ctx, *, header=True, col_widths=None, caption=None,
              name="DF_Table", font_size=None, align_numeric=True, first_col_bold=False):
    rows = [[coerce_text(c) for c in row] for row in rows if row is not None]
    if not rows or not rows[0]:
        raise ForgeError("table has no rows/cells")
    ncols = max(len(r) for r in rows)
    rows = [r + [""] * (ncols - len(r)) for r in rows]
    nrows = len(rows)
    l, t, w, h = [float(x) for x in box_in]
    cap_text = coerce_text(caption).strip()
    cap_h = 0.0
    if cap_text:
        cap_h = max(0.28, min(0.62, estimate_lines(cap_text, max(120, (w - 0.1) * 72), 11.0) * 0.20 + 0.08))
    th = max(0.5, h - cap_h - (0.05 if cap_text else 0.0))
    # Choose readable body size from grid size and longest cell width.
    if font_size is None:
        if nrows <= 4 and ncols <= 4:
            fs = 15.0
        elif nrows <= 6 and ncols <= 5:
            fs = 14.0
        elif nrows <= 8:
            fs = 12.5
        else:
            fs = 11.5
        # Dense text in cells: reduce slightly, not below 10.5, and let QA flag remaining risk.
        col_in = w / max(1, ncols)
        usable_em = max(2.0, (col_in - 0.16) * 72 / fs)
        longest_em = max((display_width_em(r[c]) for r in rows for c in range(ncols)), default=0)
        if longest_em > usable_em * 1.25 and fs > 11.5:
            fs = max(11.5, fs - 1.5)
        if nrows >= 7 or ncols >= 6:
            fs = min(fs, 12.5 if nrows >= 7 else fs)
        fs = max(10.5, fs)
        if abs(w - 13.333) > 0.2 and w < 9:
            fs = max(10.5, fs - 0.8)
    else:
        fs = float(font_size)
    shape = slide.shapes.add_table(nrows, ncols, Inches(l), Inches(t), Inches(w), Inches(th))
    shape.name = name
    table = shape.table
    try:
        table.first_row = bool(header)
        table.horz_banding = False
        table.vert_banding = False
    except Exception:
        pass
    weights = col_widths if isinstance(col_widths, (list, tuple)) and len(col_widths) == ncols else None
    if weights:
        try:
            weights = [max(0.01, float(x)) for x in weights]
            total = sum(weights)
            widths = [int(Inches(w) * x / total) for x in weights]
            widths[-1] = int(Inches(w)) - sum(widths[:-1])
        except Exception:
            widths = [int(Inches(w) / ncols)] * ncols
    else:
        widths = [int(Inches(w) / ncols)] * ncols
    for c, cw in enumerate(widths):
        table.columns[c].width = Emu(cw)
    row_h = max(int(Inches(0.28)), int(Inches(th) / nrows))
    for r in range(nrows):
        table.rows[r].height = Emu(row_h)
    accent = ctx["colors"]["accent1"]
    accent2 = ctx["colors"]["accent2"]
    bg = ctx["colors"]["bg"]
    text = ctx["colors"]["text"]
    ink_on_accent = ctx["colors"]["ink_on_accent"]
    for r in range(nrows):
        is_head = bool(header and r == 0)
        fill = accent if is_head else (bg if r % 2 == 1 else blend(bg, accent, 0.065))
        fg = ink_on_accent if is_head else text
        for c in range(ncols):
            cell = table.cell(r, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(fill)
            cell.margin_left = Inches(0.07)
            cell.margin_right = Inches(0.07)
            cell.margin_top = Inches(0.03)
            cell.margin_bottom = Inches(0.03)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            _set_cell_border(cell, blend(bg, accent, 0.28) if not is_head else blend(accent, "FFFFFF", 0.22), 0.65)
            val = rows[r][c]
            numeric = bool(re_match_numeric(val))
            al = "center" if is_head else ("right" if (numeric and align_numeric and c > 0) else "left")
            bold = is_head or (first_col_bold and c == 0)
            tf = cell.text_frame
            write_text_frame(tf, [{"text": val}], default_size=fs, default_color=fg, default_bold=bold,
                             latin=ctx["fonts"].get("minor_latin") or None,
                             ea=ctx["fonts"].get("minor_ea") or ctx["fonts"].get("minor_latin") or None,
                             default_align=al, margins_in=(0.05, 0.02, 0.05, 0.02),
                             vertical_anchor="middle", line_spacing=1.0, word_wrap=True)
    if cap_text:
        cap = add_textbox(slide, (l, t + th + 0.04, w, max(0.24, cap_h)), [{"text": cap_text}], ctx,
                          name=name + "_caption", default_size=11.0, color="muted", align="center",
                          margins=(0.01, 0.0, 0.01, 0.0), line_spacing=1.0)
    return {"shape_id": int(shape.shape_id), "rows": nrows, "cols": ncols, "font_size_pt": fs,
            "table_height_in": th, "caption": cap_text}


def re_match_numeric(s: str) -> bool:
    import re
    t = (s or "").strip().replace(",", "")
    return bool(re.fullmatch(r"[+\-−–]?[$¥€£]?\d+(?:\.\d+)?(?:[eE][+\-]?\d+)?%?", t))


CHART_TYPES = None


def _chart_type(name: str):
    key = str(name or "column").strip().lower().replace(" ", "_").replace("-", "_")
    mapping = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED, "columns": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED, "bars": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS, "line_markers": XL_CHART_TYPE.LINE_MARKERS,
        "line_only": XL_CHART_TYPE.LINE, "area": XL_CHART_TYPE.AREA, "pie": XL_CHART_TYPE.PIE,
        "doughnut": XL_CHART_TYPE.DOUGHNUT, "radar": XL_CHART_TYPE.RADAR,
        "scatter": XL_CHART_TYPE.XY_SCATTER, "xy": XL_CHART_TYPE.XY_SCATTER,
        "scatter_lines": XL_CHART_TYPE.XY_SCATTER_LINES, "xy_lines": XL_CHART_TYPE.XY_SCATTER_LINES,
        "stacked_column": XL_CHART_TYPE.COLUMN_STACKED, "stacked_bar": XL_CHART_TYPE.BAR_STACKED,
        "percent_stacked_column": XL_CHART_TYPE.COLUMN_STACKED_100,
        "percent_stacked_bar": XL_CHART_TYPE.BAR_STACKED_100,
    }
    if key not in mapping:
        raise ForgeError(f"unsupported chart_type {name!r}; supported: {', '.join(sorted(mapping))}")
    return mapping[key], key


def _style_chart_font(font, ctx, size=11.5, bold=None, color=None):
    try:
        font.size = Pt(size)
        if ctx["fonts"].get("minor_latin"):
            font.name = ctx["fonts"]["minor_latin"]
        if bold is not None:
            font.bold = bold
        if color:
            font.color.rgb = rgb(color)
    except Exception:
        pass


def add_chart(slide, box_in, spec, ctx, *, name="DF_Chart"):
    chart_kind, key = _chart_type(spec.get("chart_type", spec.get("type", "column")))
    l, t, w, h = [float(x) for x in box_in]
    series = spec.get("series") or []
    if isinstance(series, dict):
        series = [{"name": k, "values": v} for k, v in series.items()]
    if isinstance(series, list) and series and all(isinstance(x, (int, float)) for x in series):
        series = [{"name": spec.get("series_name", "Value"), "values": series}]
    if not series:
        raise ForgeError("chart has no series")
    palette = [ctx["colors"].get(f"accent{i}", DEFAULT_THEME["colors"][f"accent{i}"]) for i in range(1, 7)]
    palette = [ctx["colors"]["accent1"]] + [c for c in palette if c.upper() != ctx["colors"]["accent1"].upper()]
    is_xy = key.startswith("scatter") or key == "xy" or key == "xy_lines"
    if is_xy:
        data = XyChartData()
        for si, s in enumerate(series):
            if not isinstance(s, dict):
                continue
            xs = s.get("x_values", s.get("x"))
            ys = s.get("y_values", s.get("y"))
            pts = s.get("points")
            ser = data.add_series(coerce_text(s.get("name", f"Series {si + 1}")))
            if pts and not ys:
                for p in pts:
                    if isinstance(p, (list, tuple)) and len(p) >= 2:
                        ser.add_data_point(float(p[0]), float(p[1]))
                    elif isinstance(p, dict):
                        ser.add_data_point(float(p.get("x", 0)), float(p.get("y", 0)))
            else:
                if not isinstance(xs, list) or not isinstance(ys, list) or len(xs) != len(ys):
                    raise ForgeError("scatter series needs equal-length x_values/y_values or points")
                for x, y in zip(xs, ys):
                    ser.add_data_point(float(x), float(y))
        chart_data = data
    else:
        cats = spec.get("categories")
        if not isinstance(cats, list) or not cats:
            raise ForgeError("chart needs a nonempty categories list")
        data = CategoryChartData()
        data.categories = cats
        for si, s in enumerate(series):
            if isinstance(s, (list, tuple)):
                s = {"name": f"Series {si + 1}", "values": list(s)}
            if not isinstance(s, dict):
                raise ForgeError("each chart series must be an object with name/values")
            values = s.get("values", s.get("y_values", s.get("y")))
            if not isinstance(values, list) or len(values) != len(cats):
                raise ForgeError(f"series {s.get('name', si + 1)!r} values length must equal categories length {len(cats)}")
            vals = []
            for v in values:
                if v is None or v == "":
                    vals.append(None)
                else:
                    vals.append(float(v))
            data.add_series(coerce_text(s.get("name", f"Series {si + 1}")), vals)
        chart_data = data
    gframe = slide.shapes.add_chart(chart_kind, Inches(l), Inches(t), Inches(w), Inches(h), chart_data)
    gframe.name = name
    chart = gframe.chart
    try:
        chart.font.name = ctx["fonts"].get("minor_latin") or "Arial"
        chart.font.size = Pt(11.5)
        chart.font.color.rgb = rgb(ctx["colors"]["text"])
    except Exception:
        pass
    title = first_nonempty(spec.get("title"), spec.get("chart_title"))
    if title:
        chart.has_title = True
        chart.chart_title.text_frame.text = coerce_text(title)
        for p in chart.chart_title.text_frame.paragraphs:
            for r in p.runs:
                style_run(r, size=first_nonempty(spec.get("title_size"), 14.5), bold=True,
                          color=ctx["colors"]["text"], latin=ctx["fonts"].get("minor_latin"),
                          ea=ctx["fonts"].get("minor_ea"))
    else:
        chart.has_title = False
    show_legend = spec.get("legend")
    if show_legend is None:
        show_legend = len([s for s in series if isinstance(s, dict)]) > 1
    chart.has_legend = bool(show_legend)
    if chart.has_legend:
        try:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            _style_chart_font(chart.legend.font, ctx, size=10.5)
        except Exception:
            pass
    try:
        plot = chart.plots[0]
    except Exception:
        plot = None
    if plot is not None and not is_xy:
        if key in {"column", "columns", "bar", "bars", "stacked_column", "stacked_bar",
                   "percent_stacked_column", "percent_stacked_bar"}:
            try:
                plot.gap_width = int(spec.get("gap_width", 65))
                plot.overlap = int(spec.get("overlap", -8 if "stacked" not in key else 100))
            except Exception:
                pass
        labels = bool(spec.get("data_labels", spec.get("show_values", False)))
        if labels:
            try:
                plot.has_data_labels = True
                dl = plot.data_labels
                if spec.get("number_format"):
                    dl.number_format = str(spec["number_format"])
                    dl.number_format_is_linked = False
                dl.font.size = Pt(float(spec.get("label_size", 10.5)))
                dl.font.color.rgb = rgb(ctx["colors"]["text"])
                if key in {"bar", "bars", "column", "columns"}:
                    dl.position = XL_LABEL_POSITION.OUTSIDE_END
            except Exception:
                pass
        for si, s in enumerate(plot.series):
            color = palette[si % len(palette)]
            try:
                if key in {"line", "line_markers", "line_only"}:
                    s.format.line.color.rgb = rgb(color)
                    s.format.line.width = Pt(2.4)
                    if key != "line_only":
                        s.marker.style = XL_MARKER_STYLE.CIRCLE
                        s.marker.size = 7
                        s.marker.format.fill.solid()
                        s.marker.format.fill.fore_color.rgb = rgb(color)
                        s.marker.format.line.color.rgb = rgb(color)
                    try:
                        s.smooth = False
                    except Exception:
                        pass
                elif key in {"pie", "doughnut"}:
                    for pi, point in enumerate(s.points):
                        point.format.fill.solid()
                        point.format.fill.fore_color.rgb = rgb(palette[pi % len(palette)])
                        try:
                            point.format.line.color.rgb = rgb(ctx["colors"]["bg"])
                            point.format.line.width = Pt(1.0)
                        except Exception:
                            pass
                else:
                    s.format.fill.solid()
                    s.format.fill.fore_color.rgb = rgb(color)
                    s.format.line.color.rgb = rgb(blend(color, ctx["colors"]["bg"], 0.25))
            except Exception:
                pass
    # Axis titles and tick fonts (both chart families expose axes).
    x_title = first_nonempty(spec.get("x_title"), spec.get("x_axis_title"), spec.get("x"))
    y_title = first_nonempty(spec.get("y_title"), spec.get("y_axis_title"), spec.get("y"))
    num_fmt = str(spec.get("number_format", "General"))
    try:
        cat_axis = chart.category_axis
        if x_title:
            cat_axis.has_title = True
            cat_axis.axis_title.text_frame.text = coerce_text(x_title)
            for p in cat_axis.axis_title.text_frame.paragraphs:
                for r in p.runs:
                    style_run(r, size=11.5, bold=False, color=ctx["colors"]["muted"],
                              latin=ctx["fonts"].get("minor_latin"), ea=ctx["fonts"].get("minor_ea"))
        cat_axis.tick_labels.font.size = Pt(float(spec.get("tick_size", 10.5)))
        cat_axis.tick_labels.font.color.rgb = rgb(ctx["colors"]["text"])
        cat_axis.format.line.color.rgb = rgb(ctx["colors"]["border"])
        cat_axis.major_tick_mark = XL_TICK_MARK.OUTSIDE
    except Exception:
        pass
    try:
        val_axis = chart.value_axis
        # Bar/column/area charts encode magnitude by length; never truncate the baseline.
        # Starting at zero is the honest default. (Line charts may legitimately zoom.)
        if key in {"column", "columns", "bar", "bars", "area", "stacked_column", "stacked_bar"} and not is_xy:
            flat_vals = []
            for s in series:
                if isinstance(s, dict) and isinstance(s.get("values"), list):
                    flat_vals.extend(float(v) for v in s["values"] if v is not None and v != "")
            if flat_vals and all(v >= 0 for v in flat_vals):
                val_axis.minimum_scale = float(spec.get("y_min", 0.0))
            elif flat_vals and all(v <= 0 for v in flat_vals) and "y_max" not in spec:
                val_axis.maximum_scale = 0.0
            if "y_min" in spec and flat_vals and any(v < 0 for v in flat_vals):
                val_axis.minimum_scale = float(spec["y_min"])
        if spec.get("y_min") is not None and val_axis.minimum_scale != float(spec["y_min"]):
            val_axis.minimum_scale = float(spec["y_min"])
        if spec.get("y_max") is not None:
            val_axis.maximum_scale = float(spec["y_max"])
        if y_title:
            val_axis.has_title = True
            val_axis.axis_title.text_frame.text = coerce_text(y_title)
            for p in val_axis.axis_title.text_frame.paragraphs:
                for r in p.runs:
                    style_run(r, size=11.5, bold=False, color=ctx["colors"]["muted"],
                              latin=ctx["fonts"].get("minor_latin"), ea=ctx["fonts"].get("minor_ea"))
        val_axis.tick_labels.font.size = Pt(float(spec.get("tick_size", 10.5)))
        val_axis.tick_labels.font.color.rgb = rgb(ctx["colors"]["text"])
        if num_fmt and num_fmt != "General":
            val_axis.tick_labels.number_format = num_fmt
            val_axis.tick_labels.number_format_is_linked = False
        val_axis.major_tick_mark = XL_TICK_MARK.OUTSIDE
        val_axis.format.line.fill.background()
        if spec.get("gridlines", True):
            val_axis.has_major_gridlines = True
            val_axis.major_gridlines.format.line.color.rgb = rgb(blend(ctx["colors"]["bg"], ctx["colors"]["text"], 0.14))
            val_axis.major_gridlines.format.line.width = Pt(0.6)
        else:
            val_axis.has_major_gridlines = False
    except Exception:
        pass
    try:
        # Subtle chart area border keeps visuals anchored on busy templates.
        chart.format.line.fill.background()
        chart.format.fill.background()
    except Exception:
        pass
    return {"shape_id": int(gframe.shape_id), "chart_type": key, "series_count": len(series)}


def add_takeaway(slide, box_in, text, ctx, *, label=None, name="DF_Takeaway", font_size=None):
    l, t, w, h = [float(x) for x in box_in]
    accent = ctx["colors"]["accent1"]
    fill = blend(ctx["colors"]["bg"], accent, 0.12)
    add_rect(slide, (l, t, w, h), fill=fill, line=None, rounded=True, name=name + "_bg")
    add_rect(slide, (l + 0.04, t + 0.06, 0.065, h - 0.12), fill=accent, line=None, rounded=False, name=name + "_bar")
    txt = coerce_text(text).strip()
    if label and not txt.lower().startswith(str(label).lower()):
        txt = f"{label}: {txt}"
    if font_size is None:
        inner_w = max(1.0, w - 0.35)
        for cand in (16.0, 15.0, 14.0, 13.0):
            lines = estimate_lines(txt, inner_w * 72, cand)
            if lines * cand * 1.22 / 72 + 0.08 <= h:
                font_size = cand
                break
        font_size = font_size or 12.5
    add_textbox(slide, (l + 0.16, t + 0.02, w - 0.24, h - 0.04), [{"text": txt, "bold": True}], ctx,
                name=name, default_size=font_size, color=ctx["colors"]["text"], bold=True,
                align="left", anchor="middle", margins=(0.02, 0.0, 0.02, 0.0), line_spacing=1.0)
    return {"box_in": [l, t, w, h], "text": txt, "font_size_pt": font_size}


def format_notes(notes) -> str:
    if notes is None:
        return ""
    if isinstance(notes, str):
        return notes.strip()
    if isinstance(notes, list):
        return "\n".join(coerce_text(x) for x in notes if coerce_text(x).strip())
    if isinstance(notes, dict):
        labels = {
            "text": "", "full": "", "script": "", "opening": "Opening", "transition": "Transition",
            "emphasis": "Emphasis", "evidence": "Evidence", "source": "Source", "limitations": "Limitations",
            "limitation": "Limitations", "uncertainty": "Uncertainty", "backup": "Backup",
            "question": "Anticipated question", "qa": "Anticipated question", "timing": "Timing",
            "audience_takeaway": "Audience takeaway", "takeaway": "Takeaway", "delivery": "Delivery",
        }
        lines = []
        for k, v in notes.items():
            txt = coerce_text(v).strip() if not isinstance(v, list) else " ".join(coerce_text(x) for x in v)
            if not txt:
                continue
            label = labels.get(str(k), str(k).replace("_", " ").strip().title())
            lines.append(f"{label}: {txt}" if label else txt)
        return "\n".join(lines)
    return coerce_text(notes).strip()


def fit_font_size(items, box_in, *, candidates=(22, 21, 20, 19, 18, 17, 16, 15, 14, 13),
                  bullet_indent_em=0.25, line_factor=1.22, padding=0.15, min_pt=12.0):
    """Pick the largest readable body size whose conservative line estimate fits."""
    specs = normalize_paragraph_specs(items)
    l, t, w, h = box_in
    avail_w_pt = max(40.0, (w - 2 * padding) * 72)
    avail_h_pt = max(20.0, (h - 2 * padding) * 72)
    for sz in candidates:
        if sz < min_pt:
            break
        total = 0.0
        for s in specs:
            if not isinstance(s, dict):
                s = {"text": s}
            text = coerce_text(s.get("text", ""))
            if not text:
                total += sz * 0.8
                continue
            level = int(s.get("level", 0) or 0)
            width_pt = max(30.0, avail_w_pt - (level + 1) * bullet_indent_em * sz)
            lines = estimate_lines(text, width_pt, sz)
            total += lines * sz * line_factor
            total += float(first_nonempty(s.get("space_after"), s.get("space_after_pt"), 7)) * 1.0
            total += float(first_nonempty(s.get("space_before"), s.get("space_before_pt"), 0)) * 1.0
        if total <= avail_h_pt:
            return sz
    return max(min_pt, min(candidates) if candidates else min_pt)
