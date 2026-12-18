"""Pixel-level rendered-scope check for an edit (baseline vs candidate PNG previews)."""
from __future__ import annotations

import argparse
import json
from pathlib import Path

from fg_common import ForgeError, atomic_write_json, sha256_file, utc_now


def _parse_region(text: str):
    if ":" not in text:
        raise ForgeError(f"region must be SLIDE:x0,y0,x1,y1 with normalized 0..1 corners, got {text!r}")
    snum, coords = text.split(":", 1)
    try:
        vals = [float(x) for x in coords.split(",")]
        slide = int(snum)
    except Exception as e:
        raise ForgeError(f"invalid region {text!r}: {e}")
    if len(vals) != 4 or not all(0.0 <= v <= 1.0 for v in vals):
        raise ForgeError(f"region coordinates must be four normalized values in [0,1]: {text!r}")
    x0, y0, x1, y1 = vals
    if x1 <= x0 or y1 <= y0:
        raise ForgeError(f"region must satisfy x1>x0 and y1>y0: {text!r}")
    if slide < 1:
        raise ForgeError("region slide numbers are 1-based")
    return slide, (x0, y0, x1, y1)


def _list_previews(directory: Path):
    if not directory.is_dir():
        raise ForgeError(f"preview directory not found: {directory}")
    out = {}
    for p in directory.glob("slide-*.png"):
        import re
        m = re.fullmatch(r"slide-(\d+)\.png", p.name)
        if m:
            out[int(m.group(1))] = p
    return out


def pixel_scope_check(before_dir: str | Path, after_dir: str | Path, *, allow_slides=(),
                      regions=(), threshold: int = 8, min_fraction: float = 1e-6,
                      before_pptx=None, after_pptx=None) -> dict:
    from PIL import Image, ImageChops, ImageDraw
    bdir, adir = Path(before_dir).resolve(), Path(after_dir).resolve()
    bmap, amap = _list_previews(bdir), _list_previews(adir)
    allow = {int(x) for x in allow_slides}
    region_map = {}
    for r in regions or []:
        s, box = _parse_region(r) if isinstance(r, str) else r
        region_map.setdefault(int(s), []).append(tuple(box))
    violations = []
    slides = []
    all_nums = sorted(set(bmap) | set(amap) | allow | set(region_map))
    for n in all_nums:
        rec = {"slide": n, "allowed": n in allow, "regions_norm": [list(x) for x in region_map.get(n, [])],
               "status": "missing", "changed_pixels": 0, "fraction_changed": 0.0,
               "mean_abs_channel_diff": 0.0, "threshold_per_channel": int(threshold),
               "bbox_px": None, "bbox_norm": None}
        bp, ap = bmap.get(n), amap.get(n)
        if bp is None or ap is None:
            if n in allow:
                violations.append(f"slide {n}: missing baseline or candidate preview (before={bp is not None}, after={ap is not None})")
            rec["reason"] = "missing preview on one side"
            slides.append(rec)
            continue
        rec["before_png_sha256"] = sha256_file(bp)
        rec["after_png_sha256"] = sha256_file(ap)
        with Image.open(bp) as im1raw, Image.open(ap) as im2raw:
            im1 = im1raw.convert("RGB")
            im2 = im2raw.convert("RGB")
            if im1.size != im2.size:
                rec.update(status="dimension_mismatch", reason=f"before {im1.size} vs after {im2.size}",
                           changed_pixels=im1.size[0] * im1.size[1], fraction_changed=1.0)
                violations.append(f"slide {n}: preview dimensions changed {im1.size} → {im2.size}")
                slides.append(rec)
                continue
            w, h = im1.size
            rec["size_px"] = [w, h]
            diff = ImageChops.difference(im1, im2)
            r, g, b = diff.split()
            maxch = ImageChops.lighter(ImageChops.lighter(r, g), b)
            mask = maxch.point(lambda x: 255 if x > int(threshold) else 0)
            bbox = mask.getbbox()
            hist = mask.histogram()
            changed = int(hist[255]) if len(hist) > 255 else 0
            total = w * h
            rec["changed_pixels"] = changed
            rec["fraction_changed"] = round(changed / total, 8) if total else 0.0
            try:
                means = diff.resize((1, 1), Image.Resampling.BOX).getpixel((0, 0))
                rec["mean_abs_channel_diff"] = round(sum(means) / (3.0 * 255.0), 8)
            except Exception:
                rec["mean_abs_channel_diff"] = None
            if bbox:
                rec["bbox_px"] = [int(bbox[0]), int(bbox[1]), int(bbox[2]), int(bbox[3])]
                rec["bbox_norm"] = [round(bbox[0] / w, 6), round(bbox[1] / h, 6),
                                    round(bbox[2] / w, 6), round(bbox[3] / h, 6)]
            changed_bool = changed > 0 and (changed / total if total else 0) >= float(min_fraction)
            if not changed_bool:
                rec["changed_pixels"] = changed
                rec["status"] = "allowed_unchanged" if n in allow else "identical"
                slides.append(rec)
                continue
            if n not in allow:
                rec["status"] = "out_of_scope"
                violations.append(f"slide {n}: {changed} pixels changed ({changed / total:.4%}) though it is not in the allowed slide set")
                slides.append(rec)
                continue
            regs = region_map.get(n)
            if regs:
                allowed_mask = Image.new("L", (w, h), 0)
                dr = ImageDraw.Draw(allowed_mask)
                for x0, y0, x1, y1 in regs:
                    dr.rectangle([int(x0 * w), int(y0 * h), max(int(x0 * w), int(x1 * w) - 1), max(int(y0 * h), int(y1 * h) - 1)], fill=255)
                # Changed pixels that are outside every allowed normalized region.
                outside = ImageChops.multiply(mask, ImageChops.invert(allowed_mask))
                outside_count_hist = outside.histogram()
                outside_count = int(outside_count_hist[255]) if len(outside_count_hist) > 255 else 0
                rec["outside_region_changed_pixels"] = outside_count
                if outside_count > 0:
                    rec["outside_region_bbox_px"] = list(outside.getbbox()) if outside.getbbox() else None
                    rec["status"] = "region_violation"
                    violations.append(f"slide {n}: {outside_count} changed pixels fall outside allowed region(s) {regs}")
                else:
                    rec["status"] = "allowed_changed"
            else:
                rec["status"] = "allowed_changed"
        slides.append(rec)
    summary = {"identical": 0, "allowed_unchanged": 0, "allowed_changed": 0,
               "out_of_scope": 0, "region_violation": 0, "other": 0}
    for s in slides:
        st = s.get("status")
        if st in summary:
            summary[st] += 1
        else:
            summary["other"] += 1
    report = {
        "schema_version": "deck-forge-rendered-scope/v1", "checked_at": utc_now(),
        "before_dir": str(bdir), "after_dir": str(adir),
        "before_pptx": str(Path(before_pptx).resolve()) if before_pptx else None,
        "after_pptx": str(Path(after_pptx).resolve()) if after_pptx else None,
        "before_pptx_sha256": sha256_file(before_pptx) if before_pptx and Path(before_pptx).is_file() else None,
        "after_pptx_sha256": sha256_file(after_pptx) if after_pptx and Path(after_pptx).is_file() else None,
        "allowed_slides": sorted(allow),
        "regions": [{"slide": k, "regions": [list(x) for x in v]} for k, v in sorted(region_map.items())],
        "threshold_per_channel": int(threshold), "min_fraction": float(min_fraction),
        "slides": slides, "violations": violations,
        "summary": summary, "ok": len(violations) == 0,
        "notes": [
            "PNG pixels are compared after RGB conversion with a per-channel noise threshold; deterministic same-backend renders make unchanged slides pixel-identical.",
            "Bounding boxes are inspection aids; region checks count changed pixels outside every allowed rectangle, not just their bounding box.",
            "A pixel diff proves visibility scope, not scientific correctness; inspect changed pixels and source facts separately.",
        ],
    }
    return report


def cmd_pixel_diff(args) -> int:
    rep = pixel_scope_check(args.before_dir, args.after_dir, allow_slides=args.allow or [],
                            regions=args.region or [], threshold=args.threshold,
                            min_fraction=args.min_fraction, before_pptx=args.before_pptx,
                            after_pptx=args.after_pptx)
    if args.out:
        atomic_write_json(args.out, rep)
    print(json.dumps({"ok": rep["ok"], "summary": rep["summary"], "violations": rep["violations"][:20],
                      "report": args.out}, ensure_ascii=False, indent=2))
    return 0 if rep["ok"] else 1


def add_pixel_parser(sub):
    p = sub.add_parser("pixel-diff", help="verify rendered pixel changes stay within allowed edited slides/regions")
    p.add_argument("--before-dir", required=True, help="baseline renders directory (slide-NNN.png)")
    p.add_argument("--after-dir", required=True, help="candidate renders directory (slide-NNN.png)")
    p.add_argument("--allow", nargs="*", type=int, default=[], help="1-based slide numbers allowed to change visibly")
    p.add_argument("--region", action="append", default=[], help="SLIDE:x0,y0,x1,y1 normalized allowed region (repeatable)")
    p.add_argument("--threshold", type=int, default=8, help="max per-channel difference still treated as noise (0..255)")
    p.add_argument("--min-fraction", type=float, default=1e-6, help="minimum fraction of changed pixels to call a slide changed")
    p.add_argument("--before-pptx", default=None)
    p.add_argument("--after-pptx", default=None)
    p.add_argument("--out", default=None, help="rendered_scope.json output")
    p.set_defaults(func=cmd_pixel_diff)
    return p
