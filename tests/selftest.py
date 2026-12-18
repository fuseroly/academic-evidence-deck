#!/usr/bin/env python3
"""End-to-end regression suite for the Deck Forge skill (SYNTHETIC fixtures only).

Usage:
    python tests/selftest.py [--keep] [--workdir PATH]

The test never contacts the network and never writes inside the skill directory
(unless an explicit --workdir is supplied). Missing Office renderer is reported as
a skipped export, not a failure; every generation/edit/audit check still runs.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
SCRIPTS = SKILL / "scripts"
FORGE = SCRIPTS / "forge.py"
EXAMPLES = SKILL / "examples" / "minimal-demo"
sys.path.insert(0, str(SCRIPTS))


def sha(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def run_cli(args, *, expect=0):
    cmd = [sys.executable, str(FORGE)] + [str(x) for x in args]
    p = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
                       encoding="utf-8", errors="replace", timeout=360)
    if expect is not None and p.returncode != expect:
        raise AssertionError(f"CLI exit {p.returncode}, expected {expect}\nCMD: {cmd}\nSTDOUT:\n{p.stdout[-3000:]}\nSTDERR:\n{p.stderr[-3000:]}")
    return p


def check(cond, msg):
    if not cond:
        raise AssertionError(msg)
    print(f"[PASS] {msg}", flush=True)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--keep", action="store_true", help="keep generated test artifacts and print path")
    ap.add_argument("--workdir", default=None, help="explicit empty/new directory to use")
    args = ap.parse_args(argv)
    if args.workdir:
        root = Path(args.workdir).resolve()
        root.mkdir(parents=True, exist_ok=True)
    else:
        root = Path(tempfile.mkdtemp(prefix="deck-forge-selftest-"))
    inp = root / "input"
    work = root / "work"
    out = root / "output"
    inp.mkdir(exist_ok=True)
    results = {"synthetic_fixture_only": True, "started_at": __import__("datetime").datetime.now(__import__("datetime").timezone.utc).isoformat(), "checks": []}
    print(f"Deck Forge self-test workspace: {root}", flush=True)
    try:
        # 1. synthetic fixtures -------------------------------------------------
        p = subprocess.run([sys.executable, str(EXAMPLES / "generate_fixtures.py"), "--out", str(inp)],
                           stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="replace")
        check(p.returncode == 0, "synthetic fixture generator succeeds")
        for name in ("template.pptx", "starting_deck.pptx", "paper.md", "case.json", "synthetic_figure.png", "synthetic_schematic.png"):
            check((inp / name).is_file(), f"fixture exists: {name}")

        # 2. init / inspect -----------------------------------------------------
        p = run_cli(["init", "--case", inp / "case.json", "--work", work, "--output-dir", out])
        init_summary = json.loads(p.stdout)
        check(init_summary["case_id"] == "SYNTH-DEMO-001", "init preserves exact case_id")
        check("template.pptx" in init_summary["template_candidates"] and "starting_deck.pptx" in init_summary["starting_candidates"],
              "init distinguishes template and starting deck candidates")
        check(set(init_summary["contract_fields"]) == {"case_id", "status", "deck_title", "actual_slide_count", "slides_plan", "deliverables", "uncertainty"},
              "init extracts strict output_contract fields")
        check((work / "case_brief.json").is_file() and (work / "extracted").is_dir(), "init writes brief and extracted text directory")
        extracted_paper = next((work / "extracted").glob("paper.md*.txt"), None)
        check(extracted_paper is not None and "64% yield" in extracted_paper.read_text(encoding="utf-8"),
              "source text extraction preserves key fixture quote")

        p = run_cli(["inspect", inp / "template.pptx", "--out", work / "template_inventory.json", "--md-out", work / "template_inventory.md"])
        inv = json.loads((work / "template_inventory.json").read_text(encoding="utf-8"))
        check(inv["master_count"] >= 1 and sum(len(m["layouts"]) for m in inv["masters"]) >= 5, "template inspection exposes masters/layouts")
        check(any(s["is_placeholder"] for sl in inv["slides"] for s in sl["shapes"]), "template inventory exposes real placeholder objects")
        p = run_cli(["inspect", inp / "starting_deck.pptx", "--out", work / "starting_inventory.json"])
        sinv = json.loads((work / "starting_inventory.json").read_text(encoding="utf-8"))
        check(sinv["slide_count"] == 5, "starting deck inspection counts five slides")
        ids = {s["slide_id"]: [x["id"] for x in s["shapes"]] for s in sinv["slides"]}
        check(all(2 in ids[k] for k in ids), "starting deck shape ids located on every slide")

        # 3. evidence audit -----------------------------------------------------
        p = run_cli(["check-evidence", "--plan", EXAMPLES / "plan.json", "--brief", work / "case_brief.json",
                     "--out", out / "evidence_audit.json"])
        ev = json.loads((out / "evidence_audit.json").read_text(encoding="utf-8"))
        check(ev["counts"]["verified"] == 9 and ev["counts"]["unverified"] == 0, "nine plan evidence entries verify against fixture text")

        # 4. template build -----------------------------------------------------
        deck = out / "presentation.pptx"
        p = run_cli(["build", "--plan", EXAMPLES / "plan.json", "--template", inp / "template.pptx",
                     "--out", deck, "--report", out / "build_report.json", "--evidence-out", out / "evidence_map.json",
                     "--history", out / "version_index.json", "--work-dir", work, "--label", "v001",
                     "--input-dir", inp, "--expected-slides", "9", "--expected-minutes", "6", "--strict-time"])
        build = json.loads((out / "build_report.json").read_text(encoding="utf-8"))
        check(build["slide_count"] == 9 and build["planned_seconds"] == 360.0 and not build["warnings"], "template build produces 9 slides and 360 s plan without warnings")
        check(build["template"]["sha256"] == sha(inp / "template.pptx"), "build records the exact template hash")
        with zipfile.ZipFile(deck) as z:
            names = z.namelist()
            check(not any(b"TEMPLATE SAMPLE" in z.read(n) for n in names if n.endswith(".xml")),
                  "template sample slide is removed, not left as hidden output")
            check(any(n.startswith("ppt/charts/chart") for n in names), "native chart part is present")
            check(any(n.startswith("ppt/embeddings/") for n in names), "native chart embeds editable workbook data")
        check(not any(b"TEMPLATE SAMPLE" in deck.read_bytes() for _ in [0]), "generated package excludes sample-slide text")
        from pptx import Presentation
        prs = Presentation(str(deck))
        check(all(sl.has_notes_slide and sl.notes_slide.notes_text_frame.text.strip() for sl in prs.slides), "every generated slide has speaker notes")
        charts = [sh.chart for sl in prs.slides for sh in sl.shapes if sh.has_chart]
        check(len(charts) == 1 and float(charts[0].value_axis.minimum_scale) == 0.0, "column chart starts at zero baseline")
        check("Synthetic academic" not in "\n".join(s.shapes.title.text for s in prs.slides if s.shapes.title), "synthetic wording sanity check")
        check(build["history_entry"]["label"] == "v001" and Path(build["history_entry"]["snapshot_path"]).is_file(),
              "build records and snapshots version v001")
        from fg_inspect import inspect_pptx
        built_inv = inspect_pptx(deck)
        pics = [sh["picture"] for sl in built_inv["slides"] for sh in sl["shapes"] if "picture" in sh]
        check(pics and all(p["distortion"] is not None and p["distortion"] <= 0.05 for p in pics), "all generated pictures preserve native aspect ratio")
        check(built_inv["theme"]["sha256"] == inv["theme"]["sha256"], "output theme XML byte-identical to template theme")
        check(sum(len(m["layouts"]) for m in built_inv["masters"]) == sum(len(m["layouts"]) for m in inv["masters"]),
              "output keeps template master/layout inventory")

        # 5. export (optional if renderer unavailable) ---------------------------
        render_ok = False
        pr = run_cli(["render", "--pptx", deck, "--pdf", out / "presentation.pdf", "--preview-dir", out / "previews",
                      "--report", out / "export_record.json", "--font-record", out / "font_record.json",
                      "--dpi", "120"], expect=None)
        render_rec = json.loads((out / "export_record.json").read_text(encoding="utf-8")) if (out / "export_record.json").is_file() else {}
        if pr.returncode == 0 and render_rec.get("ok"):
            render_ok = True
            check(render_rec["pdf_pages"] == 9 and render_rec["preview_count"] == 9, "real PDF and nine PNG previews verified")
            check(all(p["width"] >= 1000 and p["bytes"] > 1000 for p in render_rec["previews"]), "previews have real raster dimensions")
            check(render_rec["pptx_sha256"] == sha(deck), "render record binds to exact PPTX hash")
            check((out / "previews" / "contact_sheet.png").is_file(), "contact sheet generated")
            fr = json.loads((out / "font_record.json").read_text(encoding="utf-8"))
            check(fr["pptx_sha256"] == sha(deck) and len(fr["requested_fonts_all"]) >= 1,
                  "font record binds to deck hash and lists requested/theme fonts")
            print(f"[INFO] renderer used: {render_rec.get('renderer', {}).get('backend')}; rasterizer: {render_rec.get('rasterizer', {}).get('backend')}")
        else:
            print(f"[SKIP] real Office export unavailable in this environment (exit {pr.returncode}); generation/edit/audit still tested. stderr={pr.stderr[-300:]}")
            results["render_skipped"] = True

        # 6. structural audit ---------------------------------------------------
        audit_args = ["audit", "--pptx", deck, "--template", inp / "template.pptx", "--plan", EXAMPLES / "plan.json",
                      "--case", inp / "case.json", "--out", out / "audit_report.json", "--expected-slides", "9",
                      "--expected-minutes", "6", "--evidence-audit", out / "evidence_audit.json"]
        if render_ok:
            audit_args += ["--render-record", out / "export_record.json"]
            audit_args += ["--font-record", out / "font_record.json"]
        run_cli(audit_args)
        audit = json.loads((out / "audit_report.json").read_text(encoding="utf-8"))
        check(audit["ok"] and audit["hard_defects"] == [], "structural audit passes with no hard defects")
        check(audit["checks"]["template_theme_preserved"] and audit["checks"]["template_layout_inventory_preserved"],
              "audit confirms theme and layout inventory preserved")
        check(audit["warnings"] == [], f"clean synthetic deck has no audit warnings (got {audit['warnings']})")

        # 7. PDF text extraction through pypdf --------------------------------
        if render_ok:
            from fg_case import extract_file_text
            ex = extract_file_text(out / "presentation.pdf")
            check(ex["status"] == "extracted" and ex["pages"] == 9 and "Catalyst" in ex["text"],
                  "pypdf extracts page-indexed text from the real exported PDF")

        # 8. finalize contract --------------------------------------------------
        fields = json.loads((EXAMPLES / "result_fields.example.json").read_text(encoding="utf-8"))
        fields["status"] = "complete" if render_ok else "partial"
        # Retain only artifacts that actually exist in this environment.
        fields["deliverables"] = {k: v for k, v in fields["deliverables"].items()
                                  if (out / v).exists()}
        fields_path = work / "result_fields.json"
        fields_path.write_text(json.dumps(fields, ensure_ascii=False, indent=2), encoding="utf-8")
        fin_args = ["finalize", "--case", inp / "case.json", "--fields", fields_path, "--output-dir", out,
                    "--plan", EXAMPLES / "plan.json", "--audit-report", out / "audit_report.json",
                    "--evidence-audit", out / "evidence_audit.json", "--history", out / "version_index.json",
                    "--label", "v001"]
        if render_ok:
            fin_args += ["--render-record", out / "export_record.json"]
            fin_args += ["--font-record", out / "font_record.json"]
        run_cli(fin_args)
        result = json.loads((out / "result.json").read_text(encoding="utf-8"))
        check(result["case_id"] == "SYNTH-DEMO-001" and result["status"] == fields["status"], "finalize writes exact case_id and honest allowed status")
        declared = {"case_id", "status", "deck_title", "actual_slide_count", "slides_plan", "deliverables", "uncertainty"}
        check(declared.issubset(result.keys()), "result-first output preserves every declared contract field at top level")
        check(len(result.get("slides", [])) == 9 and len(result.get("page_audit", [])) == 9 and len(result.get("template_rule_map", [])) == 9,
              "result-first output embeds 9 per-slide records, six-element audits and template rule mappings")
        check(result.get("contract_coverage", {}).get("missing") == [] and result.get("verification", {}).get("ok") is True,
              "result-first coverage/verification metadata is complete for the synthetic run")
        hist = json.loads((out / "version_index.json").read_text(encoding="utf-8"))
        check(hist.get("final_version") == "v001", "finalize marks final version in history")

        # 9. negative finalize: completion claim without render record ----------
        bad_fields = dict(fields); bad_fields["status"] = "complete"
        bad_path = work / "bad_fields.json"
        bad_path.write_text(json.dumps(bad_fields, ensure_ascii=False), encoding="utf-8")
        bad_out = root / "negative_result"
        shutil.copytree(out, bad_out, ignore=shutil.ignore_patterns("export_record.json", "result.json", "font_record.json"))
        before_bad = sha(out / "result.json")
        p_bad = run_cli(["finalize", "--case", inp / "case.json", "--fields", bad_path, "--output-dir", bad_out,
                         "--plan", EXAMPLES / "plan.json", "--audit-report", out / "audit_report.json"], expect=1)
        check("prerequisites are not met" in p_bad.stdout, "complete status without render proof is rejected")
        check(not (bad_out / "result.json").exists(), "rejected finalize writes no result in the incomplete output directory")
        check(sha(out / "result.json") == before_bad, "rejected finalize does not overwrite existing valid result")

        # 10. scoped edit (text/notes/table/chart) ------------------------------
        base_sha0 = sha(inp / "starting_deck.pptx")
        eout = root / "edit_out"
        p = run_cli(["edit", "--base", inp / "starting_deck.pptx", "--operations", EXAMPLES / "operations.json",
                     "--out", eout / "presentation.pptx", "--report", eout / "edit_report.json",
                     "--diff-out", eout / "deck_diff.json", "--history", eout / "version_index.json",
                     "--work-dir", root / "edit_work", "--label", "v001", "--input-dir", inp])
        er = json.loads((eout / "edit_report.json").read_text(encoding="utf-8"))
        dd = json.loads((eout / "deck_diff.json").read_text(encoding="utf-8"))
        check(er["ok"] and er["scope_violations"] == [], "scoped edit passes with zero scope violations")
        check(er["summary"]["modified_slides"] == 3 and er["summary"]["unchanged_slides"] == 2,
              "edit changes exactly slides 2–4 and leaves two slides untouched")
        check(sha(inp / "starting_deck.pptx") == base_sha0, "starting deck is never modified in place")
        check(any(s["slide_id"] == sinv["slides"][3]["slide_id"] and s["status"] == "modified" for s in dd["slides"]),
              "chart-part change is detected in package diff")
        prs2 = Presentation(str(eout / "presentation.pptx"))
        s2 = prs2.slides[1]
        body = next(sh for sh in s2.shapes if sh.has_text_frame and sh.shape_id == ids[sinv["slides"][1]["slide_id"]][1])
        check("rose 15% at 298 K" in body.text_frame.text and "84%" in body.text_frame.text, "replace_text changes only the targeted numeric anchor")
        first_run = body.text_frame.paragraphs[0].runs[0]
        check(first_run.font.bold is True and abs(first_run.font.size.pt - 24.0) < 0.01, "replace_text preserves bold and 24 pt run formatting")
        check("Updated synthetic note." in s2.notes_slide.notes_text_frame.text and "Old baseline note." in s2.notes_slide.notes_text_frame.text,
              "set_notes append preserves prior notes")
        tbl = next(sh.table for sh in prs2.slides[2].shapes if sh.has_table)
        check(tbl.cell(2, 1).text == "65" and tbl.cell(1, 1).text == "58", "table cell updates 64→65 only")
        chart2 = next(sh.chart for sh in prs2.slides[3].shapes if sh.has_chart)
        check([round(float(v), 3) for v in chart2.plots[0].series[0].values] == [58.0, 65.0] and chart2.chart_title.text_frame.text == "Synthetic activity comparison",
              "native chart data and title update in place")
        if render_ok:
            bdir = root / "baseline_render"
            run_cli(["render", "--pptx", inp / "starting_deck.pptx", "--pdf", bdir / "baseline.pdf",
                     "--preview-dir", bdir / "previews", "--report", bdir / "export_record.json",
                     "--dpi", "100", "--no-contact-sheet"])
            run_cli(["render", "--pptx", eout / "presentation.pptx", "--pdf", eout / "presentation.pdf",
                     "--preview-dir", eout / "previews", "--report", eout / "export_record.json",
                     "--dpi", "100", "--no-contact-sheet"])
            run_cli(["pixel-diff", "--before-dir", bdir / "previews", "--after-dir", eout / "previews",
                     "--allow", "2", "3", "4", "--before-pptx", inp / "starting_deck.pptx",
                     "--after-pptx", eout / "presentation.pptx", "--out", eout / "rendered_scope.json"])
            rscope = json.loads((eout / "rendered_scope.json").read_text(encoding="utf-8"))
            check(rscope["ok"] and rscope["summary"]["identical"] == 2 and rscope["summary"]["allowed_changed"] == 3,
                  "pixel diff: two untouched slides pixel-identical, three edited slides changed within allowed set")
            pneg = run_cli(["pixel-diff", "--before-dir", bdir / "previews", "--after-dir", eout / "previews",
                            "--allow", "2", "--before-pptx", inp / "starting_deck.pptx",
                            "--after-pptx", eout / "presentation.pptx", "--out", root / "bad_rendered_scope.json"], expect=1)
            badscope = json.loads((root / "bad_rendered_scope.json").read_text(encoding="utf-8"))
            check(not badscope["ok"] and badscope["summary"]["out_of_scope"] == 2,
                  "pixel diff refuses visibly changed slides 3–4 when only slide 2 is allowed")

        # 11. advanced edit (add/replace image, add text/slide, move/delete) ----
        aout = root / "edit_adv_out"
        run_cli(["edit", "--base", inp / "starting_deck.pptx", "--operations", EXAMPLES / "operations_advanced.json",
                 "--out", aout / "presentation.pptx", "--report", aout / "edit_report.json",
                 "--diff-out", aout / "deck_diff.json", "--work-dir", root / "edit_adv_work",
                 "--label", "v001", "--input-dir", inp])
        ar = json.loads((aout / "edit_report.json").read_text(encoding="utf-8"))
        ad = json.loads((aout / "deck_diff.json").read_text(encoding="utf-8"))
        check(ar["ok"] and ar["slide_count_before"] == 5 and ar["slide_count_after"] == 5, "advanced edit keeps final slide count 5 and passes scope")
        check(len(ar["summary"]["added_slide_ids"]) == 1 and len(ar["summary"]["removed_slide_ids"]) == 1,
              "add_slide and delete_slide are tracked")
        check(ad["slide_order_after"][1] in ar["summary"]["added_slide_ids"], "inserted slide sits at requested position 2")
        prs3 = Presentation(str(aout / "presentation.pptx"))
        moved_ids = [sh.shape_id for sh in prs3.slides[2].shapes if sh.has_chart]
        check(len(moved_ids) == 1, "native chart survives reordering")
        check(any(sh.shape_type == 13 or "PICTURE" in str(sh.shape_type) for sh in prs3.slides[2].shapes), "replacement picture exists after advanced edit")
        check("Right-side annotation" in "\n".join(sh.text_frame.text for sh in prs3.slides[2].shapes if sh.has_text_frame), "added annotation text is editable")
        if render_ok:
            p_ar = run_cli(["render", "--pptx", aout / "presentation.pptx", "--pdf", aout / "presentation.pdf",
                            "--preview-dir", aout / "previews", "--report", aout / "export_record.json", "--dpi", "100"])
            arrec = json.loads((aout / "export_record.json").read_text(encoding="utf-8"))
            check(arrec["ok"] and arrec["pdf_pages"] == 5, "advanced edited deck re-renders to valid five-page PDF")

        # 12. negative guards ---------------------------------------------------
        from fg_edit import edit_deck, snapshot_with_geom, diff_snapshots, _scope_violations, ForgeError
        neg_ops = work / "negative_ops.json"
        neg_ops.write_text(json.dumps({"operations": [{"op": "replace_text", "slide": 2, "shape_id": ids[sinv["slides"][1]["slide_id"]][1],
                                                       "old": "12%", "new": "13%"}]}), encoding="utf-8")
        raised = False
        try:
            edit_deck(inp / "starting_deck.pptx", neg_ops, root / "negative_out.pptx", input_dir=inp)
        except ForgeError as e:
            raised = "requires a nonempty 'evidence'" in str(e)
        check(raised, "numeric edit without evidence is refused")
        check(not (root / "negative_out.pptx").exists(), "refused edit writes no candidate deck")
        unauth = _scope_violations(diff_snapshots(snapshot_with_geom(inp / "starting_deck.pptx"),
                                                  snapshot_with_geom(eout / "presentation.pptx")),
                                   {"modified_slides": {}, "removed_slides": set(), "added_slides": set(), "order_change": False})
        check(len(unauth) >= 3, "scope detector flags unauthorized changes when no operations are authorized")

        # 13. no-template 16:9 fallback ----------------------------------------
        nt_plan = json.loads((EXAMPLES / "plan.json").read_text(encoding="utf-8"))
        nt_plan.pop("template", None)
        nt_path = work / "plan_no_template.json"
        nt_path.write_text(json.dumps(nt_plan, ensure_ascii=False, indent=2), encoding="utf-8")
        nt_out = root / "no_template"
        run_cli(["build", "--plan", nt_path, "--out", nt_out / "presentation.pptx", "--report", nt_out / "build_report.json",
                 "--input-dir", inp])
        nti = inspect_pptx(nt_out / "presentation.pptx")
        check(abs(nti["slide_width_in"] - 13.333) < 0.01 and abs(nti["slide_height_in"] - 7.5) < 0.01, "no-template fallback is true 16:9")
        bad_geom = []
        for sl in nti["slides"]:
            for sh in sl["shapes"]:
                if all(sh.get(k) is not None for k in ("left_in", "top_in", "width_in", "height_in")):
                    if sh["left_in"] < -0.05 or sh["top_in"] < -0.05 or sh["left_in"] + sh["width_in"] > 13.40 or sh["top_in"] + sh["height_in"] > 7.56:
                        if (sh.get("text_frame", {}).get("text") or "").strip() or "picture" in sh:
                            bad_geom.append((sl["index"], sh["name"]))
        check(not bad_geom, f"no-template content stays inside canvas (violations: {bad_geom[:3]})")
        title_ok = all(any(sh.get("placeholder_type") in ("TITLE", "CENTER_TITLE") and (sh.get("height_in") or 0) > 0.3 for sh in sl["shapes"]) for sl in nti["slides"][1:])
        check(title_ok, "no-template titles retain positive vertical geometry")

        results.update({"ok": True, "finished_at": __import__("datetime").datetime.now(__import__("datetime").timezone.utc).isoformat(),
                        "render_ok": render_ok, "workspace": str(root),
                        "slides": 9, "previews": 9 if render_ok else 0,
                        "pdf_pages": 9 if render_ok else 0,
                        "edit_scope_violations": 0,
                        "advanced_scope_violations": 0,
                        "negative_guards_passed": True,
                        "no_template_fallback": True})
        print("\nSELFTEST SUMMARY")
        print(json.dumps(results, ensure_ascii=False, indent=2))
        return 0
    except Exception as e:
        results.update({"ok": False, "error": f"{type(e).__name__}: {e}", "workspace": str(root)})
        print("\nSELFTEST FAILED")
        print(json.dumps(results, ensure_ascii=False, indent=2))
        raise
    finally:
        if not args.keep and not args.workdir:
            shutil.rmtree(root, ignore_errors=True)
        elif args.keep or args.workdir:
            print(f"[KEPT] {root}")


if __name__ == "__main__":
    try:
        sys.exit(main())
    except AssertionError as exc:
        print(f"ASSERTION FAILED: {exc}", file=sys.stderr)
        sys.exit(1)
