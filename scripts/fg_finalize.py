"""Merge authored result fields into the contract-preserving skeleton and validate deliverables."""
from __future__ import annotations

import argparse
import json
import mimetypes
from pathlib import Path

from fg_common import (ForgeError, as_list, atomic_write_json, coerce_text, first_nonempty, read_json,
                       safe_rel, sha256_file, utc_now)
from fg_case import parse_output_contract, result_skeleton
from fg_history import mark_final

COMPLETE_WORDS = {"complete", "completed", "success", "succeeded", "done", "final", "ok", "finished"}
EMPTY_OK_REQUIRED = {"errors", "warnings", "issues", "missing", "missing_items", "optional_notes"}


def _deep_merge(target, source):
    if not isinstance(target, dict) or not isinstance(source, dict):
        return
    for k, v in source.items():
        if isinstance(v, dict) and isinstance(target.get(k), dict):
            _deep_merge(target[k], v)
        else:
            target[k] = v


def _describe_type(v):
    if v is None:
        return "null"
    if isinstance(v, bool):
        return "boolean"
    if isinstance(v, int):
        return "integer"
    if isinstance(v, float):
        return "number"
    if isinstance(v, str):
        return "string"
    if isinstance(v, list):
        return "array"
    if isinstance(v, dict):
        return "object"
    return type(v).__name__


def _type_check(value, desc, trail, errors):
    if not isinstance(desc, dict):
        return
    enum = desc.get("enum")
    if isinstance(enum, list) and enum and value not in enum:
        errors.append(f"{trail}: value {value!r} is not in enum {enum}")
        return
    typ = desc.get("type")
    if isinstance(typ, list):
        types = typ
    elif typ:
        types = [typ]
    else:
        types = []
    if not types:
        return
    actual = _describe_type(value)
    ok = False
    for t in types:
        if t == "object" and isinstance(value, dict): ok = True
        elif t == "array" and isinstance(value, list): ok = True
        elif t == "string" and isinstance(value, str): ok = True
        elif t == "integer" and isinstance(value, int) and not isinstance(value, bool): ok = True
        elif t == "number" and isinstance(value, (int, float)) and not isinstance(value, bool): ok = True
        elif t == "boolean" and isinstance(value, bool): ok = True
        elif t == "null" and value is None: ok = True
    if not ok:
        errors.append(f"{trail}: expected type {types}, got {actual} ({value!r:.80})")
        return
    if isinstance(value, dict) and isinstance(desc.get("properties"), dict):
        for k, sub in desc["properties"].items():
            if k in value:
                _type_check(value[k], sub, f"{trail}.{k}", errors)
        req = desc.get("required") or []
        for k in req:
            if k not in value:
                errors.append(f"{trail}: missing required nested property {k!r}")
    if isinstance(value, list) and isinstance(desc.get("items"), dict):
        for i, item in enumerate(value[:100]):
            _type_check(item, desc["items"], f"{trail}[{i}]", errors)


def _file_record(output_dir: Path, p: Path) -> dict:
    rel = safe_rel(p, output_dir)
    mime = mimetypes.guess_type(str(p))[0] or "application/octet-stream"
    return {"path": rel, "bytes": p.stat().st_size, "sha256": sha256_file(p), "media_type": mime}


def _deliverable_files(output_dir: Path) -> list[Path]:
    exts = {".pptx", ".pdf", ".png", ".json", ".md", ".txt", ".csv", ".xlsx", ".jsonl", ".svg", ".jpg", ".jpeg"}
    files = []
    for p in sorted(output_dir.rglob("*")):
        if not p.is_file():
            continue
        rel = safe_rel(p, output_dir)
        if rel == "result.json" or "__pycache__" in p.parts or rel.startswith("."):
            continue
        if p.suffix.lower() in exts:
            files.append(p)
    return files


def finalize(case_path: str | Path, fields_path: str | Path | None, output_dir: str | Path, *,
             plan_path=None, audit_report_path=None, render_record_path=None, evidence_audit_path=None,
             edit_report_path=None, history_path=None, label=None, result_out=None, allow_incomplete=False,
             font_record_path=None, rendered_scope_path=None) -> dict:
    case_p = Path(case_path).resolve()
    case = read_json(case_p)
    if not isinstance(case, dict):
        raise ForgeError("case.json must be a JSON object")
    case_id = coerce_text(first_nonempty(case.get("case_id"), case.get("caseId"), case.get("id")))
    if not case_id:
        raise ForgeError("case.json lacks a nonempty case_id")
    out_dir = Path(output_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    result_out = Path(result_out).resolve() if result_out else out_dir / "result.json"
    ci = parse_output_contract(case)
    skeleton, sk_notes = result_skeleton(case, ci)
    errors, warnings = [], list(sk_notes)
    # Start with existing result only when it is this case's skeleton/working copy.
    merged = json.loads(json.dumps(skeleton))
    if result_out.exists():
        try:
            existing = read_json(result_out)
            if isinstance(existing, dict) and existing.get("case_id") == case_id:
                _deep_merge(merged, existing)
        except Exception:
            pass
    fields = {}
    if fields_path and Path(fields_path).is_file():
        fields = read_json(fields_path)
        if not isinstance(fields, dict):
            raise ForgeError("result fields file must be a JSON object")
        if "case_id" in fields and coerce_text(fields["case_id"]) != case_id:
            raise ForgeError(f"fields case_id {fields['case_id']!r} differs from input case_id {case_id!r}")
        unknown = [k for k in fields if ci["strict"] and k not in ci["fields"] and k != "case_id"]
        if unknown:
            raise ForgeError("strict output_contract rejects undeclared field(s): " + ", ".join(unknown) +
                             "; only declared fields and case_id may be supplied")
        _deep_merge(merged, fields)
    elif fields_path:
        warnings.append(f"fields file not found: {fields_path}; using skeleton/existing values")
    # case_id is mandatory by runtime contract.
    merged["case_id"] = case_id
    if "case_id" not in ci["fields"] and ci["found"]:
        warnings.append("contract did not declare case_id explicitly; runtime-required case_id retained")

    # Load optional reports.
    plan = read_json(plan_path) if plan_path and Path(plan_path).is_file() else None
    audit = read_json(audit_report_path) if audit_report_path and Path(audit_report_path).is_file() else None
    render = read_json(render_record_path) if render_record_path and Path(render_record_path).is_file() else None
    evaudit = read_json(evidence_audit_path) if evidence_audit_path and Path(evidence_audit_path).is_file() else None
    editrep = read_json(edit_report_path) if edit_report_path and Path(edit_report_path).is_file() else None
    fontrec = read_json(font_record_path) if font_record_path and Path(font_record_path).is_file() else None
    rscope = read_json(rendered_scope_path) if rendered_scope_path and Path(rendered_scope_path).is_file() else None
    if audit_report_path and not audit:
        errors.append(f"audit report not found: {audit_report_path}")
    if render_record_path and not render:
        errors.append(f"render record not found: {render_record_path}")
    if font_record_path and not fontrec:
        errors.append(f"font record not found: {font_record_path}")
    if rendered_scope_path and not rscope:
        errors.append(f"rendered scope report not found: {rendered_scope_path}")

    # If status is absent on a non-strict schema, assign honest partial (or supplied value).
    status = merged.get("status")
    allowed_statuses = None
    sdesc = ci["fields"].get("status") if isinstance(ci["fields"], dict) else None
    if isinstance(sdesc, dict) and isinstance(sdesc.get("enum"), list):
        allowed_statuses = sdesc["enum"]
    if allowed_statuses is None and isinstance(case.get("output_contract"), dict):
        se = case["output_contract"].get("status_enum")
        if isinstance(se, list):
            allowed_statuses = se
    if status in (None, "") and not ci["strict"]:
        merged["status"] = "partial"
        status = "partial"
    if allowed_statuses and status is not None and status not in allowed_statuses:
        errors.append(f"status {status!r} not allowed by contract enum {allowed_statuses}")
    complete_claim = status is not None and str(status).lower() in COMPLETE_WORDS

    # Auto-populate neutral operational fields only when the contract allows extras.
    if not ci["strict"]:
        merged.setdefault("case_id", case_id)
        files = _deliverable_files(out_dir)
        # sources
        if not merged.get("sources"):
            auto_sources = []
            if isinstance(plan, dict) and isinstance(plan.get("sources"), list) and plan["sources"]:
                auto_sources = plan["sources"]
            if auto_sources:
                merged["sources"] = auto_sources
            else:
                # Do not invent provenance: derive only from actual plan source strings when present.
                merged["sources"] = []
        # uncertainty singular/plural
        for key in ("uncertainty", "uncertainties"):
            val = merged.get(key)
            if key in merged and val in (None, "", []):
                if isinstance(ci["fields"].get(key), dict) and ci["fields"][key].get("type") == "array":
                    merged[key] = ["Mechanical checks do not certify scientific correctness; every claim and number still requires source/page review."]
                elif key == "uncertainty" and not ci["strict"]:
                    merged[key] = ["Mechanical checks do not certify scientific correctness; every claim and number still requires source/page review."]
        if not ci["found"]:
            if not merged.get("uncertainties"):
                merged["uncertainties"] = ["Mechanical checks do not certify scientific correctness; every claim and number still requires source/page review."]
            # artifacts mapping
            auto_art = {safe_rel(p, out_dir): {"bytes": p.stat().st_size, "sha256": sha256_file(p),
                                                "media_type": mimetypes.guess_type(str(p))[0] or "application/octet-stream"}
                        for p in files}
            if not merged.get("artifacts"):
                merged["artifacts"] = auto_art
            elif isinstance(merged["artifacts"], dict):
                for k, v in auto_art.items():
                    merged["artifacts"].setdefault(k, v)
            # change records fallback
            if not merged.get("change_records"):
                records = []
                if isinstance(editrep, dict):
                    for op in editrep.get("operations", []):
                        records.append({"time": op.get("applied_at"), "operation": op.get("op"),
                                        "target": {k: op.get(k) for k in ("slide", "shape_id", "row", "col") if op.get(k) is not None},
                                        "evidence": op.get("evidence", []),
                                        "before": coerce_text(op.get("before"))[:300],
                                        "after": coerce_text(op.get("after"))[:300]})
                elif isinstance(plan, dict):
                    records.append({"time": utc_now(), "operation": "generate",
                                    "description": "Generated deck from plan using Deck Forge.",
                                    "plan_slides": len(plan.get("slides") or plan.get("pages") or [])})
                merged["change_records"] = records
        # If a declared deliverables-like field is empty, let the author supply it; only add neutral artifact map when absent.
        merged["verification"] = {
            "audit_ok": None if audit is None else bool(audit.get("ok")),
            "audit_hard_defects": [] if audit is None else audit.get("hard_defects", []),
            "audit_warnings": [] if audit is None else audit.get("warnings", []),
            "render_ok": None if render is None else bool(render.get("ok")),
            "render_pptx_sha256": None if render is None else render.get("pptx_sha256"),
            "render_previews": None if render is None else render.get("preview_count"),
            "evidence_counts": None if evaudit is None else evaudit.get("counts"),
            "font_record_ok": None if fontrec is None else bool(fontrec.get("pptx_sha256") == (render or {}).get("pptx_sha256")),
            "rendered_scope_ok": None if rscope is None else bool(rscope.get("ok")),
            "mechanical_only": True,
            "scientific_review": "Manual source-to-slide review remains required.",
        }
        merged["deliverable_files"] = [_file_record(out_dir, p) for p in files]
    # Fill missing editable artifact presence check for complete claim.
    pptx_files = sorted(out_dir.glob("*.pptx"))
    if not pptx_files:
        errors.append("no editable .pptx deliverable found in output directory")

    # Required-field presence and type validation.
    for name, desc in ci["fields"].items():
        if name not in merged:
            errors.append(f"result is missing contract field {name!r}")
            continue
        val = merged[name]
        is_required = name in ci["required_fields"] or name in ci["required"] or name == "status"
        is_empty_container = isinstance(val, (list, dict)) and len(val) == 0 and name not in EMPTY_OK_REQUIRED
        if val is None or (isinstance(val, str) and not val.strip()) or (is_empty_container and is_required):
            if is_required:
                errors.append(f"required contract field {name!r} is empty/null")
            else:
                errors.append(f"contract field {name!r} is still empty/null; fill it or use a truthful empty value")
        _type_check(val, desc, name, errors)
    for name in ci["required_fields"]:
        if name not in merged:
            errors.append(f"missing required contract field listed by name: {name!r}")
    # status consistency for non-strict too
    if "status" in merged and merged.get("status") is None:
        errors.append("status is null; choose an honest allowed status")

    # Verify file references inside result fields where they are obviously output-relative paths.
    def walk_strings(obj, trail=""):
        if isinstance(obj, dict):
            for k, v in obj.items():
                yield from walk_strings(v, f"{trail}.{k}" if trail else str(k))
        elif isinstance(obj, list):
            for i, v in enumerate(obj):
                yield from walk_strings(v, f"{trail}[{i}]")
        elif isinstance(obj, str):
            yield trail, obj

    known_ext = (".pptx", ".pdf", ".png", ".json", ".md", ".csv", ".xlsx", ".svg", ".jpg", ".jpeg", ".txt")
    missing_refs = []
    for trail, val in walk_strings(merged):
        s = val.strip()
        if not s or "\n" in s or len(s) > 260 or not s.lower().endswith(known_ext):
            continue
        if s.startswith("http://") or s.startswith("https://") or s.startswith("/"):
            continue
        cand = out_dir / s
        if not cand.exists():
            # Only flag inside artifact/deliverable-like fields, to avoid treating prose as a path.
            low = trail.lower()
            if any(w in low for w in ("artifact", "deliverable", "file", "path", "preview", "deck", "pdf", "pptx", "result")):
                missing_refs.append({"field": trail, "path": s})
    if missing_refs:
        for m in missing_refs[:20]:
            errors.append(f"result references missing output-relative file: {m['path']} (field {m['field']})")

    # Complete-claim gate.
    blockers = []
    if complete_claim:
        if audit is None:
            blockers.append("no audit report supplied")
        elif not audit.get("ok"):
            blockers.append("audit report is not ok")
        if render is None or not render.get("ok"):
            blockers.append("render record missing or not ok")
        if audit and render and audit.get("deck_sha256") != render.get("pptx_sha256"):
            blockers.append("audit and render refer to different deck hashes")
        if audit and pptx_files and audit.get("deck_sha256") != sha256_file(pptx_files[0]):
            blockers.append("audit report is stale versus current editable deck")
        if render and pptx_files and render.get("pptx_sha256") != sha256_file(pptx_files[0]):
            blockers.append("render record is stale versus current editable deck")
        if not pptx_files:
            blockers.append("no editable PPTX present")
        if evaudit is not None:
            c = evaudit.get("counts", {})
            if c.get("unverified", 0) or c.get("missing", 0):
                blockers.append(f"evidence audit has {c.get('unverified', 0)} unverified and {c.get('missing', 0)} missing entries")
        if fontrec is not None and pptx_files and fontrec.get("pptx_sha256") != sha256_file(pptx_files[0]):
            blockers.append("font record is stale versus current editable deck")
        if rscope is not None:
            if not rscope.get("ok"):
                blockers.append("rendered pixel scope report is not ok")
            if rscope.get("after_pptx_sha256") not in (None, sha256_file(pptx_files[0]) if pptx_files else None):
                blockers.append("rendered pixel scope report is stale versus current editable deck")
        if audit and audit.get("manual_review_required"):
            warnings.append("complete claim still depends on documented manual visual/scientific review")
        if blockers:
            errors.append("status claims completion but prerequisites are not met: " + "; ".join(blockers))

    # History finalization only when contract validation passes.
    final_entry = None
    if history_path and Path(history_path).is_file() and not errors:
        try:
            final_entry = mark_final(history_path, label=label, note=f"Finalized result status={status}")
            if not ci["strict"]:
                merged.setdefault("version", {"final_label": final_entry.get("label"),
                                              "final_sha256": final_entry.get("candidate_sha256"),
                                              "history_path": str(Path(history_path).resolve())})
        except Exception as e:
            errors.append("could not mark final version: " + str(e))
    if errors:
        summary = {"ok": False, "status": status, "case_id": case_id, "errors": errors,
                   "warnings": warnings, "result_path": str(result_out), "written": False}
        if allow_incomplete:
            # Still write an honest partial copy for debugging, never as final.
            _deep_merge(merged, {"_draft_validation_errors": errors})
            atomic_write_json(result_out, merged)
            summary["written"] = True
        return summary
    atomic_write_json(result_out, merged)
    return {"ok": True, "status": status, "case_id": case_id, "errors": [], "warnings": warnings,
            "result_path": str(result_out), "written": True, "contract_fields": list(ci["fields"].keys()),
            "missing_required": [], "deliverable_count": len(_deliverable_files(out_dir)),
            "history_final": final_entry}


def cmd_finalize(args) -> int:
    summary = finalize(args.case, args.fields, args.output_dir, plan_path=args.plan,
                       audit_report_path=args.audit_report, render_record_path=args.render_record,
                       evidence_audit_path=args.evidence_audit, edit_report_path=args.edit_report,
                       history_path=args.history, label=args.label, result_out=args.result_out,
                       allow_incomplete=args.allow_incomplete, font_record_path=args.font_record,
                       rendered_scope_path=args.rendered_scope)
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if summary.get("ok") else 1


def add_finalize_parser(sub):
    p = sub.add_parser("finalize", help="merge result fields, validate contract and mark final version")
    p.add_argument("--case", required=True)
    p.add_argument("--fields", default=None, help="authored result fields JSON (e.g. /app/work/result_fields.json)")
    p.add_argument("--output-dir", default="/app/output")
    p.add_argument("--plan", default=None)
    p.add_argument("--audit-report", default=None)
    p.add_argument("--render-record", default=None)
    p.add_argument("--evidence-audit", default=None)
    p.add_argument("--edit-report", default=None)
    p.add_argument("--font-record", default=None)
    p.add_argument("--rendered-scope", default=None)
    p.add_argument("--history", default=None)
    p.add_argument("--label", default=None)
    p.add_argument("--result-out", default=None)
    p.add_argument("--allow-incomplete", action="store_true", help="write annotated draft even if validation fails (not for submission)")
    p.set_defaults(func=cmd_finalize)
    return p
