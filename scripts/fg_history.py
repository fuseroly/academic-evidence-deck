"""Append-only version history for candidate decks and rollback."""
from __future__ import annotations

import shutil
from pathlib import Path

from fg_common import ForgeError, atomic_write_json, read_json, sha256_file, utc_now


def _next_label(history: dict, requested: str | None) -> str:
    existing = {v.get("label") for v in history.get("versions", [])}
    if requested:
        lab = str(requested).strip()
        if lab and lab not in existing:
            return lab
        if lab:
            # Never overwrite history silently: suffix a deterministic counter.
            n = 2
            while f"{lab}-{n}" in existing:
                n += 1
            return f"{lab}-{n}"
    nums = []
    for v in history.get("versions", []):
        lab = str(v.get("label", ""))
        if lab.startswith("v") and lab[1:].isdigit():
            nums.append(int(lab[1:]))
    return f"v{(max(nums) if nums else 0) + 1:03d}"


def record_version(history_path: str | Path | None, deck_path: str | Path, *, label=None, reason="",
                   status="candidate", report_path=None, work_dir=None, extra=None) -> dict | None:
    if not history_path:
        return None
    hp = Path(history_path).resolve()
    deck = Path(deck_path).resolve()
    if not deck.is_file():
        raise ForgeError(f"cannot record missing deck: {deck}")
    if hp.exists():
        history = read_json(hp)
        if not isinstance(history, dict):
            raise ForgeError("version history must be a JSON object")
    else:
        history = {"schema_version": "deck-forge-history/v1", "created_at": utc_now(),
                   "versions": [], "last_version": None, "final_version": None}
    history.setdefault("versions", [])
    lab = _next_label(history, label)
    parent = history.get("last_version")
    if work_dir:
        snap_dir = Path(work_dir).resolve() / "versions" / lab
    else:
        snap_dir = hp.parent / (hp.stem + "_snapshots") / lab
    snap_dir.mkdir(parents=True, exist_ok=True)
    snap_file = snap_dir / deck.name
    shutil.copy2(deck, snap_file)
    entry = {
        "version": len(history["versions"]) + 1, "label": lab, "parent": parent,
        "created_at": utc_now(), "status": status, "reason": reason or "",
        "candidate_path": str(deck), "candidate_sha256": sha256_file(deck),
        "candidate_bytes": deck.stat().st_size, "snapshot_path": str(snap_file),
        "snapshot_sha256": sha256_file(snap_file),
        "report_path": str(Path(report_path).resolve()) if report_path else None,
    }
    if isinstance(extra, dict):
        for k, v in extra.items():
            if k not in entry:
                entry[k] = v
    history["versions"].append(entry)
    history["last_version"] = lab
    history["updated_at"] = utc_now()
    hp.parent.mkdir(parents=True, exist_ok=True)
    atomic_write_json(hp, history)
    return entry


def mark_final(history_path: str | Path, label: str | None = None, note: str = "") -> dict:
    hp = Path(history_path).resolve()
    history = read_json(hp)
    versions = history.get("versions", [])
    if not versions:
        raise ForgeError("version history has no versions")
    target = None
    if label:
        for v in versions:
            if v.get("label") == label:
                target = v
                break
        if target is None:
            raise ForgeError(f"version label not found: {label}")
    else:
        target = versions[-1]
    for v in versions:
        if v.get("status") == "final":
            v["status"] = "superseded"
    target["status"] = "final"
    target["finalized_at"] = utc_now()
    if note:
        target["final_note"] = note
    history["final_version"] = target["label"]
    history["updated_at"] = utc_now()
    atomic_write_json(hp, history)
    return target
