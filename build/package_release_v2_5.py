# -*- coding: utf-8 -*-
"""Assemble the public v2.5 release ZIP with an explicit allow/deny boundary.

Included: code (build/validation/source_audit scripts), aggregate CSV/JSON,
public MD reports, the dictionary CSV/XLSX, figure binaries and documentation.
Excluded: private manual review, private intermediates, patient/encounter
detail, notes/evidence dumps, credentials, frozen v2.4 baseline, scratch,
old archives and preview binaries.
"""
import hashlib
import json
import os
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
MANU = ROOT / "manuscript"
OUT_ZIP = ROOT / "ARIC_v2_5_closeout_release_20261225.zip"
MANIFEST = ROOT / "release_manifest_v2_5.json"

DENY_DIRS = {
    "private_manual_review",
    "source_v2_4",
    "_render_scratch",
    "source_audit/logs",
}
DENY_SUFFIX = {".zip", ".log", ".pyc", ".tmp", ".bak"}
DENY_FILES = {"V2_5_CLOSEOUT_SPEC.md"}


def sha256(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def classify(rel: Path):
    """Return (include: bool, reason: str). rel uses '/' separators."""
    parts = rel.parts
    if rel.name in DENY_FILES:
        return False, "spec/internal organizer document"
    if rel.suffix.lower() in DENY_SUFFIX:
        return False, f"excluded suffix {rel.suffix}"
    if "__pycache__" in parts:
        return False, "python cache"

    # Deny directories (prefix match)
    for d in DENY_DIRS:
        if rel.as_posix().startswith(d + "/") or rel.as_posix() == d:
            return False, f"private/forbidden directory: {d}"

    top = parts[0] if parts else ""

    # Root public reports
    if rel.as_posix() in {
        "SOURCE_DATA_AUDIT_v2_5.md",
        "CHANGELOG_v2_5.md",
        "FINAL_HUMAN_ACTIONS_v2_5.md",
    }:
        return True, "public closeout report"

    # Journal decision workline (public aggregate MD/XLSX/JSON)
    if top == "journal_decision":
        if rel.suffix.lower() in {".md", ".xlsx", ".json"}:
            return True, "journal decision public aggregate"
        return False, "non-aggregate journal file"

    # source_audit public reports, gate outputs, scripts; logs already denied
    if top == "source_audit":
        if rel.suffix.lower() == ".py":
            return True, "audit script (code)"
        if "los_model_gate" in parts:
            if rel.suffix.lower() in {".md", ".json", ".csv"}:
                return True, "model-gate aggregate/report"
            return False, "non-public audit artifact"
        if rel.name == "eicu_source_audit_summary_v2_5.json":
            return True, "eICU public aggregate summary"
        if rel.suffix.lower() == ".md":
            return True, "public audit report"
        return False, "audit artifact outside public boundary"

    # manuscript subtree
    if top == "manuscript":
        sub = parts[1] if len(parts) > 1 else ""
        if sub == "build":
            return rel.suffix.lower() == ".py", "build script"
        if sub in {"data", "jinhua_tables", "v2_tables"}:
            return rel.suffix.lower() in {".csv", ".json", ".md"}, "aggregate/backing table"
        if sub == "Figures":
            return rel.suffix.lower() in {".png", ".pdf"}, "figure binary"
        if sub == "validation":
            if rel.suffix.lower() == ".py":
                return True, "validation script"
            if rel.suffix.lower() == ".json":
                return True, "machine-readable validation report"
            return False, "raw extracted text/evidence dump"
        # manuscript root deliverables
        if len(parts) == 2:
            if rel.suffix.lower() in {".docx", ".xlsx", ".csv", ".md"}:
                return True, "manuscript deliverable"
            return False, "non-deliverable manuscript file"
        return False, "manuscript path outside release boundary"

    return False, "outside release boundary"


included, excluded = [], []
for p in ROOT.rglob("*"):
    if not p.is_file():
        continue
    rel = p.relative_to(ROOT)
    if rel == Path(OUT_ZIP.name) or rel == Path(MANIFEST.name):
        continue
    inc, reason = classify(rel)
    rec = {"path": rel.as_posix(), "size_bytes": p.stat().st_size, "reason": reason}
    if inc:
        rec["sha256"] = sha256(p)
        included.append(rec)
    else:
        excluded.append(rec)

included.sort(key=lambda r: r["path"])
excluded.sort(key=lambda r: r["path"])

if OUT_ZIP.exists():
    OUT_ZIP.unlink()
with zipfile.ZipFile(OUT_ZIP, "w", zipfile.ZIP_DEFLATED) as z:
    for rec in included:
        z.write(ROOT / rec["path"], arcname=rec["path"])

# Integrity check
with zipfile.ZipFile(OUT_ZIP) as z:
    bad = z.testzip()
    names = z.namelist()
    crc_ok = bad is None

manifest = {
    "release_zip": OUT_ZIP.name,
    "entry_count": len(names),
    "testzip_crc_ok": crc_ok,
    "testzip_bad_entry": bad,
    "included_count": len(included),
    "excluded_count": len(excluded),
    "included": included,
    "excluded": excluded,
}
manifest["zip_size_bytes"] = OUT_ZIP.stat().st_size
manifest["zip_sha256"] = sha256(OUT_ZIP)
with open(MANIFEST, "w", encoding="utf-8") as f:
    json.dump(manifest, f, ensure_ascii=False, indent=2)

print(json.dumps({
    "zip": OUT_ZIP.name,
    "size_bytes": OUT_ZIP.stat().st_size,
    "entries": len(names),
    "testzip_crc_ok": crc_ok,
    "included": len(included),
    "excluded": len(excluded),
}, ensure_ascii=False, indent=2))
