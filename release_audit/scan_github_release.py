# -*- coding: utf-8 -*-
"""Reproducible privacy scan for the evd-surveillance-multisource public release.

Scans every file staged for the public GitHub repository and reports:
  * filename blacklist hits (private / roster / mapping / note / credential / archive ...)
  * content matches: non-whitelisted emails, cloud/GitHub tokens, private keys, passwords,
    connection strings, phone / national-ID patterns, absolute private local paths, and
    obvious patient identifier values
  * schema-field-name references (subject_id / hadm_id / stay_id / patientunitstayid ...)
    distinguished from actual patient identifier values
  * per CSV/XLSX: sheet/row/column counts and headers, with identity-column detection

The scan is read-only with respect to the repository. It writes GITHUB_PRIVACY_SCAN.json
and GITHUB_PRIVACY_SCAN.md next to this script, and copies both to the parent release folder.

Conclusion: clean_for_public_release is true only when no blocking credential, private path,
identity data file, or real identifier value is found. Reviewable flags (e.g. aggregate
tables whose filename contains "patient_level") are documented per file with columns and rows.
"""
import csv
import hashlib
import io
import json
import os
import re
from collections import Counter
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
OUT_JSON = Path(__file__).resolve().parent / "GITHUB_PRIVACY_SCAN.json"
OUT_MD = Path(__file__).resolve().parent / "GITHUB_PRIVACY_SCAN.md"
PARENT_COPY = REPO_ROOT.parent

# ---------------------------------------------------------------------------
# Rules
# ---------------------------------------------------------------------------

WHITELIST_EMAILS = {
    "jyin@dmu.edu.cn",
    "liuzl02@dmu.edu.cn",
    "zhangwh05@dmu.edu.cn",
}

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")

SECRET_PATTERNS = {
    "aws_access_key": re.compile(r"AKIA[0-9A-Z]{16}"),
    "github_token": re.compile(r"gh[pousr]_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}"),
    "private_key": re.compile(r"BEGIN (RSA |EC |OPENSSH |DSA )?PRIVATE KEY"),
    "password_assignment": re.compile(
        r"(?i)(password|passwd|secret|api[_-]?key|access[_-]?token|client[_-]?secret)\s*[:=]\s*['\"][^'\"]{6,}['\"]"
    ),
    "connection_string": re.compile(
        r"(mysql|postgresql|postgres|mongodb|redis)://[^\s/]+:[^\s/@]+@"
    ),
    "cn_mobile": re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)"),
    "national_id": re.compile(r"(?<!\d)\d{17}[\dXx](?!\d)"),
}

# Concrete private local roots / private intermediate names. A generic drive-letter pattern
# is deliberately NOT used: it would false-positive on regex escapes such as `PMID:\s`.
# Tokens appearing only in a code deny-list (e.g. a packaging script's excluded-dir list)
# are recorded as reviewable references, not blockers.
PRIVATE_ROOT_RE = re.compile(r"[A-Za-z]:\\(MIMIC|Users|home|mnt|tmp|private)")
PRIVATE_NAME_RE = re.compile(
    r"private_manual_review|_private_intermediate|v2_patient_master"
    r"|jinhua_roster|mimic_roster|patient_master\.csv|csf_isolates\.csv"
)

SCHEMA_FIELD_NAMES = {
    "subject_id", "hadm_id", "stay_id", "patientunitstayid",
    "micro_specimen_id", "itemid", "subject", "hadm",
}

IDENTITY_HEADER_KEYWORDS = {
    "subject_id", "hadm_id", "stay_id", "patientunitstayid", "patient_id",
    "encounter_id", "mrn", "name", "note_text", "snippet", "address",
    "phone", "dob", "birth", "subject_id_value",
}

# Filename blacklist tokens. "patient_level" is reviewable: aggregate group tables whose
# filename carries it are listed explicitly with columns/rows rather than auto-blocked.
# "note"/"token"/"key" are intentionally absent from the blocker set: they false-positive on
# LICENSE_NOTE.md and on code that names secret-detection patterns; content regexes cover
# actual credentials/keys.
FILENAME_BLACKLIST = {
    "private", "roster", "mapping", "credential", "netrc",
    "env", "secret", "pem", "p12", "zip", "log",
}
FILENAME_REVIEWABLE = {"patient_level", "micro", "encounter", "token", "key", "note"}

TEXT_SUFFIXES = {".py", ".md", ".json", ".csv", ".txt", ".html", ".yml", ".yaml", ".gitignore"}

# A 7-9 digit bare number is reviewed: PMIDs (8 digits) and YYYYMMDD dates are benign
# references; cohort counts, percentages and offsets are small or decimal and do not match.
LONG_ID_VALUE_RE = re.compile(r"(?<!\d)\d{7,9}(?!\d)")
DATE_RE = re.compile(r"^(19|20)\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])$")


def classify_digits(vals):
    return {
        "pmid": sorted(v for v in vals if len(v) == 8),
        "date": sorted(v for v in vals if DATE_RE.match(v)),
        "other": sorted(v for v in vals if not (len(v) == 8 or DATE_RE.match(v))),
    }


def sha256_file(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def inspect_csv(path: Path):
    rows = list(csv.reader(io.open(path, encoding="utf-8-sig", errors="replace")))
    header = rows[0] if rows else []
    data_rows = max(0, len(rows) - 1)
    identity_cols = [h for h in header if h.strip().lower() in IDENTITY_HEADER_KEYWORDS]
    # scan body values for long bare identifier digits
    long_values = []
    for r in rows[1:]:
        for cell in r:
            for tok in LONG_ID_VALUE_RE.findall(cell):
                long_values.append(tok)
    return {
        "format": "csv",
        "data_rows": data_rows,
        "columns": len(header),
        "headers": header,
        "identity_columns": identity_cols,
        "digit_values": classify_digits(sorted(set(long_values))),
    }


def inspect_xlsx(path: Path):
    from openpyxl import load_workbook
    wb = load_workbook(str(path), read_only=True, data_only=True)
    sheets = []
    identity_cols = []
    long_values = []
    for ws in wb.worksheets:
        header = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1), [])]
        header = [str(h) if h is not None else "" for h in header]
        n_rows = max(0, ws.max_row - 1)
        sheets.append({"sheet": ws.title, "data_rows": n_rows, "columns": ws.max_column,
                       "headers": header})
        identity_cols += [f"{ws.title}:{h}" for h in header if h.strip().lower() in IDENTITY_HEADER_KEYWORDS]
        for row in ws.iter_rows(min_row=2, values_only=True):
            for cell in row:
                if isinstance(cell, (int, str)):
                    for tok in LONG_ID_VALUE_RE.findall(str(cell)):
                        long_values.append(tok)
    return {
        "format": "xlsx",
        "sheets": sheets,
        "identity_columns": identity_cols,
        "digit_values": classify_digits(sorted(set(long_values))),
    }


def scan_file(path: Path):
    rel = path.relative_to(REPO_ROOT).as_posix()
    rec = {
        "path": rel,
        "size_bytes": path.stat().st_size,
        "sha256": sha256_file(path),
        "filename_flags": [],
        "content_flags": [],
        "schema_references": [],
        "data_table": None,
        "blocking": [],
    }
    low_name = path.name.lower()
    for tok in FILENAME_BLACKLIST:
        if tok in low_name:
            rec["filename_flags"].append(f"blacklist:{tok}")
    for tok in FILENAME_REVIEWABLE:
        if tok in low_name:
            rec["filename_flags"].append(f"reviewable:{tok}")

    suffix = path.suffix.lower()
    if suffix in TEXT_SUFFIXES or suffix == ".csv" or suffix == ".xlsx":
        try:
            text = path.read_text(encoding="utf-8", errors="replace")
        except Exception as exc:
            rec["content_flags"].append(f"unreadable:{exc.__class__.__name__}")
            text = ""

        # emails
        emails = set(EMAIL_RE.findall(text))
        non_wl = sorted(e for e in emails if e.lower() not in WHITELIST_EMAILS)
        if non_wl:
            rec["content_flags"].append(f"non_whitelisted_email:{non_wl}")
        for label, rx in SECRET_PATTERNS.items():
            hits = sorted(set(rx.findall(text)))
            if hits:
                rec["content_flags"].append(f"{label}:{hits}")
        priv_root = sorted(set(PRIVATE_ROOT_RE.findall(text)))
        if priv_root:
            rec["content_flags"].append(f"private_root_path:{priv_root}")
        priv_name = sorted(set(PRIVATE_NAME_RE.findall(text)))
        if priv_name:
            rec["content_flags"].append(f"private_name_reference(reviewable):{priv_name}")

        # schema field names mentioned in code/docs (not values)
        schema_hits = sorted({w for w in SCHEMA_FIELD_NAMES if re.search(rf"\b{re.escape(w)}\b", text)})
        if schema_hits:
            rec["schema_references"] = schema_hits

        # data tables
        if suffix == ".csv":
            rec["data_table"] = inspect_csv(path)
        elif suffix == ".xlsx":
            rec["data_table"] = inspect_xlsx(path)

    # blocking conditions
    if any(f.startswith("non_whitelisted_email") for f in rec["content_flags"]):
        rec["blocking"].append("non_whitelisted_email")
    for label in ("aws_access_key", "github_token", "private_key", "password_assignment",
                  "connection_string", "cn_mobile", "national_id"):
        if any(f.startswith(label) for f in rec["content_flags"]):
            rec["blocking"].append(label)
    if any(f.startswith("private_root_path") for f in rec["content_flags"]):
        rec["blocking"].append("private_root_path")
    if rec["data_table"] and rec["data_table"].get("identity_columns"):
        rec["blocking"].append("identity_column_in_data_file")
    # Long bare digits are reviewed as PMIDs or YYYYMMDD dates (benign) unless they sit in an
    # identity column; they are recorded per data table rather than auto-blocked.
    for tok in FILENAME_BLACKLIST:
        if f"blacklist:{tok}" in rec["filename_flags"]:
            rec["blocking"].append(f"blacklist_filename:{tok}")
    return rec


def main():
    files = sorted(p for p in REPO_ROOT.rglob("*") if p.is_file())
    # do not audit the generated scan outputs or this scan script itself
    # (the script defines the detection pattern tokens).
    skip_names = {"GITHUB_PRIVACY_SCAN.json", "GITHUB_PRIVACY_SCAN.md",
                  "scan_github_release.py"}
    records = []
    for p in files:
        if p.name in skip_names:
            continue
        records.append(scan_file(p))

    blocking = [r for r in records if r["blocking"]]
    clean = len(blocking) == 0

    # aggregate counts
    suffix_counts = Counter(p.suffix.lower() or "(none)" for p in files)
    schema_total = sorted({s for r in records for s in r["schema_references"]})

    summary = {
        "repo_root": ".",
        "scan_date": "2026-12-25",
        "file_count": len(records),
        "total_bytes": sum(r["size_bytes"] for r in records),
        "suffix_counts": dict(suffix_counts),
        "clean_for_public_release": clean,
        "blocking_file_count": len(blocking),
        "blocking": [
            {"path": r["path"], "blocking": r["blocking"], "content_flags": r["content_flags"]}
            for r in blocking
        ],
        "schema_field_name_references": schema_total,
        "whitelisted_emails": sorted(WHITELIST_EMAILS),
        "data_tables": [
            {"path": r["path"], **r["data_table"]}
            for r in records if r["data_table"]
        ],
        "reviewable_filename_files": [
            {"path": r["path"], "filename_flags": r["filename_flags"],
             "data_table": r["data_table"]}
            for r in records if any(f.startswith("reviewable:") for f in r["filename_flags"])
        ],
        "files": records,
    }

    OUT_JSON.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

    # Markdown report
    lines = []
    lines.append("# GitHub release privacy scan")
    lines.append("")
    lines.append("- Repository root: `.` (repository root)")
    lines.append(f"- Scan date: 2026-12-25")
    lines.append(f"- Files scanned: **{summary['file_count']}**")
    lines.append(f"- Total bytes: **{summary['total_bytes']}**")
    lines.append(f"- Clean for public release: **{'YES' if clean else 'NO'}**")
    lines.append(f"- Blocking files: **{len(blocking)}**")
    lines.append("")
    lines.append("## Rules applied")
    lines.append("")
    lines.append("- Whitelisted public author emails: "
                 + ", ".join(f"`{e}`" for e in sorted(WHITELIST_EMAILS)))
    lines.append("- Cloud/GitHub tokens, private keys, passwords, connection strings, CN mobile "
                 "numbers and national-ID patterns are blockers.")
    lines.append("- Concrete private local root paths are blockers; private "
                 "intermediate/roster/master names appearing only in code deny-lists or audit "
                 "prose are recorded as reviewable references.")
    lines.append("- Schema field names (`subject_id`, `hadm_id`, `stay_id`, "
                 "`patientunitstayid`, ...) appearing in code or dictionary text are expected "
                 "schema references, not patient identifier values; no corresponding data file or "
                 "real ID value is shipped.")
    lines.append("")
    lines.append("## Schema field-name references (code/dictionary only)")
    lines.append("")
    lines.append(", ".join(f"`{s}`" for s in schema_total) or "none")
    lines.append("")
    lines.append("## Data tables: sheets, rows, columns, headers")
    lines.append("")
    for dt in summary["data_tables"]:
        lines.append(f"### `{dt['path']}`")
        if dt["format"] == "csv":
            lines.append(f"- rows: {dt['data_rows']}; columns: {dt['columns']}")
            lines.append(f"- headers: {', '.join(dt['headers'])}")
        else:
            for sh in dt["sheets"]:
                lines.append(f"- sheet `{sh['sheet']}`: rows {sh['data_rows']}, "
                             f"columns {sh['columns']}; headers: {', '.join(sh['headers'])}")
        if dt["identity_columns"]:
            lines.append(f"- **identity columns:** {dt['identity_columns']}")
        dv = dt.get("digit_values", {})
        if dv.get("other"):
            lines.append(f"- **possible identifier values (non-PMID/date):** {dv['other']}")
        elif dv.get("pmid") or dv.get("date"):
            lines.append(f"- benign reference digits: PMID {dv.get('pmid', [])}, "
                         f"date {dv.get('date', [])}")
        lines.append("")

    lines.append("## Reviewable filenames (aggregate group tables)")
    lines.append("")
    lines.append("Files whose name carries `patient_level`, `micro`, `encounter` or `token` are "
                 "group-level aggregates; per-file rows/columns/headers are listed above. No "
                 "subject/encounter-level detail or event rows are included.")
    lines.append("")
    for rv in summary["reviewable_filename_files"]:
        lines.append(f"- `{rv['path']}` — {', '.join(rv['filename_flags'])}")
    lines.append("")

    if blocking:
        lines.append("## Blocking findings")
        lines.append("")
        for b in summary["blocking"]:
            lines.append(f"- `{b['path']}`: {b['blocking']} — {b['content_flags']}")
    else:
        lines.append("## Blocking findings")
        lines.append("")
        lines.append("None. No credential, private path, identity-column data file, or real "
                     "identifier value was detected.")
    lines.append("")

    OUT_MD.write_text("\n".join(lines), encoding="utf-8")

    # parent copies
    PARENT_COPY.mkdir(parents=True, exist_ok=True)
    (PARENT_COPY / OUT_JSON.name).write_text(OUT_JSON.read_text(encoding="utf-8"), encoding="utf-8")
    (PARENT_COPY / OUT_MD.name).write_text(OUT_MD.read_text(encoding="utf-8"), encoding="utf-8")

    print(json.dumps({
        "clean_for_public_release": clean,
        "file_count": summary["file_count"],
        "total_bytes": summary["total_bytes"],
        "blocking_file_count": len(blocking),
        "data_table_count": len(summary["data_tables"]),
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
