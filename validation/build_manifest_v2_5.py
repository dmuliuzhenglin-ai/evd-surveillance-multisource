# -*- coding: utf-8 -*-
"""Build the v2.5 deliverable manifest: SHA-256, size, structural counts, §11.3 blocker scan."""
import os, re, json, hashlib, zipfile
from pathlib import Path
from docx import Document
from openpyxl import load_workbook

HERE = Path(os.path.dirname(os.path.abspath(__file__)))
MANU = HERE.parent

DOCX = [
    "EVD_surveillance_ARIC_manuscript_v2_5_closeout_20261225.docx",
    "Supplementary_Materials_ARIC_v2_5_closeout_20261225.docx",
    "Cover_Letter_ARIC_v2_5_closeout_20261225.docx",
    "AUTHOR_ETHICS_SUBMISSION_PACKET_v2_5.docx",
]
XLSX = ["SUBMISSION_READINESS_v2_5.xlsx"]
DICT_FILES = ["variable_dictionary_v2_5.csv", "variable_dictionary_v2_5.xlsx"]
FIG_DIR = MANU / "Figures"
FIG_FILES = sorted(p.name for p in FIG_DIR.iterdir() if p.is_file())

BLOCKERS = ["grant number", "ethics approval or exemption reference",
            "approval number has been invented", "institutional ethics approval or exemption reference",
            "waiver number"]

FUNDING_EXACT = ("The authors received no specific grant from any funding agency "
                 "in the public, commercial, or not-for-profit sectors.")
ETHICS_FRAGMENT = ("under the authors' understanding of applicable local requirements, did not "
                   "require separate institutional ethics approval or informed consent")


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def docx_text(path):
    doc = Document(str(path))
    parts = [p.text for p in doc.paragraphs]
    for tb in doc.tables:
        for row in tb.rows:
            for c in row.cells:
                parts.append(c.text)
    with zipfile.ZipFile(path) as z:
        images = [n for n in z.namelist() if n.startswith("word/media/")]
    return "\n".join(parts), len(doc.paragraphs), len(doc.tables), len(images)


manifest = {"docx": {}, "xlsx": {}, "dict": {}, "figures": {}, "blocker_findings": {}, "facts": {}}

for fname in DICT_FILES:
    p = MANU / fname
    manifest["dict"][fname] = {"sha256": sha256(p), "size_bytes": p.stat().st_size}

for fname in FIG_FILES:
    p = FIG_DIR / fname
    manifest["figures"][fname] = {"sha256": sha256(p), "size_bytes": p.stat().st_size}

for fname in DOCX:
    p = MANU / fname
    text, npar, ntbl, nimg = docx_text(p)
    low = text.lower()
    hits = {ph: low.count(ph) for ph in BLOCKERS if ph in low}
    manifest["docx"][fname] = {
        "sha256": sha256(p),
        "size_bytes": p.stat().st_size,
        "paragraphs": npar,
        "tables": ntbl,
        "images": nimg,
        "blocker_hits": hits,
    }
    manifest["blocker_findings"][fname] = hits

for fname in XLSX:
    p = MANU / fname
    wb = load_workbook(p)
    sheets = {ws.title: ws.max_row - 1 for ws in wb.worksheets}
    allx = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            allx.append(" ".join(str(v) for v in row if v is not None))
    xlow = "\n".join(allx).lower()
    hits = {ph: xlow.count(ph) for ph in BLOCKERS if ph in xlow}
    manifest["xlsx"][fname] = {
        "sha256": sha256(p),
        "size_bytes": p.stat().st_size,
        "sheets": sheets,
        "blocker_hits": hits,
    }
    manifest["blocker_findings"][fname] = hits

main = MANU / DOCX[0]
mtext, _, _, _ = docx_text(main)
manifest["facts"]["funding_exact_present"] = FUNDING_EXACT in mtext
manifest["facts"]["ethics_fragment_present"] = ETHICS_FRAGMENT in mtext
manifest["facts"]["blocker_clean"] = all(
    not any(v.values()) for v in manifest["blocker_findings"].values())

out = HERE / "manifest_v2_5.json"
with open(out, "w", encoding="utf-8") as f:
    json.dump(manifest, f, ensure_ascii=False, indent=2)
print(json.dumps(manifest, ensure_ascii=False, indent=2))
