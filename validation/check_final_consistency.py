# -*- coding: utf-8 -*-
"""Final consistency checks for v2.5 deliverables: old title remnants, blocker phrases, facts."""
import os, json, zipfile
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
OLD_TITLE = "EVD and Broader Neurosurgical"
BLOCKERS = ["grant number", "ethics approval or exemption reference",
            "approval number has been invented", "institutional ethics approval or exemption reference",
            "waiver number"]

def docx_text(path):
    doc = Document(str(path))
    parts = [p.text for p in doc.paragraphs]
    for tb in doc.tables:
        for row in tb.rows:
            for c in row.cells:
                parts.append(c.text)
    return "\n".join(parts)

report = {"old_title_hits": {}, "blocker_hits": {}}
for fname in DOCX:
    t = docx_text(MANU / fname).lower()
    report["old_title_hits"][fname] = t.count(OLD_TITLE.lower())
    report["blocker_hits"][fname] = {ph: t.count(ph) for ph in BLOCKERS if ph in t}

for fname in XLSX:
    wb = load_workbook(MANU / fname)
    parts = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            parts.append(" ".join(str(v) for v in row if v is not None))
    t = "\n".join(parts).lower()
    report["old_title_hits"][fname] = t.count(OLD_TITLE.lower())
    report["blocker_hits"][fname] = {ph: t.count(ph) for ph in BLOCKERS if ph in t}

report["clean"] = (
    all(v == 0 for v in report["old_title_hits"].values())
    and all(not any(v.values()) for v in report["blocker_hits"].values())
)
out = HERE / "final_consistency_v2_5.json"
out.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
print(json.dumps(report, ensure_ascii=False, indent=2))
