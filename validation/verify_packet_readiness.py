# -*- coding: utf-8 -*-
"""Verify author packet DOCX and readiness XLSX against §11.3 rules."""
import os, sys
from docx import Document
from openpyxl import load_workbook

MANU = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PACKET = os.path.join(MANU, "AUTHOR_ETHICS_SUBMISSION_PACKET_v2_5.docx")
XLSX = os.path.join(MANU, "SUBMISSION_READINESS_v2_5.xlsx")

BLOCKERS = ["grant number", "ethics approval or exemption reference",
            "approval number has been invented", "institutional ethics approval or exemption reference",
            "waiver number"]

doc = Document(PACKET)
parts = [p.text for p in doc.paragraphs]
for tb in doc.tables:
    for row in tb.rows:
        for c in row.cells:
            parts.append(c.text)
text = "\n".join(parts)
low = text.lower()

print("== packet paragraphs:", len(doc.paragraphs), "tables:", len(doc.tables))
for ph in BLOCKERS:
    print("blocker", ph, "->", low.count(ph))

must = [
    "Zhenglin Liu, MD1\u2020; Wuhao Zhang1\u2020; Jian Yin, MD1,2",
    "1 Department of Neurosurgery, The Second Affiliated Hospital of Dalian Medical University, Dalian, Liaoning, China",
    "2 Shenzhen Hospital of Southern Medical University, Shenzhen, Guangdong, China",
    "0009-0009-1964-8337", "liuzl02@dmu.edu.cn",
    "0009-0003-9828-2244", "zhangwh05@dmu.edu.cn",
    "jyin@dmu.edu.cn", "467 Zhongshan Road, Shahekou District, Dalian 116023",
    "The authors received no specific grant from any funding agency in the public, commercial, or not-for-profit sectors.",
]
for m in must:
    print("verbatim_ok" if m in text else "MISSING", m[:60])
print("JY orcid present:", "0009" in [p.text for p in doc.paragraphs if "Jian Yin, ORCID" in p.text][0] if any("Jian Yin, ORCID" in p.text for p in doc.paragraphs) else "no JY ORCID line (correct)")

wb = load_workbook(XLSX)
print("== sheets:", wb.sheetnames)
allx = []
for ws in wb.worksheets:
    rows = list(ws.iter_rows(values_only=True))
    print(ws.title, "rows:", len(rows) - 1, "cols:", len(rows[0]))
    for r in rows:
        allx.append(" ".join(str(v) for v in r if v is not None))
xlow = "\n".join(allx).lower()
for ph in BLOCKERS:
    print("xlsx blocker", ph, "->", xlow.count(ph))
# rows that mention grant/ethics number should not frame them as required
for ws in wb.worksheets:
    for r in ws.iter_rows(values_only=True):
        joined = " | ".join(str(v) for v in r if v is not None)
        if "grant" in joined.lower() or "ethics" in joined.lower():
            print("xlsx row:", joined[:150])
