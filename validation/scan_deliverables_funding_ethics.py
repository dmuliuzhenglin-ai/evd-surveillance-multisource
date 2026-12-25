# -*- coding: utf-8 -*-
"""Word-only funding/ethics identifier scan over the v2.5 deliverable DOCX (SPEC §11.1).

Extracts paragraphs, table cells, headers/footers and text-box content and scans for
concrete grant identifiers, named funding bodies, ethics committees, approval/exemption
numbers or consent-waiver identifiers. The finalized Funding sentence and §11.2 ethics
draft are declared known-good and are not flagged.
"""
import os, re, json, zipfile
from pathlib import Path
from docx import Document

HERE = os.path.dirname(os.path.abspath(__file__))
MANU = os.path.dirname(HERE)

DOCX = {
    "main": "EVD_surveillance_ARIC_manuscript_v2_5_closeout_20261225.docx",
    "supplement": "Supplementary_Materials_ARIC_v2_5_closeout_20261225.docx",
    "cover": "Cover_Letter_ARIC_v2_5_closeout_20261225.docx",
    "packet": "AUTHOR_ETHICS_SUBMISSION_PACKET_v2_5.docx",
}

KNOWN_GOOD = [
    "The authors received no specific grant from any funding agency "
    "in the public, commercial, or not-for-profit sectors.",
    "no specific grant from any funding agency",
    "did not require separate institutional ethics approval or informed consent",
    "no approval or exemption number is required",
    "no grant identifier",
    "exemption identifier",
]

IDENTIFIER_PATTERNS = [
    r"NSFC|National Natural Science Foundation|81[0-9]{8}",
    r"grant\s*(?:no|number|id|code|号)\s*[:#]?\s*[A-Z0-9-]{3,}",
    r"ethics\s*committee|IRB\s*[Nn]o\.?\s*[A-Z0-9-]{3,}|批准号\s*[A-Z0-9-]{3,}|豁免编号\s*[A-Z0-9-]{3,}",
]

EXCLUDE_FRAGMENTS = ["009600Z", "009630Z", "009640Z", "0221", "022"]


def _iter_paragraphs(doc):
    for p in doc.paragraphs:
        yield p.text
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    yield p.text
    for sec in doc.sections:
        for hf in (sec.header, sec.footer):
            for p in hf.paragraphs:
                yield p.text


def textbox_texts(path):
    out = []
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not name.startswith("word/") or not name.endswith(".xml"):
                continue
            xml = z.read(name).decode("utf-8", errors="ignore")
            for block in re.findall(r"<w:txbxContent>(.*?)</w:txbxContent>", xml, re.S):
                for t in re.findall(r"<w:t[^>]*>(.*?)</w:t>", block, re.S):
                    out.append(re.sub(r"<[^>]+>", "", t))
    return out


def collect(path):
    doc = Document(str(path))
    lines = list(_iter_paragraphs(doc))
    lines += textbox_texts(path)
    return [x.strip() for x in lines if x and x.strip()]


report = {}
for key, fname in DOCX.items():
    p = Path(MANU) / fname
    lines = collect(p)
    ident_hits = []
    for i, line in enumerate(lines):
        if any(g in line for g in KNOWN_GOOD):
            continue
        if any(x in line for x in EXCLUDE_FRAGMENTS):
            continue
        for pat in IDENTIFIER_PATTERNS:
            if re.search(pat, line, re.I):
                ident_hits.append({"line": i, "pattern": pat, "text": line})
                break
    report[key] = {
        "file": fname,
        "paragraph_cell_lines": len(lines),
        "concrete_identifier_hits": ident_hits,
    }

out_json = os.path.join(HERE, "funding_ethics_scan_v2_5_deliverables.json")
with open(out_json, "w", encoding="utf-8") as f:
    json.dump(report, f, ensure_ascii=False, indent=2)

total = sum(len(r["concrete_identifier_hits"]) for r in report.values())
print("concrete identifier hits:", total)
for key, r in report.items():
    print(key, len(r["concrete_identifier_hits"]))
    for h in r["concrete_identifier_hits"]:
        print("  HIT:", h["text"])
