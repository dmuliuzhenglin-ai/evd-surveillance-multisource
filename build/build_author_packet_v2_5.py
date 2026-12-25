# -*- coding: utf-8 -*-
"""Build AUTHOR_ETHICS_SUBMISSION_PACKET_v2_5.docx (internal working draft).

Per SPEC v2.5 §9 and §11 (2026-12-25 funding/ethics instruction):
- Author block, affiliations, ORCIDs and corresponding-author address/email are verbatim.
- No grant-number, ethics approval/exemption-number, waiver-number placeholder or
  default blocker is carried. CRediT, COI, AI-use, publication consent, acknowledgements
  and all-author approval remain author-confirmation items.
- Wuhao Zhang's CRediT role has no source record and must not be invented.
"""
import os
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
MANU = os.path.dirname(HERE)
OUT = os.path.join(MANU, "AUTHOR_ETHICS_SUBMISSION_PACKET_v2_5.docx")

FUNDING_EXACT = ("The authors received no specific grant from any funding agency "
                 "in the public, commercial, or not-for-profit sectors.")
ETHICS_EXACT = ("This study used de-identified records. MIMIC-IV and eICU are public "
                "de-identified databases accessed under PhysioNet data-use agreements, and "
                "their original data-collection and consent arrangements are described in "
                "the source database documentation. The retrospective Jinhua analysis used "
                "de-identified aggregate records and, under the authors' understanding of "
                "applicable local requirements, did not require separate institutional ethics "
                "approval or informed consent.")

doc = Document()
sec = doc.sections[0]
sec.top_margin = Inches(0.9); sec.bottom_margin = Inches(0.9)
sec.left_margin = Inches(1.0); sec.right_margin = Inches(1.0)

style = doc.styles["Normal"]
style.font.name = "Arial"
style.font.size = Pt(10.5)
style.element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")


def title(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(14)
    return p


def heading(text):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(11.5)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    return p


def para(text, italic=False, size=10.5, space_after=6):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.italic = italic
    r.font.size = Pt(size)
    p.paragraph_format.space_after = Pt(space_after)
    return p


def check(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run("\u2610  " + text)
    r.font.size = Pt(10.5)
    return p


def shade(cell, color="5B9BD5"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def header_row(row, labels):
    for i, lab in enumerate(labels):
        cell = row.cells[i]
        cell.text = ""
        r = cell.paragraphs[0].add_run(lab)
        r.bold = True
        r.font.size = Pt(10)
        shade(cell)


# ---- 1. Cover / scope ----
title("Author, Ethics and Submission Packet \u2014 ARIC v2.5 Closeout")
para("Internal working draft, 2026-12-25. This packet is not submitted with the manuscript. "
     "All bracketed [AUTHOR CONFIRMATION REQUIRED] items must be resolved by the authors before "
     "submission. Per the 2026-12-25 instruction, no grant identifier and no ethics approval "
     "or exemption identifier are required as a default submission item; none has been invented.",
     italic=True)

# ---- 2. Author and affiliation block (verbatim) ----
heading("1. Author block, affiliations and contact details (verbatim)")
para("Zhenglin Liu, MD1\u2020; Wuhao Zhang1\u2020; Jian Yin, MD1,2")
para("1 Department of Neurosurgery, The Second Affiliated Hospital of Dalian Medical University, Dalian, Liaoning, China")
para("2 Shenzhen Hospital of Southern Medical University, Shenzhen, Guangdong, China")
para("\u2020 These authors contributed equally to this work.")
para("Zhenglin Liu, ORCID: https://orcid.org/0009-0009-1964-8337; Email: liuzl02@dmu.edu.cn.")
para("Wuhao Zhang, ORCID: https://orcid.org/0009-0003-9828-2244; Email: zhangwh05@dmu.edu.cn.")
para("Corresponding author: Jian Yin, MD, Department of Neurosurgery, The Second Affiliated "
     "Hospital of Dalian Medical University, 467 Zhongshan Road, Shahekou District, Dalian "
     "116023, Liaoning, China; and Shenzhen Hospital of Southern Medical University, Shenzhen, "
     "Guangdong, China; Email: jyin@dmu.edu.cn.")
para("Jian Yin has no ORCID on record. Do not add one unless the author provides it.", italic=True)

# ---- 3. CRediT draft ----
heading("2. CRediT contribution draft (all pending author confirmation)")
para("The roles below are organizer drafts only. The final CRediT role for each author must be "
     "confirmed. Wuhao Zhang's specific contribution has no source record; it must not be "
     "invented.", italic=True)
t = doc.add_table(rows=1, cols=3)
t.style = "Table Grid"
header_row(t.rows[0], ["Author", "Draft CRediT roles", "Status"])
rows = [
    ("Zhenglin Liu", "Conceptualization; Methodology; Data curation; Formal analysis; "
     "Writing \u2013 original draft; Visualization", "[AUTHOR CONFIRMATION REQUIRED]"),
    ("Wuhao Zhang", "Investigation; Data curation (provisional; specific role unconfirmed)",
     "[AUTHOR CONFIRMATION REQUIRED] \u2014 no source record; do not invent"),
    ("Jian Yin", "Supervision; Resources; Writing \u2013 review & editing; Project "
     "administration; Conceptualization", "[AUTHOR CONFIRMATION REQUIRED]"),
]
for a, roles, status in rows:
    row = t.add_row()
    row.cells[0].text = a
    row.cells[1].text = roles
    row.cells[2].text = status
    for c in row.cells:
        for p in c.paragraphs:
            for r in p.runs:
                r.font.size = Pt(10)

# ---- 4. Approval / copyright / COI checklist ----
heading("3. Approval, copyright and competing-interest checklist")
check("All authors have read and approved the final manuscript and confirm the author order.")
check("The open-access license / copyright statement selected for the chosen journal is confirmed.")
check("Competing interests: none declared (otherwise list any financial or non-financial "
      "competing interest below). [AUTHOR CONFIRMATION REQUIRED: none must be stated unless "
      "confirmed by all authors.]")
check("Acknowledgements, if any, are recorded only after author confirmation.")

# ---- 5. Ethics / consent boundary ----
heading("4. Ethics and consent \u2014 boundary draft and single attestation")
para("MIMIC-IV and eICU are public de-identified databases accessed under PhysioNet data-use "
     "agreements; their original data-collection and consent arrangements are described in the "
     "source database documentation. The Jinhua component is a retrospective analysis of "
     "de-identified aggregate records.")
check("I confirm that the de-identified aggregate record and local-requirement statement in the "
      "manuscript is accurate.")
para("Conditional only: an approval or exemption certificate would be supplied if the "
     "submission system or a reviewer mandates one, or if the Jinhua source data used in the "
     "analysis prove to contain identifiable information. No approval or exemption identifier "
     "is requested by default.", italic=True)

# ---- 6. Editable declaration drafts ----
heading("5. Editable declaration drafts carried in the manuscript")

para("Funding", size=10.5, space_after=2)
para(FUNDING_EXACT)

para("Ethics approval and consent to participate", size=10.5, space_after=2)
para(ETHICS_EXACT)

para("Competing interests", size=10.5, space_after=2)
para("[AUTHOR CONFIRMATION REQUIRED: Declare any financial or non-financial conflict; none "
     "should be stated unless confirmed by all authors.]", italic=True)

para("Consent for publication", size=10.5, space_after=2)
para("[AUTHOR CONFIRMATION REQUIRED: Confirm whether individual consent or a publication "
     "consent waiver applies to the retained de-identified/aggregate data.]", italic=True)

para("Use of AI-assisted tools", size=10.5, space_after=2)
para("Document preparation, language polishing and organization of analysis code were assisted "
     "by AI-assisted tools; the authors reviewed all extracted aggregates, results and "
     "interpretations, and retain scientific responsibility for the report.")
para("[AUTHOR CONFIRMATION REQUIRED: Confirm the scope of AI/assistant use described above and "
     "that all results were reviewed by the authors.]", italic=True)
para("The AI-use statement must not claim that no AI was used. Assistance is limited to "
     "verifiable language polishing, code organization/analysis assistance and document "
     "preparation.", italic=True)

# ---- 7. Data availability and release operating instructions ----
heading("6. Data availability and repository release (no action without explicit authorization)")
para("MIMIC-IV and eICU-CRD require credentialed access. Jinhua patient-level mapping and "
     "master tables remain local. Public release of the analysis scripts and derived aggregate "
     "tables, with repository accession IDs, is pending authorization.")
for step in [
    "Prepare a public repository for the production scripts and derived aggregate tables; "
    "keep patient-level mapping and local master tables out of the public release.",
    "Decide and attach a LICENSE (journal/publisher requirements to be checked after journal "
    "selection).",
    "Archive the release on Zenodo and obtain a DOI after the repository contents are frozen.",
    "Backfill the DOI and repository accession into the manuscript "
    "\u201cAvailability of data and materials\u201d section.",
    "Record the PhysioNet credentialed-access and local-data restrictions in the availability "
    "statement.",
]:
    p = doc.add_paragraph(style="List Number")
    p.add_run(step).font.size = Pt(10.5)

# ---- 8. Facts still needed from authors ----
heading("7. Facts still required from the authors")
for item in [
    "Final CRediT roles for each author, including Wuhao Zhang's specific contribution.",
    "Competing-interest declaration (none, or the list).",
    "Publication-consent position for the retained de-identified/aggregate data.",
    "Any acknowledgements.",
    "Confirmation of the Jinhua de-identified aggregate / local-requirement statement.",
    "Confirmation of the AI-assisted-tool scope described above.",
]:
    p = doc.add_paragraph(style="List Bullet")
    p.add_run(item).font.size = Pt(10.5)

doc.save(OUT)
print("saved", OUT)
