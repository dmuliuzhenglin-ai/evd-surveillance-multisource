# -*- coding: utf-8 -*-
"""ARIC v2.5 closeout Cover letter DOCX (author-facing draft; not submitted).

Title and cohort-boundary wording are aligned to the v2.5 main manuscript. Author facts, locked
numbers and the retained author-confirmation placeholders are carried from v2.4; under the
2026-12-25 instruction, no grant-number or ethics approval/exemption number is requested as a
default pending item.
"""
import os
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
MANU = os.path.dirname(HERE)
OUT = os.path.join(MANU, "Cover_Letter_ARIC_v2_5_closeout_20261225.docx")

doc = Document()
normal = doc.styles["Normal"]
normal.font.name = "Times New Roman"; normal.font.size = Pt(11)
normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
sec = doc.sections[0]
sec.top_margin = Inches(1); sec.bottom_margin = Inches(1)
sec.left_margin = Inches(1.1); sec.right_margin = Inches(1.1)

def para(text="", bold=False, italic=False, size=11, align=None, space_after=8):
    p = doc.add_paragraph()
    if align is not None: p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    if text:
        r = p.add_run(text); r.bold = bold; r.italic = italic; r.font.size = Pt(size)
    return p

para("25 December 2026", space_after=12)
para("[AUTHOR CONFIRMATION REQUIRED: Editor name and journal title to be inserted at submission; "
     "target journal and final submission remain pending author confirmation.]", italic=True, size=10)
para("Dear Editor,", space_after=10)

para("On behalf of the author group, we submit for consideration our manuscript entitled "
     "“Culture Ascertainment and Infection-Surveillance Denominators in EVD-Coded and Broader "
     "Neurosurgical Cohorts: A Multi-Database Descriptive Study” as a Research article for "
     "Antimicrobial Resistance & Infection Control (ARIC). The manuscript is not under consideration "
     "elsewhere, has not been published previously, and no part of it has been submitted to another "
     "journal in parallel. Final approval by all authors is still pending confirmation and has not "
     "yet been obtained.",
     space_after=10)

para("Article type and scope fit", bold=True, space_after=6)
para("This report presents a descriptive, multi-database surveillance and culture-ascertainment "
     "analysis of EVD-coded and broader neurosurgical cohorts across two critical-care databases and a "
     "single-center neurosurgical dataset, together with a documented structured narrative "
     "literature review. The analysis is framed for infection prevention and control, surveillance, "
     "diagnostic stewardship and antimicrobial/pathogen monitoring. The literature component uses a "
     "PubMed/MEDLINE abstract-level search; it is not a systematic review or meta-analysis, and no "
     "pooled incidence or effect estimate is reported. The clinical conclusions rest on side-by-side "
     "descriptive database reporting; no cross-center infection rate was pooled, meta-analyzed, or "
     "causally modeled.")

para("What the surveillance reports", bold=True, space_after=6)
para("We re-queried MIMIC-IV 3.1 and the eICU-CRD 2.0 from structured tables to trace the "
     "ascertainment chain from cohort identification through CSF culture yield, pathogen and "
     "resistance description, antimicrobial exposure, coding labels and descriptive outcomes. The "
     "primary MIMIC timestamped procedure-event cohort comprised 150 patients, split for outcome "
     "description into 39 uncultured unknown, 97 cultured-negative and 14 culture-positive patients; "
     "the primary outcome comparison was culture-positive versus cultured-negative only. Diagnosis "
     "codes were checked against the culture isolate reference among ever-cultured patients only: in "
     "the cultured PE cohort (n=111) codes were TP5/FP5/FN9/TN92, and in the broad cultured cohort "
     "(n=247) TP14/FP7/FN20/TN206. Against this imperfect culture-isolate reference, the "
     "descriptive code-versus-isolate agreement proportions (reported with the conventional "
     "sensitivity/specificity/PPV/NPV labels) are 35.7%, 94.9%, 50.0% and 91.1% (PE n=111) and "
     "41.2%, 96.7%, 66.7% and 91.2% (Broad n=247); these are agreement figures among ever-cultured "
     "patients only, not diagnostic accuracy against clinical adjudication, not a prediction model and "
     "not an external validation, and uncultured patients are not counted as TN or FN.")

para("Chinese single-center cohort", bold=True, space_after=6)
para("We also report a descriptive, single-center Chinese neurosurgical cohort reconstructed from "
     "pre-derived local aggregate tables: 1,238 adult neurosurgical patients with non-traumatic "
     "spontaneous SAH (I60, excluding S06.6), analyzed at index hospitalization, split into 943 "
     "uncultured unknown, 283 cultured-negative and 12 culture-positive; a verified Tier-1/2 EVD "
     "subgroup of 146 (1 positive) and a legacy curated 171-person bridge list (2 single-isolate "
     "exploratory cases) are described separately. This broader neurosurgical cohort is "
     "culture-access and culture-yield evidence from a different healthcare setting and sampling "
     "environment. It is not a confirmed-EVD cohort, not an external validation of the MIMIC/eICU "
     "findings, and no infection rate was pooled or compared across centers.")

para("Scope and limitations", bold=True, space_after=6)
para("This is an observational ascertainment and surveillance study, not a causal treatment-effect "
     "analysis. No target-trial emulation, MSM/IPTW or Cox causal model is reported; the culture-"
     "positive strata are small. The uncultured patients are unknown rather than culture-negative, and "
     "the culture isolate is an imperfect reference that does not by itself establish a clinical "
     "diagnosis of ventriculitis or meningitis. The eICU cohort has extremely sparse microbiology "
     "coverage (2 patients ever CSF-cultured, 8 CSF microbiology rows, 0 named isolates, 7 "
     "infection-code patients, zero code-culture overlap); culture-negative status for the two "
     "cultured patients could not be reconstructed, and they are not counted as confirmed "
     "culture-negative; culture status for the remaining uncultured patients is unknown, not "
     "negative. In the Chinese cohort the 12 culture-positive patients represent a culture-isolate "
     "proxy rather than confirmed ventriculitis; medication records are treatment/sampling background "
     "and are not an infection label, and a reliable EVD catheter-day interval could not be "
     "reconstructed.")

para("Data and code availability", bold=True, space_after=6)
para("MIMIC-IV and eICU-CRD are de-identified, publicly access-controlled databases distributed "
     "through credentialed access; this analysis used already de-identified structured tables and did "
     "not contact identifiable patients. The JinhuaNSICU database has been described in the published "
     "literature; local aggregate tables and derivation scripts are archived with this package, while "
     "patient-level mapping and master tables remain local. Public repository release of the analysis "
     "scripts and derived small result tables, together with accession IDs and metadata, is pending "
     "authorization and is recorded as such in the submission checklist.")

para("[AUTHOR CONFIRMATION REQUIRED: Before submission, confirm the final CRediT contributions "
     "(including Wuhao Zhang's unspecified role), any competing-interest declaration, the AI/assistant-use "
     "statement, the publication-consent position, the data-availability statement, and final approval "
     "by all authors. The authors received no specific grant from any funding agency; no conflict "
     "declaration has been invented.]", italic=True, size=10, space_after=10)

para("We thank the editors and reviewers for their time and consideration.", space_after=12)

para("Sincerely,", space_after=4)
para("Jian Yin, MD", bold=True, space_after=2)
para("Department of Neurosurgery, The Second Affiliated Hospital of Dalian Medical University, "
     "467 Zhongshan Road, Shahekou District, Dalian 116023, Liaoning, China", space_after=2)
para("Shenzhen Hospital of Southern Medical University, Shenzhen, Guangdong, China", space_after=2)
para("Corresponding author: Jian Yin, MD, Department of Neurosurgery, The Second Affiliated "
     "Hospital of Dalian Medical University, 467 Zhongshan Road, Shahekou District, Dalian 116023, "
     "Liaoning, China; and Shenzhen Hospital of Southern Medical University, Shenzhen, Guangdong, "
     "China. Email: jyin@dmu.edu.cn.", size=10)

doc.save(OUT)
print("saved", OUT, "paragraphs:", len(doc.paragraphs))
