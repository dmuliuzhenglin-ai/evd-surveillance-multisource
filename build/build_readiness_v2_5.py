# -*- coding: utf-8 -*-
"""Build SUBMISSION_READINESS_v2_5.xlsx for the v2.5 closeout.

Three sheets:
  Agent_completed       - prepared and locally reproducible verification by the agent
  Facts_from_author     - facts the authors must supply
  Author_actions        - actions only the authors can perform
Per SPEC §11.3, no row requires a grant number or ethics approval/exemption number by
default. The single conditional ethics risk appears only in Author_actions.
"""
import os
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
MANU = os.path.dirname(HERE)
OUT = os.path.join(MANU, "SUBMISSION_READINESS_v2_5.xlsx")

HEADERS = ["ID", "Item", "Current draft / status", "Evidence / artifact", "Owner",
           "Blocks submission?", "Notes"]

AGENT = [
    ("A1", "Main manuscript v2.5 DOCX generated",
     "Generated; target title, six ordered keywords and cohort-boundary wording in place.",
     "EVD_surveillance_ARIC_manuscript_v2_5_closeout_20261225.docx", "Agent", "No",
     "Locked denominators and figures carried from v2.4; no new causal/diagnostic/pooled claim."),
    ("A2", "Supplementary materials v2.5 DOCX generated",
     "Generated; 15 tables, 0 figures; table matrices equal to v2.4 baseline.",
     "Supplementary_Materials_ARIC_v2_5_closeout_20261225.docx", "Agent", "No",
     "Source-field labels retained pending the second-stage variable dictionary."),
    ("A3", "Cover letter v2.5 DOCX generated",
     "Generated; new title, verbatim author block, no payment/open-access-payment claim.",
     "Cover_Letter_ARIC_v2_5_closeout_20261225.docx", "Agent", "No", ""),
    ("A4", "Reference, citation, author-block, abbreviation and table checks",
     "46 reference entries equal; 11 citation markers equal; author fact lines verbatim; "
     "abbreviations and table matrices equal to v2.4; 4 figure binaries hash-equal.",
     "validation/validation_v2_5.json", "Agent", "No",
     "Validated by validation/validate_v2_5.py; all_passed=true."),
    ("A5", "Locked numbers and guardrail wording",
     "Locked denominators, TP/FP/FN/TN, percentages, medians and IQRs present; unknown/negative "
     "and culture/clinical boundaries retained; no pooled incidence or diagnostic-performance "
     "claim; no GEO result, legacy 169 or AUC in the main text.",
     "validation/validation_v2_5.json", "Agent", "No",
     "Second-stage dictionary, Fig2, eICU audit and clinical workbook are other worklines."),
    ("A6", "Funding and ethics declarations finalized",
     "Funding uses the exact no-specific-grant statement; ethics uses the §11.2 de-identified "
     "draft; no grant-number or approval/exemption-number blocker remains in any v2.5 DOCX.",
     "EVD_surveillance_ARIC_manuscript_v2_5_closeout_20261225.docx", "Agent", "No",
     "Finalized under the 2026-12-25 instruction; narrow conditional ethics risk retained."),
    ("A7", "v2.4 baseline archived for audit comparison",
     "Three v2.4 DOCX and four v2.4 validation JSONs retained as the audit source.",
     "source_v2_4/manuscript/", "Agent", "No",
     "Word audit runs target v2.5 against this frozen v2.4 baseline."),
    ("A8", "Author/ethics submission packet DOCX generated",
     "Verbatim author block, CRediT draft, approval/COI checklist, ethics boundary draft, "
     "editable declaration drafts and repository-release instructions.",
     "AUTHOR_ETHICS_SUBMISSION_PACKET_v2_5.docx", "Agent", "No", ""),
    ("A9", "Readiness workbook generated",
     "This workbook; three categories separated into sheets.",
     "SUBMISSION_READINESS_v2_5.xlsx", "Agent", "No", ""),
    ("A10", "Closeout skeleton reports drafted",
     "README, CHANGELOG, SOURCE_DATA_AUDIT, VALIDATION_REPORT and FINAL_HUMAN_ACTIONS drafted "
     "with second-stage pending items marked.",
     "manuscript/README_v2_5.md; CHANGELOG_v2_5.md; SOURCE_DATA_AUDIT_v2_5.md; "
     "VALIDATION_REPORT_v2_5.md; FINAL_HUMAN_ACTIONS_v2_5.md", "Agent", "No",
     "Final numbers/hashes and second-stage outputs backfilled before release."),
]

FACTS = [
    ("B1", "Final CRediT roles per author",
     "Draft roles in the author packet are provisional; Wuhao Zhang's specific contribution has "
     "no source record.",
     "AUTHOR_ETHICS_SUBMISSION_PACKET_v2_5.docx, §2", "Authors", "Yes",
     "Do not invent an unspecified role."),
    ("B2", "Competing-interest declaration",
     "Draft states none must be declared unless confirmed by all authors; any financial or "
     "non-financial interest to be listed.",
     "Main manuscript, Competing interests", "Authors", "Yes", ""),
    ("B3", "Publication-consent position",
     "Confirm whether individual consent or a publication-consent waiver applies to the retained "
     "de-identified/aggregate data.",
     "Main manuscript, Consent for publication", "Authors", "Yes", "If applicable to the chosen journal."),
    ("B4", "Acknowledgements",
     "Record any acknowledgement only after author confirmation.",
     "Main manuscript, Acknowledgements", "Authors", "No", ""),
    ("B5", "Jinhua aggregate / local-requirement attestation",
     "Confirm the de-identified aggregate record and local-requirement statement in the ethics "
     "section is accurate.",
     "AUTHOR_ETHICS_SUBMISSION_PACKET_v2_5.docx, §4", "Authors", "Yes",
     "Single attestation only; no approval/exemption number requested by default."),
    ("B6", "AI-assisted-tool scope confirmation",
     "Confirm the AI-use draft scope (language polishing, code organization/analysis assistance, "
     "document preparation) and that all results were reviewed.",
     "Main manuscript, Use of AI-assisted tools", "Authors", "Yes",
     "Do not state that no AI was used."),
]

ACTIONS = [
    ("C1", "All-author final approval and order confirmation",
     "Every author reads and approves the final manuscript and confirms the author order.",
     "AUTHOR_ETHICS_SUBMISSION_PACKET_v2_5.docx, §3", "Authors", "Yes", ""),
    ("C2", "Public repository release and DOI backfill",
     "After explicit authorization: prepare the repository, decide LICENSE, archive on Zenodo, "
     "obtain DOI, and backfill the DOI/accession into the availability statement.",
     "AUTHOR_ETHICS_SUBMISSION_PACKET_v2_5.docx, §6", "Authors (with agent support)", "Yes",
     "No repository action without explicit user authorization."),
    ("C3", "Submission-system entry for the chosen journal",
     "Enter the submission once the journal match is decided by the authors; upload manuscript, "
     "supplement, cover letter and any journal-specific forms.",
     "journal_decision/ (other workline)", "Authors", "Yes", ""),
    ("C4", "Journal-specific open-access license and APC decision",
     "Choose the open-access license and APC route consistent with institutional reimbursement "
     "rules.",
     "Main manuscript, declaration section", "Authors", "No", "Decision follows journal selection."),
    ("C5", "Conditional ethics documentation",
     "Supply hospital-required approval/exemption documentation only if the submission system "
     "or a reviewer mandates one, or if the Jinhua source data prove to contain identifiable "
     "information.",
     "FINAL_HUMAN_ACTIONS_v2_5.md", "Authors", "Conditional",
     "Default state: no ethics identifier action is required."),
]

FILL = PatternFill("solid", fgColor="5B9BD5")
LINE = Side(style="thin", color="B8C7D9")


def write_sheet(ws, rows):
    ws.append(HEADERS)
    for c in ws[1]:
        c.fill = FILL
        c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r in rows:
        ws.append(list(r))
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for c in row:
            c.font = Font(name="Arial", size=10)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    widths = [8, 26, 46, 34, 22, 16, 34]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


wb = Workbook()
ws1 = wb.active
ws1.title = "Agent_completed"
write_sheet(ws1, AGENT)
ws2 = wb.create_sheet("Facts_from_author")
write_sheet(ws2, FACTS)
ws3 = wb.create_sheet("Author_actions")
write_sheet(ws3, ACTIONS)

wb.save(OUT)
print("saved", OUT)
