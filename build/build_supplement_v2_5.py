# -*- coding: utf-8 -*-
"""Build the ARIC v2.5 closeout Supplementary Materials DOCX.

Phase-1 carry-over from the frozen v2.4 baseline: no embedded figures; the only transcriptomic
material is a feasibility/availability gap audit table. Aggregate values, table matrices and
locked counts are unchanged. Phase-2A (SPEC §6): ordinary result tables display formal
human-readable labels; raw source identifiers are listed only in the S11 source-code dictionary
table and in the standalone variable_dictionary_v2_5.csv/.xlsx. No statistical value, row count,
or denominator is changed by label-only edits.
"""
import os, csv
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
MANU = os.path.dirname(HERE)
TBL = os.path.join(MANU, "v2_tables")
JHT = os.path.join(MANU, "jinhua_tables")
UP = os.path.join(MANU, "data", "upstream_small")
GEO = os.path.join(MANU, "data", "geo_tables")
OUT = os.path.join(MANU, "Supplementary_Materials_ARIC_v2_5_closeout_20261225.docx")

# Raw source identifier -> formal human-readable label (label-only; values/counts unchanged).
LABEL = {
    # MIMIC cohorts
    "cohort_pe_timestamped": "PE timestamped-procedure cohort (n=150)",
    "cohort_all_pe_or_icd": "Broad procedure/ICD cohort (n=354)",
    "eicu_all": "eICU-CRD feasibility cohort (n=150)",
    # Strata / outcomes
    "not_cultured_unknown": "Uncultured/unknown",
    "csf_culture_negative": "CSF culture-negative",
    "culture_negative": "Culture-negative",
    "culture_positive": "Culture-isolate positive",
    "cohort_total": "Total cohort",
    "positive_defA_repeat_concordant": "Def A: repeat concordant isolate",
    "positive_defB_repeat_plus_inflammation": "Def B: repeat isolate plus CSF inflammation",
    "positive_defC_exploratory": "Def C: exploratory single isolate",
    "positive_single_isolate_possible_contamination": "Possible contamination (single isolate)",
    "positive_total": "All culture-positive patients",
    # Jinhua cohorts / scope / units
    "adult_I60_neurosurg": "Primary adult non-traumatic SAH neurosurgical cohort",
    "whole_DB": "Whole-database reference scope",
    "legacy_old171": "Legacy curated 171-person bridge list",
    "EVD_verified_T1or2": "Verified EVD Tier 1/2 subgroup",
    "EVD_T1_only": "Tier 1 surgery-only EVD evidence",
    "patient_index_hadm": "Index hospitalization",
    "patient_all_admissions_sensitivity": "All-admission sensitivity aggregation",
    # Def labels
    "Def_A_repeat_concordant_isolate": "Def A: repeat concordant isolate",
    "Def_B_repeat_plus_CSF_inflammation": "Def B: repeat plus CSF inflammation",
    "Def_C_single_isolate_exploratory": "Def C: exploratory single isolate",
    # Exposure classes
    "systemic": "Systemic",
    "intrathecal": "Intrathecal/intraventricular",
    "topical_non_systemic": "Topical non-systemic",
    "unspecified_other": "Unspecified/other",
    # Outcomes
    "hospital_los_days": "Hospital length of stay (days)",
    "icu_los_days": "ICU length of stay (days)",
    "death_hospital_expire": "Hospital death",
    # Legacy bridge metrics
    "old171_n": "Legacy bridge list size",
    "old171_adult": "Adults in legacy list",
    "old171_has_I60": "I60 SAH code in legacy list",
    "old171_traumatic_S066": "Traumatic S06.6 in legacy list",
    "old171_neurosurgery": "Neurosurgery department in legacy list",
    "old171_aneurysm_tx": "Aneurysm treatment in legacy list",
    "old171_T1_surgery": "Tier 1 surgery evidence",
    "old171_T2_order_nursing": "Tier 2 order/nursing evidence",
    "old171_T3_mrtext": "Tier 3 record-text evidence",
    "old171_verified_T1or2": "Verified Tier 1/2 evidence",
    "old171_any_alltier": "Any tier evidence",
    "old171_positive_old": "Legacy list prior culture-positive flag",
}

ROUTE_TOKEN = {
    "IT_intrathecal": "IT",
    "eye_topical": "eye topical",
}


def lab(v):
    if v is None:
        return ""
    return LABEL.get(str(v), str(v))


def routes(v):
    if not v:
        return ""
    return ", ".join(ROUTE_TOKEN.get(t, t) for t in str(v).split(",") if t)


# Missing-value marker in a numeric/outcome cell (not a zero count).
VALUE_LABEL = {"not_estimable": "Not estimable"}

# Reader-facing prose for source note phrases; raw source-table identifiers are removed.
NOTE_LABEL = {
    "index hadm": "Index hospitalization",
    "index hadm; exploratory possible-contamination": "Index hospitalization; exploratory possible-contamination",
}
NOTE_CLEAN = {
    "hosp/icu tables (admissions, diagnoses_icd, labevents, procedureevents, ...) present; "
    "no microbiologyevents equivalent, so CSF culture cascade cannot be reconstructed.":
        "Hospital/ICU records (admissions, diagnoses, labs and procedures) are present; "
        "no microbiology equivalent, so the CSF culture cascade cannot be reconstructed.",
}


def note_label(v):
    if v is None:
        return ""
    return NOTE_CLEAN.get(str(v), NOTE_LABEL.get(str(v), str(v)))


def read_csv(path):
    with open(path, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))

doc = Document()
normal = doc.styles["Normal"]
normal.font.name = "Times New Roman"; normal.font.size = Pt(11)
normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
sec = doc.sections[0]
sec.top_margin = Inches(1); sec.bottom_margin = Inches(1)
sec.left_margin = Inches(1.1); sec.right_margin = Inches(1.1)

def para(text="", bold=False, italic=False, size=None, space_after=6, resolve=True):
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(space_after)
    if text:
        r = p.add_run(text); r.bold = bold; r.italic = italic
        if size: r.font.size = Pt(size)
    return p

def heading(text, level=1):
    h = doc.add_heading(level=level); h.paragraph_format.space_before = Pt(10)
    h.paragraph_format.space_after = Pt(6); h.add_run(text); return h

def table(headers, rows, note=None, fs=9.0):
    t = doc.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        t.rows[0].cells[i].text = ""
        r = t.rows[0].cells[i].paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(fs)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""; r = cells[i].paragraphs[0].add_run(str(v)); r.font.size = Pt(fs)
    if note: para(note, italic=True, size=9, space_after=8)
    else: para("", space_after=6)
    return t

heading("Supplementary Materials", level=1)
para("These supplementary tables provide cohort-level detail and sensitivity analyses supporting the "
     "main manuscript. All denominators are reported explicitly; the not-cultured group is unknown "
     "rather than negative, and culture-positive isolates are not a clinical diagnosis of ventriculitis "
     "or meningitis. Ordinary result tables use formal human-readable labels; raw source variable and "
     "cohort identifiers are collected in the S11 source-code dictionary table and in the standalone "
     "variable_dictionary_v2_5.csv/.xlsx. No figure is embedded in this supplement.", italic=True)

# S1 eICU feasibility
heading("S1. eICU-CRD feasibility cohort detail", level=2)
eicu = read_csv(os.path.join(UP, "eicu_cascade.csv"))[0]
table(["Item", "Value"], [
    ["Cohort n", eicu["cohort_n"]],
    ["Patients ever CSF-cultured", eicu["ever_csf_cultured_n"]],
    ["CSF microbiology rows", eicu["csf_micro_rows"]],
    ["Named isolates / lab-positive patients", eicu["csf_micro_lab_positive_patients"]],
    ["Infection-code patients", eicu["code_infection_patients_n"]],
    ["Code and lab positive overlap", eicu["code_and_lab_positive"]],
], note="Microbiology coverage is too sparse to reconstruct specimen, isolate or AST denominators; "
        "these are recorded as NA, not zero. Two patients had documented CSF-culture records: one "
        "specimen-level explicit no-growth result (not a clinical infection-negative adjudication) and "
        "one unresolved non-specific Other result without a named isolate; neither is counted as "
        "confirmed culture-negative. The 148 figure counts stays without a recorded CSF culture; 146 "
        "had no microbiology record at any site and 2 had non-CSF cultures only.")

# S2 MIMIC operational definitions and positive-stratum detail
heading("S2. MIMIC operational definitions and positive-stratum outcomes", level=2)
defs = read_csv(os.path.join(TBL, "v2_pe_positive_definitions_outcomes.csv"))
table(["Positive stratum", "n", "Deaths", "Death %", "Median hospital LOS", "IQR hospital LOS"],
      [[lab(r["group"]), r["n"], r["deaths"], r["death_pct"], r["median_hosp_los"], r["iqr_hosp_los"]] for r in defs],
      note="Operational proxies only; Def A repeat concordance, Def B repeat plus inflammation, "
           "Def C exploratory single isolate, and the possible-contamination single-isolate "
           "stratum. These strata overlap and are not mutually exclusive; total culture-positive "
           "patients n=14. The possible-contamination stratum is exploratory and is not a "
           "confirmed infection. Not clinical diagnoses.")
tests = read_csv(os.path.join(TBL, "v2_pe_positive_vs_cultured_negative_tests.csv"))
table(["Outcome", "n positive", "n cultured-negative", "Median positive", "Median negative",
       "Median difference", "MW p", "Fisher p"],
      [[lab(r["outcome"]), r["n_positive"], r["n_cultured_negative"], r["median_positive"],
        r["median_cultured_negative"], r["median_difference_pos_minus_neg"], r["mw_p_two_sided"],
        r["fisher_exact_p"]] for r in tests],
      note="Unadjusted exploratory Mann–Whitney comparisons; bootstrap 95% CIs for median "
           "differences include zero; findings are not adjusted or causal and do not establish a "
           "robust LOS difference. No causal effect estimate and no HR/OR is reported.")

# S3 MIMIC pathogen / AST detail (broad cohort)
heading("S3. MIMIC broad-cohort pathogen and antimicrobial-susceptibility detail", level=2)
path = read_csv(os.path.join(UP, "mimic_pathogens.csv"))
table(["Normalized organism", "Isolate rows", "Specimens", "Patients"],
      [[r["org_norm"], r["isolate_rows"], r["specimens"], r["patients"]] for r in path],
      note="Broad-cohort isolate detail. Patients are counted per organism; patients with multiple "
           "organisms appear in more than one row.")
ast = read_csv(os.path.join(UP, "mimic_ast.csv"))
table(["Antimicrobial", "Tested", "S", "I", "R", "Susceptible %"],
      [[r["ab_name"], r["tested"], r["S"], r["I"], r["R"], r["susceptible_pct"]] for r in ast],
      note="AST denominators are tested isolates only; percentages are not population resistance prevalence.")

# S4 Code metrics detail
heading("S4. Code-versus-isolate agreement detail", level=2)
unc = {r["cohort_definition"]: r for r in read_csv(os.path.join(TBL, "v2_uncultured_code_status.csv"))}
overlap = {r["cohort_definition"]: r for r in read_csv(os.path.join(TBL, "v2_full_cohort_code_overlap.csv"))}
table(["Cohort", "Uncultured n", "Uncultured code+", "Uncultured code-", "Code-positive total",
       "Culture-positive total", "Code+ and culture+"],
      [[lab(r["cohort_definition"]), unc[r["cohort_definition"]]["uncultured_n"],
        unc[r["cohort_definition"]]["uncultured_code_positive"],
        unc[r["cohort_definition"]]["uncultured_code_negative"],
        overlap[r["cohort_definition"]]["code_positive_total"],
        overlap[r["cohort_definition"]]["culture_positive_total"],
        overlap[r["cohort_definition"]]["code_pos_and_culture_pos"]]
       for r in overlap.values()],
      note="Uncultured code+ events are unverified unknown and are not labelled false positives. "
           "Agreement figures are descriptive code-versus-isolate agreement among ever-cultured "
           "patients, not diagnostic accuracy against clinical adjudication.")

# S5 Jinhua cohort construction and sensitivity
heading("S5. Jinhua cohort construction and admission-level sensitivity", level=2)
subj = {r["cohort"]: r for r in read_csv(os.path.join(JHT, "jinhua_subject_audit.csv"))}
table(["Cohort", "Admissions", "Subjects", "Subjects with multiple admissions"],
      [[lab(r["cohort"]), r["admissions"], r["subjects"], r["subjects_with_multiple_admissions"]] for r in subj.values()],
      note="The primary analysis uses the subject and index hospitalization; the 1,274-admission "
           "figure is an admission-level sensitivity analysis only.")
sens = read_csv(os.path.join(JHT, "jinhua_patient_level_all_admissions_sensitivity.csv"))
table(["Cohort", "Unit", "Group", "n", "Deaths", "Death %", "Median hospital LOS"],
      [[lab(r["cohort"]), lab(r["unit"]), lab(r["group"]), r["n"], r["deaths"], r["death_pct"],
        r["median_hosp_los_days"]] for r in sens],
      note="Subject-level aggregation across all admissions; 1,274 admissions correspond to 1,238 "
           "subjects, and this table is a sensitivity analysis only. It is not the primary "
           "index-hospitalization denominator.")

# S6 Jinhua definitions, specimens, medication and CSF availability
heading("S6. Jinhua operational definitions, specimens, medication and CSF laboratory availability", level=2)
defs_jh = read_csv(os.path.join(JHT, "jinhua_index_definitions.csv"))
table(["Cohort", "Definition", "n", "Deaths", "Death %", "Note"],
      [[lab(r["cohort"]), lab(r["definition"]), VALUE_LABEL.get(r["n"], r["n"]),
        r["deaths"], r["death_pct"], note_label(r["note"])] for r in defs_jh],
      note="Def B is not estimable because CSF inflammatory indices are incomplete and no validated "
           "threshold rule was applied.")
spec = read_csv(os.path.join(JHT, "jinhua_specimen_category_breakdown.csv"))
table(["Scope", "CSF rows", "CSF culture-package rows", "Dedup specimens", "Positive specimens",
       "No-growth specimens", "Smear-only specimens"],
      [[lab(r["scope"]), r["csf_rows"], r["csf_culture_pkg_rows"], r["dedup_specimens"],
        r["positive_specimens"], r["no_growth_specimens"], r["smear_only_specimens"]] for r in spec])
abx = read_csv(os.path.join(JHT, "jinhua_index_antibiotic_exposure.csv"))
table(["Cohort", "Exposure class", "Prescriptions", "Patients", "Routes included"],
      [[lab(r["cohort"]), lab(r["exposure_class"]), r["prescriptions"], r["patients"], routes(r["routes_included"])] for r in abx],
      note="Medication records are treatment/sampling background; prophylaxis, empiric and targeted "
           "treatment cannot be distinguished, and medication is not an infection label.")
lab_avail = read_csv(os.path.join(JHT, "jinhua_index_csf_lab_availability.csv"))
table(["Cohort", "n", "Glucose/protein/chloride patients", "Nucleated cells", "Segmented neutrophils",
       "Mononuclear cells"],
      [[lab(r["cohort"]), r["cohort_n"], r["glucose_patients"], r["wbc_nucleated_patients"],
        r["segmented_neutrophil_patients"], r["mononuclear_patients"]] for r in lab_avail],
      note="Laboratory availability fractions describe missingness, not infection status.")

# S7 Legacy bridge
heading("S7. Legacy curated 171-person bridge audit", level=2)
bridge = {r["metric"]: r["n"] for r in read_csv(os.path.join(JHT, "jinhua_bridge_old171.csv"))}
table(["Metric", "n"], [[lab(k), v] for k, v in bridge.items()],
      note="The legacy list is a bridge audit only; only 76/171 carry structured Tier 1/Tier 2 EVD "
           "evidence, and it is not a confirmed-EVD cohort or a validation cohort.")

# S8 Public transcriptomic data gap (audit only; no clinical result)
heading("S8. Public transcriptomic data availability audit (feasibility gap)", level=2)
para("The public-transcriptome archive audit was performed on 2026-12-25, separately from the "
     "2026-12-24 PubMed literature search, to determine whether any suitable comparator existed "
     "for EVD/device-associated ventriculitis or post-neurosurgical CNS infection. No suitable "
     "dataset was identified. The listed records concern community-acquired bacterial/viral "
     "meningitis, SAH peripheral blood, tuberculous meningitis or Neuro-COVID and differ in "
     "compartment, age, etiology and design; this audit does not participate in any clinical effect "
     "estimate or diagnostic conclusion, and these records are not an external validation of any "
     "diagnostic model. No differential-expression, pathway enrichment, immune-composition or "
     "diagnostic-performance result was computed from any external transcriptome. The only reachable "
     "meningitis CSF series lacked a non-infected CSF control; the controlled-access EGA record was "
     "not requested and was not analyzed.")
audit = read_csv(os.path.join(GEO, "geo_dataset_audit.csv"))
table(["Accession", "Compartment", "Population", "Control", "Decision", "Reason"],
      [[r["accession"], r["compartment"], r["age_group"], r["control_definition"], r["decision"],
        r["reason"]] for r in audit],
      note="GSE36791 (Pera J et al., PMID 23512133, ref 46 in the main reference list) is a "
           "peripheral-blood SAH series; it is a distant background record only and is not an EVD, "
           "CSF, ventriculitis or meningitis comparator. It is cited solely for transcriptomic "
           "data-gap provenance and does not enter any clinical result.")

# S9 Secondary sources
heading("S9. Other secondary sources", level=2)
sec_src = read_csv(os.path.join(UP, "secondary_sources_inventory.csv"))
table(["Source", "Availability status", "Note"],
      [[r["source"], r["availability_status"], note_label(r["note"])] for r in sec_src],
      note="These sources are not described as reproduced multicenter cohorts.")

# S10 Limitations carried from locked analysis
heading("S10. Limitations and non-estimable items", level=2)
for item in [
    "No independent clinical infection adjudication, symptom/imaging review, or treatment-intent field is available.",
    "EVD insertion-to-removal dwell days cannot be reconstructed from the available fields and are reported as not estimable.",
    "Jinhua ICU length of stay was not reconstructable; Jinhua outcome reporting was limited to hospital LOS and death as available.",
    "Culture-positive strata are small; the exploratory adjusted LOS model did not pass the feasibility gate, and no adjusted regression, causal model, hazard or odds ratio was fitted or reported.",
    "Cross-center cohorts differ in definition, sampling and setting; no pooled infection rate or meta-analysis was performed.",
    "AST percentages are restricted to tested isolates and are not population resistance prevalence.",
    "Medication indication and timing relative to culture are not reconstructable.",
    "One eICU care-plan structured Definite-infection label was retained as a source field and was not treated as a clinical infection adjudication.",
]:
    para("• " + item, space_after=3)

# S11 Source variable dictionary (raw identifiers only)
heading("S11. Source variable dictionary (raw field identifiers)", level=2)
para("Raw source identifiers used in S2–S7 and their formal labels. Definitions, source tables and "
     "usage locations are listed in the standalone variable_dictionary_v2_5.csv and "
     "variable_dictionary_v2_5.xlsx; this table is a traceability aid and does not present any "
     "clinical result.", italic=True)
dict_raw_order = [
    "cohort_pe_timestamped", "cohort_all_pe_or_icd", "eicu_all",
    "not_cultured_unknown", "csf_culture_negative", "culture_negative", "culture_positive",
    "cohort_total", "positive_defA_repeat_concordant", "positive_defB_repeat_plus_inflammation",
    "positive_defC_exploratory", "positive_single_isolate_possible_contamination",
    "positive_total", "adult_I60_neurosurg", "whole_DB", "legacy_old171",
    "EVD_verified_T1or2", "EVD_T1_only", "patient_index_hadm", "patient_all_admissions_sensitivity",
    "Def_A_repeat_concordant_isolate", "Def_B_repeat_plus_CSF_inflammation",
    "Def_C_single_isolate_exploratory", "systemic", "intrathecal", "topical_non_systemic",
    "unspecified_other", "hospital_los_days", "icu_los_days", "death_hospital_expire",
    "old171_n", "old171_T1_surgery", "old171_T2_order_nursing", "old171_T3_mrtext",
    "old171_verified_T1or2", "not_estimable",
]
dict_map = dict(LABEL); dict_map.update(VALUE_LABEL)
dict_rows = [[raw, dict_map[raw]] for raw in dict_raw_order if raw in dict_map]
table(["Raw source identifier", "Formal label"], dict_rows)

doc.save(OUT)
print("saved", OUT, "tables:", len(doc.tables), "inline_shapes:", len(doc.inline_shapes))
