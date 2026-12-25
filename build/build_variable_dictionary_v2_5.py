# -*- coding: utf-8 -*-
"""Build variable_dictionary_v2_5.csv and .xlsx (SPEC v2.5 §6).

Columns: original_field, human_readable_label, source_table, definition, used_in, notes.
Raw field/value names are preserved here as the source-code dictionary; ordinary result
tables in the supplement display the formal human-readable labels only.
"""
import os, csv
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

HERE = os.path.dirname(os.path.abspath(__file__))
MANU = Path(os.path.dirname(HERE))
CSV_OUT = MANU / "variable_dictionary_v2_5.csv"
XLSX_OUT = MANU / "variable_dictionary_v2_5.xlsx"

HEADERS = ["original_field", "human_readable_label", "source_table",
           "definition", "used_in", "notes"]

ROWS = [
    # --- MIMIC cohort definitions ---
    ("cohort_pe_timestamped", "PE timestamped-procedure cohort",
     "v2_tables/v2_code_metrics_culture_reference.csv; v2_tables/v2_full_cohort_code_overlap.csv; "
     "v2_tables/v2_pathogen_denominator_audit.csv; v2_tables/v2_uncultured_code_status.csv; "
     "data/upstream_small/mimic_cascade.csv",
     "Adults with aSAH whose EVD placement is supported by a timestamped procedure-event insertion; n=150.",
     "S2, S4; main Methods/Results", "Primary cleanest definition."),
    ("cohort_all_pe_or_icd", "Broad procedure/ICD cohort",
     "v2_tables/v2_code_metrics_culture_reference.csv; data/upstream_small/mimic_cascade.csv; "
     "data/upstream_small/summary_metrics.csv",
     "Broad sensitivity definition accepting procedure events or an ICD procedure code; n=354.",
     "S4; main Methods/Results", "Sensitivity definition; overlaps the PE subset and is not an independent cohort."),
    ("eicu_all", "eICU-CRD feasibility cohort",
     "data/upstream_small/eicu_cascade.csv",
     "eICU-CRD 2.0 feasibility cohort; n=150.",
     "S1", "Microbiology coverage is sparse."),

    # --- Outcome / group strata ---
    ("not_cultured_unknown", "Uncultured/unknown",
     "v2_tables/v2_pe_three_group_outcomes.csv; jinhua_tables/jinhua_patient_level_three_group.csv",
     "No CSF culture record on file; remains unknown, not culture-negative.",
     "S2, S5, S6", "Not counted as true negative or false positive."),
    ("csf_culture_negative", "CSF culture-negative",
     "v2_tables/v2_pe_three_group_outcomes.csv",
     "CSF culture with no growth reported.",
     "S2; main Results", ""),
    ("culture_negative", "Culture-negative",
     "data/upstream_small/mimic_outcomes_by_group.csv",
     "Culture-negative comparator stratum.",
     "S2", ""),
    ("culture_positive", "Culture-isolate positive",
     "multiple aggregate CSVs",
     "At least one CSF isolate recorded; an imperfect reference, not a clinical diagnosis of ventriculitis/meningitis.",
     "S2, S3, S4, S6", ""),
    ("positive_defA_repeat_concordant", "Def A: repeat concordant isolate",
     "v2_tables/v2_pe_positive_definitions_outcomes.csv",
     "Repeat culture with the same organism.",
     "S2", "Operational proxy; strata overlap and are not mutually exclusive."),
    ("positive_defB_repeat_plus_inflammation", "Def B: repeat isolate plus CSF inflammation",
     "v2_tables/v2_pe_positive_definitions_outcomes.csv",
     "Repeat isolate plus CSF inflammatory indices; not estimable where indices are incomplete.",
     "S2, S6", "Operational proxy."),
    ("positive_defC_exploratory", "Def C: exploratory single isolate",
     "v2_tables/v2_pe_positive_definitions_outcomes.csv",
     "Single exploratory isolate; possible contamination considered separately.",
     "S2, S6", "Operational proxy."),
    ("positive_single_isolate_possible_contamination", "Possible contamination (single isolate)",
     "data/upstream_small/mimic_pathogens.csv; data/upstream_small/summary_metrics.csv",
     "Single isolate considered possible contamination.",
     "S3", "Not classified as true infection."),
    ("positive_total", "All culture-positive patients",
     "v2_tables/v2_pe_positive_definitions_outcomes.csv",
     "All culture-positive patients in the PE cohort (denominator of the positive-stratum outcomes); n=14.",
     "S2", "Overlapping strata; not a clinical diagnosis."),
    ("possible_contamination", "Possible contamination",
     "data/upstream_small/summary_metrics.csv",
     "Code-culture discordant / single-isolate possible-contamination group.",
     "main Results", ""),
    ("true_infection", "Locked true-infection proxy",
     "data/upstream_small/summary_metrics.csv",
     "Locked isolate-concordance proxy; not an adjudicated clinical infection.",
     "main Results", "Not clinical adjudication."),

    # --- Jinhua cohort / scope ---
    ("adult_I60_neurosurg", "Primary adult non-traumatic SAH neurosurgical cohort",
     "jinhua_tables/jinhua_index_*.csv; jinhua_tables/jinhua_patient_level_three_group.csv",
     "Adult (\u226518), non-traumatic spontaneous SAH (I60) neurosurgical cohort; 1,274 admissions / 1,238 subjects.",
     "S5, S6; main Results", "Index hospitalization is the primary unit."),
    ("whole_DB", "Whole-database reference scope",
     "jinhua_tables/jinhua_pathogen_denominator_audit.csv; jinhua_tables/jinhua_specimen_category_breakdown.csv",
     "Entire JinhuaNSICU database reference scope; not an analysis cohort.",
     "S6", "Background denominator only."),
    ("legacy_old171", "Legacy curated 171-person bridge list",
     "jinhua_tables/jinhua_bridge_old171.csv; jinhua_tables/jinhua_index_definitions.csv",
     "Legacy curated bridge list; n=171.",
     "S6, S7", "Bridge audit only; not a confirmed-EVD or validation cohort."),
    ("EVD_verified_T1or2", "Verified EVD Tier 1/2 subgroup",
     "jinhua_tables/jinhua_index_definitions.csv; jinhua_tables/jinhua_patient_level_three_group.csv",
     "Verified EVD evidence from Tier 1 surgery or Tier 2 order/nursing; n=146.",
     "S6", "Nested within the primary cohort."),
    ("EVD_T1_only", "Tier 1 surgery-only EVD evidence",
     "jinhua_tables/jinhua_bridge_old171.csv",
     "EVD evidence from the surgery record only.",
     "S7", ""),
    ("patient_index_hadm", "Index hospitalization",
     "jinhua_tables/jinhua_index_*.csv",
     "Per-index-hospitalization aggregation.",
     "S5, S6", "Primary analysis unit."),
    ("patient_all_admissions_sensitivity", "All-admission sensitivity aggregation",
     "jinhua_tables/jinhua_patient_level_all_admissions_sensitivity.csv",
     "Subject-level aggregation across all admissions; sensitivity analysis only.",
     "S5", "Not the primary denominator."),

    # --- Specimen / denominator fields ---
    ("csf_specimens_key1", "CSF specimens (specimen key 1)",
     "jinhua_tables/jinhua_index_pathogen_audit.csv; jinhua_tables/jinhua_index_denominator_audit.csv",
     "CSF specimen count under deduplication rule 1.",
     "S6", ""),
    ("csf_specimens_key2", "CSF specimens (specimen key 2)",
     "jinhua_tables/jinhua_index_pathogen_audit.csv; jinhua_tables/jinhua_index_denominator_audit.csv",
     "CSF specimen count under alternative deduplication rule 2.",
     "S6", ""),
    ("isolate_rows", "Isolate rows",
     "v2_tables/v2_pathogen_denominator_audit.csv; data/upstream_small/mimic_pathogens.csv; jinhua_tables",
     "Number of isolate-level rows; isolate-row unit, not a patient or specimen unit.",
     "S3, S6", ""),
    ("distinct_organisms / unique_organisms", "Distinct organisms",
     "v2_tables/v2_pathogen_denominator_audit.csv; jinhua_tables",
     "Number of distinct organism names.",
     "S3, S6", ""),
    ("ast_test_rows / ast_csf_rows", "AST test rows",
     "v2_tables/v2_pathogen_denominator_audit.csv; jinhua_tables/jinhua_index_pathogen_audit.csv",
     "Antimicrobial susceptibility test rows among tested isolates.",
     "S3, S6", "AST denominator is tested isolates only; not population resistance prevalence."),
    ("ast_s / ast_i / ast_r", "AST S / I / R results",
     "jinhua_tables/jinhua_index_pathogen_audit.csv",
     "Susceptible / intermediate / resistant isolate rows.",
     "S6", ""),
    ("positive_patients", "Positive patients",
     "multiple aggregate CSVs",
     "Patients with at least one positive CSF isolate.",
     "S6", ""),
    ("positive_specimens", "Positive specimens",
     "multiple aggregate CSVs",
     "Positive CSF specimen count.",
     "S6", ""),
    ("specimens", "Specimens",
     "data/upstream_small/mimic_pathogens.csv",
     "Specimen count reported per organism.",
     "S3", ""),

    # --- Outcome / LOS fields ---
    ("median_hosp_los / median_hosp_los_days", "Median hospital length of stay (days)",
     "v2_tables/v2_pe_*.csv; jinhua_tables/jinhua_*.csv",
     "Hospital LOS in days; descriptive only.",
     "S2, S5, S6", "Not catheter days; unadjusted."),
    ("median_icu_los / median_icu_los_days", "Median ICU length of stay (days)",
     "v2_tables/v2_pe_*.csv",
     "ICU LOS in days; available for MIMIC, not reconstructable for Jinhua.",
     "S2", "Jinhua ICU LOS is unavailable."),
    ("hospital_los_days", "Hospital LOS outcome",
     "v2_tables/v2_pe_positive_vs_cultured_negative_tests.csv",
     "Exploratory hospital LOS comparison outcome.",
     "S2", "Unadjusted Mann-Whitney; not a causal effect."),
    ("icu_los_days", "ICU LOS outcome",
     "v2_tables/v2_pe_positive_vs_cultured_negative_tests.csv",
     "Exploratory ICU LOS comparison outcome.",
     "S2", "Unadjusted; not a causal effect."),
    ("death_hospital_expire", "Hospital death",
     "v2_tables/v2_pe_positive_vs_cultured_negative_tests.csv",
     "Hospital death outcome.",
     "S2", ""),
    ("not_estimable", "Not estimable (missing-value marker)",
     "jinhua_tables/jinhua_index_definitions.csv",
     "Missing-value marker where a stratum cannot be estimated; not a zero count.",
     "S6", "Displayed as \"Not estimable\" in the result table."),
    ("evd_duration_n / median_evd_duration_days", "EVD dwell days (not reconstructable)",
     "v2_tables/v2_pe_*.csv; jinhua_tables/jinhua_evd_dwell_feasibility.csv",
     "Paired EVD insertion/removal timestamps are unavailable; dwell days were not computed.",
     "S2, S10", "Not estimable locally; hospital/ICU LOS are not substituted."),

    # --- Procedure itemids ---
    ("225456, 226475, 229519, 229520", "MIMIC EVD insertion procedureevent itemids",
     "MIMIC-IV 3.1 hosp/icu/procedureevents.csv (Methods)",
     "Procedure-event itemids identifying EVD insertion.",
     "main Methods", ""),
    ("227711", "MIMIC EVD removal itemid",
     "MIMIC-IV 3.1 hosp/icu/procedureevents.csv (Methods)",
     "Procedure-event itemid for EVD removal; recorded for too few stays to compute dwell days.",
     "main Methods, S10", ""),

    # --- Positive-stratum definition labels ---
    ("Def_A_repeat_concordant_isolate", "Def A: repeat concordant isolate",
     "jinhua_tables/jinhua_index_definitions.csv",
     "Repeat culture with the same organism.",
     "S6", ""),
    ("Def_B_repeat_plus_CSF_inflammation", "Def B: repeat plus CSF inflammation",
     "jinhua_tables/jinhua_index_definitions.csv",
     "Repeat isolate plus CSF inflammatory indices; not estimable for Jinhua.",
     "S6", ""),
    ("Def_C_single_isolate_exploratory", "Def C: exploratory single isolate",
     "jinhua_tables/jinhua_index_definitions.csv",
     "Single exploratory isolate; possible contamination.",
     "S6", ""),
    ("evd_tier1_surgery", "EVD evidence Tier 1: surgery record",
     "jinhua_tables/jinhua_cohort_flag_dictionary.csv",
     "Explicit EVD in the operation/surgical/anesthesia record, excluding shunt/third ventriculostomy/Omaya/lumbar.",
     "S7", ""),
    ("evd_tier2_order", "EVD evidence Tier 2: nursing order",
     "jinhua_tables/jinhua_cohort_flag_dictionary.csv",
     "EVD nursing routine order in orders.csv.",
     "S7", ""),
    ("evd_tier3_mrtext", "EVD evidence Tier 3: medical-record text",
     "jinhua_tables/jinhua_cohort_flag_dictionary.csv",
     "Complaint/main diagnosis EVD post-op text only.",
     "S7", ""),
    ("evd_any_verified", "Verified EVD (Tier 1 or Tier 2)",
     "jinhua_tables/jinhua_cohort_flag_dictionary.csv",
     "Tier 1 OR Tier 2 structured evidence.",
     "S7", ""),

    # --- Antibiotic exposure / route ---
    ("systemic", "Systemic antibiotic exposure",
     "jinhua_tables/jinhua_index_antibiotic_exposure.csv; jinhua_tables/jinhua_antibiotic_generic.csv",
     "Systemic antibiotics (IV/NG/PO/SC/IM etc.).",
     "S6", "Medication is treatment/sampling background, not an infection label."),
    ("intrathecal / IT_intrathecal", "Intrathecal/intraventricular route",
     "jinhua_tables/jinhua_antibiotic_generic.csv; jinhua_tables/jinhua_it_antibiotic.csv",
     "Intrathecal/intraventricular medication route.",
     "S6", ""),
    ("topical_non_systemic", "Topical non-systemic route",
     "jinhua_tables/jinhua_med_by_route.csv",
     "Topical non-systemic route.",
     "S6", ""),
    ("unspecified_other", "Unspecified/other route",
     "jinhua_tables/jinhua_med_by_route.csv",
     "Route unspecified or other.",
     "S6", ""),
    ("routes_included", "Routes included",
     "jinhua_tables/jinhua_index_antibiotic_exposure.csv",
     "Route string list for the exposure class.",
     "S6", ""),
    ("generic", "Generic antibiotic name",
     "jinhua_tables/jinhua_antibiotic_generic.csv",
     "Drug generic name.",
     "S6", ""),
    ("ab_name", "Antimicrobial name (AST)",
     "data/upstream_small/mimic_ast.csv",
     "Antimicrobial tested in the AST table.",
     "S3", ""),

    # --- Organism / provenance ---
    ("org_norm", "Normalized organism name",
     "data/upstream_small/mimic_pathogens.csv",
     "Normalized organism label reported per isolate row.",
     "S3", ""),
    ("old171_n", "Legacy bridge list size",
     "jinhua_tables/jinhua_bridge_old171.csv",
     "Total legacy bridge list n=171.",
     "S7", ""),
    ("old171_T1_surgery", "Legacy Tier 1 surgery count",
     "jinhua_tables/jinhua_bridge_old171.csv",
     "Legacy list subjects with Tier 1 surgery evidence.",
     "S7", ""),
    ("old171_T2_order_nursing", "Legacy Tier 2 order/nursing count",
     "jinhua_tables/jinhua_bridge_old171.csv",
     "Legacy list subjects with Tier 2 order/nursing evidence.",
     "S7", ""),
    ("old171_T3_mrtext", "Legacy Tier 3 record-text count",
     "jinhua_tables/jinhua_bridge_old171.csv",
     "Legacy list subjects with Tier 3 record-text evidence only.",
     "S7", ""),
    ("old171_verified_T1or2", "Legacy verified Tier 1/2 count",
     "jinhua_tables/jinhua_bridge_old171.csv",
     "Legacy list subjects with Tier 1 or Tier 2 structured evidence; 76/171.",
     "S7", ""),
    ("accession", "GEO archive accession",
     "data/geo_tables/geo_dataset_audit.csv",
     "Public transcriptomic archive accession for the data-gap audit.",
     "S8", "Provenance only; not an analysis result."),
    # --- eICU feasibility aggregate fields ---
    ("cohort_n (eICU)", "eICU cohort size",
     "data/upstream_small/eicu_cascade.csv",
     "Adult SAH ventriculostomy cohort deduplicated by health-system stay; n=150.",
     "S1, Table 2", ""),
    ("ever_csf_cultured_n", "Ever CSF-cultured patients",
     "data/upstream_small/eicu_cascade.csv",
     "Stays with at least one CSF microLab record; n=2.",
     "S1, Table 2", "One explicit no-growth specimen; one unresolved Other; neither confirmed culture-negative."),
    ("csf_micro_rows", "CSF microbiology rows",
     "data/upstream_small/eicu_cascade.csv",
     "CSF microLab rows in the cohort; n=8.",
     "S1, Results", ""),
    ("csf_micro_lab_positive_patients", "Named-isolate patients",
     "data/upstream_small/eicu_cascade.csv",
     "Patients with a named CSF isolate; 0 in this cohort.",
     "S1, Table 2", "No-growth, Other, mixed flora and morphology labels are not named isolates."),
    ("code_infection_patients_n", "Infection-code patients",
     "data/upstream_small/eicu_cascade.csv",
     "Patients with meningitis/ventriculitis/meningoencephalitis/abscess diagnosis strings; n=7.",
     "S1, Results", "Descriptive coding only; not a clinical adjudication."),
    ("code_and_lab_positive", "Code-and-culture overlap",
     "data/upstream_small/eicu_cascade.csv",
     "Patients both infection-coded and CSF isolate-positive; n=0.",
     "S1, Results", ""),
    ("stays_without_any_microLab_row", "Stays with no microbiology record",
     "source_audit/eicu_source_audit_summary_v2_5.json",
     "Stays with no microLab row at any site; n=146.",
     "S1", "Part of the 148 without a recorded CSF culture."),
    ("stays_with_nonCSF_micro_only", "Stays with non-CSF cultures only",
     "source_audit/eicu_source_audit_summary_v2_5.json",
     "Stays whose microbiology records are non-CSF only; n=2.",
     "S1", "Non-CSF isolates are outside the CSF isolate tally."),
]

# --- CSV ---
with open(CSV_OUT, "w", encoding="utf-8-sig", newline="") as f:
    w = csv.writer(f)
    w.writerow(HEADERS)
    w.writerows(ROWS)

# --- XLSX ---
wb = Workbook()
ws = wb.active
ws.title = "variable_dictionary"
ws.append(HEADERS)
for r in ROWS:
    ws.append(list(r))

header_fill = PatternFill("solid", fgColor="5B9BD5")
line = Side(style="thin", color="B8C7D9")
for c in ws[1]:
    c.fill = header_fill
    c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
widths = [28, 34, 34, 50, 22, 30]
for i, wdt in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = wdt
for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    for c in row:
        c.font = Font(name="Arial", size=10)
        c.alignment = Alignment(vertical="top", wrap_text=True)
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:F{ws.max_row}"
# Landscape, fit to one page wide (printing convenience only; no data change).
ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
ws.page_setup.orientation = "landscape"
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0

wb.save(XLSX_OUT)
print("saved", CSV_OUT.name, "rows=", len(ROWS))
print("saved", XLSX_OUT.name, "rows=", len(ROWS))
