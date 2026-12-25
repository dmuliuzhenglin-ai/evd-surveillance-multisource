# GitHub release privacy scan

- Repository root: `.` (repository root)
- Scan date: 2026-12-25
- Files scanned: **87**
- Total bytes: **762071**
- Clean for public release: **YES**
- Blocking files: **0**

## Rules applied

- Whitelisted public author emails: `jyin@dmu.edu.cn`, `liuzl02@dmu.edu.cn`, `zhangwh05@dmu.edu.cn`
- Cloud/GitHub tokens, private keys, passwords, connection strings, CN mobile numbers and national-ID patterns are blockers.
- Concrete private local root paths are blockers; private intermediate/roster/master names appearing only in code deny-lists or audit prose are recorded as reviewable references.
- Schema field names (`subject_id`, `hadm_id`, `stay_id`, `patientunitstayid`, ...) appearing in code or dictionary text are expected schema references, not patient identifier values; no corresponding data file or real ID value is shipped.

## Schema field-name references (code/dictionary only)

`hadm`, `hadm_id`, `itemid`, `patientunitstayid`, `stay_id`, `subject`, `subject_id`

## Data tables: sheets, rows, columns, headers

### `audit/availability_summary.csv`
- rows: 25; columns: 8
- headers: cohort, timeline_category, metric, n, denominator, pct, grade, missing_fields

### `data/geo_tables/geo_dataset_audit.csv`
- rows: 10; columns: 20
- headers: accession, citation, title, url, organism, age_group, compartment, disease_definition, control_definition, n_by_group, assay, platform, processed_file_type, processed_availability, batch_notes, infection_definition, relevance_to_evd, decision, reason, accessed_date
- benign reference digits: PMID ['23512133', '23515576', '31443725', '33382973', '36119025', '40633592', '40795373'], date []

### `data/upstream_small/eicu_cascade.csv`
- rows: 1; columns: 10
- headers: source, cohort_n, ever_csf_cultured_n, ever_csf_cultured_pct, csf_micro_rows, csf_micro_lab_positive_patients, code_infection_patients_n, code_and_lab_positive, lab_positive_not_code, code_positive_not_lab

### `data/upstream_small/mimic_abx_by_cohort.csv`
- rows: 53; columns: 3
- headers: drug, patients_all, patients_pe

### `data/upstream_small/mimic_ast.csv`
- rows: 22; columns: 6
- headers: ab_name, tested, S, I, R, susceptible_pct

### `data/upstream_small/mimic_cascade.csv`
- rows: 2; columns: 11
- headers: cohort_definition, cohort_n, ever_cultured_n, ever_cultured_pct, csf_specimens_n, specimens_per_cohort_patient, specimens_per_cultured_patient, positive_specimens_n, positive_patients_n, true_infection_patients_n, possible_contamination_patients_n

### `data/upstream_small/mimic_outcomes_by_group.csv`
- rows: 6; columns: 10
- headers: cohort_definition, group, n, deaths, death_pct, death_wilson95, median_hosp_los, iqr_hosp_los, median_icu_los, iqr_icu_los

### `data/upstream_small/mimic_pathogens.csv`
- rows: 13; columns: 4
- headers: org_norm, isolate_rows, specimens, patients

### `data/upstream_small/secondary_sources_inventory.csv`
- rows: 3; columns: 4
- headers: source, availability_status, note, detail

### `data/upstream_small/summary_metrics.csv`
- rows: 3; columns: 15
- headers: source, cohort_definition, cohort_n, ever_cultured_n, ever_cultured_pct, ever_cultured_wilson95, csf_specimens_n, positive_specimens_n, positive_patients_n, positive_pct, positive_wilson95, true_infection_n, contamination_n, true_infection_per_100_cultured, true_infection_per_100_specimens

### `data/upstream_small/table1_baseline.csv`
- rows: 6; columns: 4
- headers: Characteristic, MIMIC-IV_PE, MIMIC-IV_all, eICU-CRD

### `jinhua_tables/cross_center_funnel.csv`
- rows: 6; columns: 12
- headers: source, cohort_n, unknown_n, culture_negative_n, culture_positive_n, positive_specimens, isolate_rows, distinct_organisms, ast_rows, ast_patients, positive_wilson95, caveat

### `jinhua_tables/jinhua_antibiotic_exposure_summary.csv`
- rows: 12; columns: 5
- headers: cohort, exposure_class, prescriptions, patients, routes_included

### `jinhua_tables/jinhua_antibiotic_generic.csv`
- rows: 103; columns: 5
- headers: cohort, generic, route, prescriptions, patients

### `jinhua_tables/jinhua_bridge_old171.csv`
- rows: 12; columns: 2
- headers: metric, n

### `jinhua_tables/jinhua_cohort_audit.csv`
- rows: 12; columns: 3
- headers: definition, n_admissions, n_subjects

### `jinhua_tables/jinhua_cohort_flag_dictionary.csv`
- rows: 12; columns: 2
- headers: flag, definition

### `jinhua_tables/jinhua_csf_lab_availability.csv`
- rows: 3; columns: 14
- headers: cohort, cohort_n, glucose_patients, glucose_pct, protein_patients, protein_pct, chloride_patients, chloride_pct, wbc_nucleated_patients, wbc_nucleated_pct, segmented_neutrophil_patients, segmented_neutrophil_pct, mononuclear_patients, mononuclear_pct

### `jinhua_tables/jinhua_death_consistency.csv`
- rows: 4; columns: 9
- headers: cohort, n, fp_die, mr_disease_outcome_die, mr_expire_flag_yes, fp_vs_mr_die_agreement, fp_vs_expire_agreement, disagree_fp_die_mr_alive, disagree_fp_alive_mr_die

### `jinhua_tables/jinhua_evd_dwell_feasibility.csv`
- rows: 4; columns: 2
- headers: item, note

### `jinhua_tables/jinhua_index_antibiotic_exposure.csv`
- rows: 12; columns: 6
- headers: cohort, unit, exposure_class, prescriptions, patients, routes_included

### `jinhua_tables/jinhua_index_antibiotic_generic.csv`
- rows: 103; columns: 5
- headers: cohort, generic, route, prescriptions, patients

### `jinhua_tables/jinhua_index_csf_lab_availability.csv`
- rows: 3; columns: 15
- headers: cohort, unit, cohort_n, glucose_patients, glucose_pct, protein_patients, protein_pct, chloride_patients, chloride_pct, wbc_nucleated_patients, wbc_nucleated_pct, segmented_neutrophil_patients, segmented_neutrophil_pct, mononuclear_patients, mononuclear_pct

### `jinhua_tables/jinhua_index_definitions.csv`
- rows: 9; columns: 7
- headers: cohort, definition, n, deaths, death_pct, median_hosp_los, note

### `jinhua_tables/jinhua_index_denominator_audit.csv`
- rows: 3; columns: 16
- headers: cohort, unit, cohort_n, csf_specimens_key1, csf_specimens_key2, positive_specimens, positive_patients, isolate_rows, unique_organisms, ast_csf_rows, ast_csf_patients, systemic_rx, systemic_patients, it_rx, it_patients, lab_glucose_pct

### `jinhua_tables/jinhua_index_pathogen_audit.csv`
- rows: 3; columns: 18
- headers: scope, unit, cohort_n, csf_rows, csf_culture_pkg_rows, csf_specimens_key1, csf_specimens_key2, positive_specimens, positive_patients, isolate_rows, unique_organisms, repeat_isolate_patients, multi_isolate_specimens, ast_csf_rows, ast_csf_patients, ast_s, ast_i, ast_r

### `jinhua_tables/jinhua_it_antibiotic.csv`
- rows: 4; columns: 5
- headers: cohort, generic, route, prescriptions, patients

### `jinhua_tables/jinhua_med_by_route.csv`
- rows: 27; columns: 4
- headers: cohort, route, prescriptions, patients

### `jinhua_tables/jinhua_pathogen_denominator_audit.csv`
- rows: 5; columns: 17
- headers: scope, micro_rows_total, csf_rows, csf_culture_pkg_rows, csf_specimens_key1, csf_specimens_key2, positive_specimens, positive_patients, isolate_rows, unique_organisms, repeat_isolate_patients, multi_isolate_specimens, ast_csf_rows, ast_csf_patients, ast_s, ast_i, ast_r

### `jinhua_tables/jinhua_patient_level_all_admissions_sensitivity.csv`
- rows: 12; columns: 9
- headers: cohort, unit, group, n, deaths, death_pct, death_wilson95, median_hosp_los_days, iqr_hosp_los_days

### `jinhua_tables/jinhua_patient_level_three_group.csv`
- rows: 12; columns: 13
- headers: cohort, unit, group, n, deaths, death_pct, death_wilson95, male_n, male_pct, median_age, iqr_age, median_hosp_los_days, iqr_hosp_los_days

### `jinhua_tables/jinhua_positive_definitions_outcomes.csv`
- rows: 9; columns: 8
- headers: cohort, definition, n, deaths, death_pct, median_hosp_los, iqr_hosp_los, note

### `jinhua_tables/jinhua_specimen_category_breakdown.csv`
- rows: 4; columns: 9
- headers: scope, csf_rows, csf_culture_pkg_rows, dedup_specimens, positive_specimens, no_growth_specimens, smear_only_specimens, smear_morphology_rows, no_growth_rows

### `jinhua_tables/jinhua_subject_audit.csv`
- rows: 3; columns: 4
- headers: cohort, admissions, subjects, subjects_with_multiple_admissions

### `jinhua_tables/jinhua_three_group_outcomes.csv`
- rows: 12; columns: 12
- headers: cohort, group, n, deaths, death_pct, death_wilson95, male_n, male_pct, median_age, iqr_age, median_hosp_los_days, iqr_hosp_los_days

### `v2_tables/v2_code_metrics_culture_reference.csv`
- rows: 2; columns: 17
- headers: cohort_definition, cultured_n, culture_positive_ref, culture_negative_ref, TP, FP, FN, TN, sensitivity, sensitivity_wilson95, specificity, specificity_wilson95, PPV, PPV_wilson95, NPV, NPV_wilson95, reference_note

### `v2_tables/v2_full_cohort_code_overlap.csv`
- rows: 2; columns: 9
- headers: cohort_definition, cohort_n, code_positive_total, culture_positive_total, code_pos_and_culture_pos, code_pos_culture_neg_cultured, code_pos_uncultured, culture_pos_code_neg, note

### `v2_tables/v2_pathogen_denominator_audit.csv`
- rows: 2; columns: 12
- headers: cohort_definition, cohort_n, positive_patients, positive_specimen_rows, isolate_rows, distinct_organisms, repeat_concordant_patient_org_pairs, repeat_concordant_patients, multi_strain_patients, ast_test_rows, ast_patients, denominator_note

### `v2_tables/v2_pe_positive_definitions_outcomes.csv`
- rows: 5; columns: 12
- headers: group, n, deaths, death_pct, death_wilson95, median_hosp_los, iqr_hosp_los, median_icu_los, iqr_icu_los, evd_duration_n, median_evd_duration_days, iqr_evd_duration_days

### `v2_tables/v2_pe_positive_vs_cultured_negative_tests.csv`
- rows: 3; columns: 18
- headers: outcome, n_positive, n_cultured_negative, median_positive, median_cultured_negative, median_difference_pos_minus_neg, mw_U, mw_p_two_sided, rank_biserial, cliffs_delta, bootstrap_median_diff_95pct_ci, bootstrap_seed, bootstrap_n, interpretation, deaths_positive, deaths_cultured_negative, fisher_exact_OR, fisher_exact_p
- benign reference digits: PMID ['20261224'], date ['20261224']

### `v2_tables/v2_pe_three_group_outcomes.csv`
- rows: 4; columns: 12
- headers: group, n, deaths, death_pct, death_wilson95, median_hosp_los, iqr_hosp_los, median_icu_los, iqr_icu_los, evd_duration_n, median_evd_duration_days, iqr_evd_duration_days

### `v2_tables/v2_uncultured_code_status.csv`
- rows: 2; columns: 5
- headers: cohort_definition, uncultured_n, uncultured_code_positive, uncultured_code_negative, classification

### `variable_dictionary_v2_5.csv`
- rows: 68; columns: 6
- headers: original_field, human_readable_label, source_table, definition, used_in, notes

### `variable_dictionary_v2_5.xlsx`
- sheet `variable_dictionary`: rows 68, columns 6; headers: original_field, human_readable_label, source_table, definition, used_in, notes

## Reviewable filenames (aggregate group tables)

Files whose name carries `patient_level`, `micro`, `encounter` or `token` are group-level aggregates; per-file rows/columns/headers are listed above. No subject/encounter-level detail or event rows are included.

- `jinhua_tables/jinhua_patient_level_all_admissions_sensitivity.csv` — reviewable:patient_level
- `jinhua_tables/jinhua_patient_level_three_group.csv` — reviewable:patient_level
- `LICENSE_NOTE.md` — reviewable:note

## Blocking findings

None. No credential, private path, identity-column data file, or real identifier value was detected.
