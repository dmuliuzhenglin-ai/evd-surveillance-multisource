# evd-surveillance-multisource

Code, aggregate backing tables and reproducibility scripts for the v2.5 closeout of a
multi-database descriptive study of external ventricular drain (EVD) coding, CSF culture
ascertainment and infection-surveillance denominators.

## Study scope

This repository accompanies the manuscript:

> **Culture Ascertainment and Infection-Surveillance Denominators in EVD-Coded and Broader
> Neurosurgical Cohorts: A Multi-Database Descriptive Study** (v2.5 closeout, 2026-12-25).

The work is an observational, side-by-side descriptive analysis across MIMIC-IV 3.1, the
eICU-CRD 2.0 and a single-center neurosurgical (Jinhua NSICU) dataset. It traces the
ascertainment chain from cohort identification through CSF culture yield, pathogen and
resistance description, antimicrobial exposure, coding labels and descriptive outcomes.

The study makes **no** infection-incidence estimate, diagnostic-accuracy claim, treatment-effect
estimate, pooled cross-center rate or causal/adjusted model. Code-versus-isolate agreement
proportions are reported only among ever-cultured patients and are not a diagnostic performance
measure against clinical adjudication. Uncultured events are unknown rather than culture-negative.
No adjusted or causal length-of-stay model was fitted; only unadjusted descriptive
Mann–Whitney/bootstrap results are retained.

## Authors

- Zhenglin Liu, MD — Department of Neurosurgery, The Second Affiliated Hospital of Dalian Medical
  University, Dalian, Liaoning, China; ORCID 0009-0009-1964-8337; liuzl02@dmu.edu.cn
- Wuhao Zhang — Department of Neurosurgery, The Second Affiliated Hospital of Dalian Medical
  University, Dalian, Liaoning, China; ORCID 0009-0003-9828-2244; zhangwh05@dmu.edu.cn
- Jian Yin, MD — Department of Neurosurgery, The Second Affiliated Hospital of Dalian Medical
  University, Dalian, Liaoning, China; Shenzhen Hospital of Southern Medical University, Shenzhen,
  Guangdong, China; **corresponding author**, jyin@dmu.edu.cn

## Repository URL

Repository URL: https://github.com/dmuliuzhenglin-ai/evd-surveillance-multisource

Release tag: `v2.5.0` — https://github.com/dmuliuzhenglin-ai/evd-surveillance-multisource/tree/v2.5.0

(No DOI is assigned; the GitHub release tag is the public code snapshot.)

## Directory structure

```
evd-surveillance-multisource/
├── README.md                         # this file
├── LICENSE_NOTE.md                   # reuse terms reserved; no open-source license selected yet
├── requirements.txt                   # Python third-party dependencies
├── .gitignore
├── build/                            # v2.5 manuscript/supplement/cover/dictionary builders
│   ├── build_manuscript_v2_5.py
│   ├── build_supplement_v2_5.py
│   ├── build_coverletter_v2_5.py
│   ├── build_author_packet_v2_5.py
│   ├── build_readiness_v2_5.py
│   ├── build_variable_dictionary_v2_5.py
│   └── package_release_v2_5.py
├── validation/                       # reproducible checkers and machine-readable validation records
│   ├── check_final_consistency.py
│   ├── enumerate_csv_fields.py
│   ├── enumerate_raw_values.py
│   ├── scan_deliverables_funding_ethics.py
│   ├── verify_packet_readiness.py
│   ├── build_manifest_v2_5.py
│   └── *.json                       # deterministic audit/validation records from the v2.5 closeout
├── Figures/                          # Fig1–Fig4 PNG/PDF pairs
├── v2_tables/                        # MIMIC aggregate cohort/outcome/audit CSV tables
├── jinhua_tables/                    # Jinhua single-center aggregate CSV tables (group-level only)
├── data/
│   ├── upstream_small/               # MIMIC/eICU small aggregate backing CSVs
│   ├── geo_tables/                   # GEO transcriptome audit metadata (CSV/JSON)
│   └── references_vancouver.md       # Vancouver reference list reproducible from PubMed records
├── audit/                            # public aggregate audit summaries and model-gate notes
├── variable_dictionary_v2_5.csv      # raw-field ↔ formal-label dictionary (68 rows, 6 columns)
├── variable_dictionary_v2_5.xlsx
└── release_audit/                     # privacy scan report and reproducible scan script
```

## Environment

- Python 3.10+ (developed on Windows; scripts use only the Python standard library plus the
  dependencies below).
- Third-party packages:

  ```
  python-docx
  openpyxl
  ```

  Install with:

  ```
  pip install -r requirements.txt
  ```

- No R scripts are included in this release. No database driver, DuckDB, pandas or machine-learning
  dependency is required to run the checked-in builders and aggregate checks.

## Reproduction order

1. Install dependencies: `pip install -r requirements.txt`.
2. From the repository root, rebuild the derived documents and dictionary:
   - `python build/build_variable_dictionary_v2_5.py` — regenerate the CSV/XLSX dictionary.
   - `python build/build_manuscript_v2_5.py` — regenerate the main manuscript DOCX from the aggregate
     tables under `v2_tables/`, `jinhua_tables/` and `data/upstream_small/`.
   - `python build/build_supplement_v2_5.py` — regenerate the supplementary materials DOCX.
   - `python build/build_coverletter_v2_5.py`, `build_author_packet_v2_5.py`,
     `build_readiness_v2_5.py` regenerate the remaining submission-facing documents.
3. Run the deterministic checks under `validation/`; the `.json` records there are the v2.5
   closeout audit outputs (word/OXML audit summaries, consistency checks, funding/ethics scans and
   manifest hashes).

The closeout packaging script `build/package_release_v2_5.py` preserves the original v2.5 allow/deny
boundary; it was run against the closeout tree and is retained for reference.

## Input data access and redistribution boundary

- **MIMIC-IV 3.1** and **eICU-CRD 2.0** are de-identified, access-controlled databases distributed
  through PhysioNet. Access requires credentialed PhysioNet training and acceptance of the
  relevant data-use agreement (DUA). The restricted raw tables are **not** redistributed in this
  repository.
- The **Jinhua NSICU** single-center data are not shipped here. Only group-level aggregate tables
  (counts, percentages, medians, IQRs) that entered the v2.5 manuscript and supplement are
  included. Patient-level master tables, encounter/roster mappings, event-level detail and notes
  remain local and are excluded from this package.
- This repository contains **no** raw gz/csv extracts, patient-level derived tables,
  admission/encounter mappings, note fragments, credentials, connection strings or access tokens.
- Schema field names such as `subject_id`, `hadm_id`, `stay_id` or `patientunitstayid` appear only
  as identifier schema references in the code; no corresponding real identifier values are included.

## Data and code availability

The analysis code and group-level aggregate backing tables are archived in this repository at tag
`v2.5.0`: https://github.com/dmuliuzhenglin-ai/evd-surveillance-multisource/tree/v2.5.0
Restricted MIMIC-IV/eICU raw data are available from PhysioNet under credentialed access; the
Jinhua local source tables are not publicly redistributed. If the journal requires a persistent
archived snapshot with a DOI, a Zenodo deposit may be linked from the repository release after
explicit authorization.

## Limitations and guardrails retained from the manuscript

- Uncultured events are not labeled infection-negative.
- Culture reference is the microbiology record; codes and single isolates are not confirmed
  infection.
- Cross-center cohorts are reported side by side and are not pooled or meta-analyzed.
- eICU clinical infection adjudication, EVD insertion/removal timestamps and catheter-days are not
  reconstructable from the available tables; the two ever-CSF-cultured eICU encounters are not
  classified as confirmed culture-negative.
- No adjusted/causal LOS model was fitted; positive strata are sparse.

## License

See `LICENSE_NOTE.md`. No open-source license file has been selected by the author yet; the
repository is released for public code viewing only, and reuse terms remain reserved until a
license is added.
