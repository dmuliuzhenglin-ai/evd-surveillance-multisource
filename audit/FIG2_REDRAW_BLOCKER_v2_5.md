# Figure 2 Dual-Panel Redraw — Blocker Record (ARIC v2.5 Closeout)

- Date: 2026-12-25
- Scope: SPEC v2.5 §7 — two-panel/faceted pathogen figure for the MIMIC PE timestamped cohort and the broad descriptive cohort.
- Decision: **Blocked.** The v2.4 `Fig2_pathogens.png` / `Fig2_pathogens.pdf` are retained unchanged; no dual-panel figure was generated.

## 1. What the locked aggregate CSVs do support

| Source | Locked content |
|---|---|
| `manuscript/data/upstream_small/mimic_pathogens.csv` | Broad-cohort per-organism table only: 13 normalized organism categories; isolate rows / specimens / patients per category. Isolate-row total 255; positive patients 34 (union across organisms). |
| `manuscript/v2_tables/v2_pathogen_denominator_audit.csv` | Cohort-level totals only: PE cohort n=150, positive patients 14, positive specimen rows 32, isolate rows 129, distinct organisms 10, AST test rows 114, AST patients 11; broad cohort n=354, positive patients 34, positive specimen rows 67, isolate rows 255, distinct organisms 16, AST rows 228, AST patients 29. |
| `manuscript/data/upstream_small/mimic_ast.csv` | Broad-cohort AST table; no PE split. |

The v2.4 Figure 2 was built from `mimic_pathogens.csv` (broad cohort only); the original locked pipeline script (`clinical/scripts/20_tables_figures.py`, Fig 2 block) never produced a PE per-organism aggregate.

## 2. What is missing for a faithful PE panel

1. **No locked PE per-organism aggregate exists.** No v2.1/v2.3/v2.4 locked aggregate CSV contains organism-level isolate-row, specimen, or patient counts for the PE cohort. The PE-only figures would have to be re-derived from the patient-level isolate master (subject/encounter-level rows, not shipped in this package) joined to the patient master.
2. **Patient-level detail is excluded from the public package.** Per the release boundary, subject/hadm-level mappings and isolate detail are confined to the private manual-review package; a PE panel would rest on明细 that cannot be shipped as source data.
3. **Category normalization does not reconcile to the locked audit.** The locked audit counts distinct organisms on the raw `org_clean` label (PE 10, broad 16). Applying the delivered `org_norm` normalization to the PE isolate rows collapses the PE cohort to 8 normalized categories, and the per-organism specimen count derived from the isolate master (33) does not match the locked PE positive specimen rows (32). No locked per-category PE table is available to validate these category-level numbers.
4. **Per-organism patient bars are non-additive.** The locked broad table counts patients per organism; patients with multiple organisms recur across categories. The PE panel cannot be cross-checked against a locked PE union-patient count at category level.

## 3. Reproducibility check performed (aggregate totals only)

Joined the patient master (`evd_pe=True`, n=150) to the isolate master and reconciled against `v2_pathogen_denominator_audit.csv`:

- PE cohort: isolate rows 129 (locked 129, match); positive patients 14 (locked 14, match); distinct organisms on `org_clean` 10 (locked 10, match).
- Broad cohort: isolate rows 255 (locked 255, match); positive patients 34 (locked 34, match); distinct organisms on `org_clean` 16 (locked 16, match).

Aggregate totals reconcile, but the category-level PE distribution does not appear in any locked aggregate and cannot be regenerated without patient-level明细 and a normalization that was never locked.

## 4. Action taken

- Retained v2.4 `manuscript/Figures/Fig2_pathogens.png` and `Fig2_pathogens.pdf`; no overwrite.
- Main manuscript Figure 2 legend and in-text reference remain the v2.4 broad-cohort wording; the PE-subset counts continue to be reported in Table 3 and the Results text only.
- No patient-level data were emitted to any public deliverable.
- A future faithful redraw would require a locked, published PE per-organism aggregate CSV (isolate rows, specimens, patients per organism, with the organism normalization and specimen deduplication rule fixed) before the PE panel can be plotted.

## 5. Cohort relationship note

The PE timestamped cohort (n=150) is nested within the broad procedure/ICD cohort (n=354); they are not independent replication cohorts. If a future dual-panel figure is produced, the legend must state that the two panels are nested/overlapping and are not independent replication cohorts.
