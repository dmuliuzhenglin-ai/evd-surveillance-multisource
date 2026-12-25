# Pre-specified Exploratory Adjusted LOS Analysis Plan (Not Executed)

- Version: `v2.5-closeout-20261225`
- Status: **BLOCKED by feasibility gate** — see `../CLINICAL_TIMELINE_FEASIBILITY_v2_5.md` §5 and `gate_summary.json`. No adjusted model was fitted; this plan records the pre-specified design and the reasons it could not be estimated.

## 1. Cohort
- Primary: MIMIC PE timestamped n=150 (culture-positive n=14, culture-negative/ever-cultured n=97, unknown n=39).
- Sensitivity: MIMIC broad n=354 (isolate-positive n=34).
- Jinhua: not eligible for an ICU-LOS adjusted model (no ICU LOS field, no severity grade, n=12 positives).

## 2. Exposure
- Locked isolate culture-positive flag (imperfect proxy), **not** an adjudicated infection endpoint.
- Discordant code-positive/culture-negative and code-negative/culture-positive subjects would be reported separately; uncultured subjects remain unknown and are not treated as culture-negative.

## 3. Outcomes
- ICU LOS (days) and hospital LOS (days), as descriptive continuous outcomes. Death handled separately; no cause-specific or competing-risk model assumed.

## 4. Candidate covariates (pre-exposure where available)
- Demographics: age, sex, race, insurance, admission type.
- Comorbidity: htn, dm, cad, af, ckd, copd.
- Resource/treatment: vasopressor, intubation, tracheostomy, RRT — only if a pre-exposure anchor can be verified.
- Severity/SAH grade: required but absent locally (APACHE/SAPS/GCS, Hunt-Hess/Fisher).

## 5. Planned model (had gate passed)
- Descriptive: median and IQR by exposure; unadjusted Mann–Whitney and bootstrap median-difference intervals (already preserved from v2.4).
- Adjusted: log-LOS linear model or discrete-time survival model with the enumerated covariates, reported only if convergence, no quasi-complete separation, adequate positive-stratum size, and stable coefficients are demonstrated. Sensitivity: exclusion of unknown/uncultured; broad-cohort refit.

## 6. Why it was not estimated
- Positive stratum too small (14 PE / 34 broad; 3 positive deaths).
- No validated baseline severity or SAH grade; treatment/resource variables not reliably pre-exposure.
- Exposure is an imperfect isolate proxy with unresolved code–culture discordance.
- Confounding by indication/severity and differential sampling intensity cannot be controlled; no catheter-days measure.
- Expected separation on death and unstable LOS coefficients; an adjusted coefficient/HR/OR would not be interpretable.

## 7. Re-estimation triggers
Proceed only after the required data listed in `../CLINICAL_TIMELINE_FEASIBILITY_v2_5.md` §5.4 are available and the gate is re-run; all design choices above remain pre-specified and must not be changed after inspecting results.
