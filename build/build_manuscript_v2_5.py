# -*- coding: utf-8 -*-
"""Build the ARIC v2.5 closeout main manuscript DOCX.

Phase-1 changes over the frozen v2.4 baseline: title, keywords, cohort-boundary wording
(EVD-coded; verified EVD subgroup n=146 distinguished; broad n=1,238 and legacy n=171 are
broader neurosurgical cohorts), and the finalized funding/ethics declarations under the
user's 2026-12-25 instruction (SPEC v2.5 §11). All locked denominators, TP/FP/FN/TN,
percentages, medians, IQRs, P values, CIs, availability counts, reference entries, citation
numbering, author facts and figure binaries are unchanged. No new causal, diagnostic-accuracy,
treatment-effect or pooled-incidence claim is added.
"""
import os, re, csv
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
MANU = os.path.dirname(HERE)
FIG = os.path.join(MANU, "Figures")
TBL = os.path.join(MANU, "v2_tables")
JHT = os.path.join(MANU, "jinhua_tables")
UP = os.path.join(MANU, "data", "upstream_small")
REF_MD = os.path.join(MANU, "data", "references_vancouver.md")
OUT = os.path.join(MANU, "EVD_surveillance_ARIC_manuscript_v2_5_closeout_20261225.docx")

def read_csv(path):
    with open(path, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))

# ---- locked aggregates ----
three = {r["group"]: r for r in read_csv(os.path.join(TBL, "v2_pe_three_group_outcomes.csv"))}
code = {r["cohort_definition"]: r for r in read_csv(os.path.join(TBL, "v2_code_metrics_culture_reference.csv"))}
unc = {r["cohort_definition"]: r for r in read_csv(os.path.join(TBL, "v2_uncultured_code_status.csv"))}
overlap = {r["cohort_definition"]: r for r in read_csv(os.path.join(TBL, "v2_full_cohort_code_overlap.csv"))}
pathog = {r["cohort_definition"]: r for r in read_csv(os.path.join(TBL, "v2_pathogen_denominator_audit.csv"))}

jh_three = {(r["cohort"], r["group"]): r for r in read_csv(os.path.join(JHT, "jinhua_patient_level_three_group.csv"))}
jh_subj = {r["cohort"]: r for r in read_csv(os.path.join(JHT, "jinhua_subject_audit.csv"))}
jh_path = {r["scope"]: r for r in read_csv(os.path.join(JHT, "jinhua_index_pathogen_audit.csv"))}
jh_funnel = read_csv(os.path.join(JHT, "cross_center_funnel.csv"))
jh_abx = {(r["cohort"], r["exposure_class"]): r for r in read_csv(os.path.join(JHT, "jinhua_index_antibiotic_exposure.csv"))}
jh_lab = {r["cohort"]: r for r in read_csv(os.path.join(JHT, "jinhua_index_csf_lab_availability.csv"))}
base = {r["Characteristic"]: r for r in read_csv(os.path.join(UP, "table1_baseline.csv"))}
cascade = {r["cohort_definition"]: r for r in read_csv(os.path.join(UP, "mimic_cascade.csv"))}
eicu = read_csv(os.path.join(UP, "eicu_cascade.csv"))[0]

# locked-number assertions against copied aggregates
assert three["not_cultured_unknown"]["n"] == "39" and three["csf_culture_negative"]["n"] == "97" and three["culture_positive"]["n"] == "14"
assert code["cohort_pe_timestamped"]["TP"] == "5" and code["cohort_pe_timestamped"]["FP"] == "5"
assert code["cohort_pe_timestamped"]["FN"] == "9" and code["cohort_pe_timestamped"]["TN"] == "92"
assert code["cohort_all_pe_or_icd"]["TP"] == "14" and code["cohort_all_pe_or_icd"]["FP"] == "7"
assert code["cohort_all_pe_or_icd"]["FN"] == "20" and code["cohort_all_pe_or_icd"]["TN"] == "206"
assert jh_three[("adult_I60_neurosurg", "cohort_total")]["n"] == "1238"
assert jh_three[("adult_I60_neurosurg", "not_cultured_unknown")]["n"] == "943"
assert jh_three[("adult_I60_neurosurg", "csf_culture_negative")]["n"] == "283"
assert jh_path["adult_I60_neurosurg"]["csf_specimens_key1"] == "702"
assert jh_path["adult_I60_neurosurg"]["csf_specimens_key2"] == "701"
assert jh_path["adult_I60_neurosurg"]["positive_specimens"] == "24"
assert jh_path["adult_I60_neurosurg"]["isolate_rows"] == "25"
assert jh_path["adult_I60_neurosurg"]["unique_organisms"] == "13"
assert jh_path["adult_I60_neurosurg"]["ast_csf_rows"] == "373"
assert jh_abx[("adult_I60_neurosurg", "systemic")]["prescriptions"] == "3300"
assert jh_abx[("adult_I60_neurosurg", "systemic")]["patients"] == "714"
assert jh_lab["adult_I60_neurosurg"]["glucose_patients"] == "718"
assert jh_lab["adult_I60_neurosurg"]["wbc_nucleated_patients"] == "722"
assert jh_lab["adult_I60_neurosurg"]["segmented_neutrophil_patients"] == "705"
assert jh_lab["adult_I60_neurosurg"]["mononuclear_patients"] == "706"

# ---- reference parsing (original Vancouver number retained) ----
ref_by_pmid, ref_num, order = {}, {}, []
with open(REF_MD, encoding="utf-8") as f:
    for line in f:
        line = line.strip()
        m = re.match(r"^(\d+)\.\s+(.*PMID:\s*(\d+)\.)\s*$", line)
        if not m:
            continue
        num, entry, pmid = int(m.group(1)), m.group(2), m.group(3)
        ref_by_pmid[pmid] = entry
        ref_num[pmid] = num
        order.append(pmid)

cite_seq, cite_map = [], {}
def cite(pmids):
    if isinstance(pmids, str):
        pmids = [pmids]
    return "[#" + ",".join(pmids) + "]"

def resolve_markers(text):
    def repl(m):
        pmids = [p for p in m.group(1).split(",") if p]
        nums = []
        for p in pmids:
            nums.append(str(ref_num[p]))
        return "[" + ",".join(nums) + "]"
    return re.sub(r"\[#([0-9,]+)\]", repl, text)

# ---- scaffolding ----
doc = Document()
normal = doc.styles["Normal"]
normal.font.name = "Times New Roman"
normal.font.size = Pt(11)
normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
for lvl, sz in [("Heading 1", 13), ("Heading 2", 11.5), ("Heading 3", 11)]:
    st = doc.styles[lvl]
    st.font.name = "Times New Roman"; st.font.size = Pt(sz)
    st.font.color.rgb = __import__("docx.shared", fromlist=["RGBColor"]).RGBColor(0, 0, 0)
    rf = st.element.get_or_add_rPr().find(qn("w:rFonts"))
    if rf is not None:
        for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme", "w:themeMajorFont", "w:themeMinorFont"):
            if rf.get(qn(attr)) is not None:
                del rf.attrib[qn(attr)]
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")

sec = doc.sections[0]
sec.top_margin = Inches(1); sec.bottom_margin = Inches(1)
sec.left_margin = Inches(1.1); sec.right_margin = Inches(1.1)

def add_para(text="", style=None, bold=False, italic=False, align=None, size=None,
             space_after=6, resolve=True):
    p = doc.add_paragraph(style=style)
    if align is not None: p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    if text:
        if resolve: text = resolve_markers(text)
        parts = re.split(r"(\[\d+(?:,\d+)*\])", text)
        for part in parts:
            if re.fullmatch(r"\[\d+(?:,\d+)*\]", part):
                r = p.add_run(part); r.font.superscript = True
            else:
                r = p.add_run(part); r.bold = bold; r.italic = italic
                if size: r.font.size = Pt(size)
    return p

def add_heading(text, level=1):
    h = doc.add_heading(level=level)
    h.paragraph_format.space_before = Pt(10); h.paragraph_format.space_after = Pt(6)
    h.add_run(text); return h

def add_table(headers, rows, caption=None, note=None, font_size=9.5):
    if caption: add_para(caption, bold=True, space_after=3)
    t = doc.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""; r = hdr[i].paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(font_size)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""; r = cells[i].paragraphs[0].add_run(str(val)); r.font.size = Pt(font_size)
    if note: add_para(note, italic=True, size=9, space_after=8)
    else: add_para("", space_after=6)
    return t

def add_figure(png, legend, width=5.2):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(png, width=Inches(width))
    add_para(legend, size=9.5, space_after=10)

# ================= TITLE PAGE =================
add_para("Culture Ascertainment and Infection-Surveillance Denominators in EVD-Coded and "
         "Broader Neurosurgical Cohorts: A Multi-Database Descriptive Study",
         align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=13, space_after=8)
add_para("Zhenglin Liu, MD1†; Wuhao Zhang1†; Jian Yin, MD1,2",
         align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
add_para("1 Department of Neurosurgery, The Second Affiliated Hospital of Dalian Medical University, "
         "Dalian, Liaoning, China", align=WD_ALIGN_PARAGRAPH.CENTER, size=10, space_after=2)
add_para("2 Shenzhen Hospital of Southern Medical University, Shenzhen, Guangdong, China",
         align=WD_ALIGN_PARAGRAPH.CENTER, size=10, space_after=4)
add_para("† These authors contributed equally to this work.",
         align=WD_ALIGN_PARAGRAPH.CENTER, italic=True, size=10)
add_para("Author order, affiliations and the equal-contribution designation are recorded from prior "
         "drafts; final author approval and CRediT confirmation remain pending. [AUTHOR CONFIRMATION "
         "REQUIRED: confirm that all authors have read and approved the submitted manuscript, and "
         "confirm the final CRediT contributions.]", size=9, italic=True, space_after=4)
add_para("Zhenglin Liu, ORCID: https://orcid.org/0009-0009-1964-8337; Email: liuzl02@dmu.edu.cn.", size=9, space_after=2)
add_para("Wuhao Zhang, ORCID: https://orcid.org/0009-0003-9828-2244; Email: zhangwh05@dmu.edu.cn.", size=9, space_after=2)
add_para("Corresponding author: Jian Yin, MD, Department of Neurosurgery, The Second Affiliated Hospital "
         "of Dalian Medical University, 467 Zhongshan Road, Shahekou District, Dalian 116023, "
         "Liaoning, China; and Shenzhen Hospital of Southern Medical University, Shenzhen, Guangdong, "
         "China; Email: jyin@dmu.edu.cn.", size=9, space_after=4)

doc.add_paragraph()

# ================= ABSTRACT (no citations, four parts, <=350 words) =================
add_heading("Abstract", level=1)
add_para("Background: External ventricular drain (EVD)-related infection surveillance estimates vary "
         "with sampling access, specimen deduplication, microbiology coverage, infection coding and "
         "cohort definition; the two critical-care databases and a broader single-center neurosurgical "
         "SAH cohort have not been examined side by side for how each ascertainment choice changes the "
         "monitoring denominator.", resolve=False)
add_para("Methods: We performed a descriptive, multi-database observational surveillance and "
         "ascertainment analysis. MIMIC-IV 3.1 and the eICU-CRD 2.0 were re-queried from structured "
         "tables; a timestamped procedure-event cohort of aSAH patients with EVD documentation "
         "(n=150) was split into uncultured unknown, cultured-negative and culture-positive groups, "
         "with positives compared against cultured-negative only. A broader Chinese single-center "
         "non-traumatic SAH neurosurgical cohort (n=1,238) was analyzed at index hospitalization, "
         "together with a verified EVD T1/T2 subgroup (n=146) and a legacy bridge list (n=171). Codes "
         "were checked against cultured isolates; uncultured events remain unverified. A structured "
         "PubMed narrative review was conducted. No causal model, pooled infection rate or "
         "diagnostic-performance estimate was produced.", resolve=False)
add_para("Results: In MIMIC, 39 patients were uncultured unknown, 97 cultured-negative and 14 "
         "culture-positive; among ever-cultured PE patients (n=111) codes versus culture isolates gave "
         "TP5/FP5/FN9/TN92, and in the broad ever-cultured cohort (n=247) TP14/FP7/FN20/TN206. The "
         "Chinese primary cohort comprised 943 unknown, 283 cultured-negative and 12 positive; the "
         "verified EVD subgroup had 1 positive, and 76/171 legacy-list patients had structured EVD "
         "evidence. Specimen, isolate and antimicrobial-susceptibility denominators, together with "
         "medication and cerebrospinal-fluid laboratory availability, are reported separately as "
         "ascertainment context in the supplement.", resolve=False)
add_para("Conclusions: Available databases support a descriptive account of culture access and "
         "ascertainment gaps, but not a validated infection incidence or diagnosis. Coding-only labels "
         "and single isolates are not confirmed infection; cross-center cohorts are reported "
         "side-by-side and are not pooled. A prospective adjudicated cohort with standardized sampling "
         "and device-dwell records is required for reliable EVD-associated infection surveillance.",
         resolve=False)
add_para("Keywords: external ventricular drain; cerebrospinal fluid culture; infection surveillance; "
         "diagnostic coding; subarachnoid hemorrhage; antimicrobial resistance", resolve=False)

# ================= BACKGROUND =================
add_heading("Background", level=1)
add_para("External ventricular drains are among the most common neurosurgical devices used to monitor "
         "intracranial pressure and divert cerebrospinal fluid (CSF) in patients with aneurysmal "
         "subarachnoid hemorrhage (aSAH), traumatic brain injury, spontaneous intracerebral hemorrhage "
         "and other acute brain injuries" + cite(["26738503", "29070645"]) + ". EVD-related infection, "
         "variously termed ventriculostomy-related infection, ventriculostomy-associated infection, "
         "EVD-related ventriculitis or healthcare-associated meningitis, is a recognized complication "
         "associated with additional antimicrobial exposure, prolonged hospitalization and potentially "
         "adverse neurological outcome" + cite(["28203777", "18538699"]) + ".")
add_para("Diagnosis is clinically difficult. Culture results are delayed; noninflammatory CSF "
         "changes, intraventricular blood and sampling practices can mimic infection, and CSF "
         "cell-count variability itself confounds leukocyte-based interpretation" + cite(["34380543"])
         + ". No universally accepted case definition exists; studies applying multiple published "
         "definitions to the same patients report substantial disagreement in who is classified as "
         "infected" + cite(["26372297", "28219470", "28716567", "25124106", "40069523"])
         + ", and standardized reporting criteria remain proposals" + cite(["24343563"])
         + ". Published frequency ranges across studies are wide and are attributed to heterogeneous "
         "diagnostic criteria and settings" + cite(["25567583", "39032570", "42290525", "42707548"])
         + "; these ranges should not be averaged into a single typical incidence.")
add_para("Surveillance practice is itself an ascertainment choice: routine versus clinically indicated "
         "sampling alters the number of detected positive cultures and can trigger unnecessary "
         "empiric treatment" + cite(["33956527", "40316913", "37923016", "42791425"])
         + ". Diagnosis codes are frequently used in administrative-cohort studies, yet code-only "
         "labels are a less-specific case definition than microbiology" + cite(["43043942", "28219470"])
         + ". This study focuses on what the two critical-care databases and a broader single-center "
         "neurosurgical cohort can and cannot support for infection prevention and control, surveillance "
         "and diagnostic stewardship: culture access, specimen deduplication, microbiology, antimicrobial "
         "susceptibility testing (AST) and CSF coverage, infection-code versus culture reference "
         "differences, and how cohort definition changes the EVD/CNS infection monitoring denominator.")

# ================= METHODS =================
add_heading("Methods", level=1)
add_heading("Data sources, access and reporting standards", level=2)
add_para("This re-analysis used MIMIC-IV version 3.1" + cite(["36596836"]) + " and the eICU Collaborative "
         "Research Database version 2.0" + cite(["30204154"]) + ". Both are de-identified, publicly "
         "available critical-care databases distributed through credentialed access; the present "
         "analysis used already de-identified structured tables and required no contact with "
         "identifiable patients. A third neurosurgical ICU dataset, JinhuaNSICU, is a single-center, "
         "bilingual, de-identified neurosurgical ICU database from Jinhua Central Hospital (Jinhua, "
         "China)" + cite(["41068168"]) + "; in this workspace only pre-derived local aggregate Jinhua "
         "tables were available, so this cohort was described separately and was not merged with the "
         "MIMIC or eICU cohorts. The analysis follows the Strengthening the Reporting of Observational "
         "Studies in Epidemiology (STROBE) statement and the RECord Extraction from Observational Data "
         "(RECORD) guidance; RECORD-PE was not applicable because medication records are "
         "treatment/sampling background rather than a drug-exposure analysis. The literature "
         "component is an unregistered structured narrative review; it is not reported against a "
         "systematic-review checklist.")
add_heading("MIMIC-IV cohort construction", level=2)
add_para("Adults (age ≥18) with aSAH were identified from diagnoses using ICD-9 code 430 or ICD-10 "
         "codes with the I60* prefix. EVD placement was identified by timestamped procedure-events "
         "insertion itemids 225456, 226475, 229519 and 229520, or ICD-9 procedure 0221/022, or "
         "ICD-10-PCS 009600Z, 009630Z and 009640Z. Non-EVD drainage items were excluded. The first "
         "eligible admission per subject was retained. Two EVD-coded definitions were carried "
         "together: the primary cleanest definition (cohort_pe_timestamped) required an EVD supported "
         "by a timestamped procedure-event insertion (n=150); the broader sensitivity definition "
         "(cohort_all_pe_or_icd) accepted procedure events or an ICD procedure code (n=354). Drain "
         "removal time was recorded only where itemid 227711 appeared, so cohort-level EVD dwell time "
         "could not be estimated and was not imputed.")
add_heading("eICU-CRD cohort construction", level=2)
add_para("In eICU, aSAH was identified from diagnosis strings containing disorders of vasculature and "
         "subarachnoid hemorrhage; AVM, cavernous angioma and traumatic diagnoses were excluded. EVD "
         "placement was identified from treatment strings containing ventriculostomy or CSF drainage "
         "via ventriculostomy. Adults ≥18 were retained with one stay per health-system admission "
         "(n=150). eICU variables were analyzed in their native coding; no MIMIC–eICU code "
         "standardization or pooled cohort was produced.")
add_heading("Jinhua single-center cohort construction", level=2)
add_para("The Jinhua descriptive cohort was reconstructed from pre-derived local aggregate tables. The "
         "primary unit is the subject and the index hospitalization; for subjects with multiple "
         "admissions the deterministic index admission was retained, and admission-level and "
         "all-admission aggregates were kept as sensitivity analyses only. The primary cohort comprised "
         "adults (age ≥18) with an I60 non-traumatic spontaneous SAH diagnosis admitted to a "
         "neurosurgery department; traumatic SAH (S06.6) was excluded. The I60 prefix identifies "
         "non-traumatic spontaneous SAH and is not a confirmed aneurysmal-SAH label. This broader "
         "neurosurgical cohort is not itself a confirmed-EVD cohort. EVD evidence was stratified into "
         "tiers: Tier 1 explicit EVD/ventricular drainage operations; Tier 2 EVD nursing routine order; "
         "Tier 3 nursing/history/diagnosis text only. The verified EVD T1/T2 subgroup used Tier 1 plus "
         "Tier 2 (n=146); the Tier 1-only subset was kept as a sensitivity group. The legacy curated "
         "171-person list was retained as a bridge audit only; it is not labelled a confirmed-EVD "
         "cohort, because only 76/171 carry structured Tier 1/Tier 2 EVD evidence.")
add_heading("CSF microbiology ascertainment and operational definitions", level=2)
add_para("Only CSF microbiology tied to the cohort index admission was counted; rows with a missing "
         "hadm_id or a non-index admission were excluded from the primary cascade. The primary "
         "specimen key combined hadm_id, test time, specimen name and culture package; a sensitivity "
         "key dropped the package field. An identified isolate excluded no-growth, non-isolate, "
         "antigen, antibody, viral, serology and generic-morphology reports. Organism names were "
         "synonym-normalized heuristically; ambiguous designations were retained as recorded. Three "
         "operational, microbiology-based sensitivity definitions were prespecified for "
         "culture-positive patients: Def A repeat concordance (same organism from ≥2 CSF specimens), "
         "Def B repeat concordance plus available abnormal CSF panel, and Def C exploratory single "
         "isolate of a recognized gram-negative bacillus or Staphylococcus aureus. These labels are "
         "operational proxies, not clinical diagnoses of ventriculitis or meningitis, which require "
         "joint clinical–microbiological adjudication of symptoms, CSF chemistry, cytology, imaging "
         "and response to therapy.")
add_heading("Pathogens, susceptibility, antimicrobial exposure and outcomes", level=2)
add_para("Isolate, specimen and patient counts were summarized by normalized organism. Antimicrobial "
         "susceptibility was tabulated only for isolates with an AST record; denominators are the "
         "number of isolates actually tested for each agent, and small per-agent n must not be read "
         "as population-level resistance prevalence. Systemic antimicrobial prescriptions were counted "
         "after excluding topical, ophthalmic, intrathecal, intraventricular and enema formulations; "
         "medication records are treatment/sampling background and are not an infection label. "
         "Outcomes reported descriptively were in-hospital death and hospital length of stay; ICU "
         "length of stay was described for the MIMIC and eICU cohorts where available. Jinhua ICU LOS "
         "was not reconstructable, and Jinhua outcome reporting was limited to hospital LOS and death "
         "as available. Continuous variables are reported as median (IQR); categorical variables as n "
         "(%). The uncultured unknown group is descriptive only and did not enter any "
         "positive-versus-negative test. No hypothesis test, regression, causal model or "
         "infection-rate estimate was reported for the small Jinhua positive stratum.")
add_para("The local structured fields did not support an adjusted LOS or infection comparison. Paired "
         "EVD insertion/removal timestamps and catheter-days were not reconstructable in either "
         "critical-care cohort, and Jinhua ICU LOS was unavailable; no validated baseline severity "
         "score or SAH grade, antibiotic treatment-intent field, or clinical infection adjudication "
         "could be applied. The exploratory adjusted analysis therefore did not pass the pre-specified "
         "feasibility gate: the positive strata were too small for stable multivariable adjustment, the "
         "exposure is an imperfect isolate proxy, and severity and indication confounding could not be "
         "controlled. No adjusted regression, hazard or odds ratio, or causal estimate was fitted or "
         "reported; the unadjusted MIMIC descriptive comparisons and bootstrap median-difference "
         "intervals carried over from the locked analysis are preserved unchanged.")
add_heading("Literature review", level=2)
add_para("A single-database PubMed/MEDLINE search was conducted on 2026-12-24, and records were "
         "screened in two rule-assisted stages followed by abstract-level adjudication. No dual "
         "independent full-text screening, formal risk-of-bias appraisal or quantitative pooling was "
         "performed.")

# ================= RESULTS =================
add_heading("Results", level=1)

add_heading("Cohort characteristics", level=2)
add_para("Table 1 summarizes baseline characteristics of the MIMIC timestamped (n=150), MIMIC broad "
         "(n=354) and eICU (n=150) cohorts.")
t1_rows = []
for char in ["n", "Age, median (IQR)", "Female, n (%)", "In-hospital death, n (%)",
              "ICU LOS days, median (IQR)", "Hospital LOS days, median (IQR)"]:
    r = base[char]
    t1_rows.append([char, r["MIMIC-IV_PE"], r["MIMIC-IV_all"], r["eICU-CRD"]])
add_table(["Characteristic", "MIMIC-IV PE", "MIMIC-IV broad", "eICU-CRD"], t1_rows,
          caption="Table 1. Baseline characteristics of the three critical-care cohorts.",
          note="Values are reported as recorded in the locked upstream aggregates; no adjustment was applied.")

add_heading("Ascertainment cascade and three-group split", level=2)
add_para("The MIMIC PE cohort (n=150) split into 39 not-cultured unknown, 97 CSF culture-negative and "
         "14 culture-positive patients. The broad MIMIC cohort (n=354) split into 107 unknown, 213 "
         "cultured-negative and 34 culture-positive. The eICU feasibility cohort (n=150) had 148 "
         "patients without a recorded CSF culture, 2 ever CSF-cultured and 0 named CSF isolates. Of the "
         "two ever-cultured encounters, one carried an explicit no-growth result on a single CSF specimen "
         "(a specimen-level negative, not a clinical infection-negative adjudication), and the other "
         "carried seven non-specific Other CSF microbiology records across two collection offsets with "
         "no named isolate and could not be classified as culture-negative; neither is counted as "
         "confirmed culture-negative. Eight CSF microbiology rows, 0 named isolates and 7 "
         "infection-code patients were recorded, with zero code-culture overlap. The structured "
         "care-plan Definite-infection label in one encounter was not used as an adjudicated infection "
         "endpoint. The Jinhua primary cohort (n=1,238) split into 943 unknown, 283 "
         "cultured-negative and 12 culture-positive; the verified EVD T1/T2 subgroup (n=146) split into "
         "94 unknown, 51 cultured-negative and 1 positive; the legacy bridge list (n=171) split into "
         "101 unknown, 68 cultured-negative and 2 positive, with 76/171 carrying structured Tier 1/Tier 2 "
         "EVD evidence. The not-cultured group is unknown rather than negative and was not counted as "
         "a true or false negative.")
t2_rows = [
    ["MIMIC-IV PE (timestamped)", "150", "39", "97", "14", "111", "32"],
    ["MIMIC-IV broad (PE or ICD)", "354", "107", "213", "34", "247", "67"],
    ["eICU-CRD (feasibility)", "150", "148", "NA (2 ever-cultured)†", "0", "2", "NA"],
    ["Jinhua primary (index)", "1,238", "943", "283", "12", "NA", "24"],
    ["Jinhua verified EVD T1+2", "146", "94", "51", "1", "NA", "1"],
    ["Jinhua legacy bridge", "171", "101", "68", "2", "NA", "2"],
]
add_table(["Cohort", "Total n", "Not-cultured unknown", "Culture-negative", "Culture-positive",
           "Ever-cultured n", "Positive specimens"], t2_rows,
          caption="Table 2. Ascertainment cascade and three-group split by cohort.",
          note="NA where microbiology coverage was too sparse to reconstruct. The unknown group is not a "
               "negative group. †Two patients had documented CSF-culture records: one specimen-level "
               "explicit no-growth result (not a clinical infection-negative adjudication) and one "
               "unresolved non-specific Other result without a named isolate; neither is counted as "
               "confirmed culture-negative.")

add_heading("Pathogen and susceptibility denominators", level=2)
add_para("Pathogen counts mix isolate-row, specimen and patient units and are kept separate. In the "
         "MIMIC PE cohort, 14 positive patients yielded 32 positive specimen rows, 129 isolate rows, 10 "
         "distinct organisms, 114 AST test rows across 11 AST-tested patients; the broad MIMIC cohort "
         "had 34 positive patients, 67 specimen rows, 255 isolate rows, 16 organisms, 228 AST rows "
         "across 29 patients. In the Jinhua primary cohort, 702 key-1 CSF specimens (701 after the "
         "package-deduplication sensitivity key) yielded 24 positive specimens, 12 positive patients, "
         "25 isolate rows, 13 distinct organisms and 373 AST rows in 12 patients. AST percentages "
         "apply to the tested subset only and are not population resistance prevalence.")
t3_rows = [
    ["MIMIC-IV PE", "14", "32", "129", "10", "114", "11"],
    ["MIMIC-IV broad", "34", "67", "255", "16", "228", "29"],
    ["Jinhua primary", "12", "24", "25", "13", "373", "12"],
    ["Jinhua verified EVD", "1", "1", "1", "1", "7", "1"],
    ["Jinhua legacy", "2", "2", "3", "3", "41", "2"],
]
add_table(["Cohort", "Positive patients", "Positive specimens", "Isolate rows", "Distinct organisms",
           "AST rows", "AST patients"], t3_rows,
          caption="Table 3. Pathogen and antimicrobial-susceptibility denominator audit.",
          note="Units differ across columns (patient/specimen/isolate row); AST is restricted to tested isolates.")

add_heading("Infection codes versus culture-isolate reference", level=2)
add_para("Diagnosis codes were checked against the culture-isolate reference among ever-cultured "
         "patients only. In the cultured PE cohort (n=111), agreement was TP5/FP5/FN9/TN92; against "
         "this imperfect reference, the descriptive code-versus-isolate agreement proportions "
         "(reported with the conventional sensitivity/specificity/PPV/NPV labels) were 35.7%, 94.9%, "
         "50.0% and 91.1%. In the broad cultured cohort (n=247), agreement was TP14/FP7/FN20/TN206, "
         "with 41.2%, 96.7%, 66.7% and 91.2%. These are descriptive code-versus-isolate agreement "
         "figures among ever-cultured patients only: they are not diagnostic accuracy against clinical "
         "adjudication, not a prediction model, and not an external validation. Uncultured code status "
         "is listed separately as unverified unknown and is not counted as TN or FP.")
t4_rows = [
    ["MIMIC-IV PE, cultured-only", "111", "14", "97", "5", "5", "9", "92", "35.7", "94.9", "50.0", "91.1"],
    ["MIMIC-IV broad, cultured-only", "247", "34", "213", "14", "7", "20", "206", "41.2", "96.7", "66.7", "91.2"],
]
add_table(["Cohort", "Cultured n", "Culture-positive ref", "Culture-negative ref", "TP", "FP", "FN", "TN",
           "Sensitivity* %", "Specificity* %", "PPV* %", "NPV* %"], t4_rows,
          caption="Table 4. Code-versus-isolate agreement among ever-cultured patients.",
          note="Asterisked measures are descriptive code-versus-isolate agreement proportions against "
               "an imperfect culture-isolate reference among ever-cultured patients; they are not "
               "diagnostic sensitivity/specificity/PPV/NPV for clinically adjudicated infection, "
               "prediction-model metrics, or external validation.")

add_heading("Jinhua cohort outcomes", level=2)
add_para("In the Jinhua primary cohort, in-hospital death occurred in 79/1,238 patients (6.4%); "
         "median hospital length of stay was 18 days (IQR 13–24). The 12 culture-positive patients "
         "are a culture-isolate proxy, not a clinical diagnosis of ventriculitis or meningitis; no "
         "hypothesis test, regression or causal estimate was run on this stratum. As ascertainment "
         "context, the primary cohort recorded 3,300 systemic antimicrobial prescriptions in 714 "
         "patients; CSF glucose, protein and chloride results were available for 718 patients, "
         "nucleated cells for 722, segmented neutrophils for 705 and mononuclear cells for 706. "
         "Medication indication and timing relative to culture are not reconstructable from the aggregate "
         "records.")
t5_rows = []
for grp, lbl in [("not_cultured_unknown", "Not-cultured unknown"), ("csf_culture_negative", "Culture-negative"),
                 ("culture_positive", "Culture-positive"), ("cohort_total", "Cohort total")]:
    r = jh_three[("adult_I60_neurosurg", grp)]
    t5_rows.append([lbl, r["n"], r["deaths"], r["death_pct"], r["median_hosp_los_days"], r["iqr_hosp_los_days"]])
add_table(["Group", "n", "Deaths", "Death %", "Median hospital LOS (days)", "IQR LOS (days)"], t5_rows,
          caption="Table 5. Jinhua primary cohort three-group descriptive outcomes.",
          note="Descriptive only; no positive-versus-negative inference and no adjusted estimate.")

add_heading("Cross-center descriptive comparison", level=2)
add_para("Table 6 lists the six MIMIC/eICU/Jinhua cohorts side by side. Centers differ in indication, "
         "sampling behavior, EVD definition and time window; no infection rate, culture-positive "
         "proportion or outcome was pooled, meta-analyzed, or used as an external validation. Wilson "
         "intervals describe the culture-positive proportion, not an adjudicated incidence; eICU "
         "specimen/isolate/AST counts are NA where coverage was too sparse to reconstruct.")
t6_rows = []
for r in jh_funnel:
    t6_rows.append([r["source"], r["cohort_n"], r["unknown_n"], r["culture_negative_n"],
                     r["culture_positive_n"], r["positive_specimens"], r["ast_rows"]])
add_table(["Source cohort", "Total n", "Unknown", "Culture-negative", "Culture-positive",
           "Positive specimens", "AST rows"], t6_rows,
          caption="Table 6. Cross-center ascertainment funnel (side-by-side, descriptive only).",
          note="Cohorts are not pooled; this table must not be read as a combined incidence or a cross-center validation.")

add_heading("Figures", level=2)
add_figure(os.path.join(FIG, "Fig1_ascertainment_cascade.png"),
           "Figure 1. Cohort size, ever-CSF-cultured subset, culture-positive patients, and MIMIC "
           "operational Def A repeat-concordant cases for the MIMIC PE and broad definitions and the "
           "eICU feasibility cohort. The unknown/culture-negative/culture-positive split is reported "
           "in Table 2; the Def A panel is the MIMIC operational definition and is not the Jinhua "
           "Def A stratum.", width=5.2)
add_figure(os.path.join(FIG, "Fig2_pathogens.png"),
           "Figure 2. Organism distribution among broad-cohort CSF isolates (255 isolate rows; 13 "
           "displayed organism categories; 16 organisms in total per Table 3). Dark bars show patients "
           "per organism and light bars isolate rows; PE-subset counts are reported in Table 3 and the "
           "text.", width=5.2)
add_figure(os.path.join(FIG, "Fig3_ast.png"),
           "Figure 3. Antimicrobial susceptibility among tested isolates in the broad MIMIC cohort "
           "(228 AST rows from 29 patients); the PE-subset AST counts (114 rows from 11 patients) are "
           "reported in Table 3 and the text only. Percentages are R/S/I within drugs tested, and "
           "untested agents are not counted as susceptible or resistant.", width=5.2)
add_figure(os.path.join(FIG, "Fig4_literature_flow.png"),
           "Figure 4. Documented PubMed search and screening flow for the structured narrative "
           "review, from 4,758 raw records through de-duplication and two-stage screening to the 57 "
           "retained and 45 cited references; these are review-stage exclusion counts, not clinical "
           "outcomes. The flow counts the clinical narrative review; one additional "
           "data-availability/provenance reference is cited only in Supplementary Materials S8 and is "
           "included in the consolidated reference list.", width=5.2)

# ================= DISCUSSION =================
add_heading("Discussion", level=1)
add_para("This descriptive surveillance analysis traces the ascertainment chain from cohort "
         "identification through CSF culture yield, pathogen and resistance description, antimicrobial "
         "exposure, coding labels and descriptive outcomes. The central finding is that what registers "
         "as an infection signal varies with culture access and with the chosen cohort definition: "
         "uncultured patients cannot be assumed negative, and a named CSF isolate is a microbiological "
         "finding that does not by itself establish clinical ventriculitis or meningitis.")
add_para("Code-versus-isolate agreement was computed only on the ever-cultured subset and rests on an "
         "imperfect isolate reference without clinical adjudication; these figures are descriptive "
         "agreement, not diagnostic accuracy, a prediction model or an external validation. The eICU "
         "cohort has extremely sparse microbiology coverage, so culture absence there reflects missing "
         "documentation rather than documented negativity. The Jinhua series is a single-center "
         "descriptive and culture-access cohort from a different healthcare setting; it is not a "
         "confirmed-EVD cohort and is not an external validation of the MIMIC/eICU findings. The six "
         "cohorts are reported side-by-side and descriptively only; no cross-center infection rate was "
         "pooled.")
add_para("The available retrospective sources do not provide independent infection adjudication, "
         "symptom and imaging review, EVD insertion/removal timestamps, or treatment-intent fields. "
         "Paired EVD dwell times and catheter-days were not reconstructable, Jinhua ICU LOS was "
         "unavailable, and no validated baseline severity score or SAH grade could be assigned. Event "
         "counts in the positive strata are too small for stable adjusted estimation; the exploratory "
         "adjusted LOS model did not pass the feasibility gate, and no target-trial emulation, "
         "MSM/IPTW, Cox causal model, adjusted coefficient, HR or OR is reported. A public transcriptomic "
         "comparator for EVD/device-associated ventriculitis or post-neurosurgical CNS infection was "
         "not located in the accompanying feasibility audit; details and the dataset gap are listed "
         "in the Supplementary Materials, and no host-response result was carried into the clinical "
         "results or conclusions of this report.")

# ================= CONCLUSIONS =================
add_heading("Conclusions", level=1)
add_para("The two critical-care databases and the broader single-center neurosurgical SAH cohort "
         "support a descriptive account of culture access, specimen and coding coverage, and how cohort "
         "definition shifts the infection monitoring denominator. They do not support a validated "
         "infection incidence, a diagnostic-performance estimate, or a cross-center comparison of "
         "rates. Reliable EVD-associated infection surveillance and diagnostic stewardship will "
         "require prospective adjudicated cohorts with standardized sampling, explicit device "
         "records and harmonized case definitions.")

# ================= ABBREVIATIONS =================
add_heading("List of abbreviations", level=1)
for ab in ["aSAH, aneurysmal subarachnoid hemorrhage", "AST, antimicrobial susceptibility testing",
           "CSF, cerebrospinal fluid", "EVD, external ventricular drain", "ICD, International "
           "Classification of Diseases", "IQR, interquartile range", "LOS, length of stay",
           "NPV, negative predictive value", "PPV, positive predictive value", "RECORD, RECord "
           "Extraction from Observational Data", "STROBE, Strengthening the Reporting of Observational "
           "Studies in Epidemiology", "VRI, ventriculostomy-related infection"]:
    add_para(ab, space_after=3)

# ================= DECLARATIONS =================
add_heading("Declarations", level=1)
add_heading("Ethics approval and consent to participate", level=2)
add_para("This study used de-identified records. MIMIC-IV and eICU are public de-identified databases "
         "accessed under PhysioNet data-use agreements, and their original data-collection and consent "
         "arrangements are described in the source database documentation. The retrospective Jinhua "
         "analysis used de-identified aggregate records and, under the authors' understanding of "
         "applicable local requirements, did not require separate institutional ethics approval or "
         "informed consent.", size=10)
add_para("[AUTHOR CONFIRMATION REQUIRED: Confirm that the de-identified aggregate record and "
         "local-requirement statement above is accurate. No approval or exemption number is required "
         "unless the submission system or a reviewer request requires one.]", italic=True, size=10)
add_heading("Consent for publication", level=2)
add_para("[AUTHOR CONFIRMATION REQUIRED: Confirm whether individual consent or a publication consent "
         "waiver applies to the retained de-identified/aggregate data.]", italic=True, size=10)
add_heading("Availability of data and materials", level=2)
add_para("MIMIC-IV and eICU-CRD require credentialed access. Jinhua patient-level mapping and master "
         "tables remain local; public repository release of scripts and derived aggregate tables, with "
         "accession IDs, is pending authorization. The small aggregate tables and production scripts "
         "archived with this package are described in the accompanying README.")
add_heading("Competing interests", level=2)
add_para("[AUTHOR CONFIRMATION REQUIRED: Declare any financial or non-financial conflict; none should "
         "be stated unless confirmed by all authors.]", italic=True, size=10)
add_heading("Funding", level=2)
add_para("The authors received no specific grant from any funding agency in the public, commercial, or "
         "not-for-profit sectors.", size=10)
add_heading("Authors' contributions", level=2)
add_para("ZL and WZ contributed equally to the manuscript; JY is the corresponding author. "
         "[AUTHOR CONFIRMATION REQUIRED: Confirm the final CRediT roles for each author, including "
         "Wuhao Zhang's specific contribution, which has no source record and must not be invented.]",
         italic=True, size=10)
add_heading("Use of AI-assisted tools", level=2)
add_para("Document preparation, language polishing and organization of analysis code were assisted by "
         "AI-assisted tools; the authors reviewed all extracted aggregates, results and interpretations, "
         "and retain scientific responsibility for the report.", size=10)
add_para("[AUTHOR CONFIRMATION REQUIRED: Confirm the scope of AI/assistant use described above and "
         "that all results were reviewed by the authors.]", italic=True, size=10)
add_heading("Acknowledgements", level=2)
add_para("[AUTHOR CONFIRMATION REQUIRED: Record acknowledgements only after author confirmation.]",
         italic=True, size=10)

# ================= REFERENCES (full Vancouver list, #46 retained for supplement gap note) =================
add_heading("References", level=1)
for pmid in order:
    add_para(f"{ref_num[pmid]}. {ref_by_pmid[pmid]}", size=10, space_after=4, resolve=False)

doc.save(OUT)
print("saved", OUT, "tables:", len(doc.tables), "figures:", len(doc.inline_shapes))
