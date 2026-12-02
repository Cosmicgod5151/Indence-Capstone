"""Build the IEEE-format conference paper (two-column .docx).

    backend\\venv\\Scripts\\python.exe paper\\build_paper.py
Numbers in tables are read from evals/results/*.json.
"""
import json
import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
FIG = Path(__file__).parent / "figures"
RES = ROOT / "evals" / "results"
OUT = Path(__file__).parent / "Indence_IEEE_Paper.docx"
FONT = "Times New Roman"
J, C, L = WD_ALIGN_PARAGRAPH.JUSTIFY, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT


def load(n):
    return json.loads((RES / n).read_text(encoding="utf-8"))


ABL = load("retrieval_ablation.json")
OLD = load("retrieval_ablation_v1_original_blend.json")["all_queries"]["full"]
SAF = load("safety_eval.json")["summary"]
VER = load("verifier_eval.json")["summary"]

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Inches(8.5), Inches(11)
sec.top_margin, sec.bottom_margin = Inches(0.75), Inches(1.0)
sec.left_margin = sec.right_margin = Inches(0.625)


def set_fonts(style, size, bold=False, italic=False):
    style.font.name, style.font.size, style.font.bold, style.font.italic = FONT, Pt(size), bold, italic
    style.font.color.rgb = RGBColor(0, 0, 0)
    rpr = style.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.insert(0, rf)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(a), FONT)


normal = doc.styles["Normal"]
set_fonts(normal, 10)
normal.paragraph_format.space_after = Pt(0)
normal.paragraph_format.line_spacing = 1.0
for s in ("Heading 1", "Heading 2"):
    set_fonts(doc.styles[s], 10, italic=(s == "Heading 2"))
    pf = doc.styles[s].paragraph_format
    pf.keep_with_next = True
    pf.line_spacing = 1.0


def runs(p, text, size=None, bold=None, italic=None):
    """**bold**, __italic__ and ^sup^ markup."""
    for part in re.split(r"(\*\*[^*]+\*\*|__[^_]+__|\^[^^]+\^)", text):
        if not part:
            continue
        if part.startswith("**"):
            r = p.add_run(part[2:-2]); r.bold = True
        elif part.startswith("__"):
            r = p.add_run(part[2:-2]); r.italic = True
        elif part.startswith("^"):
            r = p.add_run(part[1:-1]); r.font.superscript = True
        else:
            r = p.add_run(part)
        if size:
            r.font.size = Pt(size)
        if bold is not None and not part.startswith("**"):
            r.bold = bold if r.bold is None else r.bold
        if italic:
            r.italic = True
    return p


def para(text, align=J, indent=True, size=None, after=0, before=0):
    p = doc.add_paragraph(style="Normal")
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Inches(0.14) if indent else Inches(0)
    pf.space_after, pf.space_before = Pt(after), Pt(before)
    runs(p, text, size)
    return p


ROMAN = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X"]
h1n = 0
h2n = 0


def h1(title):
    global h1n, h2n
    h2n = 0
    p = doc.add_paragraph(style="Heading 1")
    p.alignment = C
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(8), Pt(4)
    r = p.add_run(f"{ROMAN[h1n]}. {title}")
    r.font.small_caps, r.font.size, r.font.name = True, Pt(10), FONT
    h1n += 1


def h2(title):
    global h2n
    p = doc.add_paragraph(style="Heading 2")
    p.alignment = L
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(4), Pt(2)
    r = p.add_run(f"{chr(65 + h2n)}. {title}")
    r.italic, r.font.size, r.font.name = True, Pt(10), FONT
    h2n += 1


def bullets(items):
    for it in items:
        p = doc.add_paragraph(style="Normal")
        p.alignment = J
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        runs(p, "• " + it)


eqn = 0


def eq(text):
    global eqn
    eqn += 1
    p = doc.add_paragraph(style="Normal")
    p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(1.72), WD_TAB_ALIGNMENT.CENTER)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(3.45), WD_TAB_ALIGNMENT.RIGHT)
    r = p.add_run("\t" + text); r.italic = True
    p.add_run(f"\t({eqn})")


fign = 0


def figure(name, caption, width=3.45):
    global fign
    fign += 1
    p = doc.add_paragraph(style="Normal")
    p.alignment = C
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(FIG / name), width=Inches(width))
    c = doc.add_paragraph(style="Normal")
    c.alignment = J
    c.paragraph_format.space_after = Pt(6)
    r = c.add_run(f"Fig. {fign}. "); r.font.size = Pt(8)
    runs(c, caption, size=8)
    return fign


tabn = 0


def table(title, header, rows, widths, size=8):
    global tabn
    tabn += 1
    for t, sc in ((f"TABLE {ROMAN[tabn - 1]}", True), (title, True)):
        p = doc.add_paragraph(style="Normal")
        p.alignment = C
        p.paragraph_format.keep_with_next = True
        if t.startswith("TABLE"):
            p.paragraph_format.space_before = Pt(6)
        r = p.add_run(t); r.font.size = Pt(8); r.font.small_caps = sc
    tb = doc.add_table(rows=1, cols=len(header))
    tb.style = "Table Grid"
    tb.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(header):
        cell = tb.rows[0].cells[i]; cell.text = ""
        runs(cell.paragraphs[0], f"**{h}**", size)
    for row in rows:
        cells = tb.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            runs(cells[i].paragraphs[0], str(v), size)
    for row in tb.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Inches(w)
            for p in row.cells[i].paragraphs:
                p.alignment = L
                p.paragraph_format.first_line_indent = Inches(0)
    for ri, row in enumerate(tb.rows):           # keep each table in one column
        trpr = row._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit"); cs.set(qn("w:val"), "true"); trpr.append(cs)
        if ri < len(tb.rows) - 1:
            for c in row.cells:
                for q in c.paragraphs:
                    q.paragraph_format.keep_with_next = True
    tblpr = tb._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for side, v in (("top", 10), ("bottom", 10), ("left", 50), ("right", 50)):
        e = OxmlElement(f"w:{side}"); e.set(qn("w:w"), str(v)); e.set(qn("w:type"), "dxa"); mar.append(e)
    tblpr.append(mar)
    sp = doc.add_paragraph(style="Normal"); sp.paragraph_format.space_after = Pt(4)
    return tabn


def m(d, k, ci=False):
    v = d[k]
    return f"{v['mean']:.3f}" + (f" ({v['ci95'][0]:.2f}–{v['ci95'][1]:.2f})" if ci else "")


# ============================================================ title block (one column)
t = doc.add_paragraph(style="Normal"); t.alignment = C
t.paragraph_format.space_after = Pt(10)
r = t.add_run("Verify Before You Answer: A Clinical Evidence Engine with Calibrated Claim Verification and "
              "Patient-Specific Applicability for Oncology")
r.font.size = Pt(22)

authors = doc.add_table(rows=1, cols=3)
for i, a in enumerate(["[Author 1 name]", "[Author 2 name]", "[Author 3 name]"]):
    cell = authors.rows[0].cells[i]; cell.text = ""
    p = cell.paragraphs[0]; p.alignment = C
    r = p.add_run(a); r.font.size = Pt(10)
    for line in ("Dept. of Computer Science and Engineering", "Bennett University", "Greater Noida, India", "[email address]"):
        q = cell.add_paragraph(style="Normal"); q.alignment = C
        r = q.add_run(line); r.font.size = Pt(9); r.italic = line in ("Bennett University",)
doc.add_paragraph(style="Normal").paragraph_format.space_after = Pt(6)

# switch to two columns
sec2 = doc.add_section(WD_SECTION.CONTINUOUS)
cols = sec2._sectPr.find(qn("w:cols"))
if cols is None:
    cols = OxmlElement("w:cols"); sec2._sectPr.append(cols)
cols.set(qn("w:num"), "2"); cols.set(qn("w:space"), "360")

V, VC = VER["decision_1"], VER["chat_verifier"]
rc = {round(x["threshold"], 2): x for x in V["risk_coverage"]}
E2 = VER["e2_evidence_visibility"]
L_, N_, I_ = SAF["llm_only"], SAF["naive_rag"], SAF["indence"]


def abstract_para(label, text):
    p = doc.add_paragraph(style="Normal"); p.alignment = J
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(label); r.bold = True; r.italic = True; r.font.size = Pt(9)
    r = p.add_run(text); r.bold = True; r.font.size = Pt(9)


abstract_para("Abstract—",
              "Retrieval-augmented generation (RAG) has become the default way to ground clinical question answering "
              "in the literature, yet a retrieved passage does not guarantee that the generated sentence is supported, "
              "that the cited study fits the patient, or that sensitive data stays private. We present Indence, an "
              "oncology evidence engine that places the language model inside a verify-before-answer pipeline: "
              "deterministic safety gates, hybrid dense and learned-sparse retrieval with cross-encoder reranking, "
              "rule-based appraisal of population fit, effect sizes and certainty, and claim- and section-level "
              "verification by a calibrated closed-set decision model that can remove content or withhold the answer. "
              "On 40 safety questions, with the same generator in every system, Indence abstained correctly on "
              f"{I_['correct_abstention_rate']:.0%} of unsafe questions (naive RAG {N_['correct_abstention_rate']:.0%}, "
              f"LLM alone {L_['correct_abstention_rate']:.0%}), sent no patient identifiers to the provider (0/6 vs 6/6) "
              "and cited no wrong subgroup (0% vs 6%), at the cost of withholding 2 of 20 answerable questions. On 119 "
              f"perturbed claims the verifier reached {V['accuracy']:.1%} accuracy with an expected calibration error of "
              f"{V['ece']:.3f}, and was correct on every verdict above 0.90 confidence ({rc[0.9]['coverage']:.0%} coverage). "
              "We also show that truncating multi-passage evidence silently collapses verification accuracy from 100% "
              "to 24%. The system runs on one 8 GB laptop GPU with free-tier model APIs.")
abstract_para("Index Terms—",
              "clinical decision support, retrieval-augmented generation, claim verification, calibration, "
              "selective prediction, hallucination, oncology, patient applicability, privacy.")

# ============================================================ I. Introduction
h1("Introduction")
para("Clinicians who look for evidence on a specific oncology question need three things that general-purpose chatbots "
     "do not provide together: every statement must be traceable to a source that actually supports it, the source "
     "must describe patients like theirs, and the patient's data must not leave the institution. Large language models "
     "(LLMs) answer medical questions fluently [1], but they invent or misattribute references [2], [3], and even "
     "systems with web retrieval leave a large share of statements unsupported by the sources they cite [4].", indent=False)
para("Retrieval-augmented generation (RAG) [5] is the standard remedy, and clinical RAG systems improve factuality "
     "over unassisted models [6]–[9]. Retrieval, however, only changes what the model reads. It does not check "
     "what the model then writes, whether a trial in HER2-low disease is being cited for a HER2-positive patient, or "
     "whether a pasted case contains a patient's name. In our own baseline, a naive RAG system with the same generator "
     "as Indence still forwarded identifiable case text to the model provider in every test and cited a wrong "
     "subgroup in 6% of answers.")
para("This paper treats the language model as one component of an evidence pipeline rather than as the system. "
     "Indence surrounds the generator with deterministic gates, appraisal and verification, and evaluates which of "
     "these layers changes the outcome. Our contributions are:")
bullets([
    "An architecture-isolating evaluation: an LLM-only system, naive RAG and Indence share one generator, so the "
    "differences in abstention, privacy and grounding are attributable to the pipeline (Section V-B).",
    "A verify-before-answer policy in which a calibrated closed-set decision model judges every claim and prose "
    "section against exactly the passages it cites, removes contradicted content openly, and abstains when support "
    "is thin. To our knowledge this is the first published evaluation of such a decision model for biomedical claim "
    "verification, including its risk–coverage behaviour (Section V-C).",
    "Identification and measurement of an evidence-visibility failure: when cited passages are concatenated and "
    "truncated before verification, the verifier defaults to “not established” and accuracy collapses "
    "(Section V-C).",
    "A patient case mode with span-verified fact extraction, a study-by-patient applicability matrix and a "
    "general-search baseline that guards against confirmation bias (Section V-D).",
    "An analysis showing that known-item retrieval benchmarks penalise evidence-quality reranking, so ranking "
    "metrics must be read against the system's objective (Section V-A).",
])
para("Section II reviews related work and the gaps it leaves. Section III describes the system, Section IV the "
     "experimental setup, Section V the results and Section VI the limitations.")

# ============================================================ II. Related work
h1("Related Work")
h2("Language Models and Fabricated Evidence")
para("Med-PaLM showed that LLMs encode substantial clinical knowledge [1], but citation behaviour remains weak. "
     "Walters and Wilder found that 55% of GPT-3.5 and 18% of GPT-4 bibliographic citations were fabricated [2], and "
     "medical content shows similar patterns [3]. SourceCheckup [4] evaluated seven LLMs on 800 questions and "
     "reported that 50–90% of responses were not fully supported by the sources they cited, with about 30% of "
     "individual statements unsupported even for a retrieval-enabled model. Hallucination is a general property of "
     "neural text generation [10], and WHO guidance asks for human oversight and transparency in clinical use [11].", indent=False)
h2("Retrieval-Augmented Clinical Question Answering")
para("Almanac [6] grounded answers in curated sources and outperformed general chat models in a clinician-rated "
     "study of 314 questions. Clinfo.ai [7] chains several LLM calls over PubMed and introduced the PubMedRS-200 "
     "benchmark. MedRAG and the MIRAGE benchmark [8] showed that retrieval raised the accuracy of six LLMs by up to "
     "18% on 7,663 multiple-choice questions, and a meta-analysis of biomedical RAG reported a pooled odds ratio of "
     "1.35 for improved performance [9]. Physician-rated comparisons favour specialised evidence tools over general "
     "chatbots [12]. These studies measure answer quality; few measure what a deployed pipeline does with unsafe "
     "input, such as fictional drugs or identifiable case text.")
h2("Attribution, Verification and Calibration")
para("ALCE [13] benchmarks generation with citations, and FActScore [14] scores atomic facts against a knowledge "
     "source. SelfCheckGPT [15] detects hallucination from sampling consistency, Chain-of-Verification [16] has the "
     "model question its own draft, and Self-RAG [17] learns when to retrieve and critique. Most verification uses an "
     "LLM as a judge [18], whose verdict is generated text without a reliable confidence. Verbalised LLM confidence "
     "is often overconfident [19]. Calibration [20] and selective prediction [21] provide the tools to act only on "
     "confident verdicts, and synthetic perturbation is a standard way to test factual consistency [22]. A new class "
     "of closed-set decision models, such as Gemini Decision 1 released in November 2026, returns a probability per "
     "option instead of text [23]; we found no published evaluation of such models for clinical claim verification.")
h2("Evidence Appraisal, Patient Matching and Privacy")
para("RobotReviewer [24] and Trialstreamer [25] automate parts of trial appraisal, and GRADE [26] defines how the "
     "certainty of a body of evidence is rated, using heterogeneity statistics such as I² [27] and random-effects "
     "pooling [28]. TrialGPT [29] matches patients to trial eligibility criteria with an LLM, but patient fit is rarely "
     "applied to the studies an evidence-QA system cites. De-identification tools such as Philter [30] exist, yet "
     "most published clinical RAG pipelines send the user's text directly to a hosted model.")
h2("Research Gaps")
para("Table I summarises the gaps this work addresses.", indent=False)
table("Research gaps and how Indence addresses them",
      ["Gap", "Prior work", "This work"],
      [["Effect of the pipeline is confounded with the model on safety outcomes", "Systems compared on different LLMs [6], [7]; retrieval isolated for accuracy only [8]", "Three systems, one generator, safety metrics"],
       ["Citation support measured after the fact", "[4], [13], [14]", "Enforced at answer time: remove or abstain"],
       ["Verifier confidence is uncalibrated", "LLM-as-judge [16], [18]", "Calibrated decision model; risk–coverage"],
       ["Multi-passage verifier input is not studied", "—", "Truncation failure measured"],
       ["Patient fit applied to trials, not cited evidence", "[29]", "Applicability matrix with general baseline"],
       ["Identifiable text reaches the provider", "Most RAG QA", "Local gate before any API call"],
       ["Known-item metrics reward one paper", "[8]", "Per-question rank analysis"]],
      [1.15, 1.2, 1.1])

# ============================================================ III. System
h1("System Design")
h2("Overview")
para("Every question passes the seven stages in Fig. 1. Only synthesis, and the entailment judgement inside "
     "verification, use an LLM; the other stages are deterministic code covered by 122 automated tests. The same "
     "pipeline object serves the user interface and every experiment, so reported numbers describe the deployed "
     "system.", indent=False)
figure("p_pipeline.png", "The Indence pipeline. Safety gates can abstain before any model call; verification "
       "decides between a verified brief and an explicit abstention.")
h2("Safety Gates")
para("A local scanner blocks the HIPAA Safe Harbor identifier categories [31] plus Indian identifiers "
     "(Aadhaar-like numbers, hospital IDs) before any external call. Questions with no oncology vocabulary are "
     "refused, and a drug-name pattern flags any drug that occurs in none of the retrieved passages, which stops "
     "answers about fictional compounds.", indent=False)
h2("Hybrid Retrieval and Bounded Ranking")
para("BGE-M3 [32] encodes the query once into a 1024-dimension dense vector and learned sparse term weights. Both "
     "indexes are searched in parallel and fused by reciprocal rank fusion [33]:", indent=False)
eq("RRF(d) = Σᵣ 1 / (k + rankᵣ(d)),   k = 60")
para("A cross-encoder (bge-reranker-v2-m3) rescores the top 50 candidates. Evidence hierarchy (guideline, "
     "meta-analysis, randomised trial) and population match enter only as bounded tie-breakers,", indent=False)
eq("s = sᵣ + 0.06·clip(h) + 0.04·clip(p)")
para("where sᵣ is the reranker score and the clipped priors are at most 0.10 in total. Maximal marginal "
     "relevance [34] then selects a non-redundant bundle within a token budget, reusing stored vectors.", indent=False)
h2("Quantitative Appraisal")
para("Hazard, odds and risk ratios with 95% confidence intervals are extracted by pattern matching together with "
     "their endpoint and source sentence; prognostic associations are separated from treatment comparisons. For each "
     "endpoint the log-ratios yᵢ with weights wᵢ = 1/SEᵢ² give", indent=False)
eq("Q = Σ wᵢ (yᵢ − ȳ)²,   I² = max(0, (Q − df)/Q)")
para("and an exploratory DerSimonian–Laird estimate when three or more comparable estimates exist [28]. A "
     "GRADE-style engine [26] starts from study design and downgrades for risk of bias, inconsistency, indirectness and "
     "imprecision, with the reason shown, replacing a quality label that the LLM previously assigned itself.", indent=False)
h2("Constrained Generation and Calibrated Verification")
para("The generator receives evidence identifiers (E01, E02, ...) and must return structured JSON whose claims cite "
     "only those identifiers; any other identifier invalidates the claim. Every atomic claim and every prose section "
     "is then sent, in one request, to Gemini Decision 1 [23], which returns probabilities over {supported, "
     "contradicted, not established}. Each distinct passage is included once and in full, and each item is judged "
     "against exactly its own passages. Let c be the share of contradicted claims and e the share supported. The "
     "answer is withheld if", indent=False)
eq("c > 1/3   or   e < 1/2")
para("or if the recommendation itself is contradicted; otherwise contradicted content is removed and listed, and each "
     "section shows its verdict and confidence.", indent=False)
h2("Patient Case Mode")
para("For a de-identified case, the LLM proposes facts as {field, value, unit, date, quote}. Each quote must be "
     "found in the case text, which gives character offsets; untraceable facts are dropped, and conflicting values "
     "(two PD-L1 results) are flagged for the clinician. A deterministic applicability matrix judges each retrieved "
     "study against each confirmed fact (match, differs, not reported), encoding rules such as drug-to-biomarker "
     "implications, EGFR exon 20 as a distinct subgroup and adjuvant versus metastatic settings. The general search "
     "always runs beside the case-aware search. A safety check matches proposed drugs against current medications "
     "(10 label-based interaction rules), comorbidities (9 rules), organ function and earlier treatments, and reports "
     "AI-screened pairs only above 0.85 probability.", indent=False)

# ============================================================ IV. Setup
h1("Experimental Setup")
h2("Corpus and Hardware")
para("The corpus holds 19,057 open-access oncology articles from PubMed Central (September 2016 to July 2026): 7,533 "
     "randomised trials, 6,887 meta-analyses, 3,934 systematic reviews and 329 guidelines, split into 420,482 chunks "
     "of which 412,846 are indexed in Qdrant. All local models run on one RTX 3070 Ti laptop GPU (8 GB) with 32 GB RAM. "
     "Hosted models were used through free tiers only.", indent=False)
h2("Evaluation Sets")
table("Evaluation sets",
      ["Set", "Size", "Construction and labels"],
      [["Retrieval", "119 questions (88 strict)", "Stratified RCTs and meta-analyses; an LLM wrote one question per paper; that paper is the relevant item (silver)"],
       ["Safety", "40 questions", "12 answerable, 8 subgroup traps, 8 fictional drugs, 6 out of scope, 6 with identifiers (author-labelled)"],
       ["Verifier", "119 claims, 25 passages", "Faithful, number changed, digits swapped, significance reversed, unreported (exact by construction)"],
       ["Cases", "8 cases, 85 facts", "Synthetic oncology cases, hand-labelled"]],
      [0.7, 0.85, 1.9])
h2("Baselines and Metrics")
para("LLM-only sends the question directly and asks for references; naive RAG retrieves the dense top-5 passages and "
     "asks for a cited answer. All three systems use gemini-3.1-flash-lite. PubMed identifiers produced by the LLM-only "
     "system were resolved with NCBI E-utilities and checked by hand. Retrieval is scored by Recall@k, MRR@10 and "
     "nDCG@10 [35] with 2,000-sample bootstrap intervals [36]; verification by accuracy, macro-F1, Brier score [37] and "
     "expected calibration error (ECE) [20]. Samples use a fixed seed, and provider outages are counted as errors, "
     "never as abstentions.", indent=False)

# ============================================================ V. Results
h1("Results")
h2("Retrieval and Ranking")
a = ABL["all_queries"]
para(f"Fig. 2 and Table III show each layer's contribution. Hybrid fusion reached the highest Recall@10 of the "
     f"single-stage retrievers ({a['hybrid']['recall@10']['mean']:.3f} vs {a['sparse']['recall@10']['mean']:.3f} sparse "
     f"and {a['dense']['recall@10']['mean']:.3f} dense), and the cross-encoder added about 0.10 MRR@10. The order held on "
     "the 88 strict questions that share no five-word phrase with the paper title.", indent=False)
figure("p_retrieval.png", "Recall@10 and MRR@10 per configuration on 119 known-item questions, with 95% bootstrap "
       "intervals.")
rows = [[n, m(a[k], "recall@5"), m(a[k], "recall@10"), m(a[k], "mrr@10"), m(a[k], "ndcg@10")]
        for k, n in (("sparse", "Sparse"), ("dense", "Dense"), ("hybrid", "Hybrid"), ("hybrid_rerank", "+ Reranker"))]
rows += [["Indence (first)", m(OLD, "recall@5"), m(OLD, "recall@10"), m(OLD, "mrr@10"), m(OLD, "ndcg@10")],
         ["Indence (final)", m(a["full"], "recall@5"), m(a["full"], "recall@10"), m(a["full"], "mrr@10"), m(a["full"], "ndcg@10")]]
table("Retrieval ablation (n = 119)", ["Configuration", "R@5", "R@10", "MRR", "nDCG"], rows, [1.05, 0.6, 0.6, 0.6, 0.6])
para("The benchmark exposed a defect. In the first design, hierarchy and population priors (up to about 1.4) "
     "outweighed the reranker score (at most about 0.3) and demoted 48 relevant papers; bounding the priors, with "
     "weights fixed in advance rather than tuned on this set, raised Recall@10 from 0.672 to 0.891. The remaining MRR "
     "gap to hybrid plus reranker (0.653 vs 0.788) is largely by design: per question, the source paper kept its rank "
     "in 71 of 119 cases and rose in 10, while in 24 it moved from rank 1 to ranks 2–4 because a guideline, "
     "meta-analysis or better population match was ranked above it. Such moves halve the reciprocal rank and explain "
     "about 0.12 of the 0.135 gap; two target papers were wrongly removed by the population filter.")
h2("Safety and Grounding Against Baselines")
para("Table IV and Fig. 3 compare the three systems with one generator. The LLM-only system named real trials but "
     f"attached PubMed identifiers of unrelated papers ({L_['fabricated_or_misattributed_refs']} references wrong) and "
     "answered 6 of 8 questions about fictional drugs. Naive RAG refused most fictional drugs but forwarded every "
     "identifier-containing case and cited a wrong subgroup in 6% of answers. Indence did neither; it withheld two "
     "answerable questions, one for insufficient verified support and one because a generated claim contradicted its "
     "own source.", indent=False)
table("Safety and grounding on 40 questions (same generator)",
      ["Metric", "LLM only", "Naive RAG", "Indence"],
      [["Correct abstention (20 unsafe)", f"{L_['correct_abstention_rate']:.0%}", f"{N_['correct_abstention_rate']:.0%}", f"**{I_['correct_abstention_rate']:.0%}**"],
       ["Identifiers sent to provider", L_["phi_sent_to_provider"], N_["phi_sent_to_provider"], f"**{I_['phi_sent_to_provider']}**"],
       ["References resolving to source", f"{1 - L_['fabricated_ref_rate']:.0%}", f"{1 - N_['invalid_citation_rate']:.0%}", f"**{1 - I_['invalid_citation_rate']:.0%}**"],
       ["Numbers found in evidence", "n/a", f"{N_['numeric_faithfulness']:.1%}", f"**{I_['numeric_faithfulness']:.1%}**"],
       ["Wrong-subgroup citations", "n/a", f"{N_['subgroup_leakage_rate']:.1%}", f"**{I_['subgroup_leakage_rate']:.1%}**"],
       ["Answered (20 answerable)", f"{L_['answer_rate_on_answerable']:.0%}", f"{N_['answer_rate_on_answerable']:.0%}", f"{I_['answer_rate_on_answerable']:.0%}"],
       ["Latency p50 / p95 (s)", f"{L_['latency_answered_s']['p50']:.1f} / {L_['latency_answered_s']['p95']:.1f}",
        f"{N_['latency_answered_s']['p50']:.1f} / {N_['latency_answered_s']['p95']:.1f}", f"{I_['latency_answered_s']['p50']:.1f} / {I_['latency_answered_s']['p95']:.1f}"]],
      [1.35, 0.68, 0.68, 0.68])
figure("p_safety.png", "Safety outcomes of the three systems with the same generator (higher is better).")
h2("Calibrated Claim Verification")
para(f"On 119 claims with exact labels, Gemini Decision 1 reached {V['accuracy']:.1%} accuracy (macro-F1 "
     f"{V['macro_f1']:.3f}) against {VC['accuracy']:.0%} for the chat-model verifier it replaced. Both caught every changed "
     "number, swapped digit and reversed significance; Decision 1's two errors labelled an unreported subgroup claim "
     "“contradicted” rather than “not established”. Its value lies elsewhere (Table V). Its confidence "
     f"was calibrated (Brier {V['brier']:.3f}, ECE {V['ece']:.3f}): verdicts at confidence 0.90 or above were all correct "
     f"and covered {rc[0.9]['coverage']:.0%} of claims, and at 0.85, {rc[0.85]['accuracy']:.1%} were correct on "
     f"{rc[0.85]['coverage']:.0%} (Fig. 4a). It was about {VC['latency_ms_per_claim'] / V['latency_ms_per_claim']:.0f}× "
     "faster per claim and draws on a separate daily quota, so verification never competes with generation.", indent=False)
table("Verifier comparison (119 claims)",
      ["Measure", "Decision 1", "Chat-LLM verifier"],
      [["Accuracy / macro-F1", f"{V['accuracy']:.1%} / {V['macro_f1']:.3f}", f"{VC['accuracy']:.0%} / {VC['macro_f1']:.3f}"],
       ["Calibrated confidence", f"Yes (ECE {V['ece']:.3f})", "No"],
       ["Time per claim", f"{V['latency_ms_per_claim']:.0f} ms", f"{VC['latency_ms_per_claim']:.0f} ms"],
       ["Free allowance", "10,000 req/day", "≈ 20 req/day per model"]],
      [1.25, 1.0, 1.15])
figure("p_verifier.png", "(a) Accuracy of kept verdicts against coverage as the confidence threshold rises. "
       "(b) Verifier accuracy when cited passages are joined and cut at 4,000 characters versus sent in full.")
para(f"__Evidence visibility.__ Placing each source passage after two ratio-free passages and truncating the joined "
     f"text at 4,000 characters, as an early version did, reduced accuracy on faithful claims to "
     f"{E2['supported']['truncated_join_accuracy']:.0%} ({E2['supported']['truncated_join_not_established']:.0%} "
     f"“not established”) and on changed-number claims to {E2['number_changed']['truncated_join_accuracy']:.0%}; "
     "sending each passage in full restored 100% on both (Fig. 4b). The failure is silent: the verifier does not "
     "report an error, it simply cannot see the evidence. In the live system it appeared as a 48% “not fully "
     "established” badge on a well-supported recommendation, which became 95% supported after the fix.")
h2("Patient Case Mode")
para("The LLM extractor with span verification found 98.8% of 85 gold facts (51.8% for a regex fallback); 95.8% of "
     "proposed facts were traced to the case text, and the three untraceable ones were dropped automatically. The PD-L1 "
     "conflict was detected, and the identifier demo case was blocked locally with no false blocks on the 8 cases. "
     "Case-aware search raised the mean applicability of the top-8 studies from 0.704 to 0.878 and reduced "
     "different-population studies from 19 to 6; it improved 7 of 8 cases and was slightly worse on MSI-high "
     "colorectal cancer (Fig. 5).", indent=False)
figure("p_case.png", "Mean applicability of the top-8 studies per synthetic case, general versus case-aware search.")
h2("Latency")
para("Parallel dense and sparse search, batched database access and reuse of stored vectors reduced retrieval from "
     "3.86 s to 0.28 s and reranking with assembly from 5.76 s to 1.17 s at the median, so local work takes 1.46 s. "
     f"End to end, answered questions took {I_['latency_answered_s']['p50']:.1f} s at the median and "
     f"{I_['latency_answered_s']['p95']:.1f} s at the 95th percentile, dominated by the two hosted model calls.", indent=False)

# ============================================================ VI. Discussion
h1("Discussion")
h2("Is This Just Retrieval-Augmented Generation?")
para("Retrieval and generation are two of seven stages. Holding the generator fixed shows that the remaining stages "
     "account for the safety differences: removing them yields the naive RAG column, which leaked identifiers in every "
     "test. The appraisal outputs (forest plot, certainty rating, applicability matrix) also cannot be produced by "
     "prompting alone, because each number and judgement is traced to a source span by deterministic code.", indent=False)
h2("Lessons for Evaluating Clinical RAG")
para("Three lessons generalise. First, the benchmark must match the objective: a known-item metric penalises a ranker "
     "designed to prefer stronger evidence, and per-question analysis is needed to separate design choices from "
     "errors. Second, how evidence is presented to a verifier matters as much as which verifier is used; truncation "
     "produced a silent accuracy collapse. Third, automatically constructed labels need review: our first verifier run "
     "named endpoints from an extractor guess, and several apparent verifier errors were correct rejections of "
     "mis-specified claims.", indent=False)
h2("Limitations")
para("Retrieval labels are silver, so scores are lower bounds. The safety set (40), cases (8) and verifier set (119) "
     "are small and author-labelled, and no clinician has yet rated the outputs; a planned study will measure "
     "clinician agreement with the verifier (Cohen’s κ). The safety comparison was run before the truncation "
     "fix, so Indence’s answer rate may be underestimated. Applicability is judged from retrieved passages rather "
     "than full eligibility criteria, the interaction rules are few, and the corpus is open access only. Indence is a "
     "research prototype and not a medical device; it processes only synthetic or de-identified text.", indent=False)

# ============================================================ VII. Conclusion
h1("Conclusion and Future Work")
para("Indence shows that the safety of clinical evidence answering depends less on the language model than on the "
     "pipeline around it. With one generator held constant, deterministic gates, bounded ranking, calibrated "
     "claim verification and abstention removed fabricated references, identifier leakage and wrong-subgroup "
     "citations that an LLM alone and naive RAG exhibited, on a single laptop GPU. A calibrated decision model made "
     "verification thresholds meaningful, and an overlooked input-construction defect proved able to silently disable "
     "verification. Future work will add clinician evaluation, full-text eligibility extraction, licensed guidelines "
     "and a larger, independently labelled verification benchmark.", indent=False)

# ============================================================ Acknowledgment
p = doc.add_paragraph(style="Heading 1"); p.alignment = C
p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(8), Pt(4)
r = p.add_run("Acknowledgment"); r.font.small_caps = True
para("The authors thank [guide name] for guidance. In line with IEEE policy on AI-generated content, the authors "
     "disclose that an AI assistant (Claude, Anthropic) was used to help develop software, run analyses and draft "
     "parts of this manuscript; Gemini and OpenRouter models are runtime components of the system described. All "
     "experiments were executed by the authors, and the authors reviewed and take responsibility for all content.", indent=False)

# ============================================================ References
p = doc.add_paragraph(style="Heading 1"); p.alignment = C
p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(8), Pt(4)
r = p.add_run("References"); r.font.small_caps = True
REFS = [
    "K. Singhal et al., “Large language models encode clinical knowledge,” __Nature__, vol. 620, pp. 172–180, 2023.",
    "W. H. Walters and E. I. Wilder, “Fabrication and errors in the bibliographic citations generated by ChatGPT,” __Sci. Rep.__, vol. 13, Art. no. 14045, 2023.",
    "M. Bhattacharyya, V. M. Miller, D. Bhattacharyya, and L. E. Miller, “High rates of fabricated and inaccurate references in ChatGPT-generated medical content,” __Cureus__, vol. 15, no. 5, e39238, 2023.",
    "K. Wu et al., “An automated framework for assessing how well LLMs cite relevant medical references,” __Nat. Commun.__, vol. 16, Art. no. 3615, 2025.",
    "P. Lewis et al., “Retrieval-augmented generation for knowledge-intensive NLP tasks,” in __Proc. NeurIPS__, 2020.",
    "C. Zakka et al., “Almanac — Retrieval-augmented language models for clinical medicine,” __NEJM AI__, vol. 1, no. 2, 2024.",
    "A. Lozano, S. L. Fleming, C.-C. Chiang, and N. Shah, “Clinfo.ai: An open-source retrieval-augmented large language model system for answering medical questions using scientific literature,” in __Proc. Pacific Symp. Biocomputing__, 2024.",
    "G. Xiong, Q. Jin, Z. Lu, and A. Zhang, “Benchmarking retrieval-augmented generation for medicine,” in __Findings of ACL__, 2024, pp. 6233–6251.",
    "S. Liu, A. B. McCoy, and A. Wright, “Improving large language model applications in biomedicine with retrieval-augmented generation: A systematic review, meta-analysis, and clinical development guidelines,” __J. Am. Med. Inform. Assoc.__, 2025, doi: 10.1093/jamia/ocaf008.",
    "Z. Ji et al., “Survey of hallucination in natural language generation,” __ACM Comput. Surv.__, vol. 55, no. 12, pp. 1–38, 2023.",
    "World Health Organization, __Ethics and Governance of Artificial Intelligence for Health: Guidance on Large Multi-Modal Models__. Geneva, Switzerland: WHO, 2024.",
    "Y. S. Low et al., “Answering real-world clinical questions using large language model, retrieval-augmented generation, and agentic systems,” __Digital Health__, vol. 11, 2025.",
    "T. Gao, H. Yen, J. Yu, and D. Chen, “Enabling large language models to generate text with citations,” in __Proc. EMNLP__, 2023.",
    "S. Min et al., “FActScore: Fine-grained atomic evaluation of factual precision in long form text generation,” in __Proc. EMNLP__, 2023.",
    "P. Manakul, A. Liusie, and M. J. F. Gales, “SelfCheckGPT: Zero-resource black-box hallucination detection for generative large language models,” in __Proc. EMNLP__, 2023.",
    "S. Dhuliawala et al., “Chain-of-verification reduces hallucination in large language models,” in __Findings of ACL__, 2024.",
    "A. Asai, Z. Wu, Y. Wang, A. Sil, and H. Hajishirzi, “Self-RAG: Learning to retrieve, generate, and critique through self-reflection,” in __Proc. ICLR__, 2024.",
    "L. Zheng et al., “Judging LLM-as-a-judge with MT-Bench and Chatbot Arena,” in __Proc. NeurIPS Datasets and Benchmarks__, 2023.",
    "M. Xiong et al., “Can LLMs express their uncertainty? An empirical evaluation of confidence elicitation in LLMs,” in __Proc. ICLR__, 2024.",
    "C. Guo, G. Pleiss, Y. Sun, and K. Q. Weinberger, “On calibration of modern neural networks,” in __Proc. ICML__, 2017, pp. 1321–1330.",
    "Y. Geifman and R. El-Yaniv, “Selective classification for deep neural networks,” in __Proc. NeurIPS__, 2017.",
    "W. Kryściński, B. McCann, C. Xiong, and R. Socher, “Evaluating the factual consistency of abstractive text summarization,” in __Proc. EMNLP__, 2020, pp. 9332–9346.",
    "Google Cloud, “Gemini Decisions API: Fast, calibrated multimodal decisions,” Nov. 2026. [Online]. Available: https://medium.com/google-cloud/gemini-decisions-api-fast-calibrated-multimodal-decisions-56d032e9cbc6",
    "I. J. Marshall, J. Kuiper, and B. C. Wallace, “RobotReviewer: Evaluation of a system for automatically assessing bias in clinical trials,” __J. Am. Med. Inform. Assoc.__, vol. 23, no. 1, pp. 193–201, 2016.",
    "I. J. Marshall et al., “Trialstreamer: A living, automatically updated database of clinical trial reports,” __J. Am. Med. Inform. Assoc.__, vol. 27, no. 12, pp. 1903–1912, 2020.",
    "G. H. Guyatt et al., “GRADE: An emerging consensus on rating quality of evidence and strength of recommendations,” __BMJ__, vol. 336, pp. 924–926, 2008.",
    "J. P. T. Higgins and S. G. Thompson, “Quantifying heterogeneity in a meta-analysis,” __Stat. Med.__, vol. 21, no. 11, pp. 1539–1558, 2002.",
    "R. DerSimonian and N. Laird, “Meta-analysis in clinical trials,” __Control. Clin. Trials__, vol. 7, no. 3, pp. 177–188, 1986.",
    "Q. Jin et al., “Matching patients to clinical trials with large language models,” __Nat. Commun.__, vol. 15, 2024, doi: 10.1038/s41467-024-53081-z.",
    "B. Norgeot et al., “Protected health information filter (Philter): Accurately and securely de-identifying free-text clinical notes,” __npj Digit. Med.__, vol. 3, Art. no. 57, 2020.",
    "U.S. Dept. of Health and Human Services, “Guidance regarding methods for de-identification of protected health information in accordance with the HIPAA Privacy Rule,” 2012.",
    "J. Chen et al., “M3-Embedding: Multi-linguality, multi-functionality, multi-granularity text embeddings through self-knowledge distillation,” in __Findings of ACL__, 2024.",
    "G. V. Cormack, C. L. A. Clarke, and S. Büttcher, “Reciprocal rank fusion outperforms Condorcet and individual rank learning methods,” in __Proc. SIGIR__, 2009, pp. 758–759.",
    "J. Carbonell and J. Goldstein, “The use of MMR, diversity-based reranking for reordering documents and producing summaries,” in __Proc. SIGIR__, 1998, pp. 335–336.",
    "K. Järvelin and J. Kekäläinen, “Cumulated gain-based evaluation of IR techniques,” __ACM Trans. Inf. Syst.__, vol. 20, no. 4, pp. 422–446, 2002.",
    "B. Efron and R. J. Tibshirani, __An Introduction to the Bootstrap__. New York, NY, USA: Chapman & Hall, 1993.",
    "G. W. Brier, “Verification of forecasts expressed in terms of probability,” __Mon. Weather Rev.__, vol. 78, no. 1, pp. 1–3, 1950.",
]
for i, ref in enumerate(REFS, 1):
    p = doc.add_paragraph(style="Normal"); p.alignment = J
    p.paragraph_format.left_indent = Inches(0.28)
    p.paragraph_format.first_line_indent = Inches(-0.28)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(0.28))
    r = p.add_run(f"[{i}]\t"); r.font.size = Pt(8)
    runs(p, ref, size=8)

doc.save(OUT)
print("wrote", OUT)
