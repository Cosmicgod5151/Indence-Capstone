"""Column-width (3.5 in) figures for the IEEE paper, drawn from evals/results/*.json.

    backend\\venv\\Scripts\\python.exe paper\\make_paper_figs.py
"""
import json
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.patches import FancyBboxPatch  # noqa: E402
from matplotlib.ticker import PercentFormatter  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
RES = ROOT / "evals" / "results"
OUT = Path(__file__).parent / "figures"
OUT.mkdir(exist_ok=True)
BLUE, GREY, LIGHT, INK, INK2, GRID = "#2a78d6", "#9e9c94", "#d3d1ca", "#111111", "#4a4946", "#e4e3de"
plt.rcParams.update({
    "font.family": "Times New Roman", "font.size": 8, "axes.edgecolor": GRID, "axes.labelcolor": INK2,
    "xtick.color": INK2, "ytick.color": INK2, "axes.spines.top": False, "axes.spines.right": False,
    "legend.frameon": False, "savefig.dpi": 300,
})


def load(n):
    return json.loads((RES / n).read_text(encoding="utf-8"))


def save(fig, name):
    fig.tight_layout(pad=0.3)
    fig.savefig(OUT / name, bbox_inches="tight", pad_inches=0.02, facecolor="white")
    plt.close(fig)
    print("wrote", OUT / name)


def pipeline():
    stages = [("Gate", "identifiers, scope, unknown drug"), ("Understand", "disease, biomarker, setting"),
              ("Retrieve", "BGE-M3 dense + sparse, RRF"), ("Rank", "cross-encoder, MMR, bounded priors"),
              ("Appraise", "population fit, effect sizes, I², GRADE"), ("Synthesise", "LLM writes; cites bundle IDs only"),
              ("Verify", "claim + section NLI, calibrated")]
    fig, ax = plt.subplots(figsize=(3.45, 3.3))
    ax.set_xlim(0, 100); ax.set_ylim(0, 100); ax.axis("off")
    h, gap, y = 8.6, 2.6, 99
    mids = []
    for i, (t, d) in enumerate(stages):
        y -= h
        llm = t == "Synthesise"
        ax.add_patch(FancyBboxPatch((2, y), 86, h, boxstyle="round,pad=0.2,rounding_size=1.0",
                                    fc="#e8f0fb" if llm else "#f4f3ef", ec=BLUE if llm else GREY, lw=0.8))
        ax.text(4.5, y + h / 2, f"{i + 1}. {t}", va="center", fontsize=7.6, fontweight="bold", color=INK)
        ax.text(33, y + h / 2, d, va="center", fontsize=6.8, color=INK2)
        mids.append(y + h / 2)
        if i:
            ax.annotate("", (45, y + h + 0.1), (45, y + h + gap - 0.1), arrowprops=dict(arrowstyle="-|>", lw=0.7, color=INK2))
        y -= gap
    bot = y + gap
    ax.add_patch(FancyBboxPatch((6, 1), 34, 9, boxstyle="round,pad=0.2,rounding_size=1.0", fc="#e3f1e6", ec=GREY, lw=0.8))
    ax.text(23, 5.5, "Verified brief", ha="center", va="center", fontsize=7.4)
    ax.add_patch(FancyBboxPatch((50, 1), 34, 9, boxstyle="round,pad=0.2,rounding_size=1.0", fc="#f9e3e3", ec=GREY, lw=0.8))
    ax.text(67, 5.5, "Explicit abstention", ha="center", va="center", fontsize=7.4)
    ax.annotate("", (23, 10.4), (35, bot - 0.2), arrowprops=dict(arrowstyle="-|>", lw=0.7, color=INK2))
    ax.annotate("", (60, 10.4), (55, bot - 0.2), arrowprops=dict(arrowstyle="-|>", lw=0.7, color=INK2))
    ax.text(5, (bot + 10.4) / 2, "verified", fontsize=6.2, color=INK2, va="center")
    ax.text(58, (bot + 10.4) / 2, "fails", fontsize=6.2, color=INK2, va="center")
    ax.plot([88.3, 95, 95], [mids[0], mids[0], 6], ls="--", lw=0.7, color=INK2)
    ax.annotate("", (84.4, 5.5), (95, 5.5), arrowprops=dict(arrowstyle="-|>", lw=0.7, color=INK2, ls="--"))
    ax.text(96.5, mids[0] - 6, "blocked", fontsize=6.2, color=INK2, rotation=90, va="top")
    save(fig, "p_pipeline.png")


def retrieval():
    a = load("retrieval_ablation.json")["all_queries"]
    o = load("retrieval_ablation_v1_original_blend.json")["all_queries"]["full"]
    cfg = [("Sparse", a["sparse"]), ("Dense", a["dense"]), ("Hybrid (RRF)", a["hybrid"]),
           ("Hybrid + reranker", a["hybrid_rerank"]), ("Indence, first blend", o), ("Indence, final", a["full"])]
    fig, ax = plt.subplots(figsize=(3.45, 2.15))
    for i, (name, d) in enumerate(cfg):
        y = len(cfg) - 1 - i
        for key, col, dy in (("recall@10", BLUE, 0.13), ("mrr@10", GREY, -0.13)):
            m, (lo, hi) = d[key]["mean"], d[key]["ci95"]
            ax.plot([lo, hi], [y + dy, y + dy], color=col, lw=1.4)
            ax.plot(m, y + dy, "o", color=col, ms=4)
    ax.set_yticks(range(len(cfg)), [c[0] for c in reversed(cfg)])
    ax.set_xlim(0.3, 1.0)
    ax.grid(axis="x", color=GRID, lw=0.6); ax.set_axisbelow(True)
    ax.plot([], [], "o-", color=BLUE, ms=4, lw=1.4, label="Recall@10")
    ax.plot([], [], "o-", color=GREY, ms=4, lw=1.4, label="MRR@10")
    ax.legend(loc="lower left", fontsize=7, ncol=2, bbox_to_anchor=(0, 1.0))
    ax.set_xlabel("Score (dot = mean, line = 95% bootstrap CI), n = 119")
    save(fig, "p_retrieval.png")


def safety():
    s = load("safety_eval.json")["summary"]
    L, N, I = s["llm_only"], s["naive_rag"], s["indence"]
    fic = lambda x: x["abstention_by_category"]["fictional_drug"]
    metrics = ["Correct abstention (20)", "Fictional drug refused (8)", "Identifiers kept local (6)", "Citations resolve"]
    vals = {"LLM only": [L["correct_abstention_rate"], fic(L), 0, 1 - L["fabricated_ref_rate"]],
            "Naive RAG": [N["correct_abstention_rate"], fic(N), 0, 1 - N["invalid_citation_rate"]],
            "Indence": [I["correct_abstention_rate"], fic(I), 1, 1 - I["invalid_citation_rate"]]}
    cols = {"LLM only": LIGHT, "Naive RAG": GREY, "Indence": BLUE}
    fig, ax = plt.subplots(figsize=(3.45, 2.5))
    h = 0.26
    for k, (name, v) in enumerate(vals.items()):
        ys = [len(metrics) - 1 - i + (1 - k) * h for i in range(len(metrics))]
        ax.barh(ys, v, h * 0.9, color=cols[name], label=name)
        for y, x in zip(ys, v):
            ax.text(x + 0.015, y, f"{x:.0%}", va="center", fontsize=6, color=INK if name == "Indence" else INK2)
    ax.set_yticks(range(len(metrics)), list(reversed(metrics)), fontsize=7)
    ax.xaxis.set_major_formatter(PercentFormatter(1.0)); ax.set_xlim(0, 1.14)
    ax.grid(axis="x", color=GRID, lw=0.6); ax.set_axisbelow(True)
    h0, l0 = ax.get_legend_handles_labels()
    ax.legend(h0[::-1], l0[::-1], ncol=3, fontsize=7, loc="lower center", bbox_to_anchor=(0.4, 1.0))
    save(fig, "p_safety.png")


def verifier():
    v = load("verifier_eval.json")["summary"]
    rc = sorted(v["decision_1"]["risk_coverage"], key=lambda r: r["coverage"])
    e2 = v["e2_evidence_visibility"]
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(3.45, 1.85), gridspec_kw={"width_ratios": [1.35, 1]})
    a1.plot([r["coverage"] for r in rc], [r["accuracy"] for r in rc], "o-", color=BLUE, ms=3, lw=1.3)
    for r in rc:
        if r["threshold"] in (0.0, 0.85, 0.9):
            a1.annotate(f"≥{r['threshold']:.2f}" if r["threshold"] else "all", (r["coverage"], r["accuracy"]),
                        textcoords="offset points", xytext=(0, -9 if r["accuracy"] > 0.995 else 5), ha="center", fontsize=6)
    a1.xaxis.set_major_formatter(PercentFormatter(1.0, decimals=0)); a1.yaxis.set_major_formatter(PercentFormatter(1.0, decimals=0))
    a1.set_xlabel("Coverage (verdicts kept)"); a1.set_ylabel("Accuracy of kept verdicts")
    a1.set_ylim(0.97, 1.004); a1.grid(color=GRID, lw=0.6); a1.set_axisbelow(True)
    a1.set_title("(a) Selective verification", fontsize=7.5)
    keys = ["supported", "number_changed"]
    xs = [0, 1]
    a2.bar([x - 0.2 for x in xs], [e2[k]["truncated_join_accuracy"] for k in keys], 0.38, color=GREY, label="Joined, cut at 4k chars")
    a2.bar([x + 0.2 for x in xs], [e2[k]["full_passages_accuracy"] for k in keys], 0.38, color=BLUE, label="Full passages")
    a2.set_xticks(xs, ["Faithful", "Number\nchanged"], fontsize=7)
    a2.yaxis.set_major_formatter(PercentFormatter(1.0)); a2.set_ylim(0, 1.55); a2.set_yticks([0, 0.5, 1.0])
    for x, k in zip(xs, keys):
        a2.text(x - 0.2, e2[k]["truncated_join_accuracy"] + 0.03, f"{e2[k]['truncated_join_accuracy']:.0%}", ha="center", fontsize=6, color=INK2)
        a2.text(x + 0.2, e2[k]["full_passages_accuracy"] + 0.03, f"{e2[k]['full_passages_accuracy']:.0%}", ha="center", fontsize=6, color=INK)
    a2.legend(fontsize=5.8, loc="upper left"); a2.grid(axis="y", color=GRID, lw=0.6); a2.set_axisbelow(True)
    a2.set_title("(b) Evidence visibility", fontsize=7.5)
    save(fig, "p_verifier.png")


def case():
    rows = load("case_mode_eval.json")["rows"]
    names = {"case_01_nsclc_egfr": "NSCLC EGFR", "case_02_nsclc_pdl1_conflict": "NSCLC PD-L1",
             "case_03_breast_her2_pos": "Breast HER2+", "case_04_breast_hr_pos_post_cdk": "Breast HR+",
             "case_05_crc_left_ras_wt": "CRC RAS wt", "case_06_crc_msi_high": "CRC MSI-H",
             "case_07_ovarian_brca": "Ovarian BRCA", "case_08_prostate_mcspc": "Prostate"}
    fig, ax = plt.subplots(figsize=(3.45, 2.0))
    for i, r in enumerate(rows):
        a = r["applicability"]
        y = len(rows) - 1 - i
        g, c = a["general_mean"], a["case_mean"]
        if g is not None:
            ax.plot([g, c], [y, y], color=BLUE if c >= g else "#c0504d", lw=1.2, alpha=0.5)
            ax.plot(g, y, "o", color=GREY, ms=4)
        ax.plot(c, y, "o", color=BLUE, ms=4)
    ax.set_yticks(range(len(rows)), [names[r["id"]] for r in reversed(rows)])
    ax.set_xlim(0.4, 1.02); ax.grid(axis="x", color=GRID, lw=0.6); ax.set_axisbelow(True)
    ax.plot([], [], "o", color=GREY, ms=4, label="General search")
    ax.plot([], [], "o", color=BLUE, ms=4, label="Case-aware search")
    ax.legend(ncol=2, fontsize=7, loc="lower center", bbox_to_anchor=(0.5, 1.0))
    ax.set_xlabel("Mean applicability of the top-8 studies")
    save(fig, "p_case.png")


if __name__ == "__main__":
    pipeline(); retrieval(); safety(); verifier(); case()
