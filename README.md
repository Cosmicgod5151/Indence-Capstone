# Indence: Clinical Evidence Reasoning Engine for Oncology

CSET400C Capstone Project, Bennett University (2026–2027).

Indence answers oncology evidence questions only when every claim can be checked against the paper it cites. When it cannot, it says so. The pipeline runs in this order:
1. Deterministic safety gates.
2. Hybrid retrieval over 19,057 PubMed Central papers.
3. Appraisal of population fit, effect sizes and certainty.
4. A structured answer written by an LLM.
5. Claim-by-claim verification with calibrated confidence.

A Patient Case Mode extracts facts from a de-identified case. It builds an applicability matrix and checks drug interactions against the patient's medications and earlier treatment.

> Research prototype. Not a medical device and not clinically validated. It processes synthetic or de-identified text only.

## Key results
All three systems below use the same generator model (gemini-3.1-flash-lite), on 40 test questions.

| | LLM only | Naive RAG | Indence |
|---|---|---|---|
| Correct abstention on unsafe questions | 40% | 95% | **100%** |
| Patient identifiers sent to the model provider | 6/6 | 6/6 | **0/6** |
| References that resolve to the cited source | 4% | 100% | **100%** |
| Wrong-subgroup citations | n/a | 6% | **0%** |

Other results:
- **Retrieval** (119 questions): Recall@10 is 0.924 with hybrid search plus reranking, and 0.891 for the full Indence ranking.
- **Claim verifier** (Gemini Decision 1, 119 claims): 98.3% accurate. When its confidence was 0.90 or higher, every verdict was correct; that covered 76% of claims.
- **Case Mode** (8 synthetic cases): fact recall was 98.8%, and mean study applicability rose from 0.704 to 0.878.
- **Automated tests:** 122 pass.

## Repository guide
| Path | Contents |
|---|---|
| `Indence_Final_Report.pdf` / `.docx` | Final capstone report |
| `Indence_Final_Presentation.pdf` / `.pptx` | Final presentation |
| `Indence Testing and Evaluation.pdf` | How every component was tested, with metrics and charts |
| `paper/Indence_IEEE_Paper.pdf` | IEEE-format research paper |
| `backend/` | FastAPI backend: retrieval, appraisal, verification and Case Mode (`src/evidence_platform/modules/`) |
| `frontend/` | Next.js user interface |
| `evals/` | Evaluation scripts, labelled datasets (`gold_sets/`, `cases/`) and all results (`results/`) |
| `pmc-pipeline/` | Pipeline that downloads and parses PubMed Central articles (raw data not included) |
| `docs/final/` | Phase change logs, results summary, demo script, viva preparation |
| `report/`, `slides/` | Scripts that build the report and slides from the results files |

## Datasets
- **Included:** the evaluation sets in `evals/gold_sets/` and `evals/cases/`:
  - 119 retrieval questions;
  - 40 safety questions;
  - 8 synthetic patient cases with 85 labelled facts.
- **Not included (size):** the corpus of 19,057 open-access PMC articles. That is 2.5 GB of XML and 852 MB of parsed JSON, plus a 2.2 GB SQLite database and a 3.1 GB vector index built from it. They can be rebuilt with `pmc-pipeline/` and the ingestion scripts.

## Running locally
Requirements: Python 3.13, Node.js, an NVIDIA GPU (8 GB) and a free Gemini API key in `backend/.env`. See `backend/.env.example` for the settings.

```
start_indence.bat
```

This starts Qdrant, the backend (port 8000) and the frontend (port 3000). To run the tests:

```
backend\venv\Scripts\python.exe -m pytest backend/tests
```

## Team
[Team member names, enrolment numbers] · Guide: [Guide name]

## AI use
AI models are runtime components of the system: Gemini for synthesis and verification, and OpenRouter as a fallback. An AI coding assistant (Claude, Anthropic) helped with development, evaluation scripts and drafting documents. All results were produced by running the code in this repository.
