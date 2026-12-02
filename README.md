# Vendor AI Usage Risk Pipeline — Optiv Case Study 1 (Top 5)

An AI-first, audit-grade pipeline that determines whether a financial institution's third-party vendors (**Meridian Financial**) use AI in the services they provide, how much risk that creates, and exactly which public evidence supports every finding.

> **Versions.** This repository contains the **v1 reference implementation** (deterministic pipeline, fixed OSINT sweep, keyword pre-filter + LLM classifier). The **v2 AI-first pipeline** described below (LangGraph research agent, RAG evidence index, Pydantic-validated reasoning, reviewer pass, labelled evaluation) is maintained in a private repository; a walkthrough is available on request.

---

## Design principle

**AI does the research. It is never the source of truth.**

Every version keeps four guarantees:

| Guarantee | What it means |
|---|---|
| **Deterministic criticality** | Vendor criticality comes from a fixed rubric. The same vendor profile always gets the same tier. No LLM involved. |
| **Quote Guard** | Every quote an LLM cites must match the cached source text exactly. A quote that doesn't match is discarded. The model cannot invent evidence. |
| **Coverage gaps are gaps** | An unreachable or blocked source is reported as a *Coverage Gap*, never as a "No AI found" finding. |
| **No keys in code** | All API keys and model settings come from environment variables. |

The pipeline relies **only on public information (OSINT)**: it does not contact vendors, bypass paywalls or scrape authenticated platforms. All crawling respects `robots.txt` and rate limits.

---

## v2 architecture (AI-first)

```
Vendor inventory (Excel)
        │
        ▼
[1] Criticality Engine ──── deterministic rubric → tier (Critical/High/Medium/Low) + research budget
        │
        ▼
[2] Research Agent (LangGraph) ── plans sources per vendor, fetches via tools, decides when evidence is sufficient
        │        tools: trust center · AI policy · product docs · privacy policy · news
        │        robots.txt + rate limiting enforced inside the tools
        ▼
[3] Evidence Store ──── cached snapshots (URL, timestamp, SHA-256) → chunked + embedded → vector index
        │
        ▼
[4] Classifier (RAG + Pydantic) ── retrieves the most relevant passages, returns validated JSON
        │
        ▼
    Quote Guard ──── every cited quote checked exactly against the cached page
        │
        ▼
[5] Reviewer pass ──── second LLM challenges high-risk or low-confidence verdicts
        │
        ▼
[6] Risk Engine ──── deterministic weighting → AI Security Risk (Critical/High/Medium/None)
        │
        ▼
[7] Excel export + Evidence Log + Streamlit UI
```

### 1. Criticality Engine (deterministic)
Each vendor is scored 0–3 on five metrics: **Data Sensitivity, Payment-Flow Involvement, Regulatory Exposure, Operational Dependency, Data Volume** (`config/rubric.yaml`).
- **Privileged-access modifier (+1):** production credentials but no customer data.
- **Floor rule:** vendors holding full customer master data are rated at least *High*.

The resulting tier sets how much research the agent is allowed to do for that vendor.

### 2. Agentic research (LangGraph)
The v1 fixed crawl list is replaced with an agent that:
- **plans** which sources to check for this specific vendor (trust center, AI policy, product docs, privacy policy, news),
- **fetches** them through tools, which enforce `robots.txt` compliance and rate limits, so the agent cannot bypass them,
- **adapts** when a source is missing (e.g. no trust center → check privacy policy and sub-processor list),
- **decides when it has enough evidence**, within the step budget allowed by the vendor's tier.

Sources it cannot reach are recorded as Coverage Gaps.

### 3. RAG over evidence
Every fetched page is cached with its URL, retrieval timestamp and content hash, then chunked and embedded into a vector index. Instead of keyword-filtered pages, the classifier retrieves the passages most relevant to questions such as *"Does this vendor apply AI to customer data?"* This catches AI use described without obvious keywords (e.g. "intelligent routing", "behavioural scoring").

### 4. Structured LLM reasoning (Pydantic)
The classifier must return JSON that validates against a Pydantic schema:

| Field | Description |
|---|---|
| `verdict` | Yes / No / Inconclusive |
| `use_case_type` | e.g. chatbot, fraud/risk model, GenAI on customer data, internal productivity |
| `data_exposure` | What data the AI touches |
| `confidence` | Model confidence |
| `cited_quotes` | Verbatim quotes + source URL |

Output that fails validation is rejected, not trusted. Every cited quote must then pass the **Quote Guard**.

### 5. Reviewer pass
Verdicts that are **high-risk** or **low-confidence** go to a second LLM acting as a sceptic: it argues against the verdict and checks whether the evidence actually supports it. The reviewer's own citations must also pass the Quote Guard. The reviewer can challenge a verdict but cannot set the final rating.

### 6. Risk Engine (deterministic)
Sources are weighted by tier (`config/sources.yaml`):
- **Tier A (Direct):** product docs, sub-processor lists — highest weight
- **Tier B (Corroborating):** job postings, GitHub
- **Tier C (Contextual):** press releases, executive posts
- **Tier D (Noise):** generic marketing — ignored

**Final Score = Base Score × Source Reliability × Service Linkage × Recency** (signals older than 180 days get a 0.7× discount). A vendor is marked **"No"** only when enough high-value pages were read with no valid signal; otherwise the result is an honest **Inconclusive**.

### 7. Outputs
- **Excel export:** byte-for-byte copy of the input workbook; results written only to columns L–V.
- **Evidence Log sheet:** source URL, source tier, retrieval timestamp, verbatim quote, tag and SHA-256 snapshot hash for every signal.
- **Streamlit UI:** per-vendor evidence cards with quotes, sources and timestamps.

---

## Evaluation

v2 was evaluated against the v1 keyword-only pipeline on a hand-labelled ground-truth set of ~30 real vendors (Yes / No AI usage), reporting **precision, recall, F1 and Inconclusive rate**.

| Pipeline | Precision | Recall | F1 | Inconclusive rate |
|---|---|---|---|---|
| v1 keyword-only | TBD | TBD | TBD | TBD |
| v2 AI-first | TBD | TBD | TBD | TBD |

For a bank, **recall** matters most: a vendor using AI that goes undetected is the real risk.

---

## Tests

The v2 suite (49 tests) enforces the guarantees above: criticality determinism and floor rules, Quote Guard exact-match rejection, coverage gaps never reported as "No", schema validation of LLM output, reviewer escalation rules, weighting logic, workbook round-trip integrity, and no keys in code.

v1 (this repository):
```bash
python -m pytest tests/ -v   # 18 tests
```

---

## Running v1 (this repository)

### Setup
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

### Pipeline
| Step | Command |
|------|---------|
| Criticality Engine | `python src/criticality.py` |
| OSINT Collectors (live crawl) | `python src/collectors.py` |
| AI Signal Classifier | `python src/classify.py` |
| Risk Engine & Excel Export | `python src/risk_export.py` |
| Full pipeline | `python notebooks/pipeline_demo.py` |

### Streamlit demo
```bash
streamlit run app/main.py   # http://localhost:8501
```

### LLM configuration (environment variables only)
```bash
# Groq
export LLM_PROVIDER=groq
export GROQ_API_KEY=gsk_...
export GROQ_MODEL=openai/gpt-oss-120b

# OpenAI
export LLM_PROVIDER=openai
export OPENAI_API_KEY=sk-...
export OPENAI_MODEL=gpt-4o-mini

# Ollama (local)
export LLM_PROVIDER=ollama          # requires `ollama run llama3.1`

# Mock (deterministic, offline default)
export LLM_PROVIDER=mock
```

`ASSESSED_BY` overrides the default "Optiv Assessment Team" in column V.

---

## Case study results (v1 run)

| Vendor ID | Vendor | Criticality | AI Usage | Risk | Summary |
| :--- | :--- | :---: | :---: | :---: | :--- |
| V-001 | AutomWorx | Low | Yes | Medium | AI policy confirms consultants use ChatGPT and Gemini; privileged-access modifier applied. |
| V-002 | Fiserv, Inc. | Critical | Yes | Critical | Verified signals across AML, fraud, predictive analytics and Azure OpenAI sub-processors; full customer master data. |
| V-003 | FSSI | High | No | None | 14 Tier A/B pages reviewed (SOC 2, trust center); no AI claims. |
| V-004 | Terrapin Technologies | Medium | Inconclusive | Medium | Minimal public footprint; key pages blocked or missing → coverage gap, questionnaire recommended. |
| V-005 | BNY | High | Yes | High | Verified AI document processing and workflow optimisation; handles payment files. |
| V-006 | The Clearing House | Critical | No | None | 1,016 pages of network specs and rules reviewed; no AI use found. |

---

## Project structure (v1)
```
├── config/
│   ├── rubric.yaml          # Criticality weights, anchors, thresholds
│   └── sources.yaml         # Source tiers and crawl paths
├── src/
│   ├── criticality.py       # Deterministic criticality engine
│   ├── collectors.py        # OSINT collectors & snapshot store
│   ├── classify.py          # Classifier + Quote Guard (Groq/OpenAI/Ollama/Mock)
│   └── risk_export.py       # Risk engine, Excel export
├── app/main.py              # Streamlit UI
├── tests/test_pipeline.py   # 18 tests
├── notebooks/pipeline_demo.py
├── data/                    # Input/output workbooks
└── docs/ARCHITECTURE.md
```
