# DataPilot AI — Autonomous Excel Business Intelligence Agent

**DataPilot AI** transforms raw Excel (`.xlsx`, `.xls`) and `.csv` spreadsheets into a validated executive business intelligence package in one click.

## Capabilities

1. **Multi-sheet Profiling & Header Detection** — reads all worksheets, detects offset header rows, infers numeric/currency/date columns, and flags ambiguous column meanings for user clarification.
2. **Non-Destructive Data Cleaning** — preserves the original uploaded file immutably (SHA-256 hashed) and keeps every row intact. Flags duplicates (`_is_duplicate`), statistical outliers (`_is_anomaly`, `_anomaly_columns` via 1.5×IQR), and missing cells without silent deletion or zero-imputation.
3. **Formula-Verified KPIs** — calculates *only* KPIs supported by the uploaded columns and displays both the plain-English and Excel calculation formula for every metric.
4. **6-Agent LangGraph Architecture**:
   - **Excel Reader Agent** (`datapilot/agents/reader_agent.py`)
   - **Data Cleaning Agent** (`datapilot/agents/cleaning_agent.py`)
   - **Business Intelligence Agent** (`datapilot/agents/bi_agent.py`)
   - **Visualization Agent** (`datapilot/agents/viz_agent.py`)
   - **Presentation & Report Agent** (`datapilot/agents/report_agent.py`)
   - **Validation Agent** (`datapilot/agents/validator_agent.py`)
5. **Four Board-Ready Exports** (Navy Blue `#0B1F3A`, White `#FFFFFF`, Orange `#F26419`):
   - **Editable PowerPoint (`.pptx`)** — 12 slides with **native editable PowerPoint charts**, tables, KPI scorecards, opportunities, performance gaps, recommendations, and a 90-day action plan.
   - **Editable Excel Workbook (`.xlsx`)** — `Dashboard`, `KPI Summary`, `Pivot-style Analysis`, `Cleaned Data`, `Original Data`, and `Data Quality Audit` with live Excel formulas, conditional formatting, data bars, and native Excel charts.
   - **Executive PDF Report (`.pdf`)** — ReportLab document with KPI scorecard + formulas, native vector charts, breakdowns, action plan, and audit trail.
   - **Interactive HTML Dashboard (`.html`)** — standalone browser dashboard with Plotly charts and live dimension filter dropdowns.

## Setup

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
cp .env.example .env
```

Optional: add `GEMINI_API_KEY` or `OPENAI_API_KEY` in `.env` to enable LLM-written executive summaries. Without a key, DataPilot AI runs cleanly in deterministic mode.

## Generate Demo Data

```bash
python sample_data/generate_sample.py
# Creates sample_data/DataPilot_Demo_Sales.xlsx (2 worksheets with realistic quality issues)
```

## Run the Application

### Option A: Docker Compose (Recommended — FastAPI + Streamlit Integrated)

```bash
cp .env.example .env            # Optional: set GEMINI_API_KEY or OPENAI_API_KEY
docker compose up --build
```

- Streamlit Dashboard: `http://localhost:8501`
- FastAPI Backend & Swagger Docs: `http://localhost:8000/docs`

### Option B: Local Development (Two Terminals)

Terminal 1 — FastAPI Backend:

```bash
source .venv/bin/activate
uvicorn datapilot.api.main:app --reload --port 8000
```

Terminal 2 — Streamlit Frontend (connects to FastAPI via `API_BASE_URL`):

```bash
source .venv/bin/activate
export API_BASE_URL=http://127.0.0.1:8000
streamlit run frontend/streamlit_app.py
```

See [docs/API.md](docs/API.md) for endpoint details and [docs/REPO_REVIEW.md](docs/REPO_REVIEW.md) for the license/security review of the recommended reference repositories.

## Run Tests

```bash
pytest -v
```

## Architecture & Security

- **API keys** are wrapped in Pydantic `SecretStr` and never exposed in API responses, logs, or exported files.
- **Upload validation** checks allowed extensions and binary magic bytes (`.xlsx` ZIP, `.xls` OLE2, `.csv` plaintext/no null bytes).
- **Excel formula injection protection** escapes untrusted text starting with `=`, `+`, `-`, `@`, `\t`, or `\r`.
- **Path traversal protection** ensures every file operation remains strictly inside configured `data/` directories.
- **Large files**: CSV files over 15 MB are read in memory-safe chunks.
