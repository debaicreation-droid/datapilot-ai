# Recommended Repository Review

Before building **DataPilot AI**, all three recommended repositories were inspected via the GitHub API for licensing, dependencies, security posture, and code quality.

## Summary Matrix

| Repository | License | Stack | Security & Quality Findings | Reuse Decision |
| :--- | :--- | :--- | :--- | :--- |
| [appars/excel-intelligence-agent](https://github.com/appars/excel-intelligence-agent) | **None** (`licenseInfo: null`) | FastAPI, Streamlit, LangGraph, OpenAI, Plotly, SQLAlchemy, ReportLab, python-pptx, XlsxWriter | Clean layered architecture (`api/`, `agents/`, `application/`, `core/`, `domain/`, `exporters/`, `infrastructure/`) and deterministic fallback when no LLM key is set. No license means all rights reserved by default. | **No code copied.** Adopted only the high-level layered architectural concept and deterministic-fallback pattern. |
| [sriramakh/excel-master](https://github.com/sriramakh/excel-master) | **None** (`licenseInfo: null`) | openpyxl, pandas, numpy, openai, xlsxwriter, typer, pillow | Extensive Excel theme/template/chart modules (`xl_chart.py`, `xl_dynamic.py`, `xl_style.py`). Large codebase with CLI focus; no license file present. | **No code copied.** Informed our separation of Excel styling, formulas, and native chart construction. |
| [HyperPenetrator/EAS-product](https://github.com/HyperPenetrator/EAS-product) | **MIT License** (Copyright (c) 2026 Hrishikesh) | Flask, React, `google-genai`, pandas, openpyxl, xlrd | Includes `SECURITY.md` documenting magic-byte upload validation, formula injection mitigation, and path traversal checks. Caveat: `data_cleaner.py` silently drops duplicates and fills all numeric nulls with `0`, which conflicts with DataPilot AI's strict auditability requirements. Committed `__pycache__`, uploads, and SQLite DB files in repo. | **Selective pattern reuse with attribution.** Re-implemented magic-byte validation, formula injection sanitization, and path traversal guards cleanly in `datapilot/core/security.py`. Rejected silent deduplication and zero-imputation. |

## Key Engineering Improvements in DataPilot AI

1. **Non-destructive cleaning**: Original uploaded files are preserved immutably (`storage.py`) and written verbatim to the `Original Data` worksheet. Duplicates and anomalies are flagged (`_is_duplicate`, `_is_anomaly`, `_anomaly_columns`) instead of silently discarded.
2. **Strict KPI truthfulness**: Every KPI requires detected supporting columns and records its exact human-readable and Excel formula.
3. **Ambiguity clarification**: When column roles (e.g., revenue vs. cost vs. target, or multiple date columns) are ambiguous, DataPilot AI generates explicit clarification questions before finalizing ambiguous metrics.
4. **Secret protection**: API keys use Pydantic `SecretStr`, are never returned by API endpoints or written into exported files, and are never hardcoded.
5. **Dual LLM abstraction + deterministic mode**: Supports Gemini (`google-genai`), OpenAI (`openai`), or offline deterministic analytics seamlessly.
