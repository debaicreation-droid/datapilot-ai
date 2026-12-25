# DataPilot AI — REST API Documentation

Base URL: `http://localhost:8000`  
Interactive Swagger UI: `http://localhost:8000/docs`

## Endpoints

| Method | Path | Description |
| :--- | :--- | :--- |
| `GET` | `/health` | Returns service health and active LLM provider (`gemini`, `openai`, or `none`) without exposing keys. |
| `POST` | `/api/v1/upload` | Uploads an `.xlsx`, `.xls`, or `.csv` file. Validates magic bytes, stores the original immutably with SHA-256 hash, profiles all sheets, and returns any clarification questions. |
| `POST` | `/api/v1/runs/{run_id}/analyze` | Executes the 6-agent LangGraph pipeline with optional column/sheet `overrides` and generates PPTX, XLSX, PDF, and HTML exports. |
| `GET` | `/api/v1/runs` | Lists recent analysis runs stored in SQLite. |
| `GET` | `/api/v1/runs/{run_id}` | Returns the full JSON `AnalysisResult` for a run. |
| `GET` | `/api/v1/runs/{run_id}/cleaned?limit=5000` | Returns JSON-safe cleaned rows for interactive frontend filtering and data-quality preview (max `50000`). |
| `GET` | `/api/v1/runs/{run_id}/download/{fmt}` | Downloads generated artifacts (`xlsx`, `pptx`, `pdf`, or `html`). |
| `DELETE` | `/api/v1/runs/{run_id}` | Deletes a run's database record and stored files. |
