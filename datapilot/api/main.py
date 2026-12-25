"""FastAPI REST API for DataPilot AI Autonomous Excel BI Platform."""

from __future__ import annotations

import io
import json
import logging
from pathlib import Path
from typing import Any

import pandas as pd
from fastapi import FastAPI, File, HTTPException, Query, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse

from datapilot.agents.cleaning_agent import clean_dataframe
from datapilot.agents.reader_agent import infer_column_mapping, profile_sheet, read_all_sheets, select_primary_sheet
from datapilot.agents.workflow import execute_pipeline
from datapilot.api.schemas import AnalyzeRequest, RunListItem, UploadResponse
from datapilot.core.config import get_settings
from datapilot.core.security import ALLOWED_EXTENSIONS, ensure_within_directory, validate_magic_bytes
from datapilot.infrastructure.database import DatabaseManager
from datapilot.infrastructure.storage import StorageManager

logger = logging.getLogger(__name__)

EXPORT_MEDIA_TYPES = {
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    "pdf": "application/pdf",
    "html": "text/html; charset=utf-8",
}


def create_app() -> FastAPI:
    settings = get_settings()
    db = DatabaseManager(settings.database_url)
    storage = StorageManager(settings)

    app = FastAPI(
        title="DataPilot AI API",
        version="1.0.0",
        description="Autonomous Excel Business Intelligence multi-agent REST API.",
    )
    app.add_middleware(
        CORSMiddleware,
        allow_origins=settings.cors_origin_list,
        allow_credentials=False,
        allow_methods=["GET", "POST", "DELETE"],
        allow_headers=["*"],
    )
    app.state.db = db
    app.state.storage = storage
    app.state.settings = settings

    @app.get("/health")
    def health() -> dict[str, Any]:
        return {
            "status": "ok",
            "app": settings.app_name,
            "version": "1.0.0",
            "llm_provider": settings.active_llm_provider(),
        }

    @app.post("/api/v1/upload", response_model=UploadResponse)
    async def upload_file(file: UploadFile = File(...)) -> UploadResponse:
        if not file.filename:
            raise HTTPException(status_code=400, detail="Missing filename.")
        ext = Path(file.filename).suffix.lower()
        if ext not in ALLOWED_EXTENSIONS:
            raise HTTPException(
                status_code=400,
                detail=f"Unsupported file type '{ext}'. Allowed: {', '.join(sorted(ALLOWED_EXTENSIONS))}",
            )

        content = await file.read()
        if not validate_magic_bytes(io.BytesIO(content), ext):
            raise HTTPException(status_code=400, detail="File signature does not match declared spreadsheet format.")

        run_id = storage.new_run_id()
        try:
            safe_name, saved_path, digest = storage.save_original_upload(run_id, file.filename, content)
            raw_sheets, header_rows = read_all_sheets(saved_path)
            primary_sheet = select_primary_sheet(raw_sheets)
            mapping, clarifications = infer_column_mapping(raw_sheets[primary_sheet])
            profiles = [
                profile_sheet(
                    name,
                    df,
                    header_rows.get(name, 0),
                    mapping=mapping if name == primary_sheet else None,
                    is_primary=(name == primary_sheet),
                )
                for name, df in raw_sheets.items()
            ]
        except ValueError as exc:
            storage.delete_run_files(run_id)
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        except Exception as exc:  # noqa: BLE001
            storage.delete_run_files(run_id)
            logger.exception("Upload processing failed")
            raise HTTPException(status_code=500, detail=f"Failed to read spreadsheet: {type(exc).__name__}") from exc

        db.create_run(
            run_id=run_id,
            source_filename=safe_name,
            stored_path=str(saved_path),
            source_sha256=digest,
            file_size_bytes=len(content),
            status="uploaded",
        )
        return UploadResponse(
            run_id=run_id,
            filename=safe_name,
            sha256=digest,
            file_size_bytes=len(content),
            status="uploaded",
            primary_sheet=primary_sheet,
            sheets=profiles,
            clarifications=clarifications,
        )

    @app.post("/api/v1/runs/{run_id}/analyze")
    def analyze_run(run_id: str, payload: AnalyzeRequest | None = None) -> dict[str, Any]:
        record = db.get_run(run_id)
        if record is None:
            raise HTTPException(status_code=404, detail="Analysis run not found.")

        overrides = payload.overrides if payload else {}
        db.save_overrides(run_id, overrides)
        db.update_status(run_id, "running")

        try:
            output_dir = storage.artifact_dir(run_id)
            result = execute_pipeline(
                run_id=run_id,
                file_path=record.stored_path,
                source_filename=record.source_filename,
                source_sha256=record.source_sha256,
                output_dir=output_dir,
                user_overrides=overrides,
            )
            result_dict = result.model_dump(mode="json")
            db.save_result(run_id, result_dict, status="completed")
            return result_dict
        except Exception as exc:  # noqa: BLE001
            logger.exception("Pipeline execution failed for run %s", run_id)
            db.update_status(run_id, "failed", error_message=str(exc))
            raise HTTPException(status_code=500, detail=f"Analysis failed: {exc}") from exc

    @app.get("/api/v1/runs", response_model=list[RunListItem])
    def list_runs(limit: int = 30) -> list[RunListItem]:
        rows = db.list_runs(limit=min(max(limit, 1), 100))
        return [
            RunListItem(
                run_id=r.run_id,
                source_filename=r.source_filename,
                status=r.status,
                primary_sheet=r.primary_sheet,
                file_size_bytes=r.file_size_bytes,
                created_at=r.created_at,
                updated_at=r.updated_at,
            )
            for r in rows
        ]

    @app.get("/api/v1/runs/{run_id}")
    def get_run(run_id: str) -> dict[str, Any]:
        record = db.get_run(run_id)
        if record is None:
            raise HTTPException(status_code=404, detail="Analysis run not found.")
        if record.result_json:
            return json.loads(record.result_json)
        return {
            "run_id": record.run_id,
            "source_filename": record.source_filename,
            "status": record.status,
            "error_message": record.error_message,
        }

    @app.get("/api/v1/runs/{run_id}/cleaned")
    def get_cleaned_rows(run_id: str, limit: int = Query(default=5000, ge=1, le=50000)) -> dict[str, Any]:
        record = db.get_run(run_id)
        if record is None or not record.result_json:
            raise HTTPException(status_code=404, detail="Completed analysis run not found.")
        data = json.loads(record.result_json)
        primary_sheet = data.get("primary_sheet")
        mapping_raw = data.get("column_mapping") or {}

        from datapilot.domain.models import ColumnRoleMapping

        mapping = ColumnRoleMapping.model_validate(mapping_raw)
        raw_sheets, _ = read_all_sheets(record.stored_path)
        if primary_sheet not in raw_sheets:
            raise HTTPException(status_code=404, detail="Primary worksheet not found in stored source file.")
        cleaned_df, _ = clean_dataframe(raw_sheets[primary_sheet], mapping)
        total_rows = int(len(cleaned_df))
        slice_df = cleaned_df.head(limit).copy()

        # Convert datetimes to ISO strings and NaN/NaT/Inf to None for strict JSON safety
        for col in slice_df.columns:
            if pd.api.types.is_datetime64_any_dtype(slice_df[col]):
                slice_df[col] = slice_df[col].dt.strftime("%Y-%m-%d").where(slice_df[col].notna(), None)
        slice_df = slice_df.astype(object).where(pd.notna(slice_df), None)
        records = json.loads(json.dumps(slice_df.to_dict(orient="records"), default=str))

        return {
            "run_id": run_id,
            "primary_sheet": primary_sheet,
            "total_rows": total_rows,
            "returned_rows": len(records),
            "columns": list(slice_df.columns),
            "rows": records,
        }

    @app.get("/api/v1/runs/{run_id}/download/{fmt}")
    def download_export(run_id: str, fmt: str):
        fmt_lower = fmt.lower()
        if fmt_lower not in EXPORT_MEDIA_TYPES:
            raise HTTPException(status_code=400, detail="Format must be one of: xlsx, pptx, pdf, html.")
        record = db.get_run(run_id)
        if record is None or not record.result_json:
            raise HTTPException(status_code=404, detail="Completed analysis run not found.")
        data = json.loads(record.result_json)
        path_str = (data.get("exports") or {}).get(f"{fmt_lower}_path")
        if not path_str:
            raise HTTPException(status_code=404, detail=f"Export '{fmt_lower}' not available for this run.")
        target = ensure_within_directory(Path(path_str), settings.artifacts_dir)
        if not target.exists():
            raise HTTPException(status_code=404, detail="Export file missing on disk.")
        return FileResponse(
            path=str(target),
            media_type=EXPORT_MEDIA_TYPES[fmt_lower],
            filename=target.name,
        )

    @app.delete("/api/v1/runs/{run_id}")
    def delete_run(run_id: str) -> dict[str, str]:
        deleted = db.delete_run(run_id)
        if not deleted:
            raise HTTPException(status_code=404, detail="Analysis run not found.")
        storage.delete_run_files(run_id)
        return {"status": "deleted", "run_id": run_id}

    return app


app = create_app()
