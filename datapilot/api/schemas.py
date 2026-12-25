"""API request and response schemas for DataPilot AI."""

from __future__ import annotations

from datetime import datetime
from typing import Any

from pydantic import BaseModel, Field

from datapilot.domain.models import ClarificationQuestion, SheetProfile


class UploadResponse(BaseModel):
    run_id: str
    filename: str
    sha256: str
    file_size_bytes: int
    status: str
    primary_sheet: str
    sheets: list[SheetProfile] = Field(default_factory=list)
    clarifications: list[ClarificationQuestion] = Field(default_factory=list)


class AnalyzeRequest(BaseModel):
    overrides: dict[str, Any] = Field(default_factory=dict)


class RunListItem(BaseModel):
    run_id: str
    source_filename: str
    status: str
    primary_sheet: str | None = None
    file_size_bytes: int
    created_at: datetime
    updated_at: datetime
