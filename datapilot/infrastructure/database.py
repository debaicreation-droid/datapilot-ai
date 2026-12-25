"""SQLite persistence layer via SQLAlchemy."""

from __future__ import annotations

import json
from datetime import datetime, timezone
from typing import Any


def _utc_now() -> datetime:
    return datetime.now(timezone.utc)

from sqlalchemy import DateTime, Integer, String, Text, create_engine
from sqlalchemy.orm import DeclarativeBase, Mapped, Session, mapped_column, sessionmaker

from datapilot.core.config import get_settings


class Base(DeclarativeBase):
    pass


class AnalysisRunRecord(Base):
    __tablename__ = "analysis_runs"

    run_id: Mapped[str] = mapped_column(String(64), primary_key=True)
    source_filename: Mapped[str] = mapped_column(String(255), nullable=False)
    stored_path: Mapped[str] = mapped_column(String(512), nullable=False)
    source_sha256: Mapped[str] = mapped_column(String(64), nullable=False)
    file_size_bytes: Mapped[int] = mapped_column(Integer, nullable=False, default=0)
    status: Mapped[str] = mapped_column(String(32), nullable=False, default="uploaded")
    primary_sheet: Mapped[str | None] = mapped_column(String(255), nullable=True)
    clarifications_json: Mapped[str] = mapped_column(Text, nullable=False, default="[]")
    overrides_json: Mapped[str] = mapped_column(Text, nullable=False, default="{}")
    result_json: Mapped[str | None] = mapped_column(Text, nullable=True)
    error_message: Mapped[str | None] = mapped_column(Text, nullable=True)
    created_at: Mapped[datetime] = mapped_column(DateTime, default=_utc_now)
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=_utc_now, onupdate=_utc_now)


class DatabaseManager:
    """Simple thread-safe SQLite session manager."""

    def __init__(self, database_url: str | None = None) -> None:
        url = database_url or get_settings().database_url
        connect_args = {"check_same_thread": False} if url.startswith("sqlite") else {}
        self.engine = create_engine(url, future=True, connect_args=connect_args)
        self.SessionLocal = sessionmaker(bind=self.engine, autoflush=False, autocommit=False, expire_on_commit=False)
        Base.metadata.create_all(self.engine)

    def create_run(
        self,
        *,
        run_id: str,
        source_filename: str,
        stored_path: str,
        source_sha256: str,
        file_size_bytes: int,
        status: str = "uploaded",
    ) -> AnalysisRunRecord:
        with self.SessionLocal() as session:
            record = AnalysisRunRecord(
                run_id=run_id,
                source_filename=source_filename,
                stored_path=stored_path,
                source_sha256=source_sha256,
                file_size_bytes=file_size_bytes,
                status=status,
            )
            session.add(record)
            session.commit()
            session.refresh(record)
            return record

    def get_run(self, run_id: str) -> AnalysisRunRecord | None:
        with self.SessionLocal() as session:
            return session.get(AnalysisRunRecord, run_id)

    def list_runs(self, limit: int = 50) -> list[AnalysisRunRecord]:
        with self.SessionLocal() as session:
            return (
                session.query(AnalysisRunRecord)
                .order_by(AnalysisRunRecord.created_at.desc())
                .limit(limit)
                .all()
            )

    def update_status(self, run_id: str, status: str, error_message: str | None = None) -> None:
        with self.SessionLocal() as session:
            record = session.get(AnalysisRunRecord, run_id)
            if record is not None:
                record.status = status
                record.error_message = error_message
                record.updated_at = _utc_now()
                session.commit()

    def save_overrides(self, run_id: str, overrides: dict[str, Any]) -> None:
        with self.SessionLocal() as session:
            record = session.get(AnalysisRunRecord, run_id)
            if record is not None:
                record.overrides_json = json.dumps(overrides)
                record.updated_at = _utc_now()
                session.commit()

    def save_result(self, run_id: str, result_dict: dict[str, Any], status: str = "completed") -> None:
        with self.SessionLocal() as session:
            record = session.get(AnalysisRunRecord, run_id)
            if record is not None:
                record.status = status
                record.primary_sheet = result_dict.get("primary_sheet")
                record.clarifications_json = json.dumps(result_dict.get("clarifications", []))
                record.result_json = json.dumps(result_dict, default=str)
                record.error_message = None
                record.updated_at = _utc_now()
                session.commit()

    def delete_run(self, run_id: str) -> bool:
        with self.SessionLocal() as session:
            record = session.get(AnalysisRunRecord, run_id)
            if record is None:
                return False
            session.delete(record)
            session.commit()
            return True

    def get_session(self) -> Session:
        return self.SessionLocal()
