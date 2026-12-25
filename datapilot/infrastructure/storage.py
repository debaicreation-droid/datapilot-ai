"""Immutable original file storage and artifact path management."""

from __future__ import annotations

import shutil
import uuid
from pathlib import Path

from datapilot.core.config import Settings, get_settings
from datapilot.core.security import ensure_within_directory, sanitize_filename, sha256_file


class StorageManager:
    """Stores original uploads read-only alongside per-run generated artifacts."""

    def __init__(self, settings: Settings | None = None) -> None:
        self.settings = settings or get_settings()
        self.uploads_dir = self.settings.uploads_dir
        self.artifacts_dir = self.settings.artifacts_dir
        self.uploads_dir.mkdir(parents=True, exist_ok=True)
        self.artifacts_dir.mkdir(parents=True, exist_ok=True)

    def new_run_id(self) -> str:
        return uuid.uuid4().hex[:16]

    def save_original_upload(self, run_id: str, filename: str, content: bytes) -> tuple[str, Path, str]:
        """Persist raw upload verbatim and return (safe_name, path, sha256)."""
        max_bytes = self.settings.max_upload_mb * 1024 * 1024
        if len(content) > max_bytes:
            raise ValueError(f"File exceeds maximum allowed size of {self.settings.max_upload_mb} MB.")
        if len(content) == 0:
            raise ValueError("Uploaded file is empty.")

        safe_name = sanitize_filename(filename)
        run_dir = ensure_within_directory(self.uploads_dir / run_id, self.uploads_dir)
        run_dir.mkdir(parents=True, exist_ok=True)
        target = ensure_within_directory(run_dir / f"original_{safe_name}", self.uploads_dir)
        target.write_bytes(content)
        digest = sha256_file(target)
        return safe_name, target, digest

    def artifact_dir(self, run_id: str) -> Path:
        path = ensure_within_directory(self.artifacts_dir / run_id, self.artifacts_dir)
        path.mkdir(parents=True, exist_ok=True)
        return path

    def get_artifact_path(self, run_id: str, filename: str) -> Path:
        folder = self.artifact_dir(run_id)
        return ensure_within_directory(folder / filename, self.artifacts_dir)

    def delete_run_files(self, run_id: str) -> None:
        for base in (self.uploads_dir, self.artifacts_dir):
            target = base / run_id
            try:
                safe = ensure_within_directory(target, base)
            except ValueError:
                continue
            if safe.exists():
                shutil.rmtree(safe, ignore_errors=True)
