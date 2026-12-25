"""HTTP client used by the Streamlit frontend to communicate with the FastAPI backend."""

from __future__ import annotations

from typing import Any

import httpx


class DataPilotAPIError(RuntimeError):
    """Raised when the DataPilot FastAPI backend returns an error or is unreachable."""


class DataPilotAPIClient:
    """Thin typed wrapper over the DataPilot AI FastAPI REST endpoints."""

    def __init__(self, base_url: str, timeout: float = 120.0, transport: httpx.BaseTransport | None = None) -> None:
        self.base_url = base_url.rstrip("/")
        self.timeout = timeout
        self.transport = transport

    def _client(self, timeout: float | None = None) -> httpx.Client:
        return httpx.Client(
            base_url=self.base_url,
            timeout=timeout or self.timeout,
            transport=self.transport,
        )

    def _handle_error(self, resp: httpx.Response) -> None:
        if resp.is_success:
            return
        detail = f"HTTP {resp.status_code}"
        try:
            payload = resp.json()
            if isinstance(payload, dict) and payload.get("detail"):
                detail = str(payload["detail"])
        except Exception:  # noqa: BLE001
            if resp.text:
                detail = resp.text[:300]
        raise DataPilotAPIError(detail)

    def health(self) -> dict[str, Any]:
        try:
            with self._client(timeout=5.0) as client:
                resp = client.get("/health")
                self._handle_error(resp)
                return resp.json()
        except httpx.HTTPError as exc:
            raise DataPilotAPIError(f"Backend unreachable at {self.base_url}: {exc}") from exc

    def upload(self, filename: str, content: bytes) -> dict[str, Any]:
        try:
            with self._client(timeout=60.0) as client:
                resp = client.post("/api/v1/upload", files={"file": (filename, content)})
                self._handle_error(resp)
                return resp.json()
        except httpx.HTTPError as exc:
            raise DataPilotAPIError(f"Upload failed: {exc}") from exc

    def analyze(self, run_id: str, overrides: dict[str, Any] | None = None) -> dict[str, Any]:
        try:
            with self._client(timeout=180.0) as client:
                resp = client.post(f"/api/v1/runs/{run_id}/analyze", json={"overrides": overrides or {}})
                self._handle_error(resp)
                return resp.json()
        except httpx.HTTPError as exc:
            raise DataPilotAPIError(f"Analysis request failed: {exc}") from exc

    def list_runs(self, limit: int = 20) -> list[dict[str, Any]]:
        try:
            with self._client(timeout=15.0) as client:
                resp = client.get("/api/v1/runs", params={"limit": limit})
                self._handle_error(resp)
                return resp.json()
        except httpx.HTTPError as exc:
            raise DataPilotAPIError(f"Failed to list runs: {exc}") from exc

    def get_run(self, run_id: str) -> dict[str, Any]:
        try:
            with self._client(timeout=30.0) as client:
                resp = client.get(f"/api/v1/runs/{run_id}")
                self._handle_error(resp)
                return resp.json()
        except httpx.HTTPError as exc:
            raise DataPilotAPIError(f"Failed to load run '{run_id}': {exc}") from exc

    def get_cleaned_rows(self, run_id: str, limit: int = 5000) -> dict[str, Any]:
        try:
            with self._client(timeout=60.0) as client:
                resp = client.get(f"/api/v1/runs/{run_id}/cleaned", params={"limit": limit})
                self._handle_error(resp)
                return resp.json()
        except httpx.HTTPError as exc:
            raise DataPilotAPIError(f"Failed to fetch cleaned data for '{run_id}': {exc}") from exc

    def download_export(self, run_id: str, fmt: str) -> tuple[bytes, str]:
        try:
            with self._client(timeout=60.0) as client:
                resp = client.get(f"/api/v1/runs/{run_id}/download/{fmt.lower()}")
                self._handle_error(resp)
                cd = resp.headers.get("content-disposition", "")
                filename = f"datapilot_{run_id}.{fmt.lower()}"
                if "filename=" in cd:
                    part = cd.split("filename=", 1)[1].strip().strip('"').strip("'")
                    if part:
                        filename = part
                return resp.content, filename
        except httpx.HTTPError as exc:
            raise DataPilotAPIError(f"Download failed for {fmt.upper()}: {exc}") from exc

    def delete_run(self, run_id: str) -> dict[str, Any]:
        try:
            with self._client(timeout=15.0) as client:
                resp = client.delete(f"/api/v1/runs/{run_id}")
                self._handle_error(resp)
                return resp.json()
        except httpx.HTTPError as exc:
            raise DataPilotAPIError(f"Failed to delete run '{run_id}': {exc}") from exc
