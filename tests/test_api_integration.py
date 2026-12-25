"""Integration tests for Streamlit DataPilotAPIClient <-> live FastAPI backend over HTTP."""

from __future__ import annotations

import socket
import threading
import time
from pathlib import Path

import pytest
import uvicorn

from datapilot.api.main import create_app
from datapilot.core.config import get_settings
from frontend.api_client import DataPilotAPIClient, DataPilotAPIError


def _free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def test_api_client_full_lifecycle_live_http(demo_xlsx: Path, monkeypatch, tmp_path: Path):
    monkeypatch.setenv("DATA_DIR", str(tmp_path / "data"))
    monkeypatch.setenv("DATABASE_URL", f"sqlite:///{tmp_path / 'integration.db'}")
    get_settings.cache_clear()

    port = _free_port()
    app = create_app()
    server = uvicorn.Server(uvicorn.Config(app, host="127.0.0.1", port=port, log_level="error"))
    thread = threading.Thread(target=server.run, daemon=True)
    thread.start()

    client = DataPilotAPIClient(base_url=f"http://127.0.0.1:{port}")
    try:
        # Wait for server readiness
        for _ in range(40):
            try:
                health = client.health()
                if health.get("status") == "ok":
                    break
            except DataPilotAPIError:
                time.sleep(0.1)
        else:
            pytest.fail("Live FastAPI server did not become ready in time.")

        assert health["app"] == "DataPilot AI"

        # Upload workbook
        upload = client.upload(demo_xlsx.name, demo_xlsx.read_bytes())
        run_id = upload["run_id"]
        assert upload["primary_sheet"] == "Sales Data"

        # Analyze run via 6-agent pipeline
        analysis = client.analyze(run_id, overrides={"primary_sheet": "Sales Data"})
        assert analysis["validation"]["overall_passed"] is True
        assert analysis["cleaning"]["records_discarded"] == 0

        # Fetch JSON-safe cleaned rows for dynamic dashboard filtering
        cleaned = client.get_cleaned_rows(run_id, limit=500)
        assert cleaned["total_rows"] == analysis["cleaning"]["cleaned_rows"]
        assert cleaned["returned_rows"] == cleaned["total_rows"]
        assert "_is_duplicate" in cleaned["columns"]
        assert "_is_anomaly" in cleaned["columns"]
        assert len(cleaned["rows"]) == cleaned["total_rows"]

        # List & retrieve run
        runs = client.list_runs()
        assert any(r["run_id"] == run_id for r in runs)
        loaded = client.get_run(run_id)
        assert loaded["run_id"] == run_id

        # Download all 4 artifacts and verify filenames + content
        for fmt in ("xlsx", "pptx", "pdf", "html"):
            content, filename = client.download_export(run_id, fmt)
            assert filename.endswith(f".{fmt}")
            assert len(content) > 1000

        # Delete run & verify 404 wrapped as DataPilotAPIError
        deleted = client.delete_run(run_id)
        assert deleted["status"] == "deleted"
        with pytest.raises(DataPilotAPIError):
            client.get_run(run_id)
    finally:
        server.should_exit = True
        thread.join(timeout=5)
        get_settings.cache_clear()


def test_api_client_unreachable_backend_raises_clean_error():
    client = DataPilotAPIClient(base_url="http://127.0.0.1:19999", timeout=0.5)
    with pytest.raises(DataPilotAPIError, match="Backend unreachable"):
        client.health()
