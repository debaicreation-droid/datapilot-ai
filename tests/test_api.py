"""FastAPI endpoint integration tests."""

from __future__ import annotations

from pathlib import Path

from fastapi.testclient import TestClient

from datapilot.api.main import create_app


def test_api_upload_analyze_download_delete(demo_xlsx: Path, monkeypatch, tmp_path: Path):
    monkeypatch.setenv("DATA_DIR", str(tmp_path / "data"))
    monkeypatch.setenv("DATABASE_URL", f"sqlite:///{tmp_path / 'test.db'}")
    from datapilot.core.config import get_settings

    get_settings.cache_clear()
    app = create_app()
    client = TestClient(app)

    # Health check
    r_health = client.get("/health")
    assert r_health.status_code == 200
    assert r_health.json()["status"] == "ok"

    # Reject invalid extension
    r_bad = client.post("/api/v1/upload", files={"file": ("bad.txt", b"hello", "text/plain")})
    assert r_bad.status_code == 400

    # Upload valid XLSX
    with demo_xlsx.open("rb") as f:
        r_up = client.post(
            "/api/v1/upload",
            files={"file": ("demo_sales.xlsx", f, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        )
    assert r_up.status_code == 200, r_up.text
    up_data = r_up.json()
    run_id = up_data["run_id"]
    assert up_data["primary_sheet"] == "Sales Data"

    # Run full 6-agent analysis
    r_an = client.post(f"/api/v1/runs/{run_id}/analyze", json={"overrides": {}})
    assert r_an.status_code == 200, r_an.text
    res = r_an.json()
    assert res["validation"]["overall_passed"] is True

    # List runs
    r_list = client.get("/api/v1/runs")
    assert r_list.status_code == 200
    assert any(item["run_id"] == run_id for item in r_list.json())

    # Download all 4 formats
    for fmt in ("xlsx", "pptx", "pdf", "html"):
        r_dl = client.get(f"/api/v1/runs/{run_id}/download/{fmt}")
        assert r_dl.status_code == 200
        assert len(r_dl.content) > 1000

    # Delete run
    r_del = client.delete(f"/api/v1/runs/{run_id}")
    assert r_del.status_code == 200
    assert client.get(f"/api/v1/runs/{run_id}").status_code == 404
    get_settings.cache_clear()
