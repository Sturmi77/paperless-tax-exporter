"""Excel-Download nach einem OCR-Lauf (vorher 404)."""
import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import app as app_module  # noqa: E402
from excel_export import create_excel  # noqa: E402

DOC = {"id": 1, "title": "Rechnung A", "created": "2025-03-01", "content": "Gesamt 9,00",
       "archive_serial_number": None, "correspondent": None, "document_type": None}


class _SyncThread:
    """Führt den Job sofort aus, damit der Test nicht warten muss."""
    def __init__(self, target, args=(), kwargs=None, daemon=None):
        self.run = lambda: target(*args, **(kwargs or {}))

    def start(self):
        self.run()


@pytest.fixture
def client(tmp_path, monkeypatch):
    monkeypatch.setattr(app_module, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(app_module, "PAPERLESS_TOKEN", "test")
    monkeypatch.setattr(app_module.threading, "Thread", _SyncThread)
    monkeypatch.setattr(app_module, "get_all_correspondents", dict)
    monkeypatch.setattr(app_module, "get_all_document_types", list)
    monkeypatch.setattr(app_module, "get_documents", lambda *a, **k: [dict(DOC)])
    monkeypatch.setattr(app_module, "check_ollama_available", lambda: (True, "ok"))
    monkeypatch.setattr(app_module, "extract_from_ocr", lambda c: {
        "absender": "Test GmbH", "betrag": 9.0, "error": None})
    monkeypatch.setattr(app_module, "download_pdfs", lambda *a, **k: {}, raising=False)
    app_module.job_status.update({"running": False, "excel_path": None, "error": None})
    yield app_module.app.test_client()
    app_module.job_status.update({"running": False, "excel_path": None, "error": None})


@pytest.mark.parametrize("mode", ["stage2", "both"])
def test_download_works_after_ocr(client, tmp_path, mode):
    if mode == "stage2":
        (tmp_path / "2025").mkdir()
        create_excel([dict(DOC)], {}, str(tmp_path / "2025" / "Rechnungsaufstellung_2025.xlsx"), "2025")
    response = client.post("/api/start", json={
        "mode": mode, "date_from": "2025-01-01", "date_to": "2025-12-31",
        "year_label": "2025", "tag_ids": [], "tag_names": []})
    assert response.status_code == 200, response.json
    assert app_module.job_status["error"] is None
    assert app_module.job_status["stage"] == "stage2"
    download = client.get("/api/download-excel")
    assert download.status_code == 200
    assert "Rechnungsaufstellung_2025.xlsx" in download.headers["Content-Disposition"]
