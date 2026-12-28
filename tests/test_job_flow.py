"""Tests: Ablauf der Exportstufen und Startsperre."""
import os
import sys
import threading

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import app as app_module
from excel_export import create_excel

BODY = {"date_from": "2025-01-01", "date_to": "2025-12-31", "year_label": "2025"}


@pytest.fixture
def env(tmp_path, monkeypatch):
    docs = [{"id": 1, "title": "A", "created": "2025-03-01", "content": "Summe 12,50",
             "archive_serial_number": None, "correspondent_name": "Firma"}]
    monkeypatch.setattr(app_module, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(app_module, "get_all_correspondents", lambda: {})
    monkeypatch.setattr(app_module, "enrich_documents_with_correspondents", lambda d, c: d)
    monkeypatch.setattr(app_module, "enrich_documents_with_types", lambda d: d)
    monkeypatch.setattr(app_module, "get_documents", lambda *a: docs)
    monkeypatch.setattr(app_module, "download_pdfs", lambda d, *a, **k: {1: "00001_A.pdf"})
    monkeypatch.setattr(app_module, "check_ollama_available", lambda: (True, "ok"))
    monkeypatch.setattr(app_module, "extract_from_ocr",
                        lambda text: {"absender": None, "betrag": 12.5, "error": None, "hinweis": None})
    (tmp_path / "2025").mkdir()
    yield docs, str(tmp_path / "2025" / "Rechnungsaufstellung_2025.xlsx")
    app_module.job_status.update(running=False, done=False, error=None, notice=None)


def _start(mode):
    """Startet über die API und wartet auf den Hintergrundlauf."""
    before = set(threading.enumerate())
    res = app_module.app.test_client().post("/api/start", json={**BODY, "mode": mode})
    for thread in set(threading.enumerate()) - before:
        thread.join(10)
    return res


def test_full_export_without_new_documents_still_reads_amounts(env):
    docs, xlsx = env
    create_excel(docs, {1: "00001_A.pdf"}, xlsx, "2025")
    assert _start("both").status_code == 200
    status = app_module.job_status
    assert (status["error"], status["done"], status["running"]) == (None, True, False)
    assert openpyxl.load_workbook(xlsx).active["H5"].value == 12.5
    # Das Protokoll der ersten Stufe bleibt erhalten
    log = "\n".join(status["log"])
    assert "Dokumente gefunden" in log and "[1/1]" in log


def test_job_stays_active_between_stages(env, monkeypatch):
    seen = {}
    monkeypatch.setattr(app_module, "run_stage2", lambda *a, **k: seen.update(app_module.job_status))
    _start("both")
    assert seen["running"] is True and seen["done"] is False


@pytest.mark.parametrize("mode", ["stage0", "stage1"])
def test_nothing_new_is_no_error(env, mode):
    docs, xlsx = env
    create_excel(docs, {1: "00001_A.pdf"}, xlsx, "2025")
    _start(mode)
    status = app_module.job_status
    assert status["error"] is None and "bereits in der Excel" in status["notice"]
    assert status["done"] and not status["running"] and status["excel_path"] == xlsx


def test_failed_first_stage_ends_job(env, monkeypatch):
    def fail():
        raise RuntimeError("Paperless weg")
    monkeypatch.setattr(app_module, "get_all_correspondents", fail)
    _start("both")
    status = app_module.job_status
    assert (status["error"], status["done"], status["running"]) == ("Paperless weg", True, False)


def test_second_start_is_rejected(env):
    app_module.job_status["running"] = True
    res = _start("stage1")
    assert res.status_code == 409 and "bereits ein Export" in res.get_json()["error"]
