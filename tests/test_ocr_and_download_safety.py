"""
Regressionstests: OCR-Zuordnung, Schutz manueller Werte, Textauswahl,
Dokumenttyp-Namen, abgebrochene Downloads, ETA und Jahres-Validierung.
"""
import os
import sys
import time

import openpyxl
import pytest
import requests

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

os.environ.setdefault("OUTPUT_DIR", "/tmp/pte-test-output")
os.environ.setdefault("PAPERLESS_TOKEN", "test-token")

import app as app_module  # noqa: E402
import pdf_export  # noqa: E402
from excel_export import (  # noqa: E402
    append_to_excel, create_excel, get_docs_needing_ocr, update_excel_with_ocr,
)
from llm_extract import _extract_relevant_text  # noqa: E402


def _doc(doc_id, title, created="2025-01-01", asn=None, **extra):
    return {"id": doc_id, "title": title, "created": created,
            "archive_serial_number": asn, "correspondent_name": "Firma", **extra}


def _amounts(path):
    ws = openpyxl.load_workbook(path).active
    return {ws.cell(r, 6).value: ws.cell(r, 8).value for r in range(5, ws.max_row + 1)}


def _edit(path, **cells):
    wb = openpyxl.load_workbook(path)
    for ref, value in cells.items():
        wb.active[ref] = value
    wb.save(path)


@pytest.fixture
def xlsx(tmp_path):
    return str(tmp_path / "Rechnungsaufstellung_2025.xlsx")


class TestOcrRowMapping:
    def test_asn_and_colliding_id(self, xlsx):
        docs = [_doc(10, "A", "2025-01-01", asn=500), _doc(11, "B", "2025-01-02"),
                _doc(99, "C", "2025-01-03", asn=10)]
        create_excel(docs, {}, xlsx, "2025")
        update_excel_with_ocr(
            xlsx, {10: {"betrag": 1.0}, 11: {"betrag": 2.0}, 99: {"betrag": 3.0}},
            None, "2025", documents=docs)
        assert _amounts(xlsx) == {"A": 1.0, "B": 2.0, "C": 3.0}

    def test_same_number_twice_in_sheet(self, xlsx):
        docs = [_doc(10, "ohne ASN"), _doc(99, "ASN 10", asn=10)]
        create_excel(docs, {}, xlsx, "2025")
        update_excel_with_ocr(xlsx, {10: {"betrag": 1.0}, 99: {"betrag": 2.0}},
                              None, "2025", documents=docs)
        assert _amounts(xlsx) == {"ohne ASN": 1.0, "ASN 10": 2.0}

    def test_document_missing_in_sheet_does_not_hit_foreign_row(self, xlsx):
        create_excel([_doc(99, "fremd", "2025-03-01", asn=10)], {}, xlsx, "2025")
        other = _doc(10, "nicht exportiert", "2025-01-01")
        update_excel_with_ocr(xlsx, {10: {"betrag": 1.0}}, None, "2025", documents=[other])
        assert _amounts(xlsx) == {"fremd": None}
        assert get_docs_needing_ocr(xlsx, [other]) == ([], [], [other])

    def test_asn_assigned_after_export(self, xlsx):
        create_excel([_doc(10, "A")], {}, xlsx, "2025")
        update_excel_with_ocr(xlsx, {10: {"betrag": 1.0}}, None, "2025",
                              documents=[_doc(10, "A", asn=500)])
        assert _amounts(xlsx) == {"A": 1.0}

    @pytest.mark.parametrize("both", [False, True])
    def test_new_asn_equals_foreign_id_with_same_date(self, xlsx, both):
        """Codex zu PR 37: Datum unter der neuen ASN schlug die eigene Zeile."""
        create_excel([_doc(10, "A"), _doc(500, "B")], {}, xlsx, "2025")
        docs = [_doc(10, "A", asn=500)] + ([_doc(500, "B")] if both else [])
        update_excel_with_ocr(xlsx, {10: {"betrag": 1.0}, 500: {"betrag": 2.0}},
                              None, "2025", documents=docs)
        assert _amounts(xlsx) == {"A": 1.0, "B": 2.0 if both else None}

    def test_same_title_under_asn_and_id(self, xlsx):
        """Gleicher Titel unter beiden Nummern: Datum entscheidet, sonst niemand."""
        create_excel([_doc(10, "R", "2025-01-01"), _doc(500, "R", "2025-02-02")],
                     {}, xlsx, "2025")
        ws = openpyxl.load_workbook(xlsx).active
        own = next(r for r in (5, 6) if str(ws.cell(r, 1).value) == "10")
        doc = _doc(10, "R", "2025-01-01", asn=500)
        update_excel_with_ocr(xlsx, {10: {"betrag": 1.0}}, None, "2025", documents=[doc])
        ws = openpyxl.load_workbook(xlsx).active
        assert ws.cell(own, 8).value == 1.0
        assert ws.cell(11 - own, 8).value is None

    def test_exact_file_beats_foreign_title_and_date(self, xlsx):
        """Codex zu PR 40: eigene Zeile bearbeitet, fremde passt in Titel und Datum."""
        own, foreign = _doc(10, "R", asn=500), _doc(99, "R", asn=10)
        create_excel([own, foreign], {10: "0500_R.pdf", 99: "0010_R.pdf"}, xlsx, "2025")
        ws = openpyxl.load_workbook(xlsx).active
        row = next(r for r in (5, 6) if str(ws.cell(r, 1).value) == "500")
        _edit(xlsx, **{f"F{row}": "bearbeitet", f"B{row}": None})
        update_excel_with_ocr(xlsx, {10: {"betrag": 1.0}}, None, "2025", documents=[own])
        assert _amounts(xlsx) == {"bearbeitet": 1.0, "R": None}

    def test_old_file_name_beats_foreign_similar_name(self, xlsx):
        """Neue ASN 500: 0500_R.pdf ist nicht 00500_R.pdf des fremden Belegs."""
        create_excel([_doc(10, "R"), _doc(500, "R")],
                     {10: "00010_R.pdf", 500: "00500_R.pdf"}, xlsx, "2025")
        update_excel_with_ocr(xlsx, {10: {"betrag": 1.0}}, None, "2025",
                              documents=[_doc(10, "R", asn=500)])
        ws = openpyxl.load_workbook(xlsx).active
        assert {str(ws.cell(r, 1).value): ws.cell(r, 8).value for r in (5, 6)} == {
            "10": 1.0, "500": None}

    def test_edited_title_still_matches_by_date_or_file(self, xlsx):
        docs = [_doc(10, "A", "2025-01-01"), _doc(11, "B", "2025-01-02")]
        create_excel(docs, {11: "00011_B.pdf"}, xlsx, "2025")
        _edit(xlsx, F5="neu A", F6="neu B", B6=None)
        update_excel_with_ocr(xlsx, {10: {"betrag": 1.0}, 11: {"betrag": 2.0}},
                              None, "2025", documents=docs)
        assert _amounts(xlsx) == {"neu A": 1.0, "neu B": 2.0}


class TestManualValuesProtected:
    def test_corrected_yellow_values_survive_second_run(self, xlsx):
        docs = [_doc(11, "B", correspondent_name=None)]
        create_excel(docs, {}, xlsx, "2025")
        ocr = {11: {"betrag": 222.0, "absender": "Falsch"}}
        update_excel_with_ocr(xlsx, ocr, None, "2025", documents=docs)
        _edit(xlsx, H5=250.0, E5="Richtig")
        assert update_excel_with_ocr(xlsx, ocr, None, "2025", documents=docs) == 0
        ws = openpyxl.load_workbook(xlsx).active
        assert (ws["H5"].value, ws["E5"].value) == (250.0, "Richtig")

    def test_stage2_sends_only_open_documents_to_llm(self, xlsx, monkeypatch):
        docs = [_doc(1, "fertig", content="x"), _doc(2, "offen", content="y")]
        create_excel(docs, {}, xlsx, "2025")
        _edit(xlsx, H5=5.0)
        seen = []
        monkeypatch.setattr(app_module, "check_ollama_available", lambda: (True, "ok"))
        monkeypatch.setattr(app_module, "extract_from_ocr", lambda c: (
            seen.append(c) or {"absender": None, "betrag": 9.0, "error": None}))
        app_module.run_stage2(xlsx, "2025", docs=docs)
        assert app_module.job_status["error"] is None
        assert seen == ["y"]
        assert _amounts(xlsx) == {"fertig": 5.0, "offen": 9.0}


class TestRelevantText:
    def test_long_invoice_keeps_sender_and_total(self):
        lines = ["Beispiel Telekom GmbH"] + ["Position Grundentgelt 9,90 Verbrauch 0,00"] * 300
        text = _extract_relevant_text("\n".join(lines + ["Rechnungsbetrag EUR 570,60"]))
        assert text.startswith("Beispiel Telekom GmbH")
        assert text.endswith("Rechnungsbetrag EUR 570,60")
        assert len(text) < 4100

    def test_short_text_is_not_duplicated(self):
        content = "\n".join(f"Zeile {i}" for i in range(40))
        assert _extract_relevant_text(content) == content


class TestDocumentTypeName:
    def test_enrich_resolves_names(self, monkeypatch):
        monkeypatch.setattr(app_module, "get_all_document_types",
                            lambda: [{"id": 7, "name": "Rechnung"}])
        docs = app_module.enrich_documents_with_types(
            [{"document_type": 7}, {"document_type": None}])
        assert [d["document_type_name"] for d in docs] == ["Rechnung", None]

    def test_missing_type_is_blank(self, xlsx):
        create_excel([_doc(1, "A", document_type=None)], {}, xlsx, "2025")
        append_to_excel([_doc(2, "B", document_type=None)], {}, xlsx, "2025")
        ws = openpyxl.load_workbook(xlsx).active
        assert not ws["G5"].value and not ws["G6"].value


class TestPdfDownload:
    class _Response:
        def __init__(self, chunks, fail=False):
            self.chunks, self.fail = chunks, fail

        def raise_for_status(self):
            pass

        def iter_content(self, chunk_size):
            yield from self.chunks
            if self.fail:
                raise requests.ConnectionError("Abbruch")

    def _run(self, monkeypatch, folder, response):
        monkeypatch.setattr(pdf_export.requests, "get", lambda *a, **k: response)
        return pdf_export.download_pdfs([{"id": 1, "title": "x"}], str(folder), "http://x", "t")

    def test_aborted_download_leaves_nothing_and_is_retried(self, tmp_path, monkeypatch):
        assert self._run(monkeypatch, tmp_path, self._Response([b"%PDF-1.4"], fail=True)) == {}
        assert os.listdir(tmp_path) == []
        full = b"%PDF-1.4\n%%EOF\n"
        assert self._run(monkeypatch, tmp_path, self._Response([full])) == {1: "00001_x.pdf"}
        assert (tmp_path / "00001_x.pdf").read_bytes() == full

    def test_existing_truncated_file_is_replaced(self, tmp_path, monkeypatch):
        (tmp_path / "00001_x.pdf").write_bytes(b"%PDF-1.4 halb")
        full = b"%PDF-1.4\n%%EOF\n"
        self._run(monkeypatch, tmp_path, self._Response([full]))
        assert (tmp_path / "00001_x.pdf").read_bytes() == full


class TestStatusEta:
    @pytest.mark.parametrize("prefix,eta_key", [
        ("s0", "s0_eta_seconds"), ("s1", "s1_eta_seconds"), ("ocr", "eta_seconds")])
    def test_no_eta_before_first_document_is_done(self, monkeypatch, prefix, eta_key):
        now = time.monotonic()
        client = app_module.app.test_client()
        values = {f"{prefix}_total": 11, f"{prefix}_start_time": now - 20,
                  f"{prefix}_last_doc_time": now, f"{prefix}_current": 1}
        for key, value in values.items():
            monkeypatch.setitem(app_module.job_status, key, value)
        assert client.get("/api/status").get_json()[eta_key] is None
        monkeypatch.setitem(app_module.job_status, f"{prefix}_current", 3)
        assert client.get("/api/status").get_json()[eta_key] == 90


class TestYearValidation:
    @pytest.mark.parametrize("year", ["../..", "/etc", "2025/../..", "..", "20 25"])
    def test_rejects_paths(self, year):
        client = app_module.app.test_client()
        assert client.get("/api/check-exists", query_string={"year": year}).status_code == 400
        response = client.post("/api/start", json={
            "date_from": "2025-01-01", "date_to": "2025-12-31",
            "year_label": year, "mode": "stage2"})
        assert response.status_code == 400
        assert "Jahr" in response.get_json()["error"]

    def test_accepts_year(self):
        client = app_module.app.test_client()
        assert client.get("/api/check-exists?year=2025").status_code == 200

    def test_sibling_directory_is_outside_output(self):
        with pytest.raises(PermissionError):
            app_module._assert_output_path(app_module.OUTPUT_DIR + "2")


@pytest.mark.parametrize("body", [b"", b"<html>Login</html>", b"%PDF-1.4 halb"])
def test_invalid_download_is_not_kept(tmp_path, monkeypatch, body):
    helper = TestPdfDownload()
    assert helper._run(monkeypatch, tmp_path, helper._Response([body])) == {}
    assert os.listdir(tmp_path) == []
