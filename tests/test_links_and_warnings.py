"""Tests: Links nachtragen/umstellen, Doppelbelege, Beträge ohne Kommastellen."""
import os
import sys

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import app as app_module
from excel_export import (
    COLOR_WARN_BG, create_excel, mark_possible_duplicates, prepare_stb_export,
    repair_links, update_excel_with_ocr,
)
from llm_extract import _printed_without_cents

OLD = ('=HYPERLINK(LEFT(CELL("filename"),FIND("[",CELL("filename"))-1)'
       '&"Archiv\\\\Belege\\\\00001_A.pdf","00001_A.pdf")')


def _doc(i, title, created="2025-03-01"):
    return {"id": i, "title": title, "created": created,
            "correspondent_name": "Firma", "archive_serial_number": None}


@pytest.fixture
def docs():
    return [_doc(1, "A"), _doc(2, "B"), _doc(3, "C")]


@pytest.fixture
def xlsx(tmp_path, monkeypatch, docs):
    monkeypatch.setattr(app_module, "OUTPUT_DIR", str(tmp_path))
    (tmp_path / "2025").mkdir()
    path = str(tmp_path / "2025" / "Rechnungsaufstellung_2025.xlsx")
    create_excel(docs, {}, path, "2025")
    return path


def _edit(path, values):
    wb = openpyxl.load_workbook(path)
    for ref, value in values.items():
        wb.active[ref] = value
    wb.save(path)


def _cells(path, *refs):
    ws = openpyxl.load_workbook(path).active
    return [ws[r] for r in refs]


class TestRepairLinks:
    def test_adds_missing_upgrades_old_keeps_manual(self, xlsx, docs):
        _edit(xlsx, {"J5": OLD, "J6": "von Hand"})
        pdfs = {1: "x.pdf", 2: "x.pdf", 3: "00003_C.pdf"}
        assert repair_links(xlsx, docs, pdfs, "2025", subfolder="Archiv") == (1, 1)
        a, b, c = _cells(xlsx, "J5", "J6", "J7")
        assert (a.value, a.hyperlink.target) == ("00001_A.pdf", "Archiv/Belege/00001_A.pdf")
        assert b.value == "von Hand"
        assert (c.value, c.hyperlink.target) == ("00003_C.pdf", "Archiv/Belege/00003_C.pdf")
        assert repair_links(xlsx, docs, pdfs, "2025", subfolder="Archiv") == (0, 0)

    def test_ocr_run_keeps_relative_link(self, xlsx, docs):
        repair_links(xlsx, docs, {1: "100% #1.pdf"}, "2025")
        update_excel_with_ocr(xlsx, {1: {"betrag": 5.5}}, r"\\nas\x", "2025", documents=docs)
        cell = _cells(xlsx, "J5")[0]
        assert (cell.value, cell.hyperlink.target) == ("100% #1.pdf", "Belege/100%25%20%231.pdf")

    def test_no_pdf_no_link(self, xlsx, docs):
        assert repair_links(xlsx, docs, {}, "2025") == (0, 0)
        assert _cells(xlsx, "J5")[0].value is None

    @pytest.mark.parametrize("new_doc", [False, True])
    def test_stage1_after_excel_only(self, xlsx, docs, monkeypatch, new_doc):
        _edit(xlsx, {"H5": 12.5})
        found = docs + ([_doc(4, "D")] if new_doc else [])
        monkeypatch.setattr(app_module, "get_all_correspondents", lambda: {})
        monkeypatch.setattr(app_module, "enrich_documents_with_types", lambda d: d)
        monkeypatch.setattr(app_module, "get_documents", lambda *a: found)
        calls = []

        def download(documents, *a, **k):
            calls.append([d["id"] for d in documents])
            names = {d["id"]: f"{d['id']:05d}_{d['title']}.pdf" for d in documents}
            for name in names.values():
                with open(os.path.join(a[0], name), "wb") as f:
                    f.write(b"%PDF-1.4\n%%EOF")
            return names
        monkeypatch.setattr(app_module, "download_pdfs", download)

        app_module.run_stage1("2025-01-01", "2025-12-31", [], [], "2025")
        assert app_module.job_status["error"] is None
        assert sorted(calls[0]) == [d["id"] for d in found]
        ws = openpyxl.load_workbook(xlsx).active
        assert ws.max_row == 4 + len(found)
        assert all(ws.cell(row=r, column=10).hyperlink for r in range(5, 5 + len(found)))
        assert ws["H5"].value == 12.5

        # Alles vorhanden: kein weiterer Download
        app_module.run_stage1("2025-01-01", "2025-12-31", [], [], "2025")
        assert app_module.job_status["error"] is None
        assert "bereits in der Excel" in app_module.job_status["notice"]
        assert len(calls) == 1


class TestDuplicates:
    def test_marks_and_clears(self, xlsx):
        _edit(xlsx, {"H5": 79.5, "H6": 79.5, "H7": 80})
        assert mark_possible_duplicates(xlsx) == [[1, 2]]
        a, b, c = _cells(xlsx, "A5", "A6", "A7")
        assert a.comment.text.endswith("wie 2") and b.comment.text.endswith("wie 1")
        assert a.fill.fgColor.rgb.endswith(COLOR_WARN_BG)
        assert c.comment is None
        _edit(xlsx, {"H6": None})
        assert mark_possible_duplicates(xlsx) == []
        assert all(x.comment is None for x in _cells(xlsx, "A5", "A6"))

    def test_zero_and_empty_are_no_duplicates(self, xlsx):
        _edit(xlsx, {"H5": 0, "H6": 0})
        assert mark_possible_duplicates(xlsx) == []

    def test_stb_export_removes_marks(self, xlsx):
        _edit(xlsx, {"H5": 5, "H6": 5})
        mark_possible_duplicates(xlsx)
        prepare_stb_export(xlsx)
        assert _cells(xlsx, "A5")[0].comment is None


class TestWithoutCents:
    @pytest.mark.parametrize("amount, text, expected", [
        (1640, "Summe 1640", True),
        (1640, "Summe EUR 1.640", True),
        (1640, "Summe 1.640,00", False),
        (1640, "Summe 1640,-", False),
        (1640, "Pos 1640\nSumme 1640,00", False),
        (16.6, "Summe 16,60", False),
        (0, "Summe 0", False),
    ])
    def test_detection(self, amount, text, expected):
        assert _printed_without_cents(amount, text) is expected

    def test_orange_cell(self, xlsx, docs):
        update_excel_with_ocr(xlsx, {1: {"betrag": 1640.0, "hinweis": "Prüfen"},
                                     2: {"betrag": 5.5}}, None, "2025", documents=docs)
        a, b = _cells(xlsx, "H5", "H6")
        assert a.fill.fgColor.rgb.endswith(COLOR_WARN_BG) and "Prüfen" in a.comment.text
        assert not b.fill.fgColor.rgb.endswith(COLOR_WARN_BG)
