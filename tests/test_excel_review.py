"""Tests: Hinweise vor der Weitergabe (fehlende Beträge, Kommastellen, Doppelte)."""
import io
import os
import sys

import openpyxl
import pytest
from openpyxl.comments import Comment

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import app as app_module
from excel_export import OCR_COMMENT, create_excel, review_excel


@pytest.fixture
def xlsx(tmp_path, monkeypatch):
    monkeypatch.setattr(app_module, "OUTPUT_DIR", str(tmp_path))
    (tmp_path / "2025").mkdir()
    path = str(tmp_path / "2025" / "Rechnungsaufstellung_2025.xlsx")
    docs = [{"id": i, "title": f"Beleg {i}", "created": f"2025-03-{i:02d}",
             "archive_serial_number": None, "correspondent_name": f"Firma {i}"}
            for i in range(1, 6)]
    create_excel(docs, {}, path, "2025")
    fill(path, H5=10.5, H6=20.5, H7=30.5, H8=40.5, H9=50.5)
    return path


def fill(path, comment=None, **cells):
    wb = openpyxl.load_workbook(path)
    for ref, value in cells.items():
        wb.active[ref].value = value
        if comment:
            wb.active[ref].comment = Comment(comment, "Test")
    wb.save(path)


def rows(entries):
    return [e["row"] for e in entries]


def test_clean_file_has_no_hints(xlsx):
    assert review_excel(xlsx) == {"rows": 5, "missing": [], "whole": [], "duplicates": []}


def test_missing_and_text_amounts(xlsx):
    fill(xlsx, H5=None, H6="12,50", H7=None, I7=99.9, H8="=I8*0.5", H9=0)
    result = review_excel(xlsx)["missing"]
    # Zeile 7 hat einen Vollbetrag, 8 eine Formel, 9 bewusst 0
    assert rows(result) == [5, 6]
    assert [e["text"] for e in result] == ["", "12,50"]


def test_whole_amount_only_with_ai_comment(xlsx):
    fill(xlsx, H5=1640)
    fill(xlsx, comment=OCR_COMMENT, H6=323, H7=61.1)
    assert rows(review_excel(xlsx)["whole"]) == [6]


def test_duplicates_are_grouped(xlsx):
    fill(xlsx, E6="firma  1", B6="2025-03-01", H6=10.5)
    assert [rows(g) for g in review_excel(xlsx)["duplicates"]] == [[5, 6]]


def test_inserted_column_is_respected(xlsx):
    wb = openpyxl.load_workbook(xlsx)
    ws = wb.active
    for row in range(4, 10):   # Beschreibung und alles rechts davon um eins verschieben
        for col in range(10, 5, -1):
            ws.cell(row=row, column=col + 1).value = ws.cell(row=row, column=col).value
        ws.cell(row=row, column=6).value = "Notiz" if row == 4 else None
    ws["I7"].value = None
    wb.save(xlsx)
    assert rows(review_excel(xlsx)["missing"]) == [7]


def test_endpoint_reads_selected_and_uploaded_file_without_changing_it(xlsx):
    fill(xlsx, H5=None)
    with open(xlsx, "rb") as f:
        before = f.read()
    client = app_module.app.test_client()
    selected = client.post("/api/excel-review", data={
        "excel_rel_path": "2025/Rechnungsaufstellung_2025.xlsx"})
    uploaded = client.post("/api/excel-review", data={"excel_file": (io.BytesIO(before), "neu.xlsx")})
    assert rows(selected.get_json()["missing"]) == rows(uploaded.get_json()["missing"]) == [5]
    with open(xlsx, "rb") as f:
        assert f.read() == before


def test_endpoint_rejects_foreign_paths(xlsx):
    client = app_module.app.test_client()
    assert client.post("/api/excel-review", data={"excel_rel_path": "../x.xlsx"}).status_code == 400
    assert client.post("/api/excel-review", data={}).status_code == 400
