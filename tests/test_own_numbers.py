"""Excel-Dateien, deren Belege der Benutzer selbst nummeriert hat."""
import os
import sys
from datetime import date

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import app as app_module  # noqa: E402
from excel_export import (apply_year_filter, check_numbering, create_excel, get_docs_missing_link,  # noqa: E402
                          find_known_documents, get_docs_needing_ocr)
from pdf_export import _make_pdf_filename  # noqa: E402

BODY = {"date_from": "2025-01-01", "date_to": "2025-12-31", "year_label": "2025"}


def _doc(doc_id, title=None, created="2025-03-01", asn=None):
    return {"id": doc_id, "title": title or f"Beleg {doc_id}", "created": created,
            "content": "", "archive_serial_number": asn}


DOCS = [_doc(101), _doc(102), _doc(103), _doc(104, "Ohne PDF-Nummer")]


@pytest.fixture
def excel(tmp_path):
    """Vier Belege mit eigenen Nummern 1 bis 4, der letzte mit eigenem PDF-Namen."""
    folder = tmp_path / "2025" / "Belege"
    folder.mkdir(parents=True)
    names = {d["id"]: _make_pdf_filename(d) for d in DOCS}
    names[104] = "eigener Name.pdf"
    for name in names.values():
        (folder / name).write_bytes(b"%PDF-1.4\n%%EOF")
    path = tmp_path / "2025" / "Rechnungsaufstellung_2025.xlsx"
    create_excel(DOCS, names, str(path), "2025")
    _edit(path, lambda ws: [ws.cell(5 + i, 1, i + 1) for i in range(4)])
    return path


def _edit(path, change):
    wb = openpyxl.load_workbook(path)
    change(wb.active)
    wb.save(path)


def _known(path, *docs):
    return find_known_documents(str(path), list(docs))


def test_known_documents_are_found_despite_own_numbers(excel):
    assert check_numbering(str(excel)) == (True, 1)
    assert _known(excel, *DOCS) == {101, 102, 103, 104}


def test_own_number_does_not_hide_another_document(excel):
    # Zeile 1 trägt die Nummer 1, gehört aber zu Dokument 101
    assert _known(excel, _doc(1), _doc(2, "Beleg 102"), _doc(900, asn=3)) == set()


def test_changed_title_and_later_asn_are_still_known(excel):
    assert _known(excel, _doc(101, "Umbenannt", "2025-09-09"), _doc(102, asn=77)) == {101, 102}


def test_document_split_over_two_rows_is_known(excel):
    _edit(excel, lambda ws: [setattr(ws[c], "hyperlink", "Belege/00101_Beleg_101.pdf") for c in ("J5", "J6")])
    assert _known(excel, _doc(101)) == {101}


def test_row_without_id_covers_only_one_document(excel):
    twin = _doc(105, "Ohne PDF-Nummer")
    assert len(_known(excel, DOCS[3], twin)) == 1
    assert _known(excel, _doc(105, "Ohne PDF-Nummer", "2025-04-01")) == set()


def test_old_link_formula_is_understood(excel):
    _edit(excel, lambda ws: (setattr(ws["J5"], "hyperlink", None), ws.cell(
        5, 10, '=HYPERLINK(LEFT(CELL("filename"),FIND("[",CELL("filename"))-1)'
               '&"Belege\\\\00101_Beleg_101.pdf","00101_Beleg_101.pdf")')))
    assert _known(excel, _doc(101, "Anders")) == {101}


def test_normal_excel_is_not_flagged(tmp_path):
    path = tmp_path / "x.xlsx"
    docs = [_doc(1), _doc(2, asn=7), _doc(3)]
    create_excel(docs, {1: _make_pdf_filename(docs[0]), 2: _make_pdf_filename(docs[1])}, str(path), "2025")
    assert check_numbering(str(path))[0] is False
    assert _known(path, *docs, _doc(4)) == {1, 2, 3}
    # Ohne eigene Nummern genügt wie bisher die Nummer
    assert _known(path, _doc(3, "Umbenannt", "2025-12-12")) == {3}


def test_edited_excel_gets_no_year_filter(excel):
    _edit(excel, lambda ws: ws.cell(5, 2).__setattr__("value", None))
    before = excel.read_bytes()
    assert apply_year_filter(str(excel), "2025") is None
    assert excel.read_bytes() == before


def test_ocr_finds_the_right_row(excel):
    open_docs, _done, unmatched = get_docs_needing_ocr(str(excel), DOCS[:3] + [_doc(2)])
    assert [d["id"] for d in open_docs] == [101, 102, 103]
    assert [d["id"] for d in unmatched] == [2]


@pytest.fixture
def client(tmp_path, monkeypatch):
    monkeypatch.setattr(app_module, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(app_module, "get_documents", lambda *a: [dict(d) for d in DOCS + [_doc(1)]])
    started = []
    monkeypatch.setattr(app_module, "run_stage1", lambda *a, **k: started.append("stage1"))
    monkeypatch.setattr(app_module, "run_stage0", lambda *a, **k: started.append("stage0"))
    yield app_module.app.test_client(), started
    app_module.job_status.update(running=False, done=False, error=None)


def test_preview_warns_and_counts_correctly(client, excel):
    data = client[0].post("/api/preview", json=BODY).get_json()
    assert data["new"] == 1
    assert "eigene Beleg-Nummern" in data["warnings"][0] and "1 Zeile " in data["warnings"][0]


@pytest.mark.parametrize("mode", ["stage0", "stage1", "both"])
def test_start_needs_confirmation(client, excel, mode):
    http, started = client
    response = http.post("/api/start", json={**BODY, "mode": mode})
    assert response.status_code == 400 and response.get_json()["needs_confirm"] is True
    assert started == [] and app_module.job_status["running"] is False
    assert http.post("/api/start", json={
        **BODY, "mode": mode, "confirm_own_numbers": True}).status_code == 200


def test_own_number_and_same_title_are_not_enough(excel):
    # Zeile 4 hat keine ID im PDF-Namen. Nummer und Titel passen, das Datum nicht.
    other = _doc(4, "Ohne PDF-Nummer", "2025-04-01", asn=900)
    assert _known(excel, other) == set()
    assert get_docs_needing_ocr(str(excel), [other])[2] == [other]


def test_many_new_rows_do_not_turn_the_filter_on(client, excel, tmp_path, monkeypatch):
    monkeypatch.undo()
    new = [_doc(i) for i in range(201, 211)]
    _edit(excel, lambda ws: ws.cell(5, 2, date(2024, 5, 1)))
    monkeypatch.setattr(app_module, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(app_module, "get_all_correspondents", dict)
    monkeypatch.setattr(app_module, "enrich_documents_with_correspondents", lambda d, c: d)
    monkeypatch.setattr(app_module, "enrich_documents_with_types", lambda d: d)
    monkeypatch.setattr(app_module, "get_documents", lambda *a: DOCS + new)

    def download(documents, folder, *a, **k):
        names = {d["id"]: _make_pdf_filename(d) for d in documents}
        for name in names.values():
            with open(os.path.join(folder, name), "wb") as f:
                f.write(b"%PDF-1.4\n%%EOF")
        return names
    monkeypatch.setattr(app_module, "download_pdfs", download)
    app_module.run_stage1("2025-01-01", "2025-12-31", [], [], "2025")
    assert app_module.job_status["error"] is None
    ws = openpyxl.load_workbook(excel).active
    assert ws.max_row == 4 + 4 + 10
    assert not any(d.hidden for d in ws.row_dimensions.values())
    assert check_numbering(str(excel))[0] is True
    app_module.job_status.update(running=False, done=False)


def test_filter_uses_the_state_before_appending(excel):
    _edit(excel, lambda ws: [ws.cell(4 + i, 1, 100 + i) for i in (1, 2, 3)])
    _edit(excel, lambda ws: ws.cell(5, 2, date(2024, 5, 1)))
    before = excel.read_bytes()
    app_module._filter_year(str(excel), "2025", "2025-12-31", own_numbers=True)
    assert excel.read_bytes() == before
    app_module._filter_year(str(excel), "2025", "2025-12-31")
    assert openpyxl.load_workbook(excel).active.row_dimensions[5].hidden


def test_row_found_by_title_and_date_gets_link_and_amount(excel):
    _edit(excel, lambda ws: (setattr(ws["J8"], "value", None), setattr(ws["J8"], "hyperlink", None),
                             ws.cell(8, 1, 2)))
    assert get_docs_missing_link(str(excel), DOCS) == [DOCS[3]]
    open_docs, _done, unmatched = get_docs_needing_ocr(str(excel), DOCS)
    assert DOCS[3] in open_docs and unmatched == []
    # Zwei gleiche Belege für eine Zeile sind nicht eindeutig: nichts eintragen
    twin = _doc(105, "Ohne PDF-Nummer")
    assert get_docs_missing_link(str(excel), [DOCS[3], twin]) == []
    assert len(_known(excel, DOCS[3], twin)) == 1


def test_id_equal_to_foreign_asn_is_not_known(tmp_path):
    """Zeile mit ASN 4 und gleichem Titel verdeckt Dokument 4 mit ASN 900 nicht."""
    path = tmp_path / "x.xlsx"
    march = _doc(50, "Abo", "2025-03-01", asn=4)
    create_excel([march], {50: _make_pdf_filename(march)}, str(path), "2025")
    april = _doc(4, "Abo", "2025-04-01", asn=900)
    assert _known(path, march) == {50}
    assert _known(path, april) == set()
    assert _known(path, march, april) == {50}
    assert get_docs_needing_ocr(str(path), [april])[2] == [april]


def test_later_asn_is_known_without_pdf(tmp_path):
    path = tmp_path / "x.xlsx"
    create_excel([_doc(7)], {}, str(path), "2025")
    assert _known(path, _doc(7, asn=900)) == {7}
