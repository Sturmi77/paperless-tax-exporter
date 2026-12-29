"""Jahresfilter in Spalte Re-Dat und Links der heruntergeladenen Excel."""
import os
import sys

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import app as app_module  # noqa: E402
from excel_export import (append_to_excel, apply_year_filter, create_excel,  # noqa: E402
                          make_download_copy, repair_links)
from stb_package import build_package  # noqa: E402

UNC = r"\\NAS\share\steuer"


def _doc(doc_id, created):
    return {"id": doc_id, "title": f"Beleg #{doc_id}", "created": created,
            "archive_serial_number": None}


DOCS = [_doc(1, "2024-05-01"), _doc(2, "2026-01-01"), _doc(3, "2026-12-31"), _doc(4, None)]


@pytest.fixture
def excel(tmp_path):
    folder = tmp_path / "2026" / "Sub" / "Belege"
    folder.mkdir(parents=True)
    pdfs = {d["id"]: f"{d['id']:05d}_Beleg #ä.pdf" for d in DOCS}
    for name in pdfs.values():
        (folder / name).write_bytes(b"%PDF " + name.encode())
    path = tmp_path / "2026" / "Rechnungsaufstellung_2026.xlsx"
    create_excel(DOCS, pdfs, str(path), "2026", subfolder="Sub")
    return path


def _sheet(path):
    return openpyxl.load_workbook(path).worksheets[0]


def _hidden_years(ws):
    return {(ws.cell(row, 2).value.year if ws.cell(row, 2).value else None):
            bool(ws.row_dimensions[row].hidden)
            for row in range(5, ws.max_row + 1)}


def test_filter_hides_other_years_but_not_missing_dates(excel):
    assert apply_year_filter(str(excel), "2026") == 1
    ws = _sheet(excel)
    assert _hidden_years(ws) == {2024: True, 2026: False, None: False}
    column = ws.tables["Tabelle1"].autoFilter.filterColumn[0]
    assert column.colId == 1 and column.filters.dateGroupItem[0].year == 2026
    assert ws["H1"].value == "=SUBTOTAL(109,H5:H8)"


def test_filter_covers_rows_added_later(excel):
    apply_year_filter(str(excel), "2026")
    append_to_excel([_doc(9, "2023-01-01"), _doc(10, "2026-02-02")], {}, str(excel), "2026")
    assert apply_year_filter(str(excel), "2026") == 2
    ws = _sheet(excel)
    assert ws.row_dimensions[9].hidden and not ws.row_dimensions[10].hidden
    assert ws.tables["Tabelle1"].autoFilter.ref == "A4:J10"
    assert ws["H1"].value == "=SUBTOTAL(109,H5:H10)"


def test_own_filter_and_own_sum_stay(excel):
    wb = openpyxl.load_workbook(excel)
    ws = wb.worksheets[0]
    ws.tables["Tabelle1"].autoFilter.add_filter_column(4, ["Firma"])
    ws["H1"] = "=SUM(H5:H8)*2"
    wb.save(excel)
    before = excel.read_bytes()
    assert apply_year_filter(str(excel), "2026") is None
    assert excel.read_bytes() == before


def test_old_sum_is_converted_but_custom_formula_is_not(excel):
    for formula, expected in (("=SUM(H5:H8)", "=SUBTOTAL(109,H5:H8)"),
                              ("=SUM(H5:H8)+I1", "=SUM(H5:H8)+I1")):
        wb = openpyxl.load_workbook(excel)
        wb.worksheets[0]["H1"] = formula
        wb.save(excel)
        apply_year_filter(str(excel), "2026")
        assert _sheet(excel)["H1"].value == expected


@pytest.mark.parametrize("year", ["2019", "archiv"])
def test_no_filter_without_matching_rows(excel, year):
    assert apply_year_filter(str(excel), year) is None
    assert not any(_hidden_years(_sheet(excel)).values())


def test_multi_year_range_is_not_filtered(excel):
    app_module._filter_year(str(excel), "2026", "2027-03-31")
    assert not any(_hidden_years(_sheet(excel)).values())


def test_download_links_point_to_share_and_original_stays(excel, tmp_path, monkeypatch):
    monkeypatch.setattr(app_module, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(app_module, "WINDOWS_UNC_PATH", UNC)
    monkeypatch.setitem(app_module.job_status, "excel_path", str(excel))
    before = excel.read_bytes()
    response = app_module.app.test_client().get("/api/download-excel")
    copy = tmp_path / "copy.xlsx"
    copy.write_bytes(response.data)
    cell = _sheet(copy)["J5"]
    assert cell.hyperlink.target == (
        "file:///" + UNC + r"\2026\Sub\Belege\00004_Beleg%20%23ä.pdf")
    assert cell.value == "00004_Beleg #ä.pdf"
    assert excel.read_bytes() == before


def test_returned_copy_gets_relative_links_and_packs(excel, tmp_path):
    copy = tmp_path / "copy.xlsx"
    make_download_copy(str(excel), str(copy), str(tmp_path), UNC)
    result = build_package(str(copy), "Rechnungsaufstellung_2026.xlsx", str(tmp_path))
    assert result["linked"] == 4 and not result["missing"]

    original = [_sheet(excel).cell(r, 10).hyperlink.target for r in range(5, 9)]
    os.replace(copy, excel)
    assert repair_links(str(excel), [], {}, "2026", unc_base=UNC) == (0, 4)
    assert [_sheet(excel).cell(r, 10).hyperlink.target for r in range(5, 9)] == original
    assert repair_links(str(excel), [], {}, "2026", unc_base=UNC) == (0, 0)


def test_unrelated_links_stay(excel):
    wb = openpyxl.load_workbook(excel)
    ws = wb.worksheets[0]
    ws["J5"].hyperlink = "https://example.org/2026/x.pdf"
    ws["J6"].hyperlink = "Weg/2026/../../x.pdf"
    ws["J7"].hyperlink = "https://example.org/2026/Sub/Belege/00002_Beleg%20%23ä.pdf"
    wb.save(excel)
    assert repair_links(str(excel), [], {}, "2026", unc_base=UNC) == (0, 0)


def test_encoded_umlauts_from_older_versions_are_repaired(excel):
    wb = openpyxl.load_workbook(excel)
    wb.worksheets[0]["J5"].hyperlink = "Sub/Belege/00004_Beleg%20%23%C3%A4.pdf"
    wb.save(excel)
    assert repair_links(str(excel), [], {}, "2026", unc_base=UNC) == (0, 1)
    assert _sheet(excel)["J5"].hyperlink.target == "Sub/Belege/00004_Beleg%20%23ä.pdf"


def test_custom_subtotal_survives_append(excel):
    wb = openpyxl.load_workbook(excel)
    wb.worksheets[0]["H1"] = "=SUBTOTAL(109,H5:H8)*2"
    wb.save(excel)
    append_to_excel([_doc(9, "2026-02-02")], {}, str(excel), "2026")
    assert _sheet(excel)["H1"].value == "=SUBTOTAL(109,H5:H8)*2"


def test_changed_blank_selection_in_year_filter_stays(excel):
    apply_year_filter(str(excel), "2026")
    wb = openpyxl.load_workbook(excel)
    ws = wb.worksheets[0]
    ws.tables["Tabelle1"].autoFilter.filterColumn[0].filters.blank = None
    ws.row_dimensions[5].hidden = True
    wb.save(excel)
    assert apply_year_filter(str(excel), "2026") is None
    assert _sheet(excel).row_dimensions[5].hidden


def test_download_of_uploaded_excel_uses_its_year(excel, tmp_path):
    uploads = tmp_path / "_uploads"
    uploads.mkdir()
    uploaded = uploads / "bearbeitet.xlsx"
    uploaded.write_bytes(excel.read_bytes())
    wb = openpyxl.load_workbook(uploaded)
    wb.worksheets[0]["J6"].hyperlink = "Belege/gibt es nicht.pdf"
    wb.save(uploaded)
    make_download_copy(str(uploaded), str(tmp_path / "copy.xlsx"), str(tmp_path), UNC)
    ws = _sheet(tmp_path / "copy.xlsx")
    assert ws["J5"].hyperlink.target.startswith("file:///" + UNC + "\\2026\\Sub\\Belege")
    assert ws["J6"].hyperlink.target == "Belege/gibt es nicht.pdf"
