"""Tests: Paket für Steuerberater aus einer von Hand bearbeiteten Excel."""
import io
import os
import sys
import zipfile

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import app as app_module
from excel_export import create_excel

NAME = "Rechnungsaufstellung_2025.xlsx"


@pytest.fixture
def year(tmp_path, monkeypatch):
    monkeypatch.setattr(app_module, "OUTPUT_DIR", str(tmp_path))
    folder = tmp_path / "2025"
    (folder / "Belege").mkdir(parents=True)
    (folder / "Archiv" / "Belege").mkdir(parents=True)
    docs = [{"id": i, "title": t, "created": f"2025-03-0{i}", "archive_serial_number": None}
            for i, t in enumerate("ABCD", 1)]
    pdfs = {i: f"0000{i}_{t}.pdf" for i, t in enumerate("ABCD", 1)}
    for name in pdfs.values():
        (folder / "Belege" / name).write_bytes(name.encode())
    (folder / "Belege" / "00099_Privat.pdf").write_bytes(b"privat")
    create_excel(docs, pdfs, str(folder / NAME), "2025")
    return folder


def _edit(path, change):
    wb = openpyxl.load_workbook(path)
    change(wb.active)
    wb.save(path)


def _post(**data):
    return app_module.app.test_client().post("/api/stb-package", data=data)


def _package(year, **data):
    res = _post(**(data or {"excel_rel_path": f"2025/{NAME}"}))
    report = res.get_json()
    assert res.status_code == 200, report
    zf = zipfile.ZipFile(year / report["name"])
    files = {n.split("/", 1)[1]: zf.read(n) for n in zf.namelist()}
    excel = next(n for n in files if n.endswith(".xlsx"))
    return report, files, openpyxl.load_workbook(io.BytesIO(files[excel])).active


def _pdfs(files):
    return sorted(n for n in files if n.endswith(".pdf"))


def test_contains_only_linked_pdfs_and_keeps_original(year):
    before = (year / NAME).read_bytes()
    report, files, ws = _package(year)
    assert (report["rows"], report["linked"], report["missing"]) == (4, 4, [])
    assert "Belege/00099_Privat.pdf" not in files and len(_pdfs(files)) == 4
    for row in range(5, 9):
        assert files[ws.cell(row=row, column=10).hyperlink.target]
    assert (year / NAME).read_bytes() == before
    assert "entpacken" in files["LIESMICH.txt"].decode("utf-8-sig")


def test_manual_changes(year):
    """Werte, gelöschte und neue Zeilen, eingefügte Spalte, fremde Pfade."""
    def change(ws):
        ws["H5"] = 16.6
        for ref, target in (("J5", "file:///C:\\Users\\x\\Belege\\00001_A.pdf"),
                            ("J6", "../../2025/Belege/00002_B.pdf")):
            ws[ref].hyperlink = target
        ws["J7"].hyperlink = None
        ws["J7"].value = None            # Link fehlt, Nummer und Titel passen
        for col in range(1, 11):         # Zeile D gelöscht
            ws.cell(row=8, column=col).value = None
        ws["J8"].hyperlink = None
        ws["A10"], ws["F10"] = "Kassa 1", "Von Hand ergänzt"
    _edit(year / NAME, change)
    report, files, ws = _package(year)
    assert ws["H5"].value == 16.6
    assert _pdfs(files) == [f"Belege/0000{i}_{t}.pdf" for i, t in enumerate("ABC", 1)]
    assert [ws.cell(row=r, column=10).hyperlink.target for r in (5, 6, 7)] == _pdfs(files)
    assert [m["row"] for m in report["missing"]] == [10]
    assert "Von Hand ergänzt" in files["LIESMICH.txt"].decode("utf-8-sig")


def test_inserted_column(year):
    def change(ws):
        for row in range(4, 9):
            link = ws.cell(row=row, column=10)
            target = ws.cell(row=row, column=11, value=link.value)
            if link.hyperlink:
                target.hyperlink = link.hyperlink.target
            link.hyperlink, link.value = None, "Notiz"
    _edit(year / NAME, change)
    report, _files, ws = _package(year)
    assert report["linked"] == 4
    assert ws["J5"].value == "Notiz" and ws["K5"].hyperlink.target == "Belege/00001_A.pdf"


def test_old_formula_and_same_name_in_two_folders(year):
    (year / "Archiv" / "Belege" / "00001_A.pdf").write_bytes(b"anderer Inhalt")
    formula = ('=HYPERLINK(LEFT(CELL("filename"),FIND("[",CELL("filename"))-1)'
               '&"Archiv\\\\Belege\\\\00001_A.pdf","00001_A.pdf")')

    def change(ws):
        ws["J6"].hyperlink = None
        ws["J6"] = formula
        ws["J7"].hyperlink = None
        ws["J7"] = "00001_A.pdf"         # ohne Ordner nicht eindeutig
    _edit(year / NAME, change)
    report, files, ws = _package(year)
    assert files[ws["J5"].hyperlink.target] == b"00001_A.pdf"
    assert files[ws["J6"].hyperlink.target] == b"anderer Inhalt"
    assert ws["J6"].value.endswith(".pdf")
    assert ws["J7"].hyperlink is None
    assert "Mehrere" in report["missing"][0]["grund"]


def test_link_cannot_fetch_files_outside_year(year, tmp_path):
    (tmp_path / "geheim.pdf").write_bytes(b"geheim")

    def change(ws):
        ws["J5"].hyperlink = "../geheim.pdf"
        ws["J6"].hyperlink = "https://example.com/x.pdf"
    _edit(year / NAME, change)
    report, files, ws = _package(year)
    assert b"geheim" not in files.values()
    assert ws["J5"].hyperlink is None
    assert [m["row"] for m in report["missing"]] == [5, 6]


def test_uploaded_copy(year):
    """Bearbeitete Kopie vom PC, das Jahr kommt aus Zelle A1."""
    data = (year / NAME).read_bytes()
    (year / NAME).unlink()
    report, files, _ws = _package(year, excel_file=(io.BytesIO(data), "Meine Liste.xlsx"))
    assert report["linked"] == 4 and "Meine Liste.xlsx" in files
    assert not (year.parent / "_uploads").exists()


def test_download_open_file_and_errors(year):
    (year / f"~${NAME}").write_bytes(b"")
    report, _files, _ws = _package(year)
    assert report["excel_open"] is True
    client = app_module.app.test_client()
    with client.get(f"/api/stb-package/2025/{report['name']}") as res:
        assert res.status_code == 200 and res.data[:2] == b"PK"
    assert client.get(f"/api/stb-package/2025/{NAME}").status_code == 400
    assert client.get("/api/stb-package/2025/Steuerberater_2025_1.zip").status_code == 404
    assert _post().status_code == 400
    app_module.job_status["running"] = True
    try:
        assert _post(excel_rel_path=f"2025/{NAME}").status_code == 409
    finally:
        app_module.job_status["running"] = False


@pytest.mark.parametrize("content, linked", [(b"anderer Beleg", 3), (b"00001_A.pdf", 4)])
def test_row_without_link_fits_asn_and_id(year, content, linked):
    """0001_A.pdf (ASN 1) und 00001_A.pdf (ID 1): nur bei gleichem Inhalt eindeutig."""
    (year / "Belege" / "0001_A.pdf").write_bytes(content)

    def change(ws):
        ws["J5"].hyperlink, ws["J5"].value = None, None
    _edit(year / NAME, change)
    report, _files, ws = _package(year)
    assert report["linked"] == linked
    assert (ws["J5"].hyperlink is not None) == (linked == 4)


def test_packages_in_same_second_do_not_collide(year):
    names = {_package(year)[0]["name"] for _ in range(3)}
    assert len(names) == 3
    assert not list(year.glob("*.part"))
