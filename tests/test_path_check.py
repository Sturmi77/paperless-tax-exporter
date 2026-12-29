"""Pfadprüfung vor dem Export und Kontrolle der Beleg-Links."""
import os
import sys
import zipfile

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import app as app_module  # noqa: E402
import path_check  # noqa: E402
from excel_export import create_excel, repair_links  # noqa: E402
from path_check import check_links, check_target  # noqa: E402

UNC = r"\\NAS\share\steuer"
PDF = b"%PDF-1.4\n%%EOF"
DOCS = [{"id": i, "title": t, "created": f"2025-01-0{i}", "content": "",
         "archive_serial_number": None} for i, t in enumerate("ABCD", start=1)]
BODY = {"date_from": "2025-01-01", "date_to": "2025-12-31", "year_label": "2025", "mode": "stage1"}


@pytest.fixture
def excel(tmp_path):
    """1 in Ordnung, 2 fehlt, 3 leer, 4 abgeschnitten."""
    folder = tmp_path / "2025" / "Belege"
    folder.mkdir(parents=True)
    names = {d["id"]: f"{d['id']:05d}_{d['title']}.pdf" for d in DOCS}
    for doc_id, content in ((1, PDF), (3, b""), (4, b"%PDF-1.4 halb")):
        (folder / names[doc_id]).write_bytes(content)
    path = tmp_path / "2025" / "Rechnungsaufstellung_2025.xlsx"
    create_excel(DOCS, names, str(path), "2025")
    return path


def _set_link(path, target):
    wb = openpyxl.load_workbook(path)
    wb.active["J5"].hyperlink = target
    wb.save(path)


def test_links_are_checked_for_missing_empty_and_damaged_pdfs(excel):
    assert [(b["row"], b["reason"]) for b in check_links(str(excel))] == [
        (6, "PDF fehlt"), (7, "PDF ist leer"), (8, "PDF ist beschädigt")]
    assert [b["row"] for b in check_links(str(excel), full=False)] == [6, 7]


@pytest.mark.parametrize("target,broken", [
    ("Belege/00001_A.pdf", False),
    ("file:///" + UNC + r"\2025\Belege\00001_A.pdf", False),
    ("file:///" + UNC + r"\2025\Belege\weg.pdf", True),
    ("Alt/Belege/weg.pdf", True),
    ("https://example.org/2025/weg.pdf", False),    # nicht prüfbar
    (r"file:///\\ANDERE\share\privat.pdf", False),  # nicht prüfbar
    (r"file:///\\ANDERE\share\2025\Belege\weg.pdf", False),
    (r"file:///C:\Eigene\2025\Belege\weg.pdf", False),
    ("steuer/2025/Belege/weg.pdf", True),
    ("../../geheim.pdf", False),                    # außerhalb des Jahresordners
])
def test_link_targets(excel, target, broken):
    _set_link(excel, target)
    assert (5 in [b["row"] for b in check_links(str(excel), UNC)]) is broken


def test_target_is_fine_and_check_leaves_nothing_behind(tmp_path):
    (tmp_path / "2025").mkdir()
    assert check_target(str(tmp_path), "2025", "Sub", UNC, write_test=True) == ([], [])
    assert os.listdir(tmp_path) == ["2025"] and os.listdir(tmp_path / "2025") == []


def test_target_errors(tmp_path, monkeypatch):
    missing = check_target(str(tmp_path / "weg"), "2025")[0]
    assert "fehlt" in missing[0]

    (tmp_path / "2025").mkdir()
    (tmp_path / "2025" / "Belege").write_text("Datei statt Ordner")
    assert "kein Ordner" in check_target(str(tmp_path), "2025")[0][0]
    (tmp_path / "2025" / "Belege").unlink()

    (tmp_path / "2025" / "Rechnungsaufstellung_2025.xlsx").write_bytes(b"")
    assert "leer oder beschädigt" in check_target(str(tmp_path), "2025")[0][0]
    (tmp_path / "2025" / "Rechnungsaufstellung_2025.xlsx").unlink()

    monkeypatch.setattr(path_check, "_writable", lambda *a: False)
    assert "nicht geschrieben" in check_target(str(tmp_path), "2025")[0][0]


@pytest.mark.parametrize("unc,valid", [
    (UNC, True), (UNC + "\\", True), (r"\\NAS\share", True), (r"Z:\Steuer", True),
    (r"\NAS\share", False), (r"\\NAS", False), ("smb://nas/share", False),
    (f'"{UNC}"', False), ("/volume1/steuer", False),
])
def test_windows_path_is_validated(tmp_path, unc, valid):
    (tmp_path / "2025").mkdir()
    errors, warnings = check_target(str(tmp_path), "2025", unc_base=unc)
    assert not errors and bool(warnings) is not valid
    assert bool(check_target(str(tmp_path), "2025", unc_base=unc, hyperlink_mode="unc")[0]) is not valid


def test_warnings_for_open_excel_empty_folder_and_long_path(excel, tmp_path):
    (excel.parent / f"~${excel.name}").write_bytes(b"x")
    assert "geöffnet" in check_target(str(tmp_path), "2025")[1][0]
    assert "sehr lang" in check_target(str(tmp_path), "2025", unc_base=UNC + "x" * 150)[1][1]
    (tmp_path / "leer").mkdir()
    assert "leer" in check_target(str(tmp_path / "leer"), "2025")[1][0]


@pytest.fixture
def client(tmp_path, monkeypatch):
    monkeypatch.setattr(app_module, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(app_module, "WINDOWS_UNC_PATH", UNC)
    monkeypatch.setattr(app_module, "get_all_correspondents", dict)
    monkeypatch.setattr(app_module, "enrich_documents_with_correspondents", lambda d, c: d)
    monkeypatch.setattr(app_module, "enrich_documents_with_types", lambda d: d)
    monkeypatch.setattr(app_module, "get_documents", lambda *a: [dict(d) for d in DOCS])
    yield app_module.app.test_client()
    app_module.job_status.update(running=False, done=False, error=None, notice=None, warning=None)


@pytest.mark.parametrize("mode", ["stage0", "stage1", "stage2", "both"])
def test_start_is_refused_before_anything_is_written(client, tmp_path, mode):
    (tmp_path / "2025").write_text("Datei statt Ordner")
    response = client.post("/api/start", json={**BODY, "mode": mode})
    assert response.status_code == 400 and "nichts geschrieben" in response.get_json()["error"]
    assert app_module.job_status["running"] is False
    assert os.listdir(tmp_path) == ["2025"]


def test_preview_reports_target_and_broken_links(client, excel):
    data = client.post("/api/preview", json={**BODY, "subfolder": "Sub"}).get_json()
    assert data["broken_links"] == 2 and data["warnings"] == []
    assert data["target"] == UNC + r"\2025\Sub\Belege"


def test_export_reloads_broken_pdfs_and_reports_the_rest(client, excel, monkeypatch):
    calls = []

    def download(documents, folder, *a, **k):
        calls.append([d["id"] for d in documents])
        names = {}
        for doc in documents:
            if doc["id"] != 3:   # für 3 liefert Paperless nichts
                names[doc["id"]] = f"{doc['id']:05d}_{doc['title']}.pdf"
                with open(os.path.join(folder, names[doc["id"]]), "wb") as f:
                    f.write(PDF)
        return names
    monkeypatch.setattr(app_module, "download_pdfs", download)
    app_module.run_stage1("2025-01-01", "2025-12-31", [], [], "2025", subfolder="Neu")
    status = app_module.job_status
    assert status["error"] is None and calls == [[2, 3, 4]]
    assert "Zeile 7." in status["warning"] and "1 Link(s)" in status["warning"]
    ws = openpyxl.load_workbook(excel).active
    assert [ws.cell(r, 10).hyperlink.target for r in range(5, 9)] == [
        "Belege/00001_A.pdf", "Neu/Belege/00002_B.pdf", "Belege/00003_C.pdf", "Neu/Belege/00004_D.pdf"]
    # Die Warnung überlebt den Wechsel zu Stufe 2, nicht aber einen neuen Lauf
    app_module._job_status_reset("stage2", keep_log=True)
    assert app_module.job_status["warning"]
    app_module._job_status_reset("stage1")
    assert app_module.job_status["warning"] is None


def test_damaged_workbook_in_intact_zip_is_refused(client, excel, tmp_path):
    with zipfile.ZipFile(excel, "w") as zf:
        zf.writestr("xl/workbook.xml", "<kaputt")
    response = client.post("/api/start", json={**BODY, "subfolder": "Neu"})
    assert response.status_code == 400 and "beschädigt" in response.get_json()["error"]
    assert client.post("/api/preview", json=BODY).status_code == 400
    assert not (tmp_path / "2025" / "Neu").exists()


def test_foreign_share_with_same_year_is_never_replaced(excel):
    foreign = r"file:///\\ANDERE\share\2025\Belege\00001_A.pdf"
    _set_link(excel, foreign)
    repair_links(str(excel), DOCS, {1: "00001_A.pdf"}, "2025", unc_base=UNC)
    assert openpyxl.load_workbook(excel).active["J5"].hyperlink.target == foreign


def test_replacing_a_link_updates_formula_and_copyable_path(tmp_path):
    folder = tmp_path / "2025" / "Neu" / "Belege"
    folder.mkdir(parents=True)
    (folder / "00001_A.pdf").write_bytes(PDF)
    path = str(tmp_path / "2025" / "Rechnungsaufstellung_2025.xlsx")
    create_excel(DOCS[:1], {1: "00001_A.pdf"}, path, "2025", unc_base=UNC, include_text_path=True)
    assert [b["row"] for b in check_links(path, UNC)] == [5]
    repair_links(path, DOCS[:1], {1: "00001_A.pdf"}, "2025", unc_base=UNC, subfolder="Neu",
                 hyperlink_mode="unc", include_text_path=True, replace_rows={5})
    ws = openpyxl.load_workbook(path).active
    new_path = UNC + r"\2025\Neu\Belege\00001_A.pdf"
    assert ws["J5"].hyperlink is None and new_path in ws["J5"].value
    assert ws["K5"].value == new_path
    assert check_links(path, UNC) == []
