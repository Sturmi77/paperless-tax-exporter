"""
Paket für den Steuerberater: ZIP aus der Excel und den darin verlinkten PDFs.

Grundlage ist immer die übergebene Excel mit allen manuellen Änderungen. Sie
wird nur kopiert. In der Kopie zeigen alle Links auf einen Ordner "Belege".
"""

import filecmp
import os
import re
import shutil
import tempfile
import zipfile
from datetime import datetime
from urllib.parse import unquote
from uuid import uuid4

import openpyxl

from excel_export import _get_invoice_sheet, _set_relative_link, prepare_stb_export
from pdf_export import _make_pdf_filename

_FORMULA_PDF_RE = re.compile(r'"([^"]+\.pdf)"', re.IGNORECASE)
_WEB_RE = re.compile(r"(?:https?|mailto):", re.IGNORECASE)

README_TEXT = """Steuerunterlagen {year}

1. ZIP-Datei zuerst vollständig entpacken (Rechtsklick > Alle extrahieren).
   Direkt aus der ZIP-Datei heraus funktionieren die Links nicht.
2. Excel-Datei öffnen und bei Bedarf auf "Bearbeitung aktivieren" klicken,
   damit Summen berechnet werden.
3. Excel-Datei und Ordner "Belege" immer zusammen lassen. Die Excel-Datei darf
   bearbeitet, sortiert und gespeichert werden.
4. Die Spalte "Re-Dat" kann auf das Steuerjahr gefiltert sein. Die Summe zählt
   nur sichtbare Zeilen.

Zeilen: {rows}, davon mit Beleg: {linked}
"""


def _year_of(ws, name: str) -> str:
    """Jahr aus „SUMME 2026“ in A1, sonst aus dem Dateinamen."""
    for text in (ws["A1"].value, name):
        match = re.search(r"(?<!\d)(?:19|20)\d{2}(?!\d)", str(text or ""))
        if match:
            return match.group()
    raise ValueError("Das Jahr ist weder in Zelle A1 noch im Dateinamen erkennbar.")


def _columns(ws) -> tuple:
    """Spalten Beleg-Nr., Beschreibung, Link – auch nach dem Einfügen von Spalten."""
    found = {}
    for col in range(1, ws.max_column + 1):
        header = str(ws.cell(row=4, column=col).value or "").strip().lower()
        for key in ("beleg-nr", "beschreibung", "dateiname"):
            if header.startswith(key):
                found.setdefault(key, col)
    return found.get("beleg-nr", 1), found.get("beschreibung", 6), found.get("dateiname", 10)


def _index_pdfs(folder: str) -> dict:
    """{Dateiname klein: [Pfade]} aller PDFs im Jahresordner."""
    index = {}
    for root, dirs, files in os.walk(folder):
        dirs.sort()
        for name in sorted(files):
            path = os.path.join(root, name)
            if name.lower().endswith(".pdf") and not os.path.islink(path):
                index.setdefault(name.lower(), []).append(path)
    return index


def _link_path(cell) -> str:
    """Pfad aus Hyperlink, Formel oder Text, mit / getrennt. Sonst leer."""
    value = str(cell.value or "").strip()
    if cell.hyperlink and cell.hyperlink.target:
        path = unquote(cell.hyperlink.target)
    elif value.startswith("="):
        matches = _FORMULA_PDF_RE.findall(value)
        path = matches[0] if matches else ""
    else:
        path = value if value.lower().endswith(".pdf") else ""
    return re.sub(r"[\\/]+", "/", path) if not _WEB_RE.match(path) else path


def _names_from_row(number, title) -> list:
    """Mögliche PDF-Namen einer Zeile ohne Link (Beleg-Nr. ist ASN oder ID)."""
    try:
        number = int(number)
    except (TypeError, ValueError):
        return []
    if not title:
        return []
    doc = {"id": number, "title": str(title)}
    return [_make_pdf_filename(doc),
            _make_pdf_filename({**doc, "archive_serial_number": number})]


def _same_content(paths: list) -> bool:
    return all(filecmp.cmp(paths[0], p, shallow=False) for p in paths[1:])


def _pick(paths: list, wanted: str, year_dir: str):
    """
    Ein Link ab dem Jahresordner zählt genau so, wie er dasteht. Sonst gewinnt
    bei gleichem Namen der Ort, der am besten zum Link passt. Der Link kann
    nach „Speichern unter“ einen fremden Ordner davor haben. Ohne klaren Treffer
    zählt nur ein eindeutiger Inhalt.
    """
    exact = os.path.normpath(os.path.join(year_dir, *wanted.split("/")))
    if exact in map(os.path.normpath, paths):
        return exact

    def common(path):
        ours = path.replace("\\", "/").lower().split("/")[::-1]
        count = 0
        for a, b in zip(ours, wanted.lower().split("/")[::-1]):
            if a != b:
                break
            count += 1
        return count

    best = max(map(common, paths))
    paths = [p for p in paths if common(p) == best]
    return paths[0] if _same_content(paths) else None


def build_package(excel_path: str, excel_name: str, output_dir: str) -> dict:
    """
    Schreibt <output_dir>/<Jahr>/Steuerberater_<Jahr>_<Zeit>.zip.
    Dateien werden nur im Jahresordner gesucht, egal wohin ein Link zeigt.
    """
    with tempfile.TemporaryDirectory() as tmp:
        work = os.path.join(tmp, "work.xlsx")
        shutil.copyfile(excel_path, work)
        wb = openpyxl.load_workbook(work)
        ws = _get_invoice_sheet(wb)
        year = _year_of(ws, excel_name)
        year_dir = os.path.join(output_dir, year)
        if not os.path.isdir(year_dir):
            raise FileNotFoundError(f"Kein Ordner für das Jahr {year} vorhanden.")
        index = _index_pdfs(year_dir)

        col_nr, col_title, col_link = _columns(ws)
        rows, missing = 0, []
        sources, used_names = {}, {}
        for row in range(5, ws.max_row + 1):
            number = ws.cell(row=row, column=col_nr).value
            title  = ws.cell(row=row, column=col_title).value
            cell   = ws.cell(row=row, column=col_link)
            path   = _link_path(cell)
            if number in (None, "") and title in (None, "") and not path:
                continue
            rows += 1

            source, reason = None, "Kein Beleg verlinkt"
            if _WEB_RE.match(path):
                reason = "Link führt auf eine Webadresse"
            elif path:
                found = index.get(path.split("/")[-1].lower(), [])
                source = _pick(found, path, year_dir) if found else None
                reason = ("Mehrere unterschiedliche PDFs mit diesem Namen" if found
                          else "PDF nicht gefunden")
            else:
                # ASN und Dokument-ID sind in der Excel nicht unterscheidbar
                found = [p for name in _names_from_row(number, title)
                         for p in index.get(name.lower(), [])]
                if found and _same_content(found):
                    source = found[0]
                elif found:
                    reason = "Mehrere unterschiedliche PDFs passen zu Nummer und Titel"

            text = str(cell.value or "").strip()
            if source is None:
                missing.append({"row": row, "beleg_nr": str(number or ""),
                                "beschreibung": str(title or ""), "grund": reason})
                if path and not _WEB_RE.match(path):
                    cell.hyperlink = None   # kein toter Link im Paket
                    if text.startswith("="):
                        cell.value = path.split("/")[-1]
                continue

            if source not in sources:
                stem, ext = os.path.splitext(os.path.basename(source))
                name, n = stem + ext, 2
                while name.lower() in used_names:
                    name, n = f"{stem}_{n}{ext}", n + 1
                used_names[name.lower()] = source
                sources[source] = name
            keep = None if text.startswith("=") else text
            _set_relative_link(cell, f"Belege/{sources[source]}", keep)
        wb.save(work)
        wb.close()
        prepare_stb_export(work)

        linked = rows - len(missing)
        readme = README_TEXT.format(year=year, rows=rows, linked=linked)
        if missing:
            readme += "\nZeilen ohne Beleg im Paket:\n" + "".join(
                f"- Beleg-Nr. {m['beleg_nr'] or '-'}: {m['beschreibung']} ({m['grund']})\n"
                for m in missing)

        root   = f"Steuerunterlagen_{year}"
        name   = f"Steuerberater_{year}_{datetime.now():%Y-%m-%d_%H%M%S}_{uuid4().hex[:8]}.zip"
        target = os.path.join(year_dir, name)
        part   = target + ".part"
        try:
            with zipfile.ZipFile(part, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.write(work, f"{root}/{excel_name}")
                zf.writestr(f"{root}/LIESMICH.txt",
                            readme.replace("\n", "\r\n").encode("utf-8-sig"))
                for source, pdf_name in sources.items():
                    zf.write(source, f"{root}/Belege/{pdf_name}", zipfile.ZIP_STORED)
            os.replace(part, target)
        finally:
            if os.path.exists(part):
                os.remove(part)

    # Excel legt neben geöffneten Dateien eine ~$-Datei an
    lock = os.path.join(os.path.dirname(excel_path), "~$" + os.path.basename(excel_path))
    return {
        "year": year, "name": name, "rel_path": f"{year}/{name}",
        "size": os.path.getsize(target), "rows": rows, "linked": linked,
        "pdf_count": len(sources), "missing": missing,
        "excel_open": os.path.exists(lock),
        "excel_mtime": int(os.path.getmtime(excel_path)),
    }
