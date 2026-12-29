"""
Prüft Pfade vor dem Export: Zielordner, vorhandene Excel und ihre Beleg-Links.
"""

import os
import re
import tempfile
from concurrent.futures import ThreadPoolExecutor

import openpyxl

from excel_export import _get_invoice_sheet, path_in_year
from pdf_export import _is_complete_pdf
from stb_package import _WEB_RE, _link_path

_WINDOWS_PATH_RE = re.compile(r'(?:\\\\[^\\/:*?"<>|]+\\[^\\/:*?"<>|]+|[A-Za-z]:)(?:\\[^\\/:*?"<>|]+)*\\?')
MAX_WINDOWS_PATH = 259
MAX_PDF_NAME     = 95   # Nummer, 80 Zeichen Titel und Endung


def windows_folder(unc_base: str, year: str, subfolder: str = "") -> str:
    """Belegordner, wie ihn Windows sieht."""
    parts = [unc_base.rstrip("\\"), year] + ([subfolder] if subfolder else []) + ["Belege"]
    return "\\".join(parts)


def check_target(output_dir: str, year: str, subfolder: str = "", unc_base: str = "",
                 hyperlink_mode: str = "cell", write_test: bool = False) -> tuple:
    """
    Rückgabe: (Fehler, Warnungen). Bei Fehlern darf kein Export starten.
    write_test legt kurz eine Testdatei an und löscht sie wieder.
    """
    errors, warnings = [], []
    if not os.path.isdir(output_dir):
        return [f"Der Ausgabeordner {output_dir} fehlt. Ist die Freigabe eingebunden?"], warnings
    if not os.listdir(output_dir):
        warnings.append("Der Ausgabeordner ist leer. Das ist nur beim ersten Export normal, "
                        "sonst ist die Freigabe nicht eingebunden.")

    year_dir = os.path.join(output_dir, year)
    folders  = [output_dir, year_dir]
    if subfolder:
        folders.append(os.path.join(year_dir, subfolder))
    folders.append(os.path.join(folders[-1], "Belege"))
    for folder in folders:
        if not os.path.lexists(folder):
            break
        if not os.path.isdir(folder):
            errors.append(f"{folder} ist kein Ordner.")
            break
        if not _writable(folder, write_test):
            errors.append(f"In den Ordner {folder} kann nicht geschrieben werden.")
            break

    excel = os.path.join(year_dir, f"Rechnungsaufstellung_{year}.xlsx")
    if os.path.lexists(excel):
        if not _is_workbook(excel):
            errors.append(f"Die vorhandene Excel {excel} ist leer oder beschädigt.")
        elif not os.access(excel, os.W_OK):
            errors.append(f"Die vorhandene Excel {excel} ist schreibgeschützt.")
        elif os.path.exists(os.path.join(year_dir, "~$" + os.path.basename(excel))):
            warnings.append("Die Excel ist vermutlich noch geöffnet. Bitte vorher speichern und schließen.")

    if unc_base or hyperlink_mode == "unc":
        if not _WINDOWS_PATH_RE.fullmatch(unc_base or ""):
            text = (f"WINDOWS_UNC_PATH ist kein gültiger Windows-Pfad: „{unc_base}“. "
                    r"Erwartet wird zum Beispiel \\NAS\Freigabe\Ordner.")
            # Relative Links brauchen den Pfad nur für die heruntergeladene Kopie
            (errors if hyperlink_mode == "unc" else warnings).append(text)
        elif len(windows_folder(unc_base, year, subfolder)) + 1 + MAX_PDF_NAME > MAX_WINDOWS_PATH:
            warnings.append("Der Zielpfad ist sehr lang. Windows öffnet manche Belege dann nicht.")
    return errors, warnings


def _is_workbook(path: str) -> bool:
    """Öffnet die Mappe ganz, eine intakte ZIP-Hülle allein genügt nicht."""
    try:
        wb = openpyxl.load_workbook(path)
        _get_invoice_sheet(wb)
        wb.close()
        return True
    except Exception:
        return False


def _writable(folder: str, write_test: bool) -> bool:
    if not write_test:
        return os.access(folder, os.W_OK | os.X_OK)
    try:
        with tempfile.NamedTemporaryFile(prefix=".schreibtest_", dir=folder):
            return True
    except OSError:
        return False


def _resolve(path: str, year_dir: str, unc_base: str):
    """Datei im Jahresordner zu einem Link. None, wenn er woandershin zeigt."""
    if not re.match(r"/|[A-Za-z][A-Za-z0-9+.-]*:", path):
        direct = os.path.join(year_dir, *path.split("/"))
        if os.path.exists(direct):
            return direct if _inside(direct, year_dir) else None
    rel_path = path_in_year(path, os.path.basename(year_dir), unc_base)
    target = os.path.join(year_dir, *rel_path.split("/")) if rel_path else ""
    return target if target and _inside(target, year_dir) else None


def _inside(path: str, folder: str) -> bool:
    return os.path.realpath(path).startswith(os.path.realpath(folder) + os.sep)


def _pdf_problem(path: str, full: bool) -> str:
    try:
        if not os.path.isfile(path):
            return "PDF fehlt"
        if os.path.getsize(path) == 0:
            return "PDF ist leer"
    except OSError:
        return "PDF nicht lesbar"
    return "PDF ist beschädigt" if full and not _is_complete_pdf(path) else ""


def check_links(excel_path: str, unc_base: str = "", full: bool = True) -> list:
    """
    Zeilen, deren Link auf kein brauchbares PDF im Jahresordner zeigt:
    [{row, beleg_nr, path, reason}]. Webadressen und fremde Ordner sind von
    hier aus nicht prüfbar und bleiben außen vor.
    full=False prüft nur, ob die Dateien da und nicht leer sind.
    """
    year_dir = os.path.dirname(os.path.abspath(excel_path))
    wb = openpyxl.load_workbook(excel_path)
    ws = _get_invoice_sheet(wb)
    links = []
    for row in range(5, ws.max_row + 1):
        cell = ws.cell(row=row, column=10)
        path = _link_path(cell)
        if not path or _WEB_RE.match(path):
            continue
        target = _resolve(path, year_dir, unc_base)
        if target:
            links.append((row, ws.cell(row=row, column=1).value, path, target))
    wb.close()
    with ThreadPoolExecutor(8) as pool:
        problems = list(pool.map(lambda link: _pdf_problem(link[3], full), links))
    return [{"row": row, "beleg_nr": str(number or ""), "path": path, "reason": reason}
            for (row, number, path, _target), reason in zip(links, problems) if reason]
