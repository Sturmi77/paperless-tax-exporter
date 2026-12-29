# paperless-tax-exporter

Steuerberater-Export für [Paperless NGX](https://docs.paperless-ngx.com/) –
exportiert Belege als Excel-Liste im Steuerberater-Format plus PDF-Download,
läuft als Docker Container auf dem NAS neben der Paperless-Instanz.

---

## Features

- **Web-UI** im komm|event CI – Teal, Helvetica Neue, Logo
- **Schnellauswahl** Kalenderjahr (aktuelles Jahr + 3 Vorjahre)
- **Filter** nach Datumsbereich, Tags und Dokumententyp (durchsuchbare Chip-Dropdowns)
- **Datumsfeld wählbar**: Belegdatum (`created`) oder Scan-Datum (`added`) – mit erklärendem Hilfetext
- **Subfolder-Picker Modal**: Unterordner aus Liste wählen, Suche, neuen Ordner anlegen – mit Allowlist-Validierung und Live-Pfad-Preview
- **Drei Schritte pro Jahr**: Belege holen, Kontoauszug abgleichen, Paket für Steuerberater. Seltenere Funktionen stehen unter „Auswahl ändern“
- **Vorschau**: Zeigt vor dem Start, wie viele Belege neu sind und wo PDF, Betrag oder Absender fehlen
- **Hinweise vor der Weitergabe**: Fehlende Beträge, mögliche falsche Kommastellen und Doppelbelege mit Zeilennummer
- **Belege holen**: PDFs herunterladen + Excel + Beträge auslesen (Stufe 1+2)
- **PDFs & Excel**: Download + Aufstellung ohne OCR
- **Nur Excel**: Ohne PDF-Download (bei bereits vorhandenen PDFs)
- **Beträge auslesen**: Nachträgliche Extraktion von Absender und Betrag via Ollama (lokal, kein Cloud-LLM)
- **Nachtrag**: Neu gescannte Belege zu bestehendem Export hinzufügen ohne Neuexport
- **Überschreib-Schutz**: Eine vorhandene Excel wird nur ergänzt, nie neu angelegt
- **Abbrechen-Button** während OCR – Job stoppt sauber, bisherige Ergebnisse werden gespeichert
- **Live-Log** + OCR-Fortschrittsanzeige mit Ø-Zeit und ETA
- **Portable Hyperlinks**: Relative Links bleiben nach Ordner-Verschiebung gültig; Fallback auf absoluten UNC-Pfad via `HYPERLINK_MODE=unc`
- **Kopierbarer Pfad**: Optionale Spalte K mit UNC-Pfad zum Kopieren via `INCLUDE_TEXT_PATH=true`
- **Excel im komm|event CI**: Teal-Header, CI-Farben, Hyperlinks auf NAS-Freigabe
- **Sicherheit**: read-only Zugriff auf Paperless, Schreibzugriff ausschließlich auf definierten Ausgabeordner
- **Single-Worker + Threads**: Gunicorn mit 1 Worker / 4 Threads – kein Shared-State-Problem

---

## Ausgabestruktur

```
/volume1/downloads/steuerberater/
└── 2024/
    ├── Rechnungsaufstellung_2024.xlsx
    └── Belege/
        ├── 0001_McAfee_PC-Sicherheit.pdf
        ├── 0003_Amazon_Jabra_Headset.pdf
        └── …
```

Mit optionalem Unterordner (`SUBFOLDER=Privat`):

```
/volume1/downloads/steuerberater/
└── 2024/
    └── Privat/
        ├── Rechnungsaufstellung_2024.xlsx
        └── Belege/
            └── …
```

### Excel-Spalten

| Spalte | Inhalt | Quelle |
|--------|--------|--------|
| A | Beleg-Nr. | Paperless ASN / ID |
| B | Re-Dat | `created` aus Paperless |
| C | Zahlungsdatum | leer – manuell ausfüllen |
| D | Bar / Konto / KK | leer – manuell ausfüllen |
| E | Absender | Paperless Correspondent / OCR-Vorschlag (gelb) |
| F | Beschreibung | Paperless Titel |
| G | Kennzahl | Paperless Dokumenttyp |
| H | Rechnungssumme | OCR-Vorschlag (gelb) – manuell prüfen |
| I | Rechnungssumme inkl. Privatanteil | leer – manuell ausfüllen |
| J | Dateiname / Beleg | Relativer Hyperlink (bleibt nach Verschieben gültig) |
| K | UNC-Pfad | Kopierbarer absoluter Pfad (optional, `INCLUDE_TEXT_PATH=true`) |

OCR-Vorschlagswerte (Absender, Betrag) sind **gelb hinterlegt** und mit Kommentar versehen – zur manuellen Prüfung.

„Beträge auslesen“ füllt nur leere Felder. Bereits ausgefüllte Belege werden übersprungen, auch gelbe Werte bleiben erhalten. Für einen neuen Vorschlag die Zelle leeren und die Analyse erneut starten.

Ein Betrag wird nur übernommen, wenn er wörtlich im OCR-Text steht und das Dokument als Rechnung erkannt wurde. Sonst bleibt das Feld leer und der Grund steht im Log. Eingetragen wird der volle Bruttobetrag, also vor Skonto und vor Abzug von Anzahlungen.

#### Modellwahl

Empfohlen ist `qwen3.5:9b` auf einer GPU mit rund 6 GB freiem VRAM. Test mit 26 synthetischen Belegen, echte Scans können abweichen:

| Modell | Richtig | Falscher Betrag | Feld leer gelassen |
|--------|---------|-----------------|--------------------|
| `qwen3.5:9b-q4_K_M` | 23 | 0 | 3 |
| `qwen2.5:3b` (Standard) | 18 | 5 | 3 |

`OLLAMA_MODEL` muss genau so geschrieben sein wie in `ollama list`.

---

## Schnellstart (docker run)

```bash
sudo docker stop paperless-tax-exporter && sudo docker rm paperless-tax-exporter
sudo docker pull ghcr.io/sturmi77/paperless-tax-exporter:latest
sudo docker run -d \
  --name paperless-tax-exporter \
  --restart unless-stopped \
  -p 5055:5000 \
  -e PAPERLESS_URL=http://192.168.178.115:8000 \
  -e PAPERLESS_TOKEN=dein-token-hier \
  -e OLLAMA_URL=http://192.168.178.115:11434 \
  -e OLLAMA_MODEL=qwen2.5:3b \
  -e "WINDOWS_UNC_PATH=\\\\SynologyDS923\\downloads\\steuerberater" \
  -e OUTPUT_DIR=/output \
  -e TZ=Europe/Vienna \
  -v /volume1/downloads/steuerberater:/output \
  ghcr.io/sturmi77/paperless-tax-exporter:latest
```

**Web-UI:** `http://NAS-IP:5055`

---

## Update auf neue Version

```bash
sudo docker stop paperless-tax-exporter && sudo docker rm paperless-tax-exporter
sudo docker pull ghcr.io/sturmi77/paperless-tax-exporter:latest
# docker run Befehl wie oben erneut ausführen
```

---

## Umgebungsvariablen

| Variable | Beschreibung | Standard |
|----------|-------------|---------|
| `PAPERLESS_URL` | Interne URL der Paperless-Instanz | `http://192.168.178.115:8000` |
| `PAPERLESS_TOKEN` | API-Token (read-only genügt) | – |
| `OLLAMA_URL` | Ollama API URL | `http://192.168.178.115:11434` |
| `OLLAMA_MODEL` | Ollama Modell | `qwen2.5:3b` |
| `OUTPUT_DIR` | Ausgabepfad im Container | `/output` |
| `WINDOWS_UNC_PATH` | UNC-Pfad für Excel-Hyperlinks (Fallback) | `\\SynologyDS923\downloads\steuerberater` |
| `HYPERLINK_MODE` | `cell` = relativer Hyperlink (Standard); `unc` = absoluter UNC-Pfad | `cell` |
| `DEFAULT_TAGS` | Vorausgewählte Tags, mit Komma getrennt (Belege müssen alle tragen). Leer = keine Vorauswahl | `Kommevent` |
| `INCLUDE_TEXT_PATH` | `true` = Spalte K mit kopierbarem UNC-Pfad anzeigen | `false` |
| `TZ` | Zeitzone | `Europe/Vienna` |

→ Vorlage: [`.env.example`](.env.example)

---

## Deployment via docker-compose

```bash
cp .env.example .env
# .env mit eigenen Werten befüllen
docker compose up -d
```

Zum Testen eines Entwicklungs-Builds:

```bash
# In .env setzen:
IMAGE_TAG=develop
docker compose pull && docker compose up -d
```

---

## Nachtrag: Neu gescannte Belege hinzufügen

Jahresexport bereits abgeschlossen und eine vergessene Rechnung nachgescannt?

1. Steuerjahr und dieselbe Auswahl wie beim Erstexport wählen
2. In Schritt 1 auf **„… neue Belege holen“** klicken

Bereits vorhandene Belege werden übersprungen – nur neue Dokumente werden heruntergeladen und ans Excel angehängt.

---

## Portable Hyperlinks

Spalte J enthält echte, relative Hyperlinks (`Belege/datei.pdf`). Sie funktionieren, solange die Excel-Datei und die PDF-Ordner zusammenbleiben, auch nach Sortieren, Löschen oder Kopieren von Zeilen. Anders als die frühere `CELL("filename")`-Formel sind sie auch in der geschützten Ansicht sichtbar.

**Heruntergeladene Kopie:** „Excel herunterladen“ liefert eine Kopie, deren Links auf den vollen Pfad unter `WINDOWS_UNC_PATH` zeigen. Sie funktionieren an jedem Speicherort, solange die Freigabe erreichbar ist. Für die Weitergabe ist das „Paket für Steuerberater“ gedacht. Legt man die Kopie zurück in den Jahresordner, stellt der nächste Lauf mit PDF-Download die relativen Links wieder her.

**Pfadprüfung:** Vor jedem Export werden Ausgabeordner, Schreibrechte, die vorhandene Excel und `WINDOWS_UNC_PATH` geprüft. Bei einem Fehler startet der Export nicht. Geladene PDFs werden nur übernommen, wenn sie vollständig sind. Links ohne brauchbares PDF werden neu geladen, soweit der Beleg zur Auswahl gehört. Was offen bleibt, steht nach dem Export mit Zeilennummer da.

**Eigene Beleg-Nummern:** Wurde Spalte A selbst nummeriert, erkennt die App vorhandene Belege am PDF-Namen (`00058_…`) oder an Titel und Datum. Vor dem Ergänzen fragt sie nach, und der Jahresfilter bleibt aus.

**Jahresfilter:** Nach jedem Export ist die Spalte „Re-Dat“ auf das Steuerjahr gefiltert, außer der Zeitraum umfasst mehrere Jahre oder es sind schon eigene Filter gesetzt. Andere Jahre sind nur ausgeblendet. Die Summe in H1 zählt die sichtbaren Zeilen.

**Fehlende und alte Links:** Zeilen aus „Nur Excel“ erhalten ihren Link beim nächsten Lauf mit PDF-Download für denselben Zeitraum. Dabei werden auch alte Link-Formeln umgestellt.

**Fallback auf v2.1-Verhalten:** `HYPERLINK_MODE=unc` in `.env` → absoluter UNC-Pfad wie bisher.

---

## Paket für Steuerberater

„Paket erstellen“ erzeugt im Jahresordner eine ZIP-Datei mit der Excel, einem Ordner `Belege` mit den verlinkten PDFs und einer kurzen Anleitung.

- Grundlage ist der zuletzt gespeicherte Stand der Excel mit allen manuellen Änderungen, wahlweise aus dem Ausgabeordner oder vom PC
- Das Original bleibt unverändert, Match-Farben und Match-Status werden nur in der Kopie entfernt
- PDFs werden im Jahresordner gesucht, auch wenn Links fehlen oder nach „Speichern unter“ woandershin zeigen
- Zeilen ohne Beleg werden angezeigt und in der Anleitung aufgeführt
- Nicht verlinkte PDFs kommen nicht ins Paket

Nach späteren Änderungen an der Excel einfach ein neues Paket erstellen. Der Empfänger muss die ZIP-Datei vor dem Öffnen entpacken.

---

## Sicherheit

- Paperless wird **ausschließlich lesend** verwendet (nur HTTP GET)
- Schreibzugriff ist auf `OUTPUT_DIR` beschränkt und wird per `realpath`-Prüfung erzwungen
- Subfolder-Namen werden via Allowlist-Regex `[A-Za-z0-9_-]{1,50}` validiert (server- und clientseitig)
- `OUTPUT_DIR` wird bei Startup mit `os.path.realpath()` normalisiert (Symlink-Schutz)
- Der Container hat **keinen Mount** auf Paperless-Daten, nur HTTP-Zugriff
- Ollama läuft **lokal im Heimnetz** – kein Byte verlässt das Netzwerk
- API-Token sollte in Paperless einen **read-only Benutzer** verwenden

---

## Projektstruktur

```
paperless-tax-exporter/
├── app.py              # Flask-Backend, API-Endpunkte, Job-Thread
├── excel_export.py     # Excel-Generierung (openpyxl), komm|event CI
├── pdf_export.py       # PDF-Download aus Paperless API
├── llm_extract.py      # Ollama-Integration (Absender + Betrag)
├── stb_package.py      # ZIP-Paket für den Steuerberater
├── templates/
│   └── index.html      # Web-UI
├── static/
│   ├── css/style.css   # komm|event CI
│   ├── js/app.js       # Frontend-Logik
│   └── logo.png        # komm|event Logo
├── tests/
│   ├── test_excel.py          # Excel-Export + Hyperlink-Tests (26 Tests)
│   ├── test_security.py       # Allowlist-Validierung Subfolder (23 Tests)
│   └── test_subfolders_api.py # API-Tests GET/POST /api/subfolders (18 Tests)
├── requirements.txt
├── Dockerfile
├── docker-compose.yml
└── .env.example
```

---

## Changelog

### v2.3.0 (2026-05-07)

**GUI-Verbesserungen** – Issue #12 (alle 4 Schritte)

#### Schritt 1+2 – Layout & UX
- Logo (`kommevent.at`) + Favicon im Browser-Tab
- `APP_TITLE` ENV-Variable für konfigurierbaren App-Namen
- Aktuelles Kalenderjahr automatisch vorausgewählt
- Tags- und Dokumententyp-Filter nebeneinander (CSS Grid, responsive)
- Hinweistext inline neben Sektions-Titel (kleiner, gedimmt)
- Export-Button: Primärbutton volle Breite + Sekundär-Reihe
- WCAG-konformer Fokus-Ring (`outline: 2px solid`), Touch-Targets min 44px
- Connection-Badge mit SVG-Icon, ARIA `role=alert/log/progressbar`

#### Schritt 3 – JS/UX-Fixes
- **A4** Pill-Toggle Arrow-Key-Navigation (ARIA radiogroup, roving tabindex)
- **F3** `aria-disabled` sync + `selected-info` Initialtext
- **F4** Subfolder-Row als `<fieldset>`/`<legend>` (semantisches Grouping)
- **S4** Globaler Error-Banner (`role=alert`) bei API-Verbindungsproblemen
- **P3** Phasen-Label in `progress-title` bei Stage-Wechsel
- **P4** Fokus auf `btn-cancel` beim ersten Einblenden

#### Schritt 4 – Subfolder-Picker Modal
- Freitext-Eingabe durch Picker-Button mit Modal ersetzt
- **`GET /api/subfolders`** – listet Unterverzeichnisse von `OUTPUT_DIR` (Allowlist-gefiltert, alphabetisch)
- **`POST /api/subfolders`** – legt neuen Ordner an (`_validate_subfolder` + `_assert_output_path`)
- Modal: Ordnerliste (`role=listbox`), Suchfeld (Echtzeit-Filter), Neuen-Ordner-Erstellen-Bereich
- „Kein Unterordner" als Reset-Option, Fallback wenn API nicht erreichbar
- Focus-Trap (Escape, Backdrop-Klick, X-Button), Fokus-Rückgabe an Picker-Button

#### Bugfixes
- **Paginierungsbug** – `next`-URL direkt folgen statt `page=N` (Dokumente außerhalb Datumsbereich erschienen)
- **Webkit SyntaxError** – alle mehrzeiligen Template-Literals in `innerHTML`-Strings auf einzeilig umgestellt
- **Typografische Anführungszeichen** – U+201E `„` in JS-Strings durch ASCII ersetzt (Webkit-Kompatibilität)

**Tests:** 67/67 (vorher: 49) – 18 neue API-Tests für `GET/POST /api/subfolders`

---

### v2.2.0 (2026-04-19)
- **Issue #7** – Dokumententyp als Filterkriterium auswählbar (Chip-Dropdown, analog Tags)
- **Issue #8** – Portable Hyperlinks via `CELL("filename")`-Formel; Fallback `HYPERLINK_MODE=unc`; optionale Spalte K (`INCLUDE_TEXT_PATH`)
- **Issue #9** – Auswählbarer Ausgabe-Unterordner mit Allowlist-Validierung und Pfad-Preview
- **Issue #10** – Rechnungsdatum/Scandatum Toggle: Labels, Hilfetext, Segmented-Control-Design
- **Refactoring** – `createChipDropdown()` Factory; `subfolder`-Schnittstelle in allen Excel-Funktionen; 49 automatisierte Tests

### v2.1.0
- Nachtrag-Funktion (neue Belege anhängen ohne Neuexport)
- Überschreib-Schutz mit Modal
- Abbrechen-Button während OCR
- Live-Log + ETA-Anzeige

---

## Roadmap

### v2.3 – GUI-Verbesserungen *(released als v2.3.0)*

Alle Features aus Issue #12 implementiert und released. Siehe Changelog v2.3.0.

### v2.4 – ETA-Anzeige & UX-Feinschliff *(geplant)*

| # | Feature |
|---|---------|
| [#19](https://github.com/Sturmi77/paperless-tax-exporter/issues/19) | Fortschrittsanzeige (Ø-Zeit + ETA) in allen Export-Stufen (Stufe 0, 1, 2) |

### v3.0 – Rudimentäre Buchhaltung *(Konzeptphase)*

Aufbauend auf dem bestehenden Eingangsrechnungs-Export entsteht schrittweise eine
vollständige Buchhaltungsbasis – lokal, ohne Cloud-Dienste.

#### Milestone 1 – Ausgangsrechnungen ([#20](https://github.com/Sturmi77/paperless-tax-exporter/issues/20))

- Ausgangsrechnungen aus Paperless exportieren (eigener Dokumententyp-Filter, aufbauend auf Issue #7)
- LLM-gestützte Extraktion von Betrag, Rechnungsnummer und Empfänger via Ollama
- Separates Excel `Ausgangsrechnungen_{Jahr}.xlsx` im komm|event CI
- Spalten: Rechnungsnummer, Datum, Fälligkeitsdatum, Empfänger, Betrag netto/brutto, Zahlungsstatus

#### Milestone 2 – Monatliche G+V-Berichte ([#20](https://github.com/Sturmi77/paperless-tax-exporter/issues/20))

- Gegenüberstellung Einnahmen (Ausgangsrechnungen) vs. Ausgaben (Eingangsrechnungen)
- Gruppierung nach Dokumententyp / Kennzahl (Spalte G)
- Filterbarer Zeitraum: Monat, Quartal, Jahr
- Ausgabe als separates Excel-Sheet oder PDF

#### Milestone 3 – Mahnwesen ([#20](https://github.com/Sturmi77/paperless-tax-exporter/issues/20) + [#11](https://github.com/Sturmi77/paperless-tax-exporter/issues/11))

- Aufbauend auf Issue #11 (Buchungsbestätigungen per LLM zuordnen):
  Ausgangsrechnung + Fälligkeitsdatum bekannt → fehlende Zahlung = offener Posten
- Export einer Offene-Posten-Liste
- Optional: Mahnschreiben-Vorlage aus unbezahlten Rechnungen befüllen


---

## Lizenz

Internes Projekt – keine öffentliche Lizenz.
