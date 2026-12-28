"""
llm_extract.py – Extraktion von Absender und Rechnungsbetrag via Ollama (lokal).

Strategie:
  - Sendet den OCR-Text (content-Feld aus Paperless) an Ollama
  - Erzwingt strukturiertes JSON per Schema (RESPONSE_SCHEMA)
  - Übernimmt einen Betrag nur, wenn er im OCR-Text vorkommt
  - Kein Byte verlässt das Heimnetz
"""

import os
import re
import json
import requests

OLLAMA_URL   = os.environ.get("OLLAMA_URL",   "http://192.168.178.115:11434")
OLLAMA_MODEL = os.environ.get("OLLAMA_MODEL", "qwen2.5:3b")

PROMPT = """Du liest den OCR-Text eines Dokuments aus der Buchhaltung einer österreichischen Firma.
Der Text kann Erkennungsfehler enthalten. Fülle die Felder so:

- ist_rechnung: true bei Rechnung, Honorarnote, Gutschrift, Kassabon oder Abrechnung.
  false bei Angebot, Lieferschein, Mahnung, Vertragsbedingungen, Brief oder Werbung.
- absender: Name der Firma oder Person, die das Dokument ausgestellt hat, nicht der Empfänger.
- betrag_zeile: die Zeile mit dem Gesamtbetrag, wörtlich aus dem Text kopiert.
- betrag: dieser Gesamtbetrag inklusive Umsatzsteuer als Zahl, bei Gutschriften negativ.

Der Gesamtbetrag ist der volle Wert der Leistungen auf diesem Dokument. Skonto, Anzahlungen,
Teilbeträge, Trinkgeld, Rückgeld und offene Beträge aus früheren Rechnungen ändern ihn nicht.
Rabatte sind bereits berücksichtigt. Schreibe den Betrag nur ab und rechne nie selbst.
Fehlt eine Angabe im Text, verwende null."""

RESPONSE_SCHEMA = {
    "type": "object",
    # Reihenfolge ist Absicht: erst die Textstelle zitieren, dann den Betrag nennen
    "properties": {
        "ist_rechnung": {"type": "boolean"},
        "absender":     {"type": ["string", "null"]},
        "betrag_zeile": {"type": ["string", "null"]},
        "betrag":       {"type": ["number", "null"]},
    },
    "required": ["ist_rechnung", "absender", "betrag_zeile", "betrag"],
}

_TOTAL_LINE_RE = re.compile(
    r"gesamt|summe|total|brutto|rechnungsbetrag|endbetrag|zu zahlen|zahlbetrag", re.IGNORECASE
)

_CREDIT_RE = re.compile(r"gutschrift|storno|credit note|refund|erstattung", re.IGNORECASE)

# "1 " oder "12.345 " direkt vor einer Dreiergruppe
_THOUSANDS_BEFORE_RE = re.compile(r"(?<![\d.,'])\d{1,3}(?:[.,'\s]\d{3})*[^\S\r\n]$")

# Minus direkt am Betrag oder an der Währung, nicht als Gedankenstrich ("Honorar - 650")
_MINUS_BEFORE_RE = re.compile(r"(?:^|[\s(]|EUR|€)[-–−](?:(?:EUR|€)\s?)?$", re.IGNORECASE)


def _extract_relevant_text(content: str, head_chars: int = 1500,
                           tail_chars: int = 2500, middle_chars: int = 1000) -> str:
    """
    Sendet nur den relevanten Teil des OCR-Textes ans LLM.
    Der Absender steht meist am Anfang, die Rechnungssumme am Ende. Aus dem
    ausgelassenen Mittelteil kommen Zeilen mit Summenbegriffen dazu, falls nach
    der Summe noch Geschäftsbedingungen oder Beilagen folgen.
    """
    if not content:
        return ""
    text = "\n".join(l.strip() for l in content.splitlines() if l.strip())
    if len(text) <= head_chars + tail_chars:
        return text
    middle = [l for l in text[head_chars:-tail_chars].splitlines()
              if _TOTAL_LINE_RE.search(l) and re.search(r"\d", l)]
    totals = "\n".join(middle)[-middle_chars:]
    parts = [text[:head_chars], totals, text[-tail_chars:]]
    return "\n...\n".join(part for part in parts if part)


def _find_amount(amount: float, text: str) -> list:
    """
    Fundstellen des Betrags im OCR-Text (1.234,50 / 1234.50 / 1 234,50 / 1.234,-).

    Leerzeichen können Tausender trennen: In "1 234,50" zählt weder 1 noch 234,50.
    Das gilt auch, wenn die 1 eine Menge sein könnte – im Zweifel kein Treffer.
    """
    euros, cents = divmod(round(abs(amount) * 100), 100)
    grouped = f"{euros:,}".replace(",", r"(?:[.,']|[^\S\r\n])?")
    if cents:
        decimals = rf"\s?[.,]\s?{cents:02d}" + ("?" if cents % 10 == 0 else "")
    else:
        decimals = r"(?:\s?[.,]\s?(?:00?|[-–—]+)|(?![^\S\r\n]\d{3}(?!\d)))"
    pattern = rf"(?<!\d)(?<!\d[.,']){grouped}{decimals}(?!\d|[.,]\d)"
    return [
        m for m in re.finditer(pattern, text)
        if not (re.match(r"\d{3}(?!\d)", m.group())
                and _THOUSANDS_BEFORE_RE.search(text[max(0, m.start() - 20):m.start()]))
    ]


def _amount_in_text(amount: float, text: str) -> bool:
    """So gelangen erfundene oder selbst berechnete Beträge nicht ins Excel."""
    return bool(_find_amount(amount, text))


def _printed_without_cents(amount: float, text: str) -> bool:
    """
    True, wenn ein ganzer Betrag nirgends mit Nachkommastellen steht. Oft fehlt
    dann ein Komma (1640 statt 16,60) oder die Zahl ist gar kein Betrag.
    """
    if not amount or round(abs(amount) * 100) % 100:
        return False
    return not any(re.search(r"[.,][^\S\r\n]?(?:00|[-–—]+)$", m.group())
                   for m in _find_amount(amount, text))


def _printed_negative(amount: float, text: str) -> bool:
    """
    True, wenn der Betrag im Text ausschließlich mit Minus steht (-50,00 / 50,00-).
    Steht er auch ohne Minus da, ist das Minus eher eine Zahlung oder Anzahlung.
    """
    found = _find_amount(amount, text)
    return bool(found) and all(
        _MINUS_BEFORE_RE.search(text[max(0, m.start() - 8):m.start()])
        or re.match(r"[-–−](?![\w-])", text[m.end():])
        for m in found
    )


def extract_from_ocr(content: str, timeout: int = 600) -> dict:
    """
    Sendet OCR-Text an Ollama und gibt dict zurück:
    {
        "absender": str | None,
        "betrag":   float | None,
        "error":    str | None,  (Fehler oder Grund für einen verworfenen Betrag)
        "hinweis":  str | None   (Betrag übernommen, aber besonders zu prüfen)
    }
    """
    result = {"absender": None, "betrag": None, "error": None, "hinweis": None}

    if not content or not content.strip():
        result["error"] = "Kein OCR-Text verfügbar"
        return result

    try:
        resp = requests.post(
            f"{OLLAMA_URL.rstrip('/')}/api/chat",
            json={
                "model":  OLLAMA_MODEL,
                "messages": [
                    {"role": "system", "content": PROMPT},
                    {"role": "user", "content": _extract_relevant_text(content)},
                ],
                "stream": False,
                "think":  False,      # sonst verbraucht das Nachdenken num_predict
                "format": RESPONSE_SCHEMA,
                "options": {
                    "temperature": 0.0,   # deterministisch
                    "num_predict": 300,
                    "num_ctx": 8192,      # Ziffern brauchen viele Tokens
                }
            },
            timeout=timeout,
        )
        resp.raise_for_status()
        parsed = json.loads(resp.json()["message"]["content"])
        result["absender"] = parsed.get("absender") or None
        betrag = _normalize_amount(parsed.get("betrag"))
        # Kleine Modelle setzen gelegentlich grundlos ein Minus
        if (betrag is not None and betrag < 0 and not _CREDIT_RE.search(content)
                and not _printed_negative(betrag, content)):
            betrag = -betrag

        if not parsed.get("ist_rechnung"):
            result["error"] = "Nicht als Rechnung erkannt – kein Betrag übernommen"
        elif betrag is not None and not _amount_in_text(betrag, content):
            result["error"] = f"Betrag {betrag:.2f} steht nicht im OCR-Text – verworfen"
        else:
            result["betrag"] = betrag
            if betrag is not None and _printed_without_cents(betrag, content):
                result["hinweis"] = ("Betrag steht ohne Kommastellen im OCR-Text – "
                                     "mit dem Beleg vergleichen")

    except requests.exceptions.Timeout:
        result["error"] = f"Ollama Timeout nach {timeout}s"
    except requests.exceptions.ConnectionError:
        result["error"] = f"Ollama nicht erreichbar ({OLLAMA_URL})"
    except json.JSONDecodeError as e:
        result["error"] = f"JSON-Parsing-Fehler: {e}"
    except Exception as e:
        result["error"] = f"Unbekannter Fehler: {e}"

    return result


def _normalize_amount(value) -> float | None:
    """Normalisiert Betragsformate zu float."""
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        # "1.234,56" → "1234.56"
        v = value.strip().replace("€", "").replace(" ", "")
        if "," in v and "." in v:
            # 1.234,56 Format
            v = v.replace(".", "").replace(",", ".")
        elif "," in v:
            # 1234,56 Format
            v = v.replace(",", ".")
        try:
            return float(v)
        except ValueError:
            return None
    return None


def check_ollama_available() -> tuple[bool, str]:
    """Prüft ob Ollama erreichbar ist und das Modell verfügbar ist."""
    try:
        resp = requests.get(f"{OLLAMA_URL.rstrip('/')}/api/tags", timeout=5)
        resp.raise_for_status()
        models = [m["name"] for m in resp.json().get("models", [])]
        wanted = OLLAMA_MODEL if ":" in OLLAMA_MODEL else f"{OLLAMA_MODEL}:latest"
        if wanted not in models:
            return False, f"Modell '{OLLAMA_MODEL}' nicht gefunden. Verfügbar: {models}"
        return True, f"Ollama OK – Modell: {OLLAMA_MODEL}"
    except requests.exceptions.ConnectionError:
        return False, f"Ollama nicht erreichbar ({OLLAMA_URL})"
    except Exception as e:
        return False, str(e)
