"""Tests für die Ollama-Abfrage (ohne echtes Modell)."""
import json
import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import llm_extract  # noqa: E402
from llm_extract import _amount_in_text, _extract_relevant_text, extract_from_ocr  # noqa: E402

INVOICE = "Test GmbH\nRechnung 1\nBrutto 1.500,00\n3% Skonto: 1.455,00"


@pytest.fixture
def ollama(monkeypatch):
    """Ersetzt Ollama. ollama(content) setzt die Antwort, .payload hält die Anfrage."""
    class Fake:
        payload = None
        content = ""

        def __call__(self, **answer):
            self.content = json.dumps({
                "ist_rechnung": True, "absender": "Test GmbH",
                "betrag_zeile": None, "betrag": None, **answer})

        def raise_for_status(self):
            pass

        def json(self):
            return {"message": {"content": self.content}}

    fake = Fake()

    def post(url, json, timeout):
        fake.payload = {"url": url, **json}
        return fake

    monkeypatch.setattr(llm_extract.requests, "post", post)
    return fake


class TestExtract:
    def test_request_disables_thinking_and_enforces_schema(self, ollama):
        ollama(betrag=1500)
        assert extract_from_ocr(INVOICE) == {
            "absender": "Test GmbH", "betrag": 1500.0, "error": None, "hinweis": None}
        assert ollama.payload["url"].endswith("/api/chat")
        assert ollama.payload["think"] is False
        assert ollama.payload["format"]["required"] == [
            "ist_rechnung", "absender", "betrag_zeile", "betrag"]

    def test_amount_missing_in_text_is_rejected(self, ollama):
        ollama(betrag=1800)
        result = extract_from_ocr(INVOICE)
        assert result["betrag"] is None and "1800.00" in result["error"]
        assert result["absender"] == "Test GmbH"

    def test_amount_from_omitted_part_is_accepted(self, ollama):
        ollama(betrag=77.7)
        content = "A" * 3000 + "\nBetrag 77,70\n" + "B" * 3000
        assert extract_from_ocr(content)["betrag"] == 77.7

    def test_non_invoice_has_no_amount(self, ollama):
        ollama(ist_rechnung=False, betrag=1500)
        result = extract_from_ocr(INVOICE)
        assert result["betrag"] is None and "Nicht als Rechnung" in result["error"]

    @pytest.mark.parametrize("text,expected", [
        ("Honorarnote\nHonorar 650,00", 650.0), ("Gutschrift\nBetrag -650,00", -650.0),
        # Gedrucktes Minus zählt auch ohne Stichwort
        ("Korrekturrechnung\nRechnungsbetrag -650,00 EUR", -650.0),
        ("Korrekturrechnung\nBetrag EUR -650,00", -650.0), ("Betrag -€ 650,00", -650.0),
        ("Betrag 650,00- EUR", -650.0),
        # Zahlung, Gedankenstrich und "650,-" sind kein negativer Rechnungsbetrag
        ("Brutto 650,00\nBereits bezahlt -650,00", 650.0),
        ("Honorar - 650,00", 650.0), ("Honorar 650,- EUR", 650.0)])
    def test_negative_only_for_credit_notes(self, ollama, text, expected):
        ollama(betrag=-650)
        assert extract_from_ocr(text)["betrag"] == expected

    def test_truncated_answer_is_reported(self, ollama):
        ollama.content = '{"ist_rechnung": tr'
        assert "JSON" in extract_from_ocr(INVOICE)["error"]

    def test_braces_in_ocr_text(self, ollama):
        ollama()
        extract_from_ocr("Vorlage {name} {0}")
        assert ollama.payload["messages"][1]["content"] == "Vorlage {name} {0}"


class TestAmountInText:
    @pytest.mark.parametrize("amount,text", [
        (1234.5, "EUR 1.234,50"), (1234.5, "1234,50"), (1234.5, "€1,234.50"),
        (1234.5, "1 234,50"), (1234.5, "1'234.50"), (1234.5, "1234,5"),
        (-240.0, "Gutschrift -240,00"), (650.0, "650,- EUR"), (650.0, "Honorar 650 EUR"),
        (87.43, "Summe 87, 43"), (0.99, "0,99"), (1234567.89, "1.234.567,89"),
        (57.9, "Gesamt 57,90."),
        (1234.5, "1\u00a0234,50"), (1234567.89, "1 234 567,89"), (1234.5, "2 1 234,50"),
        # Zahl davor gehört erkennbar nicht zum Betrag
        (234.5, "Pos 1  234,50"), (234.5, "1\n234,50"), (234.5, "2026 234,50"),
        (234.5, "15,20 234,50"), (234.5, "01.03.2026 234,50"),
        (234.5, "Pos 1 234,50\nGesamt 234,50"), (650.0, "650,00 123"),
    ])
    def test_found(self, amount, text):
        assert _amount_in_text(amount, text)

    @pytest.mark.parametrize("amount,text", [
        (380.0, "1.380,00"), (138.0, "1380,00"), (15.0, "15,20"), (15.2, "15,25"),
        (87.43, "187,43"), (16.58, "Summe 15,20 MwSt 1,38"), (100.0, ""),
        (234.5, "EUR 1 234,50"), (1.0, "EUR 1 234,50"), (234.5, "EUR 1\u00a0234,50"),
        (567.89, "1 234 567,89"), (1234.0, "1 234 567,89"), (1234.5, "1\n234,50"),
    ])
    def test_not_found(self, amount, text):
        assert not _amount_in_text(amount, text)


def test_total_before_long_terms_is_kept():
    terms = "\n".join(f"{i}. Es gelten die Bedingungen des Anbieters." for i in range(200))
    items = "\n".join("Position Leistung laut Vereinbarung 10,00" for _ in range(60))
    text = _extract_relevant_text(f"Firma GmbH\n{items}\nRechnungsbetrag 372,00\n{terms}")
    assert "Rechnungsbetrag 372,00" in text
    assert len(text) < 5100


@pytest.mark.parametrize("model,installed,ok", [
    ("qwen3.5:9b", ["qwen3.5:9b"], True),
    ("qwen3.5:9b", ["qwen3.5:9b-q4_K_M", "qwen3.5:4b"], False),
    ("qwen3.5", ["qwen3.5:latest"], True),
])
def test_model_check_is_exact(monkeypatch, model, installed, ok):
    class Response:
        def raise_for_status(self):
            pass

        def json(self):
            return {"models": [{"name": name} for name in installed]}

    monkeypatch.setattr(llm_extract, "OLLAMA_MODEL", model)
    monkeypatch.setattr(llm_extract.requests, "get", lambda *a, **k: Response())
    assert llm_extract.check_ollama_available()[0] is ok
