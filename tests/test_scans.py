# -*- coding: utf-8 -*-
"""Сканы и распознавание (спецификация 03): когда страницу распознавать заново, а когда брать её текст."""
from pathlib import Path

import pymupdf
import pytest

import make_test_docs as m
import ntd_index

ROOT = Path(__file__).resolve().parents[1]
TESSDATA = ROOT / "tessdata"

SENTENCE = "Акт приёмки резервуара после ремонта составляется комиссией и подписывается всеми её членами. "
BLANKS = "_" * 60


def _cp1251_in_private_use(text: str) -> str:
    """Текст шрифтом без таблицы символов: буквы попадают в область частного использования (U+F0C0 и т. п.)."""
    return "".join(chr(0xF000 + b) if b >= 0x80 else chr(b) for b in text.encode("cp1251"))


def test_form_with_blank_lines_is_not_a_broken_text_layer():
    """Бланк из приложения правил: строки «____» для заполнения — не «кракозябры»."""
    text = "\n".join(f"{SENTENCE}\n{BLANKS}\n{BLANKS}" for _ in range(5))
    assert not ntd_index.text_layer_is_bad(text)


def test_formula_symbols_are_not_a_broken_text_layer():
    """Формулы шрифтом Symbol: скобки и знаки по одному в области частного использования (\\uf0e6, \\uf0d7…)."""
    pieces = "\n".join(chr(c) for c in (0xF0E6, 0xF0F6, 0xF0E7, 0xF0F7, 0xF0E8, 0xF0F8, 0xF0D7, 0xF02D) * 4)
    text = f"{SENTENCE}\nlog\nz\nL\n{pieces}\n(А.7)\n{SENTENCE}"
    assert not ntd_index.text_layer_is_bad(text)


def test_mojibake_is_still_a_broken_text_layer():
    text = (SENTENCE * 3).encode("cp1251").decode("latin-1")         # «Àêò ïðè¸ìêè…»
    assert ntd_index.text_layer_is_bad(text)


def test_words_in_private_use_font_are_still_a_broken_text_layer():
    assert ntd_index.text_layer_is_bad(_cp1251_in_private_use(SENTENCE * 3))


def test_blank_lines_alone_do_not_make_a_page_broken():
    """Страница почти из одних линеек: букв мало — решать нечего, страница остаётся текстовой."""
    assert not ntd_index.text_layer_is_bad("Подпись " + BLANKS * 10)


@pytest.mark.skipif(not (TESSDATA / "rus.traineddata").exists(), reason="нет файлов языков OCR")
def test_form_page_keeps_its_exact_text(tmp_path):
    """Бланк с линейками индексируется своим текстом, без OCR (раньше считался «битым слоем»)."""
    path = tmp_path / "бланк.pdf"
    d = pymupdf.open()
    page = d.new_page(width=m.A4.width, height=m.A4.height)
    html = "".join(f"<p>{SENTENCE}</p><p>{BLANKS}</p><p>{BLANKS}</p>" for _ in range(6))
    page.insert_htmlbox(m.BODY, html, css=m.CSS)
    d.save(path)
    opts = ntd_index.ExtractOptions(ocr=True, langs="rus+eng", tessdata=str(TESSDATA))
    res = ntd_index.extract_pdf(path, opts)
    assert res["page_stats"][0]["ocr"] == ""
    assert res["chunks"] and all(c["kind"] == "text" for c in res["chunks"])
    assert BLANKS in "\n".join(c["text"] for c in res["chunks"])
