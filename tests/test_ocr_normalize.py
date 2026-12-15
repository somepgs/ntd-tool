# -*- coding: utf-8 -*-
"""
Буквы-двойники (спецификация 02, часть 02.1): OCR и неудачные PDF ставят в русские слова латинские буквы того же
вида («склaд» с латинской «a», «CT PK» вместо «СТ РК»), а в номера законов — кириллицу вместо римских цифр
(«188-У» вместо «188-V»). Для индекса и поиска обозначений текст исправляется буква в букву; показывается
всегда исходный текст.
"""
from __future__ import annotations

import re
from pathlib import Path

import openpyxl
import pytest
from conftest import run_tool

from ntd_common import (find_designations, highlight_ranges, norm_name_for_match, norm_token, normalize_text,
                        parse_query, stem_text, token_matcher)


@pytest.mark.parametrize("raw, fixed", [
    ("склaд", "склад"),                                   # латинская «a» в русском слове
    ("Pезервуар ГOCT", "Резервуар ГОСТ"),
    ("CT PK ГОСТР 12.4.026-2002", "СТ РК ГОСТР 12.4.026-2002"),   # обозначение целиком латиницей
    ("CH PK 2.04-01-2017, СП PK 2.02-101", "СН РК 2.04-01-2017, СП РК 2.02-101"),
    ("MCH 2.04-01", "MCH 2.04-01"),                       # без «РК» — не обозначение РК, не трогаем
    ("TP TC 004/2011", "ТР ТС 004/2011"),
    ("от 11 апреля 2014 года №188-У «О", "от 11 апреля 2014 года №188-V «О"),
    ("№ 242-ІV ЗРК, № 400-УІ", "№ 242-IV ЗРК, № 400-VI"),
    ("IP54, CO2, ISO 9001, PK-2, класс B25", "IP54, CO2, ISO 9001, PK-2, класс B25"),   # латиница — как есть
])
def test_normalize_text_letter_for_letter(raw, fixed):
    got = normalize_text(raw)
    assert got == fixed
    assert len(got) == len(raw)                           # подсветка ложится на исходный текст


def test_search_and_highlight_see_through_doubles():
    assert norm_token("склaд") == norm_token("склад")
    assert stem_text("CT PK ГОСТР") == stem_text("СТ РК ГОСТР")
    text = "Требования CT PK к склaду."
    ranges = highlight_ranges(text, parse_query("СТ РК склад"))
    assert [text[a:b] for a, b in ranges] == ["CT", "PK", "склaду"]   # исходные буквы, позиции те же
    ok = token_matcher(parse_query("СТ РК склад"))                     # слова на картинке страницы
    assert ok("CT") and ok("PK") and ok("склaду") and not ok("CO2")


def test_designations_from_ocr_text_merge_with_correct_ones():
    ocr = ("СНиП 2.07.01-89*, ГОСТР 50571.5.54-2013, CT PK ГОСТР 12.4.026-2002, Закон Республики Казахстан "
           "от 11 апреля 2014 года №188-У «О гражданской защите»")
    good = ocr.replace("ГОСТР", "ГОСТ Р").replace("CT PK", "СТ РК").replace("№188-У", "№ 188-V")
    found = [d for d, *_ in find_designations(ocr)]
    assert found == [d for d, *_ in find_designations(good)]
    assert "СТ РК ГОСТ Р 12.4.026-2002" in found
    assert any("№ 188-V" in d for d in found)
    assert norm_name_for_match("CH PK 2.04-01-2017") == norm_name_for_match("СН РК 2.04-01-2017")


def test_references_list_merges_scan_with_text(ws):
    """На тестовом скане OCR читает «CT PK ГОСТР 12.4.026-2002» и «№188-У» — в перечне это те же документы."""
    rc, out = run_tool("ntd_refs.py", "--no-open", "--config", ws["cfg"])
    assert rc == 0, out
    xlsx = Path(re.search(r"^Excel: (.+)$", out, re.M).group(1).strip())
    rows = list(openpyxl.load_workbook(xlsx)["Сводка"].iter_rows(min_row=2, values_only=True))
    gost = [r for r in rows if "12.4.026" in str(r[0])]
    assert [r[0] for r in gost] == ["СТ РК ГОСТ Р 12.4.026-2002"]
    assert "ТЕСТ скан 3 стр.pdf" in gost[0][4]
    law = [r for r in rows if "188-" in str(r[0])]
    assert len(law) == 1 and "№ 188-V" in law[0][0] and "ТЕСТ скан 3 стр.pdf" in law[0][4]
