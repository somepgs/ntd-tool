# -*- coding: utf-8 -*-
"""Разбор запросов, подсветка и поиск обозначений документов (без индекса — быстрые тесты)."""
import pytest
from make_test_docs import REFS_TEXT

from ntd_common import (designation_base, find_designations, highlight_ranges, make_snippet,
                        normalize_designation, norm_token, parse_query)


def test_word_forms_share_one_stem():
    assert norm_token("склада") == norm_token("складов") == norm_token("склад")
    assert norm_token("Ёлка") == norm_token("елка")


def test_words_are_combined_with_and():
    q = parse_query("склад резервуар")
    assert q.fts.count(" AND ") == 1 and not q.errors


def test_quoted_phrase_is_one_term():
    q = parse_query('"противопожарные расстояния"')
    assert " AND " not in q.fts and q.fts.count('"') == 2


def test_or_and_negation():
    assert " OR " in parse_query("ангар ИЛИ склад").fts
    assert " NOT " in parse_query("склад -ангар").fts


def test_only_negation_is_an_error():
    assert parse_query("-ангар").errors


def test_prefix():
    q = parse_query("противопож*")
    assert q.fts.endswith("*") and q.prefixes


def test_document_and_clause_filters():
    q = parse_query('док:"переносы" п:4.2.3. молниезащита')
    assert q.doc_filter == "переносы"
    assert q.clause == "4.2.3"
    assert q.fts


def test_regex_query():
    q = parse_query(r"re: не менее \d+ м")
    assert q.regex is not None and q.regex.search("принимается НЕ МЕНЕЕ 50 м")


def test_bad_regex_is_reported():
    assert parse_query("re: (").errors


def test_highlight_finds_all_word_forms():
    text = "Склады размещают так, чтобы до склада был проезд."
    rng = highlight_ranges(text, parse_query("складом"))
    assert [text[a:b] for a, b in rng] == ["Склады", "склада"]


def test_snippet_does_not_cut_words():
    text = ("слово " * 200) + "резервуар " + ("слово " * 200)
    a, b = make_snippet(text, highlight_ranges(text, parse_query("резервуар")), 120)
    assert "резервуар" in text[a:b]
    assert text[a - 1:a] in ("", " ") and text[b:b + 1] in ("", " ")


def test_designations_and_their_kinds():
    found = {d: kind for d, kind, *_ in find_designations(REFS_TEXT)}
    assert found["СНиП 2.07.01-89*"] == "СНиП"
    assert found["СП 4.13130.2013"] == "СП (РФ?)"
    assert found["ГОСТ Р 50571.5.54-2013"] == "ГОСТ Р"
    assert found["СТ РК ГОСТ Р 12.4.026-2002"] == "НТД РК"
    assert found["ТР ТС 004/2011"] == "ТР ТС/ЕАЭС"
    assert found["ПУЭ"] == "ПУЭ"
    assert any(k == "Закон РК" and "№ 188-V" in d for d, k in found.items())
    assert any(k == "Приказ" and d.startswith("Приказ") and d.endswith("№ 55") for d, k in found.items())


def test_designation_split_across_lines():
    found = [d for d, *_ in find_designations("в развитие СП РК\n2.02-101-2014 и ГОСТ\n12.1.004-91")]
    assert found == ["СП РК 2.02-101-2014", "ГОСТ 12.1.004-91"]


@pytest.mark.parametrize("raw, expected", [
    ("СПРК 2.02-101-2014", "СП РК 2.02-101-2014"),          # пробел потерян при распознавании
    ("ГОСТР 50571.5.54-2013", "ГОСТ Р 50571.5.54-2013"),
    ("СП РК 2.02–101–2014", "СП РК 2.02-101-2014"),          # длинные тире
    ("Законом Республики Казахстан", "Закон Республики Казахстан"),
    ("приказом Министра", "Приказ Министра"),
    ("Приказ от 1.02.2022 г. №55", "Приказ от 1.02.2022 г. № 55"),
])
def test_normalize_designation(raw, expected):
    assert normalize_designation(raw) == expected


def test_designation_base_drops_year():
    assert designation_base("СП РК 2.02-101-2014") == "СП РК 2.02-101"
