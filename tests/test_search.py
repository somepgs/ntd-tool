# -*- coding: utf-8 -*-
"""Поиск по проиндексированной тестовой библиотеке."""
from conftest import MAIN_PDF

from ntd_common import WORD_RE, norm_token, parse_query
from ntd_search import location, run_search


def search(db, text, limit=100, kind=None):
    q = parse_query(text)
    assert not q.errors, q.errors
    return run_search(db, q, limit, kind)


def test_any_word_form_finds_the_clause(db):
    hits = search(db, "складов подветренной")
    assert any(h["relpath"] == MAIN_PDF and h["clause"] == "4.1" for h in hits)


def test_phrase(db):
    hits = search(db, '"противопожарные расстояния"')
    assert {(h["relpath"], h["clause"]) for h in hits} >= {(MAIN_PDF, "4.2.3"), ("ТЕСТ docx-версия.docx", "4.2.3")}


def test_clause_lookup_includes_subclauses_and_tables(db):
    hits = run_search(db, parse_query("п:4.2 док:Пожарная"), 50)
    assert [h["clause"] for h in hits] == ["4.2", "4.2.3", "4.2.3 / Таблица 1"]


def test_regex_finds_numbers_in_text_and_in_recognized_pictures(db):
    hits = search(db, r"re: не менее \d+ м")
    kinds = {(h["clause"], h["kind"]) for h in hits if h["relpath"] == MAIN_PDF}
    assert ("4.2.3", "text") in kinds and ("5.2", "ocr") in kinds


def test_document_filter(db):
    hits = search(db, 'док:"переносы" молниезащиту')
    assert hits and {h["relpath"] for h in hits} == {"ТЕСТ переносы.pdf"}


def test_kind_filter(db):
    hits = search(db, "сварочный", kind="table")
    assert hits and all(h["kind"] == "table" for h in hits)


def test_negation(db):
    hits = search(db, "резервуары -молнии")
    stem = norm_token("молнии")
    assert hits and not any(norm_token(w) == stem for h in hits for w in WORD_RE.findall(h["text"]))
    assert any("молниезащит" in h["text"] for h in hits)     # другое слово — не исключается


def test_prefix_and_page_location(db):
    hits = search(db, "светоотраж*")
    assert len(hits) == 1
    assert location(hits[0]) == "стр. 17, п. 17.3"
