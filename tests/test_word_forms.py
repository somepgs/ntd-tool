# -*- coding: utf-8 -*-
"""
Формы слова (спецификация 02, часть 02.2): слово запроса ищется и по основе, и по словарной форме (pymorphy3).
«люди» находит «человек», «молниезащита» — «молниезащите», «материалов» — «материала»: у этих форм основы
Snowball разные, поэтому без словаря форм такие пункты не находились.
"""
from __future__ import annotations

import pytest
from conftest import run_tool, write_config
from test_web import jcall, start_server, stop_server

import ntd_common
from ntd_common import connect_db, load_settings, norm_token, word_forms
from ntd_search import SearchRequest, search

DOC = [
    "ТЕСТ ФОРМЫ Правила работы на складе (вымышленный текст, не норматив)",
    "1.1 В помещении склада одновременно находится не более трёх человек.",
    "1.2 Пребывание людей на площадке разгрузки запрещается.",
    "1.3 Требования к молниезащите резервуаров приведены в разделе 6.",
    "1.4 Ограждение выполняется из негорючего материала.",
    "1.5 Источники открытого огня у резервуаров не допускаются.",
    "1.6 Высшая категория опасности присваивается складу по расчёту.",
]


@pytest.fixture(scope="module")
def fws(tmp_path_factory):
    import docx
    lib = tmp_path_factory.mktemp("flib")
    d = docx.Document()
    for line in DOC:
        d.add_paragraph(line)
    d.save(lib / "ТЕСТ ФОРМЫ правила (тест).docx")
    work = tmp_path_factory.mktemp("fwork")
    cfg = write_config(work / "config.ini", lib, work, ocr=False)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    return {"cfg": cfg}


@pytest.fixture
def fst(fws):
    return load_settings(fws["cfg"])


@pytest.fixture
def fdb(fst):
    con = connect_db(fst)
    yield con
    con.close()


def clauses(st, db, text, **kw) -> set:
    res = search(db, st, SearchRequest(text=text, all_words=True, **kw), reg={})
    return {h["clause"] for h in res.hits}


def test_snowball_alone_splits_these_words():
    # поэтому и нужен словарь форм: у разных форм одного слова основы разные
    assert norm_token("люди") != norm_token("человек")
    assert norm_token("молниезащита") != norm_token("молниезащите")
    assert norm_token("материалов") != norm_token("материала")
    assert norm_token("огонь") != norm_token("огня")


@pytest.mark.parametrize("query, clause", [("люди", "1.1"), ("человек", "1.2"), ("молниезащита", "1.3"),
                                           ("материалов", "1.4"), ("огонь", "1.5")])
def test_other_form_of_the_word_is_found(fst, fdb, query, clause):
    assert clause in clauses(fst, fdb, query)


def test_forms_work_without_the_search_dictionary(fst, fdb):
    # «Без синонимов» выключает словарь поиска, но не формы слова: это то же слово
    assert {"1.1", "1.2"} <= clauses(fst, fdb, "люди", synonyms=False)


def test_found_form_is_highlighted_and_not_listed_as_a_synonym(fst, fdb):
    res = search(fdb, fst, SearchRequest(text="люди"), reg={})
    h = next(h for h in res.hits if h["clause"] == "1.1")
    assert "человек" in {h["text"][a:b] for a, b in h["ranges"]}
    assert h["tier"] == 1
    assert res.expansions == []                   # формы слова — не «Также искал по словарю»


def test_words_in_query_need_all_of_them(fst, fdb):
    # обе формы ищутся как одно слово: «люди склада» — пункт 1.1 («склада … человек»)
    assert clauses(fst, fdb, "люди склада") == {"1.1"}


def test_no_far_fetched_forms():
    assert word_forms("") == ()
    assert word_forms("зюзябра") == ()                  # незнакомое слово — форм не придумываем
    assert word_forms("қойма") == ()                    # казахские буквы — без форм
    assert word_forms("склад") == ()                    # у всех форм одна основа — добавлять нечего
    assert "высш" not in {s for s, _f in word_forms("высокий")}    # превосходная степень — другое слово
    assert all(len(s) > 1 for w in ("люди", "огонь", "день") for s, _f in word_forms(w))


def test_superlative_is_not_found_by_the_plain_adjective(fst, fdb):
    assert "1.6" not in clauses(fst, fdb, "высокая категория")


def test_without_the_forms_library_search_still_works(fst, fdb, monkeypatch):
    monkeypatch.setattr(ntd_common, "_morph_failed", True)
    monkeypatch.setattr(ntd_common, "_MORPH", None)
    word_forms.cache_clear()
    try:
        assert word_forms("люди") == ()
        assert clauses(fst, fdb, "люди") == {"1.2"}          # только по основе, как раньше
    finally:
        word_forms.cache_clear()


def test_window_finds_and_marks_the_form(fws):
    app = start_server(fws["cfg"])
    try:
        code, r = jcall(app, "POST", "/api/search", {"q": "люди", "answer": "best"})
        assert code == 200
        h = next(h for h in r["hits"] if h["clause"] == "1.1")
        assert "<mark>человек</mark>" in h["snippet"]
    finally:
        stop_server(app)
