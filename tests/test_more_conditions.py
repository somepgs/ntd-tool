# -*- coding: utf-8 -*-
"""
«Ещё условия» (спецификация 02, часть 02.0): точная фраза, любое из слов, без слов, слова по началу — полями
окна, без знаков. Поле даёт то же, что запрос знаками (кавычки, ИЛИ, -слово, слово*); условия полей и строки
поиска складываются. Над результатами — строка «Искал:» обычными словами.
"""
from __future__ import annotations

import pytest
from test_web import app, jcall  # noqa: F401 — фикстура окна

from ntd_common import compose_query, parse_query, searched_text
from ntd_search import SearchRequest, search


def ids(st, db, **kw) -> list:
    return [h["id"] for h in search(db, st, SearchRequest(answer="best", limit=200, **kw), reg={}).hits]


@pytest.mark.parametrize("fields, signs", [
    ({"text": "склад", "phrase": "противопожарные расстояния"}, 'склад "противопожарные расстояния"'),
    ({"text": "резервуар", "any_words": "склад хранилище"}, "резервуар склад ИЛИ хранилище"),
    ({"text": "молниезащита", "exclude": "здание"}, "молниезащита -здание"),
    ({"text": "молниезащит заземлени", "prefix": True}, "молниезащит* заземлени*"),
    ({"phrase": "противопожарные расстояния"}, '"противопожарные расстояния"'),
])
def test_field_gives_the_same_as_signs(st, db, fields, signs):
    text = fields.pop("text", "")
    got = ids(st, db, text=text, **fields)
    assert got == ids(st, db, text=signs)
    assert got, signs                                   # на тестовой библиотеке что-то находится


def test_fields_and_search_line_add_up(st, db):
    allw = set(ids(st, db, text="склад резервуар", all_words=True))
    narrowed = set(ids(st, db, text="склад резервуар", exclude="молнии"))
    assert narrowed and narrowed < allw                 # строгий поиск, и без пунктов со словом «молнии»
    res = search(db, st, SearchRequest(text="склад резервуар", exclude="молнии"), reg={})
    assert all("молни" not in h["text"].lower() for h in res.hits)


def test_compose_query_takes_only_words_from_fields():
    assert compose_query("склад", phrase='"категория" помещения"', any_words="а-б, в;г", exclude="-жилой здание") == \
        'склад "категория помещения" а-б ИЛИ в ИЛИ г -жилой -здание'
    assert compose_query("склад п:4.2 -жилой", prefix=True) == "склад* п:4.2 -жилой"
    assert compose_query("склад", any_words="хранилище") == "склад хранилище"    # одно слово — просто слово
    assert compose_query("", "", "", "", False) == ""


def test_searched_line_describes_the_query_in_words():
    q = parse_query('склад "категория помещения" резервуар ИЛИ хранилище -жилой молниезащит*')
    assert searched_text(q) == ("Искал: все слова: склад; точная фраза: «категория помещения»; любое из слов: "
                                "резервуар, хранилище; слова, которые начинаются на: молниезащит…; без слов: жилой.")
    assert searched_text(parse_query("склад резервуар")) == ""     # обычные слова — строка не нужна


def test_unpaired_quote_is_explained_with_the_field():
    q = parse_query('"категория помещения')
    assert q.errors and "кавычк" in q.errors[0] and "«Точная фраза»" in q.errors[0]


def test_window_accepts_fields(app):  # noqa: F811
    code, r = jcall(app, "POST", "/api/search", {"q": "молниезащита", "exclude": "здание", "answer": "best"})
    assert code == 200 and r["hits"]
    assert r["searched"] == "Искал: все слова: молниезащита; без слов: здание."
    code, sig = jcall(app, "POST", "/api/search", {"q": "молниезащита -здание", "answer": "best"})
    assert [h["id"] for h in r["hits"]] == [h["id"] for h in sig["hits"]]
    code, r = jcall(app, "POST", "/api/search", {"q": "", "phrase": "противопожарные расстояния"})
    assert code == 200 and r["hits"] and r["searched"] == "Искал: точная фраза: «противопожарные расстояния»."
    code, r = jcall(app, "POST", "/api/search", {"q": "", "exclude": "здание"})
    assert r.get("errors") and "исключений" in r["errors"][0]


def test_places_export_shows_fields(app):  # noqa: F811
    code, r = jcall(app, "POST", "/api/places", {"q": "", "phrase": "противопожарные расстояния", "format": "text"})
    assert code == 200
    lines = r["text"].splitlines()
    assert lines[0] == 'Запрос: "противопожарные расстояния"'          # то же знаками — как набрать в терминале
    assert lines[1] == "Искал: точная фраза: «противопожарные расстояния»."


def test_terminal_prints_searched_line(st, db, capsys):
    from types import SimpleNamespace

    from ntd_search import do_search
    args = SimpleNamespace(regex=None, doc=None, clause=None, kind=None, limit=5, answer="best", no_html=True,
                           no_images=True, no_open=True, excel=False)
    do_search(db, st, "молниезащита -здание", args, reg={})
    assert "Искал: все слова: молниезащита; без слов: здание." in capsys.readouterr().out
