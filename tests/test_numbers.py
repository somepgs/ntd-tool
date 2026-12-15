# -*- coding: utf-8 -*-
"""
Числа и единицы (спецификация 02, часть 02.8): величины из текста («не менее 50 м», «до 0,6 МПа», «15 %») хранятся
в индексе с условием, значением и единицей; фильтр «Число: от … до … [единица]» вместе со словами находит пункт
с величиной в этих пределах и подсвечивает её. Величина в другой единице той же величины пересчитывается.
"""
from __future__ import annotations

import re
from pathlib import Path

import pytest
from conftest import run_tool
from test_web import jcall, start_server, stop_server

from ntd_measures import NUMBER_NOTE, UNIT_CHOICES, find_measures, number_filter, number_text
from ntd_search import LIST, SearchRequest, places_text, query_line, search

ROOT = Path(__file__).resolve().parent.parent


def ms(text):
    return [(m.value, m.unit, m.cond, text[m.start:m.end]) for m in find_measures(text)]


def test_measures_in_text():
    assert ms("принимаются не менее 50 м, до дорог — не менее 1,5 м от бровки") == [
        (50, "м", "≥", "не менее 50 м"), (1.5, "м", "≥", "не менее 1,5 м")]
    assert ms("давлением до 0,6 МПа (6 кгс/см2)") == [(0.6, "МПа", "≤", "до 0,6 МПа"), (6, "кгс/см²", "=", "6 кгс/см2")]
    assert ms("на глубине от 10 до 20 м") == [(10, "м", "от–до", "от 10 до 20 м"), (20, "м", "от–до", "от 10 до 20 м")]
    assert ms("толщиной 8-10 мм") == [(8, "мм", "от–до", "8-10 мм"), (10, "мм", "от–до", "8-10 мм")]
    assert ms("люк не менее 0,6 х 0,8 м") == [(0.6, "м", "≥", "не менее 0,6 х 0,8 м"), (0.8, "м", "≥", "не менее 0,6 х 0,8 м")]
    assert ms("хранение более 2 400 тонн") == [(2400, "т", ">", "более 2 400 тонн")]
    assert ms("15 % от объёма; не более 135оС") == [(15, "%", "=", "15 %"), (135, "°С", "≤", "не более 135оС")]
    assert ms("запас 0,5 м3 и 2 м³, площадь 50 м2") == [(0.5, "м³", "=", "0,5 м3"), (2, "м³", "=", "2 м³"),
                                                         (50, "м²", "=", "50 м2")]
    assert ms("до 1000 В; в течение 2 ч после; 30 мА") == [(1000, "В", "≤", "до 1000 В"), (2, "ч", "=", "2 ч"),
                                                         (30, "мА", "=", "30 мА")]
    # знак: температура ниже нуля, отметка ниже нуля; дефис между числами — по-прежнему «от–до»
    assert ms("температура от -40 до +50 °С") == [(-40, "°С", "от–до", "от -40 до +50 °С"),
                                                   (50, "°С", "от–до", "от -40 до +50 °С")]
    assert ms("не ниже минус 30 °С, отметка −3,600 м") == [(-30, "°С", "≥", "не ниже минус 30 °С"),
                                                             (-3.6, "м", "=", "−3,600 м")]
    assert ms("расстояние 2-5 м") == [(2, "м", "от–до", "2-5 м"), (5, "м", "от–до", "2-5 м")]


def test_not_measures():
    for text in ("Статья 1 с изменениями", "классы 1.1В и 1.2В", "Законом РК от 29.06.2021 № 58-VII",
                 "ГОСТ 12.1.004-91 и СП РК 2.02-101-2014", "п. 3 ч. 2 статьи 5", "4.2.3 Противопожарные",
                 "не более 10 Ом·м", "и т. д. 5 т. е.", "не должна превышать 40 С. Слив"):
        assert ms(text) == [], text


def test_index_keeps_measures(db):
    rows = db.execute("SELECT m.value, m.unit, m.qty, m.base, m.cond, c.text, m.start, m.stop FROM measures m "
                      "JOIN chunks c ON c.id = m.chunk_id WHERE c.clause = '4.2.3' AND c.kind = 'text'").fetchall()
    found = {(r["value"], r["unit"], r["cond"], r["text"][r["start"]:r["stop"]]) for r in rows}
    assert (50, "м", "≥", "не менее 50 м") in found and (1.5, "м", "≥", "не менее 1,5 м") in found
    assert {r["qty"] for r in rows} == {"длина"}


def _hits(st, db, **kw):
    res = search(db, st, SearchRequest(answer="best", **kw), reg={})
    assert not res.errors, res.errors
    return res


def test_number_filter_with_words_finds_value_in_range(st, db):
    """Готово, когда (02.8): «резервуар» + «от 40 до 60 м» → пункт с «не менее 50 м», подсвечено; пункты, где числа
    только вне пределов, не находятся."""
    res = _hits(st, db, text="резервуар", num_from=45, num_to=60, unit="м")
    assert res.hits
    for h in res.hits:
        vals = [m.base for m in find_measures(h["text"]) if m.qty == "длина"]
        assert any(45 <= v <= 60 for v in vals), h["text"]
    h = next(h for h in res.hits if "не менее 50 м" in h["text"])
    lit = [h["text"][a:b] for a, b in h["ranges"]]
    assert "не менее 50 м" in lit and any(x.lower().startswith("резервуар") for x in lit)
    plain = _hits(st, db, text="резервуар")
    assert any("не менее 40 м" in x["text"] and "50 м" not in x["text"] for x in plain.hits)   # 40 м — вне 45–60
    assert not any("не менее 40 м" in x["text"] and "50 м" not in x["text"] for x in res.hits)
    assert res.searched == "Искал: все слова: резервуар; число: от 45 до 60 м."
    assert "(авто)" in res.note and "Сверяйте с оригиналом" in res.note


def test_number_filter_converts_units_and_works_without_words(st, db):
    mm = _hits(st, db, text="резервуар", num_from=45000, num_to=60000, unit="мм")
    m = _hits(st, db, text="резервуар", num_from=45, num_to=60, unit="м")
    assert {h["id"] for h in mm.hits} == {h["id"] for h in m.hits}
    only = _hits(st, db, num_from=1, num_to=2, unit="м")              # без слов — все пункты с 1–2 м
    texts = " ".join(h["text"] for h in only.hits)
    assert "1,5 м" in texts and "1,8 метра" in texts
    assert _hits(st, db, text="резервуар", num_to=1, unit="кВ").hits == []


def test_places_export_names_number_and_note(st, db):
    """«Копировать список» и другие выгрузки: в «Запрос:» и «Искал:» — число, и пояснение, что величины — авто."""
    req = SearchRequest(text="резервуар", num_from="45", num_to="60", unit="м", answer=LIST)
    res = search(db, st, req, reg={})
    assert query_line(req) == "резервуар  [число: от 45 до 60 м]"
    txt = places_text(res, query_line(req))
    assert "Запрос: резервуар  [число: от 45 до 60 м]" in txt and "число: от 45 до 60 м" in txt and NUMBER_NOTE in txt
    assert query_line(SearchRequest(num_from="1", unit="м")) == "число: от 1 м"
    assert NUMBER_NOTE not in places_text(search(db, st, SearchRequest(text="резервуар", answer=LIST), reg={}),
                                          "резервуар")


def test_number_filter_negative_and_bounds():
    """Одна граница и отрицательные числа: «до −30 °С» — величины не выше −30 °С; −40 подходит, −20 — нет."""
    f = number_filter(None, "-30", "°С")
    assert f.shown() == "до -30 °С"
    got = [m.value for m in find_measures("от −40 до −20 °С") if f.matches(m)]
    assert got == [-40]
    assert number_filter("", "", "м") is None
    assert number_filter("2 400", None, "т").lo == 2400


def test_number_filter_errors(st, db):
    res = search(db, st, SearchRequest(text="резервуар", num_from=60, num_to=40, unit="м"), reg={})
    assert res.errors and "больше" in res.errors[0]
    res = search(db, st, SearchRequest(text="резервуар", num_from=1, unit="попугай"), reg={})
    assert res.errors and "попугай" in res.errors[0]


def test_window_number_fields(ws):
    app = start_server(ws["cfg"])
    try:
        code, r = jcall(app, "POST", "/api/search", {"q": "резервуар", "answer": "best", "num_from": "45",
                                                     "num_to": "60", "unit": "м"})
        assert code == 200 and r["hits"] and "число: от 45 до 60 м" in r["searched"]
        code, r = jcall(app, "POST", "/api/search", {"q": "", "answer": "best", "num_from": "1,5", "unit": "м"})
        assert code == 200 and r["hits"]
        code, r = jcall(app, "POST", "/api/search", {"q": "резервуар", "num_from": "сорок", "unit": "м"})
        assert code == 200 and not r["hits"] and "число" in " ".join(r["errors"]).lower()
    finally:
        stop_server(app)


def test_terminal_number_filter(ws):
    rc, out = run_tool("ntd_search.py", "--config", ws["cfg"], "--no-html", "--answer", "best",
                       "--num-from", "45", "--num-to", "60", "--unit", "м", "резервуар")
    assert rc == 0, out
    assert "число: от 45 до 60 м" in out and "не менее 50 м" in out


def test_terminal_help_lists_units():
    """«%» среди единиц не ломает справку терминала (Python 3.14 проверяет её при запуске)."""
    rc, out = run_tool("ntd_search.py", "--help")
    assert rc == 0, out
    assert "--num-from" in out and "кгс/см²" in out and "%," in out


def test_window_unit_list_matches_program():
    js = (ROOT / "web" / "js" / "search-form.js").read_text(encoding="utf-8")
    m = re.search(r"const UNITS = \[([^\]]*)\]", js)
    assert m and re.findall(r'"([^"]+)"', m.group(1)) == UNIT_CHOICES
    assert number_text(40, 60, "м") == "число: от 40 до 60 м" and number_text(0.5, None, "МПа") == "число: от 0,5 МПа"
