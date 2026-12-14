# -*- coding: utf-8 -*-
"""
Единый поиск (спецификация 10): окно, терминал (с HTML-отчётом) и эталон ищут одной функцией
`ntd_search.search` и получают одинаковый список найденного и одинаковый текст цитаты.
"""
from __future__ import annotations

import html
import re
from pathlib import Path

import pytest
from conftest import run_tool
from test_web import app, jcall  # noqa: F401 — фикстура окна

import ntd_eval
import ntd_search
from ntd_common import read_registry
from ntd_eval import Question
from ntd_search import SearchRequest, search

SECTION = "Пожарная безопасность"
# (запрос окна, те же условия для терминала, для эталона: (режим, раздел))
CASES = [
    ({"q": "противопожарные расстояния"}, ["противопожарные", "расстояния"], ("слова", "")),
    ({"q": "резервуары -нефть"}, ["резервуары", "-нефть"], ("слова", "")),
    ({"q": r"не менее \d+ м", "mode": "re"}, ["-r", r"не менее \d+ м"], ("шаблон", "")),
    ({"q": "резервуаров", "sections": [SECTION]}, ["резервуаров", "-s", SECTION], ("слова", SECTION)),
    # фраза: «Понимать фразу» включён везде одинаково (спецификация 11, 11.1)
    ({"q": "найди все пункты, где упоминается резервуар"}, "найди все пункты, где упоминается резервуар".split(),
     ("слова", "")),
]
LIMIT = 10


def window(app, body):  # noqa: F811
    """«Лучшие совпадения» окна — плоский список, как в терминале и эталоне."""
    code, r = jcall(app, "POST", "/api/search", dict(body, limit=LIMIT, answer="best"))
    assert code == 200 and not r.get("errors"), r
    return r["hits"]


def report_cites(cfg, args) -> list:
    """Тексты цитат из HTML-отчёта терминала («Лучшие совпадения») — по порядку найденного."""
    rc, out = run_tool("ntd_search.py", "--config", cfg, "--no-open", "--no-images", "--answer", "best",
                       "-n", str(LIMIT), *args)
    assert rc == 0, out
    page = Path(re.search(r"^HTML-отчёт: (.+)$", out, re.M).group(1).strip()).read_text(encoding="utf-8")
    return [html.unescape(t) for t in re.findall(r"<textarea id='cite\d+' hidden>(.*?)</textarea>", page, re.S)]


@pytest.mark.parametrize("body, term, ev", CASES, ids=[c[0]["q"] for c in CASES])
def test_window_terminal_and_etalon_find_the_same(app, ws, st, db, body, term, ev):  # noqa: F811
    hits = window(app, body)
    assert hits
    # терминал и HTML-отчёт: те же фрагменты в том же порядке, тот же текст цитаты
    assert report_cites(ws["cfg"], term) == [h["cite"] for h in hits]
    # эталон: тот же список найденного
    mode, section = ev
    q = Question(row=0, no="1", section=section, text=body["q"], mode=mode, answers=[("", "")])
    got = ntd_eval.run_question(db, st, q, LIMIT, reg=read_registry(st))
    assert [h["id"] for h in got["hits"]] == [h["id"] for h in hits]


def test_search_result_carries_data_not_html(st, db):
    res = search(db, st, SearchRequest(text="противопожарные расстояния", limit=LIMIT))
    assert not res.errors and res.hits
    h = res.hits[0]
    assert "<" not in h["cite"] and "<mark" not in h["text"]
    a, b = h["ranges"][0]
    assert h["text"][a:b].lower().startswith("противопожарн")
    assert h["cite"].endswith(f"[Сверить с оригиналом. Статус документа: {h['status']}.]")
    assert h["loc"] in h["cite"]


def test_source_marks_say_check_with_the_original(st, db):
    res = search(db, st, SearchRequest(regex=r"не менее \d+ м", limit=50))
    sources = {(h["kind"], h["ext"]): h["source"] for h in res.hits}
    assert sources[("ocr", ".pdf")] == "распознано с картинки (OCR) — сверить с оригиналом"
    assert sources[("text", ".pdf")] == "текстовый слой PDF"
    assert sources[("text", ".docx")] == "текст DOCX"


def test_missing_sections_follow_one_rule(st, db):
    some = search(db, st, SearchRequest(text="резервуаров", sections=[SECTION, "нефть"], limit=LIMIT))
    only = search(db, st, SearchRequest(text="резервуаров", sections=[SECTION], limit=LIMIT))
    assert [h["id"] for h in some.hits] == [h["id"] for h in only.hits] and some.missing == ["нефть"]
    assert some.note == "Раздела «нефть» нет в индексе, в нём не искали."
    none = search(db, st, SearchRequest(text="резервуаров", sections=["нефть"], limit=LIMIT))
    assert not none.hits and none.missing == ["нефть"] and none.errors
    # эталон: та же развилка, своя подпись
    q = Question(row=0, no="9", section="нефть", text="резервуаров", mode="слова", answers=[("", "")])
    got = ntd_eval.run_question(db, st, q, LIMIT, reg={})
    assert got["hits"] == [] and got["note"] == "раздела нет в индексе: нефть"


def test_every_caller_goes_through_search(app, ws, st, db, monkeypatch):  # noqa: F811
    calls = []
    real = ntd_search.search

    def spy(*a, **kw):
        calls.append(a[2])
        return real(*a, **kw)
    monkeypatch.setattr(ntd_search, "search", spy)
    import ntd_window.api_search as api
    monkeypatch.setattr(api, "search", spy)
    monkeypatch.setattr(ntd_eval, "search", spy)
    window(app, {"q": "резервуары"})
    q = Question(row=0, no="1", section="", text="резервуары", mode="слова", answers=[("", "")])
    ntd_eval.run_question(db, st, q, LIMIT, reg={})
    ntd_search.do_search(db, st, "резервуары", ntd_search.cli_args(["--no-html"]), {})
    assert [c.text for c in calls] == ["резервуары"] * 3


@pytest.mark.parametrize("body", [c[0] for c in CASES], ids=[c[0]["q"] for c in CASES])
def test_all_places_view_is_the_same_set_grouped(app, body):  # noqa: F811
    """«Все места по документам» (11.5) — тот же найденный набор в том же порядке, без обрезки и по документам."""
    best = window(app, body)
    code, r = jcall(app, "POST", "/api/search", dict(body, limit=LIMIT))      # вид по умолчанию — все места
    assert code == 200 and r["answer"] == "list" and r["limit"] == ntd_search.LIST_LIMIT
    hits = r["hits"]
    assert [h["id"] for h in hits[:len(best)]] == [h["id"] for h in best]
    assert sorted(i for g in r["groups"] for i in g["hits"]) == list(range(len(hits)))
    for g in r["groups"]:
        assert {hits[i]["doc_id"] for i in g["hits"]} == {g["doc_id"]}
        grades = [hits[i]["grade"] for i in g["hits"]]
        assert grades == sorted(grades) and sum(g["counts"]) == len(g["hits"])
