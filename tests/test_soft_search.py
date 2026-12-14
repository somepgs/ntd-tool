# -*- coding: utf-8 -*-
"""
Мягкое совпадение (спецификация 11, часть 11.4): сначала пункты, где есть все слова запроса (ярус 1 — ровно
строгий поиск), ниже — где есть не все слова (ярус 3), с перечнем недостающих.
"""
from __future__ import annotations

import dataclasses

import pytest
from test_web import app, jcall  # noqa: F401 — фикстура окна

from ntd_common import load_settings, parse_query
from ntd_search import SearchRequest, search


def find(st, db, text, **kw):
    return search(db, st, SearchRequest(text=text, **kw), reg={})


def test_strict_results_stay_first_and_in_the_same_order(st, db):
    strict = find(st, db, "склад резервуар", all_words=True)
    soft = find(st, db, "склад резервуар")
    assert strict.hits and not strict.soft
    n = len(strict.hits)
    assert [h["id"] for h in soft.hits[:n]] == [h["id"] for h in strict.hits]
    assert all(h["tier"] == 1 and h["missing"] == [] for h in soft.hits[:n])
    assert soft.soft and len(soft.hits) > n                  # ниже — пункты только с одним из слов
    assert all(h["tier"] == 4 and len(h["missing"]) == 1 for h in soft.hits[n:])


def test_full_strict_page_is_not_diluted(st, db):
    strict = find(st, db, "склад резервуар", all_words=True, limit=2)
    soft = find(st, db, "склад резервуар", limit=2)
    assert [h["id"] for h in soft.hits] == [h["id"] for h in strict.hits]


def test_nothing_with_all_words_but_parts_are_found(st, db):
    q = "склад резервуар нефтепродуктов"
    assert find(st, db, q, all_words=True).hits == []          # раньше — пусто
    res = find(dataclasses.replace(st, soft_share=0.5), db, q)   # половина веса — два слова из трёх
    assert res.hits and all(h["tier"] == 4 for h in res.hits)
    assert {tuple(h["missing"]) for h in res.hits} <= {("склад",), ("резервуар",), ("нефтепродуктов",)}
    # где есть «склад» и «нефтепродуктов», подсвечены оба слова
    h = next(h for h in res.hits if h["missing"] == ["резервуар"])
    marked = {h["text"][a:b].lower() for a, b in h["ranges"]}
    assert any(w.startswith("склад") for w in marked) and any(w.startswith("нефтепродукт") for w in marked)


def test_rarer_words_count_more(st, db):
    # «нефтепродуктов» реже «склада»: пункты, где не хватает «склада», стоят выше, чем где не хватает
    # «нефтепродуктов»
    res = find(st, db, "склад резервуар нефтепродуктов")
    order = [tuple(h["missing"]) for h in res.hits]
    assert order.index(("резервуар",)) < order.index(("нефтепродуктов",))


def test_word_missing_from_the_library_is_reported(st, db):
    res = find(st, db, "зюзябра склад")
    assert res.absent == ["зюзябра"]
    assert find(st, db, "зюзябра склад", all_words=True).absent == ["зюзябра"]   # и почему ничего не нашлось
    assert res.hits and all(h["tier"] == 4 and h["missing"] == ["зюзябра"] for h in res.hits)


def test_share_threshold_cuts_weak_matches(st, db):
    full = dataclasses.replace(st, soft_share=1.0)
    assert find(full, db, "склад резервуар нефтепродуктов").hits == []
    half = dataclasses.replace(st, soft_share=0.5)
    res = find(half, db, "склад резервуар нефтепродуктов и в на")   # служебные слова весят мало
    assert res.hits and all("склад" not in h["missing"] or "резервуар" not in h["missing"] for h in res.hits)


@pytest.mark.parametrize("q", ['"склад" резервуар', "склад ИЛИ резервуар", "склад -резервуар",
                               "склад* резервуар"])
def test_old_syntax_stays_strict(st, db, q):
    res = find(st, db, q)
    assert not res.soft and all(h["tier"] == 1 for h in res.hits)


def test_single_word_has_no_tier_of_missing_words(st, db):
    """Одно слово: «не все слова» не бывает; слово только в заголовке над пунктом — ярус 2 (11.2)."""
    res = find(st, db, "склад")
    assert res.hits and all(h["tier"] in (1, 2) for h in res.hits)


def test_hyphenated_word_is_one_concept():
    q = parse_query("горюче-смазочных материалов")
    assert q.plain and q.terms == [("горюче-смазочных", ("горюч", "смазочн")), ("материалов", ("материал",))]


def test_filters_apply_to_the_soft_tier(st, db):
    res = find(st, db, "склад резервуар нефтепродуктов", doc="docx-версия")
    assert res.hits and all("docx" in h["relpath"] for h in res.hits)
    res = find(st, db, "склад резервуар нефтепродуктов", clause="6.1")
    assert res.hits and all(h["clause"].startswith("6.1") for h in res.hits)


def test_setting_has_a_default_and_is_read(ws, tmp_path):
    cfg = tmp_path / "config.ini"
    cfg.write_text(ws["cfg"].read_text(encoding="utf-8").replace("[search]\n", "[search]\nsoft_share = 0,6\n"),
                   encoding="utf-8")
    assert load_settings(cfg).soft_share == pytest.approx(0.6)
    assert load_settings(ws["cfg"]).soft_share == pytest.approx(0.3)


def test_window_shows_tiers_and_missing_words(app):  # noqa: F811
    code, r = jcall(app, "POST", "/api/search", {"q": "склад резервуар нефтепродуктов"})
    assert code == 200 and r["hits"]
    assert r["soft"] is True and r["absent"] == []
    assert all(h["tier"] == 4 and h["missing"] for h in r["hits"])
    code, r = jcall(app, "POST", "/api/search", {"q": "склад резервуар нефтепродуктов", "all_words": True})
    assert code == 200 and r["hits"] == [] and r["soft"] is False


def test_terminal_and_report_show_tiers(ws):
    from conftest import run_tool
    # «Лучшие совпадения» — черты между ярусами (в «Все места по документам» — уровни, test_all_places.py)
    rc, out = run_tool("ntd_search.py", "--config", ws["cfg"], "--no-images", "--answer", "best", "склад", "резервуар",
                       "зюзябра")
    assert rc == 0, out
    assert "Этого слова нет ни в одном документе: зюзябра" in out
    assert "Ниже — пункты, где есть не все слова запроса" in out and "Нет в пункте: зюзябра" in out
    report = out.split("HTML-отчёт:")[1].strip().splitlines()[0]
    page = open(report, encoding="utf-8").read()
    assert "Ниже — пункты, где есть не все слова запроса" in page and "Нет в пункте: зюзябра" in page
    rc, out = run_tool("ntd_search.py", "--config", ws["cfg"], "--no-html", "--answer", "best", "--all-words", "склад",
                       "резервуар", "зюзябра")
    assert rc == 0 and "Найдено: 0" in out and "Нет в пункте" not in out


def test_etalon_can_measure_the_old_strict_search(st, db, tmp_path):
    import ntd_eval
    from etalon_synthetic import write_etalon
    p = write_etalon(tmp_path / "e.xlsx")
    est = dataclasses.replace(st, results_dir=tmp_path / "results")
    soft = ntd_eval.evaluate(est, p, con=db, write=False)
    strict = ntd_eval.evaluate(est, p, con=db, write=False, all_words=True)
    assert strict["mode"] == "по эталону, все слова обязательно" and soft["mode"] == "по эталону"
    # мягкое совпадение не вытесняет найденное строгим поиском (п. 19)
    for a, b in zip(strict["results"], soft["results"]):
        if a["rank"]:
            assert b["rank"] == a["rank"]
