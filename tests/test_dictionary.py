# -*- coding: utf-8 -*-
"""
Словарь поиска (спецификация 11, часть 11.3): «то же» ищется всегда, как само слово запроса; найденное только
по «частному случаю» или «связано» стоит ниже (ярус 3) с пометкой «проверить применимость»; «Без синонимов»
выключает словарь; файл словаря создаётся из шаблона один раз, правка действует со следующего поиска.
"""
from __future__ import annotations

import csv
import dataclasses
import os

import pytest
from conftest import ROOT, run_tool, write_config
from test_web import app, jcall  # noqa: F401 — фикстура окна

import ntd_query as nq
from ntd_common import load_settings, parse_query, stem_text
from ntd_search import SearchRequest, related_text, search

DOC = "\n".join([
    "ТЕСТ 9.99-998-2026 Склады (вымышленный текст, не норматив)",
    "1 Общие положения",
    "1.1 Хранение горюче-смазочных материалов допускается в закрытых помещениях.",
    "1.2 Территория нефтебазы ограждается сетчатым забором высотой не менее 2 м.",
    "1.3 Склады нефти и нефтепродуктов размещаются с подветренной стороны.",
    "1.4 Резервуарные парки оборудуются земляным обвалованием.",
    "1.5 Складские помещения для нефтепродуктов проветриваются.",
    "1.6 Склад ГСМ обеспечивается первичными средствами пожаротушения.",
    "1.7 Кладовая инструмента запирается на замок.",
])


@pytest.fixture(scope="module")
def dws(tmp_path_factory):
    """Маленькая библиотека из одного текстового документа — проиндексирована."""
    lib = tmp_path_factory.mktemp("dlib")
    (lib / "ТЕСТ склады.txt").write_text(DOC, encoding="utf-8")
    work = tmp_path_factory.mktemp("dwork")
    cfg = write_config(work / "config.ini", lib, work, ocr=False)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    return {"cfg": cfg, "work": work, "out": out}


@pytest.fixture
def dst(dws):
    return load_settings(dws["cfg"])


@pytest.fixture
def ddb(dst):
    from ntd_common import connect_db
    con = connect_db(dst)
    yield con
    con.close()


def find(st, db, text, **kw):
    return search(db, st, SearchRequest(text=text, **kw), reg={})


def clauses(res, tier=None):
    return [h["clause"] for h in res.hits if tier is None or h["tier"] == tier]


# --- шаблон и словарь в памяти --------------------------------------------------------------------------------
def test_template_rows_are_valid_and_marked_for_checking():
    d = nq.read_template()
    assert d.errors == [] and len(d.links) >= 10 and d.service
    with open(nq.template_path(), encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f, delimiter=";"))
    assert rows[0] == nq.WORD_HEADERS
    words = [r for r in rows[1:] if r[1] in nq.RELATIONS]
    assert words and all("предложено Claude, проверить" in r[3] for r in words)   # связь предложена — проверить
    assert {r[1] for r in rows[1:]} <= set(nq.RELATIONS) | set(nq.SERVICE)


def test_same_groups_and_related_variants():
    d = nq.Dictionary([nq.Link("ГСМ", nq.SAME, "горюче-смазочные материалы"),
                       nq.Link("горюче-смазочные материалы", nq.SAME, "топливо и масла"),
                       nq.Link("нефтебаза", nq.PART, "склад нефти и нефтепродуктов", "п. 6.2"),
                       nq.Link("склад нефтепродуктов", nq.SAME, "склад нефти и нефтепродуктов")])
    same = d.variants(nq.phrase_key("гсм"))                 # окончания и регистр не важны
    assert [(v.text, v.kind) for v in same] == [("горюче-смазочные материалы", nq.SAME),
                                                ("топливо и масла", nq.SAME)]
    v = d.variants(nq.phrase_key("складов нефтепродуктов"))
    assert ("нефтебаза", nq.PART, "склад нефти и нефтепродуктов", "п. 6.2") in \
        [(x.text, x.kind, x.of, x.basis) for x in v]
    back = d.variants(nq.phrase_key("нефтебазы"))                       # запрос о частном находит общее
    assert ("склад нефти и нефтепродуктов", nq.PART) in [(x.text, x.kind) for x in back]
    assert d.variants(nq.phrase_key("резервуар")) == []


def test_plan_takes_the_longest_phrase_and_builds_the_strict_expression():
    d = nq.Dictionary([nq.Link("склад", nq.SAME, "складской"),
                       nq.Link("склад нефтепродуктов", nq.SAME, "нефтесклад"),
                       nq.Link("ГСМ", nq.SAME, "горюче-смазочные материалы")])
    p = nq.plan_query(parse_query("склад нефтепродуктов ГСМ").terms, d)
    assert [(s.start, s.end, s.text) for s in p.spans] == [(0, 2, "склад нефтепродуктов")]
    assert p.fts() == ('((("склад" OR "складск") AND "нефтепродукт") OR "нефтесклад") AND '
                       '("гсм" OR ("горюч смазочн" AND "материал"))')
    assert nq.plan_query(parse_query("склад нефтепродуктов").terms, None).empty


def test_match_tells_text_heading_and_related():
    d = nq.Dictionary([nq.Link("ГСМ", nq.SAME, "горюче-смазочные материалы"),
                       nq.Link("нефтебаза", nq.PART, "склад")])
    p = nq.plan_query(parse_query("склад ГСМ").terms, d)

    def st_(text, ctx=""):
        return nq.match(p, stem_text(text), stem_text(ctx))
    assert st_("склад горюче-смазочных материалов")[0] == [nq.TEXT, nq.TEXT]
    status, heads, _rel = st_("хранение горюче-смазочных материалов", "Глава 2. Склады")
    assert status == [nq.HEAD, nq.TEXT] and heads[0] == "склад"
    status, _h, rel = st_("территория нефтебазы для ГСМ")
    assert status == [nq.REL, nq.TEXT] and [(w, v.text) for w, v in rel] == [("склад", "нефтебаза")]
    assert st_("резервуар")[0] == [None, None]


# --- поиск ----------------------------------------------------------------------------------------------------
def test_abbreviation_finds_the_full_name_and_back(dst, ddb):
    res = find(dst, ddb, "ГСМ")
    assert {"1.1", "1.6"} <= set(clauses(res, 1))                         # «горюче-смазочных материалов» — ярус 1
    assert res.expansions and res.expansions[0]["text"] == "горюче-смазочные материалы"
    h = next(h for h in res.hits if h["clause"] == "1.1")
    assert any(h["text"][a:b].lower().startswith("горюче") for a, b in h["ranges"])   # подсвечено
    assert set(clauses(find(dst, ddb, "горюче-смазочные материалы"), 1)) >= {"1.1", "1.6"}
    off = find(dst, ddb, "ГСМ", synonyms=False)
    assert clauses(off) == ["1.6"] and not off.expansions                 # «Без синонимов» — как раньше


def test_related_words_are_a_tier_below_with_a_mark(dst, ddb):
    res = find(dst, ddb, "склад нефтепродуктов")
    assert {"1.3", "1.5"} <= set(clauses(res, 1))                         # «складские» — то же, что «склад»
    rel = {h["clause"]: h for h in res.hits if h["tier"] == 3}
    assert {"1.2", "1.4"} <= set(rel)                                     # нефтебаза, резервуарный парк
    tiers = [h["tier"] for h in res.hits]
    assert tiers == sorted(tiers)
    x = rel["1.2"]["related"][0]
    assert x["text"] == "нефтебаза" and x["kind"] == nq.PART and "п. 6.2" in x["basis"]
    assert "проверить применимость" in related_text(rel["1.2"])
    h = rel["1.4"]
    assert any(h["text"][a:b].lower().startswith("резервуарн") for a, b in h["ranges"])
    off = find(dst, ddb, "склад нефтепродуктов", synonyms=False)
    assert not [h for h in off.hits if h["tier"] == 3] and "1.5" not in clauses(off, 1)


def test_strict_search_uses_same_words_but_not_related(dst, ddb):
    res = find(dst, ddb, "склад нефтепродуктов", all_words=True)
    assert {"1.3", "1.5"} <= set(clauses(res)) and all(h["tier"] == 1 for h in res.hits)


# --- файл словаря ---------------------------------------------------------------------------------------------
def test_indexing_creates_the_dictionary_once(dws, dst):
    path = nq.dictionary_path(dst)
    assert path.exists() and "Создан словарь поиска" in dws["out"]
    import openpyxl
    wb = openpyxl.load_workbook(path)
    assert wb.sheetnames == [nq.SHEET_WORDS, nq.SHEET_SERVICE, nq.SHEET_HELP]
    assert [c.value for c in wb[nq.SHEET_WORDS][1]] == nq.WORD_HEADERS
    wb.close()
    before = path.read_bytes()
    assert nq.ensure_dictionary(dst) == "" and path.read_bytes() == before       # свой словарь не затирается


def test_edit_applies_on_the_next_search(dst, ddb, tmp_path):
    st2 = dataclasses.replace(dst, registry=tmp_path / "реестр_НТД.xlsx")
    assert "создан словарь поиска" in nq.ensure_dictionary(st2)
    assert clauses(find(st2, ddb, "кладовая")) == ["1.7"]
    import openpyxl
    path = nq.dictionary_path(st2)
    wb = openpyxl.load_workbook(path)
    ws = wb[nq.SHEET_WORDS]
    ws.append(["кладовая", "то же", "складские помещения", "проба", "да"])
    ws.append(["кладовая", "то же", "нефтебаза", "выключено", "нет"])
    ws.append(["кладовая", "похоже", "склад", "", "да"])
    wb.save(path)
    os.utime(path, ns=(path.stat().st_atime_ns, path.stat().st_mtime_ns + 10_000_000))
    res = find(st2, ddb, "кладовая")
    assert set(clauses(res, 1)) == {"1.5", "1.7"}                       # «нет» в «Включено» — не ищется
    assert "связь «похоже» не понята" in res.note


def test_unreadable_dictionary_falls_back_with_a_note(dst, ddb, tmp_path):
    st2 = dataclasses.replace(dst, registry=tmp_path / "реестр_НТД.xlsx")
    nq.dictionary_path(st2).write_bytes(b"not a workbook")
    res = find(st2, ddb, "ГСМ")
    assert "1.1" in clauses(res, 1) and "не прочитан" in res.note        # шаблон, поиск работает


# --- окно, терминал, эталон -----------------------------------------------------------------------------------
def test_window_returns_expansions_and_switch(app):  # noqa: F811
    code, r = jcall(app, "POST", "/api/search", {"q": "горюче-смазочные материалы"})
    assert code == 200 and r["expansions"] and r["expansions"][0]["text"] == "ГСМ"
    assert any("ГСМ" in h["full"] for h in r["hits"] if h["tier"] == 1)
    assert all("related" in h for h in r["hits"])
    code, r = jcall(app, "POST", "/api/search", {"q": "горюче-смазочные материалы", "synonyms": False})
    assert code == 200 and r["expansions"] == [] and not any(h["tier"] == 1 for h in r["hits"])


def test_dictionary_opens_from_the_window(app, tmp_path, monkeypatch):  # noqa: F811
    import ntd_window.api_settings as api_settings
    opened = []
    monkeypatch.setattr(api_settings, "open_with_system", opened.append)
    app.st.registry = tmp_path / "реестр_НТД.xlsx"
    assert jcall(app, "POST", "/api/open", {"what": "dictionary"}, token=False)[0] == 403
    assert jcall(app, "POST", "/api/open", {"what": "dictionary"})[0] == 200
    assert opened == [tmp_path / nq.DICT_NAME] and opened[0].exists()           # нет — создан из шаблона


def test_terminal_shows_what_the_dictionary_added(dws):
    rc, out = run_tool("ntd_search.py", "--config", dws["cfg"], "--no-html", "склад", "нефтепродуктов")
    assert rc == 0, out
    assert "Также искал по словарю поиска: «склад» — то же: складской" in out
    assert "по связанному слову" in out and "проверить применимость" in out
    rc, out = run_tool("ntd_search.py", "--config", dws["cfg"], "--no-html", "--no-synonyms", "склад",
                       "нефтепродуктов")
    assert rc == 0 and "Также искал" not in out and "по связанному слову" not in out


def test_etalon_can_measure_without_synonyms(st, db, tmp_path):
    import ntd_eval
    from etalon_synthetic import write_etalon
    p = write_etalon(tmp_path / "e.xlsx")
    est = dataclasses.replace(st, results_dir=tmp_path / "results")
    on = ntd_eval.evaluate(est, p, con=db, write=False)
    off = ntd_eval.evaluate(est, p, con=db, write=False, synonyms=False)
    assert on["metrics"]["Всего"]["recall"] >= off["metrics"]["Всего"]["recall"]
    rc, out = run_tool("ntd_eval.py", "--help")
    assert rc == 0 and "--no-synonyms" in out


def test_template_is_shipped_next_to_the_program():
    assert (ROOT / nq.TEMPLATE).exists() and nq.template_path() == ROOT / nq.TEMPLATE
