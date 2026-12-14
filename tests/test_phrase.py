# -*- coding: utf-8 -*-
"""
Разбор фразы (спецификация 11, часть 11.1): команды («найди») и указатели ответа («нормы», «точные ссылки»)
не ищутся; слабые слова («требования») ищутся, но не обязательны; «в разделе …», «в <обозначение>», «в ПБХ»,
«п. 1.2» — фильтры; строка со знаками старого синтаксиса не разбирается; «Понял так» — в терминале, окне
и HTML-отчёте; «Понимать фразу» включён по умолчанию, --no-smart и галочка выключают разбор.
"""
from __future__ import annotations

import pytest
from conftest import run_tool, write_config
from test_web import app, jcall  # noqa: F401 — фикстура окна

import ntd_query as nq
from ntd_common import connect_db, load_settings
from ntd_search import SearchRequest, search

SPEC_PHRASE = "Найди нормы и точные ссылки на пункты в этих нормах, где упоминается склад нефтепродуктов"

DOC_A = "\n".join([
    "СН РК 9.99-01-2026 Склады (вымышленный текст, не норматив)",
    "1 Общие положения",
    "1.1 Склад нефтепродуктов размещается с подветренной стороны.",
    "1.2 Требования к ограждению склада: высота ограждения не менее 2 м.",
    "1.3 Ограждение склада выполняется из негорючих материалов.",
    "1.4 Резервуары заземляются.",
])
DOC_B = "\n".join([
    "ТЕСТ ПБХ Электроустановки (вымышленный текст, не норматив)",
    "2 Заземление",
    "2.1 Заземление склада нефтепродуктов выполняется по проекту.",
    "2.2 Резервуары заземляются отдельным проводником.",
])


@pytest.fixture(scope="module")
def pws(tmp_path_factory):
    """Два раздела библиотеки, по документу в каждом — проиндексированы."""
    lib = tmp_path_factory.mktemp("plib")
    (lib / "пожарная").mkdir()
    (lib / "электро").mkdir()
    (lib / "пожарная" / "СН РК 9.99-01-2026 Склады (тест).txt").write_text(DOC_A, encoding="utf-8")
    (lib / "электро" / "ПБХ электроустановки (тест).txt").write_text(DOC_B, encoding="utf-8")
    work = tmp_path_factory.mktemp("pwork")
    cfg = write_config(work / "config.ini", lib, work, ocr=False)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    return {"cfg": cfg}


@pytest.fixture
def pst(pws):
    return load_settings(pws["cfg"])


@pytest.fixture
def pdb(pst):
    con = connect_db(pst)
    yield con
    con.close()


def find(st, db, text, **kw):
    return search(db, st, SearchRequest(text=text, **kw), reg={})


def places(res, tier=None):
    return [h["clause"] for h in res.hits if tier is None or h["tier"] == tier]


SERVICE = nq.read_template().service
DOCS = {"СН РК 9.99-01-2026": 1, "ПБХ": 1}
SECTIONS = [("пожарная", "пожарная"), ("электро", "электро")]


def parse(text, keep=()):
    return nq.parse_phrase(text, SERVICE, docs=lambda s: DOCS.get(s, 0), sections=SECTIONS, keep=keep)


# --- разбор без базы данных -----------------------------------------------------------------------------------
def test_spec_phrase_gives_subject_and_list_answer():
    p = parse(SPEC_PHRASE)
    assert p.parsed and p.subject == p.required == "склад нефтепродуктов"
    assert p.answer == nq.LIST                                            # «нормы», «пункты» — нужен перечень
    assert [w for w, _k in p.removed] == ["Найди", "нормы", "точные ссылки", "пункты", "нормах", "где упоминается"]
    assert nq.understood_text(p.to_dict()) == (
        "Понял так: ищу «склад нефтепродуктов». "
        "Не искал служебные слова: Найди, нормы, точные ссылки, пункты, нормах, где упоминается.")


@pytest.mark.parametrize("text, subject, required, weak, removed, flt", [
    # обычный запрос из слов — как есть
    ("противопожарные расстояния резервуар", "противопожарные расстояния резервуар", None, [], [], {}),
    # без команды «нормы», «ссылки» — предмет, а не указатель
    ("освещенность и нормы освещенности склада", "освещенность и нормы освещенности склада", None, [], [], {}),
    ("нормы освещенности склада", "нормы освещенности склада", None, [], [], {}),
    ("ссылки на отмененные нормативы в проекте", "ссылки на отмененные нормативы в проекте", None, [], [], {}),
    # начинается с «все», «перечень» или двух служебных слов — просьба
    ("все склады ГСМ", "склады ГСМ", None, [], ["все"], {}),
    ("перечень норм по складу ГСМ", "складу ГСМ", None, [], ["перечень", "норм"], {}),
    # «места, где» — указатель (11.5); «места хранения» — предмет
    ("найди все места, где упоминается склад нефтепродуктов", "склад нефтепродуктов", None, [],
     ["найди", "все", "места где", "упоминается"], {}),
    ("найди все места хранения ВМ", "места хранения ВМ", None, [], ["найди", "все"], {}),
    ("нормы и требования к ограждению склада", "требования к ограждению склада", "ограждению склада",
     ["требования"], ["нормы"], {}),
    # слабое слово и связка рядом с ним — не обязательны
    ("есть ли требования к ограждению склада ВВ", "требования к ограждению склада ВВ", "ограждению склада ВВ",
     ["требования"], ["есть ли"], {}),
    # уточнения → фильтры
    ("где говорится о заземлении в разделе электро", "заземлении", None, [], ["где говорится"],
     {"section": "электро"}),
    ("противопожарные расстояния в СН РК 9.99-01-2026 п. 7.4", "противопожарные расстояния", None, [], [],
     {"doc": "СН РК 9.99-01-2026", "clause": "7.4"}),
    ("все требования к заземлению в ПБХ", "требования к заземлению", "заземлению", ["требования"], ["все"],
     {"doc": "ПБХ"}),
    # «на» перед обозначением — ссылки на документ, это предмет; «раздел» без названия раздела — слово
    ("найди ссылки на СН РК 9.99-01-2026", "СН РК 9.99-01-2026", None, [], ["найди", "ссылки"], {}),
    ("раздел мероприятия по обеспечению пожарной безопасности",
     "раздел мероприятия по обеспечению пожарной безопасности", None, [], [], {}),
])
def test_phrases_are_parsed(text, subject, required, weak, removed, flt):
    p = parse(text)
    assert p.parsed
    assert (p.subject, p.required, p.weak) == (subject, required or subject, weak)
    assert [w for w, _k in p.removed] == removed
    assert {"doc": p.doc, "clause": p.clause, "section": p.section} == {"doc": "", "clause": "", "section": "",
                                                                        **flt}


@pytest.mark.parametrize("text", ['"склад нефтепродуктов" найди', "найди склад ИЛИ хранилище",
                                  "найди склад -жилой", "найди молниезащит*", "найди п:4.2 склад",
                                  "найди склад док:ПБХ", "re: не менее\\s+\\d+"])
def test_old_syntax_is_not_parsed(text):
    p = parse(text)
    assert not p.parsed and p.old and "знаки запроса для опытных" in p.why and not p.removed
    assert nq.understood_text(p.to_dict()) == ""                  # ищется как раньше, без лишней строки


def test_plain_words_need_no_understood_line():
    p = parse("противопожарные расстояния резервуар")
    assert p.parsed and nq.understood_text(p.to_dict()) == ""
    assert nq.understood_text(parse("найди нормы").to_dict()).startswith("Фразу не разбирал: кроме служебных")


def test_only_service_words_and_filters():
    assert not parse("найди нормы").parsed                       # искать нечего — фраза как написано
    assert not parse("СН РК 9.99-01-2026").parsed                # одно обозначение — ищется как написано
    p = parse("покажи п. 1.2 в ПБХ")                             # пункт документа — без слов
    assert p.parsed and p.subject == "" and (p.clause, p.doc) == ("1.2", "ПБХ")
    assert nq.understood_text(p.to_dict()).startswith("Понял так: только в документе «ПБХ»; пункт 1.2.")


def test_returned_words_stay_in_the_subject():
    p = parse(SPEC_PHRASE, keep=["нормы", "нормах"])
    assert p.subject == "нормы нормах склад нефтепродуктов"
    assert [w for w, _k in p.removed] == ["Найди", "точные ссылки", "пункты", "где упоминается"]


# --- поиск ----------------------------------------------------------------------------------------------------
def test_phrase_finds_the_same_as_the_subject(pst, pdb):
    by_phrase = find(pst, pdb, SPEC_PHRASE)
    by_words = find(pst, pdb, "склад нефтепродуктов", smart=False)
    assert [(h["id"], h["tier"]) for h in by_phrase.hits] == [(h["id"], h["tier"]) for h in by_words.hits]
    assert set(places(by_phrase, 1)) == {"1.1", "2.1"}
    assert by_phrase.phrase["subject"] == "склад нефтепродуктов" and by_phrase.phrase["answer"] == nq.LIST
    raw = find(pst, pdb, SPEC_PHRASE, smart=False)                # «как написано»: всех слов нет нигде
    assert raw.phrase is None and not places(raw, 1)


def test_weak_word_is_wanted_but_not_required(pst, pdb):
    res = find(pst, pdb, "требования к ограждению склада")
    assert places(res, 1)[:2] == ["1.2", "1.3"]                   # сначала с «требованиями», затем без них
    hit = res.hits[0]
    assert any(hit["text"][a:b].lower().startswith("требован") for a, b in hit["ranges"])   # подсвечено
    strict = find(pst, pdb, "требования к ограждению склада", smart=False)
    assert places(strict, 1) == ["1.2"]


@pytest.mark.parametrize("text, want", [
    ("резервуары заземляются в разделе электро", ["2.2"]),
    ("резервуары заземляются в СН РК 9.99-01-2026", ["1.4"]),
    ("резервуары заземляются в ПБХ", ["2.2"]),
    ("склад п. 1.2", ["1.2"]),
])
def test_refinements_become_filters(pst, pdb, text, want):
    res = find(pst, pdb, text)
    assert res.phrase["parsed"] and places(res) == want
    assert places(find(pst, pdb, text, smart=False), 1) == []    # без разбора уточнение — просто слова


def test_filter_from_phrase_gives_doc_id_for_the_window(pst, pdb):
    res = find(pst, pdb, "резервуары заземляются в ПБХ")
    assert len(res.phrase["doc_ids"]) == 1 and res.hits[0]["doc_id"] == res.phrase["doc_ids"][0]


def test_terminal_prints_understood_line(pws):
    rc, out = run_tool("ntd_search.py", "--config", pws["cfg"], "--no-html", *SPEC_PHRASE.split())
    assert rc == 0, out
    assert "Понял так: ищу «склад нефтепродуктов»." in out and "Не искал служебные слова: Найди" in out
    rc, out = run_tool("ntd_search.py", "--config", pws["cfg"], "--no-html", "--no-smart", *SPEC_PHRASE.split())
    assert rc == 0 and "Понял так" not in out


def test_window_returns_phrase_and_switch(app):  # noqa: F811
    code, r = jcall(app, "POST", "/api/search", {"q": "найди все пункты, где упоминается резервуар"})
    assert code == 200 and r["phrase"]["parsed"] and r["phrase"]["subject"] == "резервуар"
    assert r["phrase"]["removed"][0] == {"word": "найди", "kind": nq.CMD}
    code, r = jcall(app, "POST", "/api/search", {"q": "найди все пункты, где упоминается резервуар",
                                                 "keep": ["все"]})
    assert "все" not in [x["word"] for x in r["phrase"]["removed"]]
    code, r = jcall(app, "POST", "/api/search", {"q": "найди все пункты, где упоминается резервуар", "smart": False})
    assert code == 200 and r["phrase"] is None
