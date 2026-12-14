# -*- coding: utf-8 -*-
"""
«Все места по документам» (спецификация 11, часть 11.5): у каждого места — уровень (1 упоминается, 2 в заголовке,
3 по связанному слову, 4 не все слова или не рядом); слова понятия из нескольких слов должны стоять рядом
(`[search] near`); места сгруппированы по документам; цитата — предложение с найденными словами; окно получает
уровни, пояснения и группы.
"""
from __future__ import annotations

import pytest
from conftest import run_tool, write_config
from test_web import app, jcall  # noqa: F401 — фикстура окна

import ntd_search as ns
from ntd_common import connect_db, load_settings, sentence_bounds
from ntd_search import LIST, SearchRequest, search

DOC_A = [
    "СН РК 9.98-01-2026 Склады нефти и нефтепродуктов (вымышленный текст, не норматив)",
    "1 Общие положения",
    "1.1 Настоящие нормы распространяются на склады нефти и нефтепродуктов.",
    "1.2 Склад нефтепродуктов размещается с подветренной стороны. Ограждение выполняется из негорючих материалов.",
    "1.3 Склад материалов размещается на расстоянии не менее 10 м от дороги, а площадка для тары из-под "
    "горючих жидкостей и нефтепродуктов устраивается отдельно.",
    "1.4 Нефтебазы ограждаются по периметру.",
    "1.5 Склад угля размещается отдельно от жилой застройки.",
    "2 Требования к складам нефтепродуктов",
    "2.1 Резервуары заземляются отдельным проводником.",
]
DOC_B = [
    "ТЕСТ ПБХ Электроустановки (вымышленный текст, не норматив)",
    "3 Заземление",
    "3.1 Заземление склада нефтепродуктов выполняется по проекту.",
    "3.2 Нефтебаза оборудуется молниезащитой.",
]
DOC_C = [
    "ТЕСТ ПБЖ Молниезащита (вымышленный текст, не норматив)",
    "4 Молниезащита",
    "4.1 Нефтебаза защищается от прямых ударов молнии.",
]
QUERY = "найди все места, где упоминается склад нефтепродуктов"


HEADS = {"1 Общие положения", "2 Требования к складам нефтепродуктов", "3 Заземление", "4 Молниезащита"}


def write_docx(path, lines) -> None:
    """Документ DOCX: заголовки — жирным, как в нормах (по ним программа находит заголовки над пунктом)."""
    import docx
    d = docx.Document()
    for line in lines:
        d.add_paragraph().add_run(line).bold = line in HEADS
    d.save(path)


@pytest.fixture(scope="module")
def aws(tmp_path_factory):
    lib = tmp_path_factory.mktemp("alib")
    write_docx(lib / "СН РК 9.98-01-2026 Склады нефти и нефтепродуктов (тест).docx", DOC_A)
    write_docx(lib / "ПБХ электроустановки (тест).docx", DOC_B)
    write_docx(lib / "ПБЖ молниезащита (тест).docx", DOC_C)
    work = tmp_path_factory.mktemp("awork")
    cfg = write_config(work / "config.ini", lib, work, ocr=False)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    return {"cfg": cfg}


@pytest.fixture
def ast(aws):
    return load_settings(aws["cfg"])


@pytest.fixture
def adb(ast):
    con = connect_db(ast)
    yield con
    con.close()


def find(st, db, text=QUERY, **kw):
    return search(db, st, SearchRequest(text=text, answer=LIST, **kw), reg={})


def by_clause(res) -> dict:
    return {h["clause"]: h for h in res.hits}


def test_levels_of_places(ast, adb):
    got = by_clause(find(ast, adb))
    assert got["1.1"]["grade"] == 1                  # «склады нефти и нефтепродуктов» — «то же» из словаря, рядом
    assert got["1.2"]["grade"] == 1 and got["3.1"]["grade"] == 1
    assert got["2.1"]["grade"] == 2                  # предмет — в заголовке главы над пунктом
    assert got["1.4"]["grade"] == 3 and got["4.1"]["grade"] == 3          # нефтебаза — частный случай
    assert got["1.5"]["grade"] == 4 and got["1.5"]["missing"]               # нет «нефтепродуктов»
    far = got["1.3"]                                 # оба слова есть, но в разных частях предложения
    assert far["grade"] == 4 and far["tier"] == 1 and far["apart"] == ["склад нефтепродуктов"]
    assert ns.grade_name(far) == "не рядом" and "далеко друг от друга" in far["how"]
    assert ns.CHECK_NOTE in far["how"] and ns.CHECK_NOTE in got["1.4"]["how"]
    assert got["1.2"]["how"] == "упоминается"


def test_near_setting_decides_what_is_near(ast, adb):
    """`[search] near` — сколько других слов можно между словами понятия; 20 — «1.3» тоже упоминание."""
    wide = by_clause(search(adb, ast.__class__(**{**ast.__dict__, "near": 20}),
                            SearchRequest(text=QUERY, answer=LIST), reg={}))
    assert wide["1.3"]["grade"] == 1 and not wide["1.3"]["apart"]


def test_plain_words_are_not_one_concept(ast, adb):
    """Обычный запрос из слов (не просьба) — не одно понятие: «рядом» проверяется только для фраз словаря."""
    got = by_clause(find(ast, adb, "склад материалов дороги"))
    assert got["1.3"]["grade"] == 1


def test_groups_by_document(ast, adb):
    res = find(ast, adb)
    docs = [g["label"] for g in res.groups]
    assert docs[0].startswith("СН РК 9.98-01-2026")           # больше всего мест уровней 1–2
    assert docs[-1].startswith("ПБЖ")                          # только «по связанному слову»
    a = res.groups[0]
    assert a["whole_doc"]                                       # тема — в названии документа
    assert not res.groups[1]["whole_doc"]
    # название, 1.1, 1.2, заголовок 2 | 2.1 | 1.4 | 1.3, 1.5
    assert a["counts"] == [4, 1, 1, 2, 0]
    grades = [res.hits[i]["grade"] for i in a["hits"]]
    assert grades == sorted(grades)
    assert sorted(i for g in res.groups for i in g["hits"]) == list(range(len(res.hits)))


def test_quote_is_the_sentence_with_found_words(ast, adb):
    h = by_clause(find(ast, adb))["1.2"]
    a, b = h["sentence"]
    assert h["text"][a:b] == "1.2 Склад нефтепродуктов размещается с подветренной стороны."


def test_sentence_bounds():
    text = "Первое предложение. Второе про склад и склад. Третье про склад."
    ranges = [(i, i + 5) for i in range(len(text)) if text.startswith("склад", i)]
    a, b = sentence_bounds(text, ranges)
    assert text[a:b] == "Второе про склад и склад."
    assert sentence_bounds(text, []) == (0, len(text))          # слов нет — начало фрагмента
    long = "Слово " * 200 + "склад. Конец."
    a, b = sentence_bounds(long, [(long.index("склад"), long.index("склад") + 5)], width=100)
    assert b - a <= 120 and "склад" in long[a:b]


def test_list_answer_raises_the_limit(ast, adb):
    best = search(adb, ast, SearchRequest(text=QUERY, limit=2), reg={})
    full = search(adb, ast, SearchRequest(text=QUERY, limit=2, answer=LIST), reg={})
    assert len(best.hits) == 2 and best.limited
    assert len(full.hits) > 2 and not full.limited
    assert [h["id"] for h in full.hits[:2]] == [h["id"] for h in best.hits]


def test_old_syntax_has_no_levels(ast, adb):
    res = find(ast, adb, '"склад нефтепродуктов"')
    assert res.hits and not res.graded
    assert all(h["grade"] == 1 for h in res.hits)


def test_window_gets_levels_quotes_and_groups(app):  # noqa: F811
    code, r = jcall(app, "POST", "/api/search", {"q": "противопожарные расстояния"})
    assert code == 200 and r["answer"] == "list" and r["graded"] and r["groups"]
    h = r["hits"][0]
    assert {"grade", "grade_name", "grade_note", "how", "quote", "apart"} <= set(h)
    assert "<mark>" in h["quote"]
    code, r = jcall(app, "POST", "/api/search", {"q": "противопожарные расстояния", "answer": "best"})
    assert code == 200 and r["answer"] == "best" and r["limit"] < ns.LIST_LIMIT
