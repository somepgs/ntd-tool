# -*- coding: utf-8 -*-
"""
Заголовки над пунктом и полное место пункта (спецификация 11, часть 11.2; спецификация 02, часть 02.4).

Разбор строения проверяется на маленьких списках фрагментов, похожих на настоящие нормы: правила с главами
и параграфами, приказ с приложениями, закон со статьями, СН с номерами через точку, оглавление. Поиск —
на вымышленных «правилах хранения пиротехники» из тестовой библиотеки.
"""
from __future__ import annotations

import json

import pytest
from conftest import MAIN_PDF
from make_test_docs import RULES_NAME

from ntd_eval import answer_matches
from ntd_places import assign_places, heading_text, label_kind, number_parents, place_text, split_place
from ntd_search import SearchRequest, search


def chunks(*rows):
    """(пункт, текст) или (пункт, текст, вид) → фрагменты одного документа, места — расставлены."""
    out = [{"clause": r[0], "text": r[1], "kind": r[2] if len(r) > 2 else "text"} for r in rows]
    assign_places(out)
    return out


# --- разбор строения ----------------------------------------------------------------------------------------
def test_label_kind_and_number_parents():
    assert label_kind("Глава 24") == "глава" and label_kind("Приложение А") == "приложение"
    assert label_kind("5-бап") == "статья" and label_kind("2-тарау") == "глава"
    assert label_kind("590") is None and label_kind("Приложение 7 / Таблица 1") is None
    assert number_parents("4.2.3") == ["4", "4.2"] and number_parents("А.1.2") == ["А", "А.1"]
    assert number_parents("590") == [] and number_parents("Глава 1") == []


def test_heading_text_drops_footnote_leader_and_long_tail():
    assert heading_text("Глава 1. Основные положения Сноска. Заголовок главы 1 - в редакции") == \
        "Глава 1. Основные положения"
    assert heading_text("Приложение А (информационное) Метод катящейся сферы ......... 44") == \
        "Приложение А (информационное) Метод катящейся сферы"
    assert heading_text("7. ТРЕБОВАНИЯ К СКЛАДАМ\nНЕФТИ") == "7. ТРЕБОВАНИЯ К СКЛАДАМ НЕФТИ"
    long = heading_text("Статья 1. Основные понятия " + "слово " * 60)
    assert len(long) <= 151 and long.endswith("…")


def test_place_text_and_split_place():
    assert place_text(["Глава 24", "Параграф 1"], "590") == "Глава 24, параграф 1, п. 590"
    assert place_text(["Приложение 2"], "Приложение 2 / Таблица А.1") == "Приложение 2, таблица А.1"
    assert place_text(["Глава 9", "Статья 70"], "Статья 70") == "Глава 9, статья 70"
    assert place_text([], "4.2.3") == "п. 4.2.3" and place_text([], "") == ""
    assert split_place("Приложение 1, п. 47") == (["Приложение 1"], "п. 47")
    assert split_place("Статья 70") == (["Статья 70"], "")
    assert split_place("Приложение 7 / Таблица 1") == ([], "Приложение 7 / Таблица 1")


def test_rules_chapters_paragraphs_and_appendix_with_own_numbering():
    ch = chunks(("1", "1. Утвердить прилагаемые Правила."),
                ("Приложение 1", "Приложение 1 к приказу Правила хранения"),
                ("Глава 24", "Глава 24. Порядок устройства складов Сноска. В редакции приказа."),
                ("Параграф 1", "Параграф 1. Поверхностные склады"),
                ("590", "590. Склады ограждаются."),
                ("590 / Таблица 3", "Таблица 3\nа | б", "table"),
                ("Параграф 2", "Параграф 2. Углубленные склады"),
                ("591", "591. Хранилища заглубляются."),
                ("Приложение 2", "Приложение 2 к приказу Форма акта"),
                ("1", "1. Акт составляется комиссией."))
    assert [c["place"] for c in ch] == [
        "п. 1", "Приложение 1", "Приложение 1, глава 24", "Приложение 1, глава 24, параграф 1",
        "Приложение 1, глава 24, параграф 1, п. 590", "Приложение 1, глава 24, параграф 1, п. 590, таблица 3",
        "Приложение 1, глава 24, параграф 2", "Приложение 1, глава 24, параграф 2, п. 591", "Приложение 2",
        "Приложение 2, п. 1"]
    assert ch[4]["heads"] == ["Приложение 1 к приказу Правила хранения", "Глава 24. Порядок устройства складов",
                              "Параграф 1. Поверхностные склады"]
    assert ch[2]["heads"] == ["Приложение 1 к приказу Правила хранения"]   # над заголовком — только старшие
    assert ch[0]["heads"] == []


def test_section_above_chapters_is_found_by_the_next_heading():
    """«Раздел 2» сразу перед «Глава 10» — раздел выше глав (Правила 343)."""
    ch = chunks(("Глава 9", "Глава 9. Девятая"), ("Параграф 2", "Параграф 2. Второй"), ("183", "183. Текст."),
                ("Раздел 2", "Раздел 2. Взрывные работы"), ("Глава 10", "Глава 10. Основные положения"),
                ("184", "184. Текст."), ("Раздел 3", "Раздел 3. Склады"), ("Глава 23", "Глава 23. Общие"),
                ("600", "600. Текст."))
    assert ch[2]["place"] == "Глава 9, параграф 2, п. 183"
    assert ch[5]["place"] == "Раздел 2, глава 10, п. 184"
    assert ch[8]["place"] == "Раздел 3, глава 23, п. 600"


def test_section_inside_paragraph_when_text_follows():
    """В ТР 405 раздел вложен в параграф: за «Раздел 1» сразу идёт текст пункта."""
    ch = chunks(("Глава 3", "Глава 3. Требования"), ("Параграф 1", "Параграф 1. Общие"),
                ("Раздел 1", "Раздел 1. Предотвращение пожаров"), ("9", "9. Текст."),
                ("Раздел 2", "Раздел 2. Противопожарная защита"), ("12", "12. Текст."),
                ("Параграф 2", "Параграф 2. Проектирование"), ("Раздел 1", "Раздел 1. Градостроительство"),
                ("32", "32. Текст."), ("Глава 4", "Глава 4. Другое"), ("329", "329. Текст."))
    assert [ch[i]["place"] for i in (3, 5, 8, 10)] == [
        "Глава 3, параграф 1, раздел 1, п. 9", "Глава 3, параграф 1, раздел 2, п. 12",
        "Глава 3, параграф 2, раздел 1, п. 32", "Глава 4, п. 329"]


def test_law_articles_and_long_article_continued():
    ch = chunks(("Глава 1", "Глава 1. ОБЩИЕ ПОЛОЖЕНИЯ"),
                ("Статья 1", "Статья 1. Основные понятия " + "понятие; " * 40),
                ("Статья 1", "продолжение статьи 1 " * 20),
                ("Статья 2", "Статья 2. Законодательство " + "текст " * 60),
                ("Статья 3", "Статья 3. Признаки"),
                ("1", "1. Признаками являются."),
                ("Глава 2", "Глава 2. СИСТЕМА"), ("Статья 4", "Статья 4. Система"), ("2", "2. Текст."))
    assert ch[2]["place"] == "Глава 1, статья 1" and ch[2]["heads"][-1].startswith("Статья 1. Основные понятия")
    assert ch[5]["place"] == "Глава 1, статья 3, п. 1"     # статьи подряд с текстом — не оглавление
    assert ch[8]["place"] == "Глава 2, статья 4, п. 2"


def test_table_of_contents_does_not_cover_the_document():
    """Оглавление с приложениями в начале СН: последняя строка оглавления не становится «местом» всех пунктов."""
    ch = chunks(("Приложение А", "ПРИЛОЖЕНИЕ А (информационное) Термины"),
                ("Приложение Б", "ПРИЛОЖЕНИЕ Б (обязательное) Задание"),
                ("Приложение В", "ПРИЛОЖЕНИЕ В (обязательное) Паспорт " + "текст " * 50),
                ("4", "4 РАЗМЕЩЕНИЕ"), ("4.2", "4.2 Расстояния"), ("4.2.3", "4.2.3 Резервуары размещаются."),
                ("Приложение А", "ПРИЛОЖЕНИЕ А (информационное) Термины " + "текст " * 80),
                ("А.1", "А.1 Термин."))
    assert ch[5]["place"] == "п. 4.2.3" and ch[5]["heads"] == ["4 РАЗМЕЩЕНИЕ", "4.2 Расстояния"]
    assert ch[7]["place"] == "Приложение А, п. А.1"
    leader = chunks(("Приложение Г", "Приложение Г (справочное) Карта ............ 47"), ("1", "1 Текст."))
    assert leader[1]["place"] == "п. 1" and leader[1]["heads"] == []


def test_number_parents_use_the_latest_heading_with_that_number():
    """Номер из оглавления в начале документа не мешает: берётся последний заголовок с этим номером."""
    ch = chunks(("7", "7. ТРЕБОВАНИЯ (оглавление)"), ("7", "7. ТРЕБОВАНИЯ К СКЛАДАМ НЕФТИ И НЕФТЕПРОДУКТОВ"),
                ("7.5", "7.5 Складские здания для хранения нефтепродуктов в таре"),
                ("7.5.2", "7.5.2 Помещения отделяются стенами."),
                ("7.5.2 / Таблица 4", "Таблица 4\nа | б", "table"))
    assert ch[3]["heads"] == ["7. ТРЕБОВАНИЯ К СКЛАДАМ НЕФТИ И НЕФТЕПРОДУКТОВ",
                              "7.5 Складские здания для хранения нефтепродуктов в таре"]
    assert ch[4]["place"] == "п. 7.5.2, таблица 4" and ch[4]["heads"] == ch[3]["heads"]


# --- индекс тестовой библиотеки ---------------------------------------------------------------------------
def rows(db, relpath):
    return db.execute("SELECT c.clause, c.place, c.heads FROM chunks c JOIN docs d ON d.id = c.doc_id "
                      "WHERE d.relpath = ? ORDER BY c.seq", (relpath,)).fetchall()


def test_index_stores_place_and_headings(db):
    got = {r["place"]: json.loads(r["heads"]) for r in rows(db, RULES_NAME)}
    assert "п. 1" in got and "п. 2" in got                                    # пункты самого приказа
    assert got["Приложение 1, глава 2, параграф 2, п. 6"] == [
        "Приложение 1 к приказу (вымышленному) Правила хранения пиротехнических изделий",
        "Глава 2. Порядок устройства кладовых", "Параграф 2. Порядок вентиляции кладовых"]
    assert got["Приложение 1, глава 1, п. 1"][-1] == "Глава 1. Общие положения"        # без сноски
    assert "Приложение 2, статья 2, п. 1" in got and "Приложение 2, статья 1, п. 2" in got
    main = {r["clause"]: json.loads(r["heads"]) for r in rows(db, MAIN_PDF)}
    assert main["4.2.3"] == ["4 Размещение", "4.2 Расстояния"]


def test_headings_are_a_separate_table(db):
    """Заголовки — не колонка chunks_fts: bm25 считает длину документа по всем колонкам и менял бы порядок
    строгого поиска (на настоящих нормах MRR@10 строгого поиска падал с 0,661 до 0,656)."""
    cols = [r[1] for r in db.execute("PRAGMA table_info(chunks_fts)")]
    assert cols == ["stems"]
    n_heads = db.execute("SELECT COUNT(*) FROM chunks WHERE heads <> '[]'").fetchone()[0]
    assert n_heads and db.execute("SELECT COUNT(*) FROM chunks_ctx").fetchone()[0] == n_heads


# --- поиск: ярус 2 «слово в заголовке над пунктом» -------------------------------------------------------
def find(st, db, text, **kw):
    return search(db, st, SearchRequest(text=text, limit=kw.pop("limit", 50), **kw), reg={})


def test_word_only_in_heading_finds_clause_below(st, db):
    res = find(st, db, "вентиляции сеткой")
    assert [h["tier"] for h in res.hits][:1] == [2]
    top = res.hits[0]
    assert top["place"] == "Приложение 1, глава 2, параграф 2, п. 6" and top["missing"] == []
    assert top["in_head"] == [{"word": "вентиляции", "head": "Параграф 2. Порядок вентиляции кладовых"}]
    assert top["loc"] == "Приложение 1, глава 2, параграф 2, п. 6"
    tiers = [h["tier"] for h in res.hits]
    assert tiers == sorted(tiers) and 4 in tiers                             # ниже — где есть не все слова
    assert find(st, db, "вентиляции сеткой", all_words=True).hits == []      # строгий поиск — только текст


def test_single_word_from_heading(st, db):
    res = find(st, db, "вентиляции")
    assert [(h["tier"], h["place"]) for h in res.hits][:1] == [(1, "Приложение 1, глава 2, параграф 2")]
    assert sorted((h["tier"], h["place"]) for h in res.hits[1:]) == [
        (2, "Приложение 1, глава 2, параграф 2, п. 5"), (2, "Приложение 1, глава 2, параграф 2, п. 6")]


def test_heading_of_numbered_section_counts(st, db):
    """Спецификация 02.4: «размещение резервуаров» находит 4.2.3, хотя слова «размещение» в нём нет."""
    res = find(st, db, "размещение резервуаров", doc="9.99-999")
    top = next(h for h in res.hits if h["clause"] == "4.2.3")
    assert top["tier"] == 2 and top["in_head"] == [{"word": "размещение", "head": "4 Размещение"}]
    tiers = [h["tier"] for h in res.hits]
    assert tiers == sorted(tiers) and tiers[0] == 1                 # ярус 2 — после пунктов со всеми словами


def test_strict_tier_is_text_only_and_unchanged(st, db):
    """Ярус 1 — строгий поиск только по тексту пункта: слово главы не превращает пункт в «все слова»."""
    strict = find(st, db, "кладовых пиротехнических", all_words=True)
    soft = find(st, db, "кладовых пиротехнических")
    assert [h["id"] for h in soft.hits if h["tier"] == 1] == [h["id"] for h in strict.hits]
    assert any(h["tier"] == 2 for h in soft.hits)


# --- эталон: полное место ---------------------------------------------------------------------------------
def test_etalon_matches_full_place(st, db):
    hits = find(st, db, "журнал", limit=50).hits + find(st, db, "списание", limit=50).hits
    one = [h for h in hits if answer_matches(h, "пиротехники", "Приложение 2, статья 2, п. 1")]
    assert {h["place"] for h in one} == {"Приложение 2, статья 2, п. 1"}
    art = {h["place"] for h in hits if answer_matches(h, "пиротехники", "Статья 1")}
    assert art and all(p.startswith("Приложение 2, статья 1") for p in art)
    assert not [h for h in hits if answer_matches(h, "пиротехники", "Приложение 1, п. 1")]
    assert [h for h in hits if answer_matches(h, "пиротехники", "п. 1")]        # без приложения — как раньше


@pytest.mark.parametrize("place, ok", [("Глава 24, параграф 1, п. 590", True), ("Параграф 1, п. 590", True),
                                       ("Глава 25, п. 590", False), ("Статья 590", False), ("п. 590", True)])
def test_answer_matches_labels(place, ok):
    hit = {"relpath": "Правила 343.pdf", "name": "Правила 343.pdf", "clause": "590",
           "place": "Раздел 3, глава 24, параграф 1, п. 590", "page": 99}
    assert answer_matches(hit, "Правила 343", place) is ok


# --- окно -------------------------------------------------------------------------------------------------
def test_api_returns_place_and_headings(ws):
    from test_web import jcall, start_server, stop_server
    app = start_server(ws["cfg"])
    try:
        code, r = jcall(app, "POST", "/api/search", {"q": "вентиляции сеткой"})
    finally:
        stop_server(app)
    assert code == 200
    h = r["hits"][0]
    assert h["tier"] == 2 and h["place"] == "Приложение 1, глава 2, параграф 2, п. 6"
    assert h["in_head"][0]["word"] == "вентиляции" and h["heads"][-1] == "Параграф 2. Порядок вентиляции кладовых"
