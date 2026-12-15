# -*- coding: utf-8 -*-
"""
Язык фрагмента (спецификация 02, часть 02.7): фрагмент на казахском помечается «каз», остальные — «рус»; в поиске
фильтр «Язык: все / рус / каз», в карточке — метка. Язык определяется автоматически, по казахским буквам.
"""
from __future__ import annotations

import pytest
from conftest import run_tool, write_config
from test_web import jcall, start_server, stop_server

from ntd_common import KK, RU, connect_db, load_settings, text_lang
from ntd_search import SearchRequest, search

# Вымышленные тексты — не нормативы. Казахский — простые общие фразы, не перевод норм.
DOCS = {
    "ТЕСТ русский.txt": [
        "ТЕСТ ЯЗЫК (вымышленный текст, не норматив)",
        "1.1 Уровень защиты определяется по IEC 62305 для каждого здания.",
        "1.2 Изменения внесены приказом № 68-НҚ, текст опубликован в ИПС «Әділет».",
        "1.3 Во взрывоопасных зонах класса В-ІІа применяется защищённое оборудование.",
    ],
    "ТЕСТ двуязычный.txt": [
        "ТЕСТ ТІЛ (ойдан шығарылған мәтін)",
        "1.1 Қорғау деңгейі әр ғимарат үшін IEC 62305 бойынша анықталады.",
        "1.2 Найзағайдан қорғау жүйесі ғимараттың төбесіне орнатылады.",
        "2.1 Молниеприёмник устанавливается на кровле здания.",
    ],
}


@pytest.fixture(scope="module")
def lws(tmp_path_factory):
    lib = tmp_path_factory.mktemp("llib")
    for name, lines in DOCS.items():
        (lib / name).write_text("\n\n".join(lines), encoding="utf-8")
    work = tmp_path_factory.mktemp("lwork")
    cfg = write_config(work / "config.ini", lib, work, ocr=False)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    return {"cfg": cfg}


@pytest.fixture
def lst(lws):
    return load_settings(lws["cfg"])


@pytest.fixture
def ldb(lst):
    con = connect_db(lst)
    yield con
    con.close()


def test_language_by_kazakh_letters():
    assert text_lang("Найзағайдан қорғау жүйесі ғимараттың төбесіне орнатылады.") == KK
    assert text_lang("ҚАЗАҚСТАН РЕСПУБЛИКАСЫНЫҢ ЕРЕЖЕЛЕР ЖИНАҒЫ") == KK
    assert text_lang("жҥйесі кӛрсеткіш қҧрылғы") == KK          # ү, ө, ұ, как их передают шрифты некоторых PDF
    # одно казахское слово, номер приказа, римская цифра с «І», «ё», переданная как «Ұ», — текст русский
    assert text_lang("Изменения внесены приказом № 68-НҚ, текст опубликован в ИПС «Әділет».") == RU
    assert text_lang("Во взрывоопасных зонах класса В-ІІа применяется защищённое оборудование.") == RU
    assert text_lang("Нормативные значения гололҰдных воздействий на опоры ВЛ.") == RU
    assert text_lang("") == RU and text_lang("IEC 62305 50 м") == RU


def test_index_keeps_language_of_each_fragment(ldb):
    rows = {r["text"].split(" ", 1)[0] + " " + r["name"]: r["lang"] for r in ldb.execute(
        "SELECT c.text, c.lang, d.name FROM chunks c JOIN docs d ON d.id = c.doc_id")}
    assert rows["1.2 ТЕСТ русский.txt"] == RU and rows["1.3 ТЕСТ русский.txt"] == RU
    assert rows["1.1 ТЕСТ двуязычный.txt"] == KK and rows["1.2 ТЕСТ двуязычный.txt"] == KK
    assert rows["2.1 ТЕСТ двуязычный.txt"] == RU          # язык — у фрагмента, а не у документа


def test_language_filter(lst, ldb):
    def found(**kw):
        res = search(ldb, lst, SearchRequest(text="IEC 62305", **kw), reg={})
        return sorted((h["name"], h["lang"]) for h in res.hits)
    assert found() == [("ТЕСТ двуязычный.txt", KK), ("ТЕСТ русский.txt", RU)]
    assert found(lang=RU) == [("ТЕСТ русский.txt", RU)]
    assert found(lang=KK) == [("ТЕСТ двуязычный.txt", KK)]
    # и в ярусах «не все слова»
    soft = search(ldb, lst, SearchRequest(text="IEC 62305 зюзябра", lang=KK), reg={})
    assert soft.hits and {h["lang"] for h in soft.hits} == {KK}


def test_window_language_filter_and_label(lws):
    app = start_server(lws["cfg"])
    try:
        code, r = jcall(app, "POST", "/api/search", {"q": "IEC 62305", "answer": "best", "lang": "kk"})
        assert code == 200 and [h["lang"] for h in r["hits"]] == [KK]
        code, r = jcall(app, "POST", "/api/search", {"q": "IEC 62305", "answer": "best", "lang": "зулу"})
        assert code == 200 and len(r["hits"]) == 2           # неизвестный язык — без фильтра
    finally:
        stop_server(app)


def test_terminal_language_filter(lws):
    rc, out = run_tool("ntd_search.py", "--config", lws["cfg"], "--no-html", "--answer", "best", "--lang", "kk",
                       "IEC", "62305")
    assert rc == 0, out
    assert "ТЕСТ двуязычный" in out and "ТЕСТ русский" not in out and "[каз]" in out
