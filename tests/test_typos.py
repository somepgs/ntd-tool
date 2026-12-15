# -*- coding: utf-8 -*-
"""
Подсказки при опечатках (спецификация 02, часть 02.6): если слова запроса нет ни в одном документе, программа
предлагает ближайшие слова из индекса — настоящие слова текста (таблица vocab), а не основы. Подстановка — только
по нажатию человека: сам поиск идёт по тому, что набрано.
"""
from __future__ import annotations

import shutil

import pytest
from conftest import run_tool, write_config
from test_web import jcall, start_server, stop_server

import ntd_search
from ntd_common import connect_db, load_settings
from ntd_search import SearchRequest, search

# Вымышленные тексты — не нормативы
DOCS = {
    "ТЕСТ расстояния.txt": [
        "ТЕСТ РАССТОЯНИЯ (вымышленный текст, не норматив)",
        "1.1 Противопожарные расстояния от резервуаров до зданий принимаются по таблице.",
        "1.2 Противопожарные разрывы между складами не нормируются.",
        "1.3 Резервуары размещаются группами.",
    ],
    "ТЕСТ ограждение.txt": [
        "ТЕСТ ОГРАЖДЕНИЕ (вымышленный текст, не норматив)",
        "1.1 Ограждение склада выполняется из негорючих материалов.",
        "1.2 Высота ограждения — по заданию; резервуары ограждаются валом.",
    ],
}


@pytest.fixture(scope="module")
def tws(tmp_path_factory):
    lib = tmp_path_factory.mktemp("tlib")
    for name, lines in DOCS.items():
        (lib / name).write_text("\n\n".join(lines), encoding="utf-8")
    work = tmp_path_factory.mktemp("twork")
    cfg = write_config(work / "config.ini", lib, work, ocr=False)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    return {"cfg": cfg, "lib": lib}


@pytest.fixture
def tst(tws):
    return load_settings(tws["cfg"])


@pytest.fixture
def tdb(tst):
    con = connect_db(tst)
    yield con
    con.close()


def vocab(db) -> dict:
    return dict(db.execute("SELECT word, n FROM vocab").fetchall())


def test_index_keeps_real_words_not_stems(tdb):
    v = vocab(tdb)
    assert v["противопожарные"] == 2 and v["резервуары"] == 2 and v["резервуаров"] == 1
    assert "противопожарн" not in v                     # основ здесь нет
    assert not [w for w in v if len(w) < 3 or not w.isalpha()]   # без чисел и слов из 1–2 букв


def test_typo_gets_suggestions_but_search_is_not_changed(tst, tdb):
    res = search(tdb, tst, SearchRequest(text="противопожраные расстояния"), reg={})
    assert res.absent == ["противопожраные"]
    assert res.suggest["противопожраные"][0] == "противопожарные"
    assert all("противопожарн" not in w for w in res.query.stems)   # подстановки без нажатия нет
    strict = search(tdb, tst, SearchRequest(text="резервуaр огрождение", all_words=True), reg={})
    # «резервуaр» (латинская a) — двойник, не опечатка; «ограждения» — то же слово, что «ограждение»: одна подсказка
    assert strict.suggest == {"огрождение": ["ограждение"]}


def test_no_suggestions_for_found_or_short_words(tst, tdb):
    assert search(tdb, tst, SearchRequest(text="резервуары"), reg={}).suggest == {}
    assert search(tdb, tst, SearchRequest(text="склад зю"), reg={}).suggest == {}


def test_suggestions_for_query_with_signs(tst, tdb):
    res = search(tdb, tst, SearchRequest(text="огрождение -вал"), reg={})
    assert not res.hits and res.absent == ["огрождение"] and res.suggest["огрождение"] == ["ограждение"]
    # слово в поле «Точная фраза»
    phrase = search(tdb, tst, SearchRequest(text="", phrase="противопожарные расстаяния"), reg={})
    assert not phrase.hits and phrase.suggest == {"расстаяния": ["расстояния"]}


def test_without_rapidfuzz_standard_library_is_used(tst, tdb, monkeypatch):
    monkeypatch.setattr(ntd_search, "_fuzz", None)
    res = search(tdb, tst, SearchRequest(text="противопожраные"), reg={})
    assert res.suggest["противопожраные"][0] == "противопожарные"


def test_window_offers_suggestions(tws):
    app = start_server(tws["cfg"])
    try:
        code, r = jcall(app, "POST", "/api/search", {"q": "противопожраные расстояния", "answer": "best"})
        assert code == 200 and r["suggest"]["противопожраные"][0] == "противопожарные"
    finally:
        stop_server(app)


def test_terminal_prints_suggestions(tws):
    rc, out = run_tool("ntd_search.py", "--config", tws["cfg"], "--no-html", "огрождение", "-вал")
    assert rc == 0, out
    assert "Возможно, вы имели в виду: ограждение (вместо «огрождение»)." in out


def test_vocab_follows_removed_documents(tws, tmp_path):
    lib = tmp_path / "lib"
    shutil.copytree(tws["lib"], lib)
    cfg = write_config(tmp_path / "config.ini", lib, tmp_path, ocr=False)
    assert run_tool("ntd_index.py", "--config", cfg)[0] == 0
    (lib / "ТЕСТ ограждение.txt").unlink()
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    st = load_settings(cfg)
    con = connect_db(st)
    try:
        v = vocab(con)
    finally:
        con.close()
    assert "ограждение" not in v and "негорючих" not in v
    assert v["резервуары"] == 1 and v["противопожарные"] == 2
