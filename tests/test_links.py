# -*- coding: utf-8 -*-
"""
Ссылки между документами (спецификация 02, часть 02.5): обозначения документов во фрагменте сохраняются в индексе;
в карточке результата — «Ссылки в пункте» с отметкой, есть ли документ в библиотеке; в отчёте по документу —
«На этот документ ссылаются». Документ сопоставляется с обозначением как в перечне ссылок: по имени файла
и подтверждённому обозначению, иначе — по обозначению из текста с пометкой «(авто)».
"""
from __future__ import annotations

import re
from pathlib import Path

import openpyxl
import pytest
from conftest import run_tool, write_config
from test_web import jcall, start_server, stop_server

from ntd_common import connect_db, load_settings
from ntd_search import SearchRequest, doc_report, search

# Вымышленные документы и обозначения («9.99») — не нормативы
DOCS = {
    "СН РК 9.99-01-2026 Склады (тест).txt": [
        "СН РК 9.99-01-2026 Склады (вымышленный текст, не норматив)",
        "1.1 Настоящие нормы СН РК 9.99-01-2026 распространяются на склады.",
    ],
    "СН РК 9.99-02-2025 Расстояния (тест).txt": [
        "СН РК 9.99-02-2025 Расстояния (вымышленный текст, не норматив)",
        "1.1 Расстояния принимаются по таблице.",
    ],
    "ТЕСТ ограждение.txt": [
        "СТ РК 9.99-03-2026 Ограждения складов (вымышленный текст, не норматив)",
        "1.1 Ограждение выполняется из негорючих материалов.",
    ],
    "СН РК 9.99-05-2026 Ссылки (тест).txt": [
        "Ссылки на другие документы (вымышленный текст, не норматив)",
        "1.1 Склады проектируются по СН РК 9.99-01-2026 и СНиП 2.07.01-89*.",
        "1.2 Расстояния до зданий — по СН РК 9.99-02-2020.",
        "1.3 Ограждение площадки — по СТ РК 9.99-03-2026.",
        "1.4 Эвакуация — по Закону Республики Казахстан от 11 апреля 2014 года № 188-V «О гражданской защите».",
        "1.5 Освещение — по СН РК 9.99-09-2026.",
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


def refs_of(st, db, text: str, clause: str) -> dict:
    res = search(db, st, SearchRequest(text=text, all_words=True, answer="best"), reg={})
    hit = next(h for h in res.hits if h["clause"] == clause and "Ссылки" in h["name"])
    return {r["desig"]: r for r in hit["refs"]}


def test_index_keeps_designations_of_each_fragment(ldb):
    rows = ldb.execute("SELECT c.clause, r.desig, r.kind FROM refs r JOIN chunks c ON c.id = r.chunk_id "
                       "JOIN docs d ON d.id = r.doc_id WHERE d.name LIKE '%Ссылки%' ORDER BY c.seq").fetchall()
    assert ("1.1", "СН РК 9.99-01-2026", "НТД РК") in [tuple(r) for r in rows]
    assert ("1.1", "СНиП 2.07.01-89*", "СНиП") in [tuple(r) for r in rows]


def test_card_shows_whether_document_is_in_library(lst, ldb):
    r = refs_of(lst, ldb, "склады проектируются", "1.1")
    assert r["СН РК 9.99-01-2026"]["lib"] == "есть" and not r["СН РК 9.99-01-2026"]["auto"]
    assert [d["label"] for d in r["СН РК 9.99-01-2026"]["docs"]] == ["СН РК 9.99-01-2026 Склады (тест)"]
    assert r["СНиП 2.07.01-89*"]["lib"] == "нет в библиотеке"
    assert "проверить применимость в РК" in r["СНиП 2.07.01-89*"]["flag"]      # прежняя пометка
    other = refs_of(lst, ldb, "расстояния зданий", "1.2")["СН РК 9.99-02-2020"]
    assert other["lib"] == "другая редакция?" and other["docs"][0]["label"].startswith("СН РК 9.99-02-2025")
    auto = refs_of(lst, ldb, "ограждение площадки", "1.3")["СТ РК 9.99-03-2026"]
    assert auto["lib"] == "есть" and auto["auto"] and auto["docs"][0]["label"] == "ТЕСТ ограждение"
    law = refs_of(lst, ldb, "эвакуация", "1.4")
    assert [x["lib"] for x in law.values()] == [""]                          # закон с файлами не сопоставляется
    assert refs_of(lst, ldb, "освещение", "1.5")["СН РК 9.99-09-2026"]["lib"] == "нет в библиотеке"


def test_reference_to_itself_is_not_shown(lst, ldb):
    res = search(ldb, lst, SearchRequest(text="настоящие нормы", all_words=True, answer="best"), reg={})
    assert res.hits and all(h["refs"] == [] for h in res.hits)


def test_document_report_lists_who_refers_to_it(lst, ldb):
    doc_id = ldb.execute("SELECT id FROM docs WHERE name LIKE 'СН РК 9.99-01%'").fetchone()[0]
    html = doc_report(ldb, lst, {}, "9.99-01", ids=[doc_id]).read_text(encoding="utf-8")
    assert "На этот документ ссылаются" in html
    assert re.search(r"СН РК 9\.99-05-2026 Ссылки \(тест\)</b> — «СН РК 9\.99-01-2026»: п\. 1\.1", html)
    doc_id = ldb.execute("SELECT id FROM docs WHERE name LIKE 'СН РК 9.99-02%'").fetchone()[0]
    html = doc_report(ldb, lst, {}, "9.99-02", ids=[doc_id]).read_text(encoding="utf-8")
    assert "«СН РК 9.99-02-2020»" in html and "на другую редакцию? проверить" in html
    doc_id = ldb.execute("SELECT id FROM docs WHERE name LIKE 'СН РК 9.99-05%'").fetchone()[0]
    html = doc_report(ldb, lst, {}, "9.99-05", ids=[doc_id]).read_text(encoding="utf-8")
    assert "ссылок на него не найдено" in html


def test_references_list_uses_the_same_matching(lws):
    rc, out = run_tool("ntd_refs.py", "--no-open", "--config", lws["cfg"])
    assert rc == 0, out
    xlsx = Path(re.search(r"^Excel: (.+)$", out, re.M).group(1).strip())
    rows = {r[0]: r for r in openpyxl.load_workbook(xlsx)["Сводка"].iter_rows(min_row=2, values_only=True) if r[0]}
    assert rows["СН РК 9.99-01-2026"][5] == "есть: СН РК 9.99-01-2026 Склады (тест).txt"
    assert rows["СТ РК 9.99-03-2026"][5] == "есть (авто, проверить): ТЕСТ ограждение.txt"
    assert rows["СН РК 9.99-02-2020"][5].startswith("другая редакция?: СН РК 9.99-02-2025")
    assert rows["СН РК 9.99-09-2026"][5] == "нет в библиотеке"


def test_window_card_gets_references(lws):
    app = start_server(lws["cfg"])
    try:
        code, r = jcall(app, "POST", "/api/search", {"q": "склады проектируются", "answer": "best",
                                                     "all_words": True})
        assert code == 200
        hit = next(h for h in r["hits"] if h["clause"] == "1.1" and "Ссылки" in h["label"])
        ref = next(x for x in hit["refs"] if x["desig"] == "СН РК 9.99-01-2026")
        assert ref["lib"] == "есть" and ref["docs"][0]["doc_id"] and ref["docs"][0]["ext"] == ".txt"
    finally:
        stop_server(app)
