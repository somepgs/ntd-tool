# -*- coding: utf-8 -*-
"""
Разделы библиотеки (спецификация 01): папка первого уровня внутри папки библиотеки — раздел.

Документы прямо в папке библиотеки — раздел с именем самой этой папки. Разделы определяются по пути
документа в индексе, схема индекса не меняется. В тестовой библиотеке три раздела:
«library» (5 документов в самой папке), «Пожарная безопасность» и «Ошибки» (по одному).
"""
import os
import shutil
import sqlite3
from pathlib import Path

import pytest
from conftest import MAIN_PDF, run_tool, write_config
from test_web import jcall, start_server, stop_server

from ntd_common import (SCHEMA_SQL, connect_db, list_sections, load_settings, match_sections, read_registry,
                        section_doc_ids, section_folder)
import ntd_registry
from ntd_web import add_library_folder, remove_library_folder

FIRE = "Пожарная безопасность"


# --- определение разделов (без индекса) ------------------------------------
def fake_index(rows):
    """Индекс в памяти: rows — (папка библиотеки, путь внутри неё, число фрагментов)."""
    con = sqlite3.connect(":memory:")
    con.row_factory = sqlite3.Row
    con.executescript(SCHEMA_SQL)
    for i, (root, rel, n) in enumerate(rows, 1):
        con.execute("INSERT INTO docs(id, path, root, relpath, name, chunks) VALUES(?,?,?,?,?,?)",
                    (i, f"{root}/{rel}", root, rel, rel.rsplit("/", 1)[-1], n))
    return con


def by_name(sections):
    return {s["name"]: s for s in sections}


def test_section_is_first_folder_of_the_path():
    assert section_folder("oil/СП.pdf") == "oil"
    assert section_folder("oil/резервуары/СП.pdf") == "oil"        # глубже первого уровня — тот же раздел
    assert section_folder("oil\\СП.pdf") == "oil"                   # путь, записанный в Windows
    assert section_folder("СП.pdf") == ""                           # прямо в папке библиотеки


def test_sections_with_document_and_fragment_counts():
    con = fake_index([("/data/norm", "general/a.pdf", 10), ("/data/norm", "general/b.pdf", 5),
                      ("/data/norm", "oil/c.pdf", 7), ("/data/norm", "oil/резервуары/d.pdf", 1),
                      ("/data/norm", "в корне.pdf", 3)])
    secs = list_sections(con)
    assert [s["name"] for s in secs] == ["general", "norm", "oil"]
    s = by_name(secs)
    assert (s["general"]["docs"], s["general"]["chunks"]) == (2, 15)
    assert (s["oil"]["docs"], s["oil"]["chunks"]) == (2, 8)
    assert (s["norm"]["docs"], s["norm"]["chunks"]) == (1, 3)      # документ прямо в папке библиотеки
    assert s["oil"]["key"] == "/data/norm::oil" and s["norm"]["key"] == "/data/norm::"


def test_same_section_name_in_two_library_folders_shows_folder_name():
    con = fake_index([("/data/norm", "general/a.pdf", 1), ("/data/norm", "oil/b.pdf", 1),
                      ("/data/other", "general/c.pdf", 1), ("/data/other", "d.pdf", 1)])
    secs = list_sections(con, ["/data/norm", "/data/other"])
    assert [s["name"] for s in secs] == ["norm/general", "oil", "other", "other/general"]


def test_library_folders_with_the_same_name_show_full_path():
    con = fake_index([("/a/НТД", "general/a.pdf", 1), ("/b/НТД", "general/b.pdf", 1)])
    names = sorted(s["name"] for s in list_sections(con))
    assert names == [os.path.join("/a/НТД", "general"), os.path.join("/b/НТД", "general")]  # путь — как в системе


def test_sections_follow_the_order_of_library_folders():
    con = fake_index([("/z/second", "b/1.pdf", 1), ("/a/first", "x/2.pdf", 1)])
    assert [s["name"] for s in list_sections(con, ["/z/second", "/a/first"])] == ["b", "x"]
    assert [s["name"] for s in list_sections(con, ["/a/first", "/z/second"])] == ["x", "b"]


def test_sections_are_chosen_by_key_or_name():
    con = fake_index([("/data/norm", "general/a.pdf", 1), ("/data/norm", "Объёмы/b.pdf", 1),
                      ("/data/other", "general/c.pdf", 1), ("/data/norm", "d.pdf", 1)])
    secs = list_sections(con)
    found, unknown = match_sections(secs, ["/data/norm::Объёмы"])
    assert [s["name"] for s in found] == ["Объёмы"] and not unknown
    found, _ = match_sections(secs, ["объемы"])                     # без учёта регистра, ё = е
    assert [s["name"] for s in found] == ["Объёмы"]
    found, _ = match_sections(secs, ["NORM/GENERAL"])
    assert [s["name"] for s in found] == ["norm/general"]
    found, _ = match_sections(secs, ["general"])                    # одно имя в двух папках — оба раздела
    assert sorted(s["name"] for s in found) == ["norm/general", "other/general"]
    found, unknown = match_sections(secs, ["norm", "нет такого"])
    assert [s["name"] for s in found] == ["norm"] and unknown == ["нет такого"]


def test_document_ids_of_sections():
    con = fake_index([("/data/norm", "general/a.pdf", 1), ("/data/norm", "oil/b.pdf", 1),
                      ("/data/norm", "oil/c.pdf", 1)])
    assert section_doc_ids(con, []) == (None, [])                   # ничего не выбрано — вся библиотека
    assert section_doc_ids(con, ["oil"]) == ([2, 3], [])
    assert section_doc_ids(con, ["oil", "general"]) == ([1, 2, 3], [])
    assert section_doc_ids(con, ["tmc"]) == ([], ["tmc"])


# --- окно программы: API ----------------------------------------------------
@pytest.fixture(scope="module")
def app(ws):
    a = start_server(ws["cfg"])
    yield a
    stop_server(a)


@pytest.fixture(scope="module")
def secs(app):
    return {s["name"]: s for s in jcall(app, "GET", "/api/state")[1]["sections"]}


def search(app, **body):
    code, r = jcall(app, "POST", "/api/search", body)
    assert code == 200
    return r


def test_state_lists_sections_of_the_test_library(app, secs):
    assert {n: s["docs"] for n, s in secs.items()} == {"library": 5, FIRE: 1, "Ошибки": 1}
    _, state = jcall(app, "GET", "/api/state")
    assert sum(s["chunks"] for s in secs.values()) == state["chunks"]
    assert [s["name"] for s in state["sections"]] == ["library", "Ошибки", FIRE]
    assert all(set(s) >= {"key", "name", "docs", "chunks", "path"} for s in secs.values())


def test_documents_carry_their_section(app, secs):
    _, d = jcall(app, "GET", "/api/docs")
    by_rel = {x["relpath"]: x["section"] for x in d["docs"]}
    assert by_rel[MAIN_PDF] == secs[FIRE]["key"]
    assert by_rel["ТЕСТ docx-версия.docx"] == secs["library"]["key"]


def test_search_only_in_selected_sections(app, secs):
    every = search(app, q="резервуаров")["hits"]
    assert {h["section"]["name"] for h in every} >= {"library", FIRE}
    fire = search(app, q="резервуаров", sections=[secs[FIRE]["key"]])["hits"]
    assert fire and all(h["relpath"].startswith(FIRE + os.sep) for h in fire)
    assert all(h["section"] == {"key": secs[FIRE]["key"], "name": FIRE} for h in fire)
    top = search(app, q="резервуаров", sections=[secs["library"]["key"]])["hits"]
    assert top and all(os.sep not in h["relpath"] for h in top)
    both = search(app, q="резервуаров", sections=[secs["library"]["key"], secs[FIRE]["key"]])["hits"]
    assert len(both) == len(every)
    assert len(search(app, q="резервуаров", sections=[])["hits"]) == len(every)      # «Все»


def test_sections_apply_to_pattern_and_clause_search(app, secs):
    r = search(app, q=r"не менее \d+ м", mode="re", sections=[secs[FIRE]["key"]])
    assert r["hits"] and {h["relpath"] for h in r["hits"]} == {MAIN_PDF}
    r = search(app, clause="4.2.3", sections=[secs["library"]["key"]])
    assert r["hits"] and all(h["section"]["name"] == "library" for h in r["hits"])


def test_sections_and_document_filter_combine(app, secs):
    _, d = jcall(app, "GET", "/api/docs")
    main = next(x["id"] for x in d["docs"] if x["relpath"] == MAIN_PDF)
    r = search(app, q="резервуаров", doc_ids=[main], sections=[secs[FIRE]["key"]])
    assert r["hits"] and {h["doc_id"] for h in r["hits"]} == {main}
    r = search(app, q="резервуаров", doc_ids=[main], sections=[secs["library"]["key"]])
    assert r["hits"] == [] and not r.get("errors")


def test_sections_by_name_and_unknown_section(app):
    r = search(app, q="резервуаров", sections=[FIRE])               # название тоже подходит
    assert r["hits"] and all(h["section"]["name"] == FIRE for h in r["hits"])
    r = search(app, q="резервуаров", sections=["нет такого раздела"])
    assert r["hits"] == [] and "раздел" in " ".join(r["errors"]).lower()


def test_search_says_which_selected_sections_were_not_searched(app, secs):
    r = search(app, q="резервуаров", sections=[secs[FIRE]["key"], "C:\\ai\\norm::oil"])
    assert r["hits"] and all(h["section"]["name"] == FIRE for h in r["hits"])
    assert "oil" in r["note"] and "не искали" in r["note"] and "::" not in r["note"]
    assert r["note"] == "Раздела «oil» нет в индексе, в нём не искали."      # законченное предложение
    r = search(app, q="резервуаров", sections=[secs[FIRE]["key"], "C:\\ai\\norm::oil", "C:\\ai\\norm::gas"])
    assert r["note"] == "Разделов нет в индексе, в них не искали: oil, gas."
    assert search(app, q="резервуаров", sections=[secs[FIRE]["key"]])["note"] == ""


def test_unknown_section_error_shows_a_readable_name(app):
    r = search(app, q="резервуаров", sections=["C:\\ai\\norm::oil"])  # ключ раздела, которого нет в индексе
    err = " ".join(r["errors"])
    assert r["hits"] == [] and "oil" in err and "::" not in err and "norm" not in err


# --- терминал -----------------------------------------------------------------
def test_terminal_search_in_sections(ws):
    rc, out = run_tool("ntd_search.py", "--config", ws["cfg"], "--section", FIRE, "--no-html", "резервуаров")
    assert rc == 0, out
    assert MAIN_PDF in out and "docx-версия" not in out
    rc, out = run_tool("ntd_search.py", "--config", ws["cfg"], "--section", f"library,{FIRE}", "--no-html",
                       "резервуаров")
    assert rc == 0 and MAIN_PDF in out and "docx-версия" in out
    rc, out = run_tool("ntd_search.py", "--config", ws["cfg"], "--section", "tmc", "--no-html", "резервуаров")
    assert rc == 1 and "tmc" in out and FIRE in out                 # подсказка: какие разделы есть


def test_terminal_list_of_documents_in_a_section(ws):
    rc, out = run_tool("ntd_search.py", "--config", ws["cfg"], "--list", "--section", "Ошибки")
    assert rc == 0, out
    assert "ТЕСТ пустой" in out and "docx-версия" not in out


# --- настройки: список папок -------------------------------------------------
@pytest.fixture
def settings_app(ws, tmp_path):
    cfg = tmp_path / "config.ini"
    shutil.copy(ws["cfg"], cfg)
    a = start_server(cfg)
    yield a, cfg, ws["library"]
    stop_server(a)


def library_line(cfg):
    return next(x for x in cfg.read_text(encoding="utf-8").splitlines() if x.startswith("library ="))


def test_add_and_remove_library_folder(settings_app, tmp_path):
    app, cfg, lib = settings_app
    before = cfg.read_text(encoding="utf-8").splitlines()
    extra = tmp_path / "НПА"
    extra.mkdir()
    code, r = jcall(app, "POST", "/api/settings", {"add": str(extra)})
    assert code == 200, r
    assert library_line(cfg) == f"library = {lib} | {extra}"
    after = cfg.read_text(encoding="utf-8").splitlines()
    assert len(after) == len(before) and [a for a, b in zip(before, after) if a != b] == [f"library = {lib}"]
    assert jcall(app, "GET", "/api/state")[1]["library"] == [str(lib), str(extra)]
    code, r = jcall(app, "POST", "/api/settings", {"remove": str(lib)})
    assert code == 200, r
    assert library_line(cfg) == f"library = {extra}"
    assert jcall(app, "GET", "/api/state")[1]["library"] == [str(extra)]


def test_add_folder_errors_are_explained(settings_app, tmp_path):
    app, cfg, lib = settings_app
    before = cfg.read_text(encoding="utf-8")
    for body, words in [({"add": str(tmp_path / "нет такой")}, "не найдена"),
                        ({"add": str(lib)}, "уже есть"),
                        ({"add": str(lib / FIRE)}, "входит"),
                        ({"add": ""}, "укажите"),
                        ({"remove": str(lib)}, "единственн"),
                        ({"remove": str(tmp_path)}, "нет в списке")]:
        code, r = jcall(app, "POST", "/api/settings", body)
        assert code == 409 and words in r["error"].lower(), (body, r)
    assert cfg.read_text(encoding="utf-8") == before                  # при ошибке config.ini не меняется


def test_adding_a_parent_folder_replaces_its_subfolder(settings_app, tmp_path):
    app, cfg, lib = settings_app
    code, r = jcall(app, "POST", "/api/settings", {"add": str(lib.parent)})
    assert code == 200, r
    assert library_line(cfg) == f"library = {lib.parent}"
    assert str(lib) in r["note"]


def make_cfg(tmp_path, library_line):
    """config.ini с произвольной строкой папок — как будто пользователь правил файл сам."""
    cfg = write_config(tmp_path / "config.ini", "X", tmp_path)
    text = cfg.read_text(encoding="utf-8").replace("library = X", library_line)
    cfg.write_text(text, encoding="utf-8")
    return cfg


def test_first_folder_replaces_the_template_folder_that_does_not_exist(tmp_path):
    # Первый запуск: config.ini из шаблона, там папка-пример, которой нет на диске.
    real = tmp_path / "НТД"
    real.mkdir()
    cfg = make_cfg(tmp_path, f"library = {tmp_path / 'нет такой'}")
    parts, note = add_library_folder(load_settings(cfg), str(real))
    assert parts == [str(real)]
    assert library_line(cfg) == f"library = {real}"
    assert "нет такой" in note and "нет на диске" in note
    # Если хотя бы одна папка из списка есть, ничего не выбрасывается без спроса — только предупреждение.
    other = tmp_path / "НПА"
    other.mkdir()
    cfg.write_text(cfg.read_text(encoding="utf-8").replace(f"library = {real}",
                   f"library = {real} | {tmp_path / 'сетевой диск'}"), encoding="utf-8")
    parts, note = add_library_folder(load_settings(cfg), str(other))
    assert parts == [str(real), str(tmp_path / "сетевой диск"), str(other)]
    assert "сетевой диск" in note and "Убрать" in note and "Заменена" not in note


@pytest.mark.parametrize("line", ["Library = {a}", "library: {a}", "  LIBRARY={a}"])
def test_library_line_is_found_in_any_spelling(tmp_path, line):
    a, b = tmp_path / "A", tmp_path / "B"
    a.mkdir(), b.mkdir()
    cfg = make_cfg(tmp_path, line.format(a=a))
    add_library_folder(load_settings(cfg), str(b))
    lines = [x.strip() for x in cfg.read_text(encoding="utf-8").splitlines() if x.strip().lower().startswith("library")]
    assert lines == [f"library = {a} | {b}"]                          # отступ строки, если был, сохраняется
    assert load_settings(cfg).library_raw == [str(a), str(b)]


def test_library_value_on_several_lines_is_replaced_whole(tmp_path):
    a, b = tmp_path / "A", tmp_path / "B"
    a.mkdir(), b.mkdir()
    cfg = make_cfg(tmp_path, f"library = {a} |\n    {b}")
    assert load_settings(cfg).library_raw == [str(a), str(b)]
    remove_library_folder(load_settings(cfg), str(b))
    text = cfg.read_text(encoding="utf-8")
    assert f"library = {a}\n" in text and str(b) not in text
    assert load_settings(cfg).library_raw == [str(a)]


def test_sections_follow_a_changed_folder_list_without_rebuilding(tmp_path):
    # Была папка norm/oil, стала norm: уже прочитанные документы переезжают в новые разделы
    # при обычном обновлении индекса, без пересоздания.
    norm = tmp_path / "norm"
    for rel in ("oil/rus/a.txt", "oil/kz/b.txt", "general/g.txt"):
        f = norm / rel
        f.parent.mkdir(parents=True, exist_ok=True)
        f.write_text("Резервуары для нефтепродуктов. Тестовый текст " + rel, encoding="utf-8")
    work = tmp_path / "work"
    work.mkdir()
    cfg = write_config(work / "config.ini", norm / "oil", work, ocr=False)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    st = load_settings(cfg)
    con = connect_db(st)
    assert sorted(s["name"] for s in list_sections(con, st.library)) == ["kz", "rus"]
    con.close()
    add_library_folder(st, str(norm))
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    assert "к индексации: 1" in out                                   # заново читается только новый файл
    st = load_settings(cfg)
    con = connect_db(st)
    secs = {s["name"]: s for s in list_sections(con, st.library)}
    rel = sorted(r[0].replace("\\", "/") for r in con.execute("SELECT relpath FROM docs"))
    con.close()
    assert sorted(secs) == ["general", "oil"] and secs["oil"]["docs"] == 2
    assert rel == ["general/g.txt", "oil/kz/b.txt", "oil/rus/a.txt"]


@pytest.mark.parametrize("ind", ["    ", "\t"])
def test_indented_keys_keep_their_neighbours(tmp_path, ind):
    # configparser понимает ключи с отступом; соседние строки с тем же отступом — отдельные настройки.
    a, b = tmp_path / "A", tmp_path / "B"
    a.mkdir(), b.mkdir()
    cfg = tmp_path / "config.ini"
    cfg.write_text(f"[paths]\n{ind}library = {a}\n{ind}index_db = {tmp_path / 'my.sqlite'}\n"
                   f"{ind}registry = {tmp_path / 'my.xlsx'}\n", encoding="utf-8")
    add_library_folder(load_settings(cfg), str(b))
    st = load_settings(cfg)
    assert st.library_raw == [str(a), str(b)]
    assert st.index_db == tmp_path / "my.sqlite" and st.registry == tmp_path / "my.xlsx"


@pytest.mark.parametrize("gap", ["; вторая папка:", "", "# ещё одна"])
def test_value_continues_after_blank_and_comment_lines(tmp_path, gap):
    a, b, c = tmp_path / "A", tmp_path / "B", tmp_path / "C"
    for x in (a, b, c):
        x.mkdir()
    cfg = make_cfg(tmp_path, f"library = {a} |\n{gap}\n    {b}")
    assert load_settings(cfg).library_raw == [str(a), str(b)]
    add_library_folder(load_settings(cfg), str(c))
    assert load_settings(cfg).library_raw == [str(a), str(b), str(c)]
    assert f"    {b}" not in cfg.read_text(encoding="utf-8")


def index_txt(tmp_path, files, library):
    """Маленькая библиотека из TXT-файлов и config.ini к ней; возвращает путь к config.ini."""
    for rel in files:
        f = tmp_path / rel
        f.parent.mkdir(parents=True, exist_ok=True)
        f.write_text("Резервуары для нефтепродуктов. Тестовый текст " + rel, encoding="utf-8")
    work = tmp_path / "work"
    work.mkdir(exist_ok=True)
    return write_config(work / "config.ini", library, work, ocr=False)


def sections_of(cfg):
    st = load_settings(cfg)
    con = connect_db(st)
    try:
        return {s["name"]: s["docs"] for s in list_sections(con, st.library)}
    finally:
        con.close()


def test_registry_status_follows_the_document_to_its_new_section(tmp_path):
    # Статус, вписанный человеком в реестр, не теряется, когда документ переезжает в другой раздел.
    import openpyxl
    norm = tmp_path / "norm"
    cfg = index_txt(tmp_path, ["norm/oil/rus/a.txt", "norm/general/g.txt"], norm / "oil")
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    st = load_settings(cfg)
    wb = openpyxl.load_workbook(st.registry)
    ws = wb.worksheets[0]
    row = next(r for r in ws.iter_rows(min_row=2) if r[0].value == str(Path("rus/a.txt")))
    row[2].value, row[3].value, row[4].value = "отменён", "01.12.2026", "проверено вручную"
    wb.save(st.registry)
    add_library_folder(st, str(norm))
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    reg = read_registry(load_settings(cfg))
    key = str(Path("oil/rus/a.txt")).lower()
    assert reg[key]["status"] == "отменён" and reg[key]["source"] == "проверено вручную"
    assert str(Path("rus/a.txt")) not in reg                                     # строка перенесена, а не скопирована
    wb = openpyxl.load_workbook(st.registry)
    rows = [(r[0].value, r[6].value) for r in wb.worksheets[0].iter_rows(min_row=2)]
    assert rows == [(str(Path("oil/rus/a.txt")), "есть"), (str(Path("general/g.txt")), "есть")]


def test_nested_library_folders_do_not_flip_sections(tmp_path):
    # Папка внутри другой папки библиотеки (config.ini правили вручную): файл учитывается один раз,
    # раздел не «прыгает» при каждом обновлении.
    norm = tmp_path / "norm"
    cfg = index_txt(tmp_path, ["norm/oil/rus/a.txt", "norm/oil/kz/b.txt", "norm/general/g.txt"], norm)
    cfg.write_text(cfg.read_text(encoding="utf-8").replace(f"library = {norm}",
                   f"library = {norm / 'oil'} | {norm}"), encoding="utf-8")
    seen = []
    for _ in range(3):
        rc, out = run_tool("ntd_index.py", "--config", cfg)
        assert rc == 0, out
        assert "Файлов: 3" in out
        seen.append(sections_of(cfg))
    assert seen == [{"general": 1, "oil": 2}] * 3
    assert "Папки библиотеки изменились" not in out


def test_unreadable_file_also_moves_to_its_new_section(tmp_path):
    # Файл прочитан, потом испорчен (в индексе осталась прежняя версия), потом изменён список папок.
    import docx
    norm = tmp_path / "norm"
    cfg = index_txt(tmp_path, ["norm/general/g.txt"], norm / "oil")
    bad = norm / "oil" / "rus" / "a.docx"
    bad.parent.mkdir(parents=True)
    d = docx.Document()
    d.add_paragraph("Резервуары для нефтепродуктов.")
    d.save(bad)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    bad.write_bytes(b"not a docx at all")
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc != 0 or "ошиб" in out.lower()
    add_library_folder(load_settings(cfg), str(norm))
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert sections_of(cfg) == {"general": 1, "oil": 1}


def test_offline_folder_with_indexed_documents_is_kept(tmp_path):
    # Единственная папка временно недоступна (сетевой диск), но документы из неё уже в индексе:
    # «Добавить папку…» её не выбрасывает, а подсказывает, как убрать, если она больше не нужна.
    lib = tmp_path / "net"
    cfg = index_txt(tmp_path, ["net/a.txt"], lib)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    lib.rename(tmp_path / "net_offline")
    other = tmp_path / "Мои"
    other.mkdir()
    parts, note = add_library_folder(load_settings(cfg), str(other))
    assert parts == [str(lib), str(other)]
    assert str(lib) in note and "Убрать" in note


def test_rebuild_after_folder_change_keeps_registry_status(tmp_path):
    import openpyxl
    norm = tmp_path / "norm"
    cfg = index_txt(tmp_path, ["norm/oil/rus/a.txt"], norm / "oil")
    assert run_tool("ntd_index.py", "--config", cfg)[0] == 0
    st = load_settings(cfg)
    wb = openpyxl.load_workbook(st.registry)
    next(r for r in wb.worksheets[0].iter_rows(min_row=2) if r[0].value == str(Path("rus/a.txt")))[2].value = "действует"
    wb.save(st.registry)
    add_library_folder(st, str(norm))
    rc, out = run_tool("ntd_index.py", "--config", cfg, "--force")
    assert rc == 0, out
    assert read_registry(load_settings(cfg))[str(Path("oil/rus/a.txt")).lower()]["status"] == "действует"


def test_registry_open_in_excel_postpones_the_move(tmp_path, monkeypatch, capsys):
    # Реестр открыт в Excel (сохранить нельзя): документы остаются в прежних разделах, программа просит
    # закрыть реестр; в следующий раз переносится всё вместе — и документы, и строки реестра.
    import ntd_index
    norm = tmp_path / "norm"
    cfg = index_txt(tmp_path, ["norm/oil/rus/a.txt", "norm/oil/kz/b.txt"], norm / "oil")
    assert run_tool("ntd_index.py", "--config", cfg)[0] == 0
    (norm / "oil" / "kz" / "b.txt").write_text("Изменённый текст про резервуары", encoding="utf-8")
    add_library_folder(load_settings(cfg), str(norm))
    monkeypatch.setattr(ntd_registry, "rename_registry_rows",
                        lambda st, renames: {"moved": 0, "conflicts": [], "error": "реестр нельзя сохранить"})
    ntd_index.main(["--config", str(cfg)])
    assert "Закройте реестр" in capsys.readouterr().out
    assert sections_of(cfg) == {"kz": 1, "rus": 1}                    # в том числе перечитанный b.txt
    monkeypatch.undo()
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    assert sections_of(cfg) == {"oil": 2}


# --- реестр: перенос строк при смене папок библиотеки (третья проверка) -------------------------------
def make_registry(st, rows):
    """Реестр с заданными строками: [(путь, статус)]."""
    import openpyxl
    from ntd_common import REG_HEADERS
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(REG_HEADERS)
    for path, status in rows:
        ws.append([path, "", status, "", "", "", "есть"])
    wb.save(st.registry)


def registry_rows(st):
    import openpyxl
    ws = openpyxl.load_workbook(st.registry).worksheets[0]
    return [(r[0].value, r[2].value or "") for r in ws.iter_rows(min_row=2) if r[0].value]


def test_registry_rows_move_all_at_once(tmp_path):
    from ntd_common import rename_registry_rows
    st = load_settings(make_cfg(tmp_path, "library = X"))
    # цепочка a→b, b→c и обмен d↔e: результат не зависит от порядка
    make_registry(st, [("a", "отменён"), ("b", "действует"), ("d", "изменён"), ("e", "заменён")])
    res = rename_registry_rows(st, {"a": "b", "b": "c", "d": "e", "e": "d"})
    assert res == {"moved": 4, "conflicts": [], "error": ""}
    assert sorted(registry_rows(st)) == [("b", "отменён"), ("c", "действует"), ("d", "заменён"), ("e", "изменён")]


def test_registry_conflict_keeps_both_rows_and_is_reported(tmp_path):
    from ntd_common import rename_registry_rows
    st = load_settings(make_cfg(tmp_path, "library = X"))
    # на новом пути — строка со статусом (конфликт) и пустая строка от прошлых запусков (очищается);
    # две строки одного документа (разный регистр) переносятся вместе
    make_registry(st, [("a", "отменён"), ("new-a", "действует"), ("b", ""), ("B", "отменён"), ("new-b", None)])
    res = rename_registry_rows(st, {"a": "new-a", "b": "new-b"})
    assert res["moved"] == 1 and res["conflicts"] == [("a", "new-a", "строка")]
    assert sorted(registry_rows(st)) == [("a", "отменён"), ("new-a", "действует"), ("new-b", ""), ("new-b", "отменён")]


def test_registry_that_does_not_open_postpones_the_move(tmp_path):
    from ntd_common import rename_registry_rows
    st = load_settings(make_cfg(tmp_path, "library = X"))
    st.registry.write_bytes(b"not an xlsx")
    res = rename_registry_rows(st, {"a": "b"})
    assert res["moved"] == 0 and "не открылся" in res["error"]


def test_chained_moves_keep_each_status_on_its_document(tmp_path):
    # Было: папки НТД/oil и НТД/general; в обеих есть «general/x.txt»-подобные пути. Добавили НТД.
    ntd = tmp_path / "НТД"
    cfg = index_txt(tmp_path, ["НТД/general/x.txt", "НТД/oil/general/x.txt"], ntd / "oil")
    cfg.write_text(cfg.read_text(encoding="utf-8").replace(f"library = {ntd / 'oil'}",
                   f"library = {ntd / 'oil'} | {ntd / 'general'}"), encoding="utf-8")
    assert run_tool("ntd_index.py", "--config", cfg)[0] == 0
    st = load_settings(cfg)
    make_registry(st, [("x.txt", "отменён"), (str(Path("general/x.txt")), "действует")])
    add_library_folder(st, str(ntd))
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    reg = read_registry(load_settings(cfg))
    assert reg[str(Path("general/x.txt")).lower()]["status"] == "отменён"
    assert reg[str(Path("oil/general/x.txt")).lower()]["status"] == "действует"
    assert "x.txt" not in reg


def test_registry_conflict_keeps_the_document_in_its_old_section(tmp_path):
    norm = tmp_path / "norm"
    cfg = index_txt(tmp_path, ["norm/oil/rus/a.txt"], norm / "oil")
    assert run_tool("ntd_index.py", "--config", cfg)[0] == 0
    st = load_settings(cfg)
    make_registry(st, [(str(Path("rus/a.txt")), "отменён"), (str(Path("oil/rus/a.txt")), "действует")])  # старая строка
    add_library_folder(st, str(norm))
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    assert "уже есть другая строка" in out and "oil" in out
    assert sections_of(cfg) == {"rus": 1}                             # пока человек не решит — на старом месте
    assert read_registry(load_settings(cfg))[str(Path("rus/a.txt"))]["status"] == "отменён"


def test_unreadable_new_version_does_not_separate_document_and_registry(tmp_path):
    import docx
    norm = tmp_path / "norm"
    cfg = index_txt(tmp_path, ["norm/general/g.txt"], norm / "oil")
    f = norm / "oil" / "rus" / "a.docx"
    f.parent.mkdir(parents=True)
    d = docx.Document()
    d.add_paragraph("Резервуары для нефтепродуктов.")
    d.save(f)
    assert run_tool("ntd_index.py", "--config", cfg)[0] == 0
    st = load_settings(cfg)
    make_registry(st, [(str(Path("rus/a.docx")), "отменён")])
    add_library_folder(st, str(norm))
    f.write_bytes(b"broken docx")                                      # новая версия файла не открывается
    run_tool("ntd_index.py", "--config", cfg)
    con = connect_db(load_settings(cfg))
    rel = con.execute("SELECT relpath FROM docs WHERE name='a.docx'").fetchone()[0]
    con.close()
    assert rel == str(Path("oil/rus/a.docx"))
    assert registry_rows(load_settings(cfg))[0] == (str(Path("oil/rus/a.docx")), "отменён")
    assert str(Path("rus/a.docx")).lower() not in read_registry(load_settings(cfg))


def test_registry_that_cannot_be_saved_does_not_block_rebuild(tmp_path, monkeypatch, capsys):
    import ntd_index
    norm = tmp_path / "norm"
    cfg = index_txt(tmp_path, ["norm/oil/rus/a.txt"], norm / "oil")
    assert run_tool("ntd_index.py", "--config", cfg)[0] == 0
    add_library_folder(load_settings(cfg), str(norm))
    monkeypatch.setattr(ntd_registry, "rename_registry_rows",
                        lambda st, renames: {"moved": 0, "conflicts": [], "error": "реестр нельзя сохранить"})
    assert ntd_index.main(["--config", str(cfg), "--force"]) in (0, None)
    assert "остаются в прежних разделах" in capsys.readouterr().out
    assert sections_of(cfg) == {"rus": 1}


def test_folder_spelled_in_another_case_is_the_same_folder(tmp_path, monkeypatch, capsys):
    # Как в Windows: «c:\нтд» и «C:\НТД» — одна папка. Имитируем: регистр в путях не важен, NORM и norm —
    # одна папка (ссылка).
    import os
    import ntd_index
    real = tmp_path / "NORM"
    cfg = index_txt(tmp_path, ["NORM/oil/rus/a.txt"], tmp_path / "norm" / "oil")
    if not (tmp_path / "norm").exists():                             # в Windows NORM и norm — уже одна папка
        (tmp_path / "norm").symlink_to(real, target_is_directory=True)
    assert run_tool("ntd_index.py", "--config", cfg)[0] == 0
    st = load_settings(cfg)
    make_registry(st, [(str(Path("rus/a.txt")), "отменён")])
    monkeypatch.setattr(os.path, "normcase", lambda p: str(p).lower())
    add_library_folder(st, str(real))
    assert load_settings(cfg).library_raw == [str(real)]
    ntd_index.main(["--config", str(cfg)])
    out = capsys.readouterr().out
    assert "к индексации: 0" in out and "удалено из индекса: 0" in out, out
    assert read_registry(load_settings(cfg))[str(Path("oil/rus/a.txt")).lower()]["status"] == "отменён"


def test_library_line_is_added_to_an_unusual_paths_section(tmp_path):
    a = tmp_path / "A"
    a.mkdir()
    cfg = tmp_path / "config.ini"
    for text in (f"[paths]   ; где лежат файлы\nindex_db = {tmp_path / 'my.sqlite'}\n",
                 f"[paths]\n    index_db = {tmp_path / 'my.sqlite'}\n    registry = {tmp_path / 'my.xlsx'}\n"):
        cfg.write_text(text, encoding="utf-8")
        add_library_folder(load_settings(cfg), str(a))
        st = load_settings(cfg)
        assert st.library_raw == [str(a)] and st.index_db == tmp_path / "my.sqlite"
        assert cfg.read_text(encoding="utf-8").count("[paths]") == 1


# --- четвёртая проверка: пересоздание, конфликты, ссылки в реестре, совпадение путей ----------------------
def set_status(st, rows):
    """Вписать статусы в существующий реестр: {путь: статус}."""
    import openpyxl
    wb = openpyxl.load_workbook(st.registry)
    for r in wb.worksheets[0].iter_rows(min_row=2):
        if r[0].value in rows:
            r[2].value = rows[r[0].value]
    wb.save(st.registry)


def registry_cannot_be_saved(monkeypatch):
    monkeypatch.setattr(ntd_registry, "rename_registry_rows",
                        lambda st, renames: {"moved": 0, "conflicts": [], "error": "реестр нельзя сохранить"})


@pytest.mark.parametrize("trouble", [KeyboardInterrupt, RuntimeError])
def test_rebuild_that_stops_early_keeps_documents_with_their_registry_rows(tmp_path, monkeypatch, trouble):
    # «Пересоздать индекс» при открытом реестре: документы остаются в прежних разделах. Если пересоздание
    # прервали или документ не прочитался, решение не теряется — в следующий раз документ переедет вместе
    # со своей строкой реестра.
    import ntd_index
    norm = tmp_path / "norm"
    cfg = index_txt(tmp_path, ["norm/oil/rus/a.txt", "norm/oil/rus/b.txt"], norm / "oil")
    assert run_tool("ntd_index.py", "--config", cfg)[0] == 0
    st = load_settings(cfg)
    set_status(st, {str(Path("rus/a.txt")): "отменён", str(Path("rus/b.txt")): "действует"})
    add_library_folder(st, str(norm))
    registry_cannot_be_saved(monkeypatch)
    real = ntd_index.extract_document

    def extract(path, *a, **kw):
        if path.name == "b.txt":
            raise trouble("сбой")
        return real(path, *a, **kw)
    monkeypatch.setattr(ntd_index, "extract_document", extract)
    ntd_index.main(["--config", str(cfg), "--force"])
    assert sections_of(cfg) == {"rus": 2}                              # оба пока на прежнем месте
    monkeypatch.undo()
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc in (0, 2), out
    assert sections_of(cfg) == {"oil": 2}
    reg = read_registry(load_settings(cfg))
    assert reg[str(Path("oil/rus/a.txt")).lower()]["status"] == "отменён"
    assert reg[str(Path("oil/rus/b.txt")).lower()]["status"] == "действует"
    assert str(Path("rus/b.txt")).lower() not in reg


def test_emptied_registry_row_does_not_shift_links_of_other_rows(tmp_path):
    # Пустая строка, оставшаяся на новом пути от прошлых запусков, очищается, а не удаляется: ссылки
    # в колонке «Чем подтверждён статус» остаются у своих документов.
    import openpyxl
    from ntd_common import REG_HEADERS, rename_registry_rows
    st = load_settings(make_cfg(tmp_path, "library = X"))
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(REG_HEADERS)
    ws.append(["new-a", "", "", "", "", "", "файл не найден"])
    ws.append(["a", "", "действует", "", "источник A", "", "есть"])
    ws.append(["b", "", "отменён", "", "источник B", "", "есть"])
    ws["E3"].hyperlink = "https://example.org/A"
    ws["E4"].hyperlink = "https://example.org/B"
    wb.save(st.registry)
    assert rename_registry_rows(st, {"a": "new-a"})["moved"] == 1
    ws = openpyxl.load_workbook(st.registry).worksheets[0]
    links = {r[0].value: (r[4].value, r[4].hyperlink.target if r[4].hyperlink else None)
             for r in ws.iter_rows(min_row=2) if r[0].value}
    assert links == {"new-a": ("источник A", "https://example.org/A"), "b": ("источник B", "https://example.org/B")}
    assert read_registry(st)["new-a"]["status"] == "действует"


def test_registry_conflict_message_asks_only_where_a_decision_is_needed(tmp_path):
    # Цепочка: x.txt → general/x.txt, general/x.txt → oil/general/x.txt, а на oil/general/x.txt — старая
    # строка со статусом. Решать человеку нужно только о ней; x.txt ждёт и переедет сам.
    from ntd_common import rename_registry_rows
    from ntd_registry import move_documents
    st = load_settings(make_cfg(tmp_path, "library = X"))
    make_registry(st, [("x.txt", "отменён"), ("general/x.txt", "действует"), ("oil/general/x.txt", "заменён")])
    res = rename_registry_rows(st, {"x.txt": "general/x.txt", "general/x.txt": "oil/general/x.txt"})
    assert res["moved"] == 0
    assert sorted(res["conflicts"]) == [("general/x.txt", "oil/general/x.txt", "строка"),
                                        ("x.txt", "general/x.txt", "очередь")]
    make_registry(st, [("x.txt", "отменён"), ("general/x.txt", "действует"), ("oil/general/x.txt", "заменён")])
    plan = move_documents(st, {"k1": ("R", "x.txt", "general/x.txt"),
                               "k2": ("R", "general/x.txt", "oil/general/x.txt")}, {})
    assert plan.stay == {"k1", "k2"} and not plan.wait
    decide, wait = plan.note.split("\n")
    assert "«general/x.txt» → «oil/general/x.txt»" in decide and "x.txt» → «general" not in decide
    assert "«x.txt» → «general/x.txt»" in wait and "сам" in wait


def test_two_documents_moving_to_one_registry_row_are_explained(tmp_path):
    from ntd_common import rename_registry_rows
    st = load_settings(make_cfg(tmp_path, "library = X"))
    make_registry(st, [("a", "отменён"), ("b", "действует")])
    res = rename_registry_rows(st, {"a": "c", "b": "C"})
    assert sorted(res["conflicts"]) == [("a", "c", "два"), ("b", "C", "два")]


@pytest.mark.parametrize("why", ["conflict", "excel"])
def test_new_document_with_the_path_of_a_staying_document_waits(tmp_path, monkeypatch, capsys, why):
    # norm/oil/rus/a.txt остаётся в прежнем разделе (путь в библиотеке «rus/a.txt»), а после добавления norm
    # тот же путь получил бы другой файл — norm/rus/a.txt. Он подождёт: иначе два документа делили бы одну
    # строку реестра (и статус одного показывался бы у другого).
    import ntd_index
    norm = tmp_path / "norm"
    cfg = index_txt(tmp_path, ["norm/oil/rus/a.txt"], norm / "oil")
    assert run_tool("ntd_index.py", "--config", cfg)[0] == 0
    st = load_settings(cfg)
    if why == "conflict":
        make_registry(st, [(str(Path("rus/a.txt")), "отменён"), (str(Path("oil/rus/a.txt")), "действует")])
    else:
        make_registry(st, [(str(Path("rus/a.txt")), "отменён")])
        registry_cannot_be_saved(monkeypatch)
    other = norm / "rus" / "a.txt"
    other.parent.mkdir(parents=True)
    other.write_text("Другой документ про резервуары", encoding="utf-8")
    add_library_folder(st, str(norm))
    for force in ([], ["--force"]):
        ntd_index.main(["--config", str(cfg), *force])
        out = capsys.readouterr().out
        assert "пока не добавлен" in out and str(Path("rus/a.txt")) in out, out
        con = connect_db(load_settings(cfg))
        paths = [r[0] for r in con.execute("SELECT path FROM docs")]
        con.close()
        assert paths == [str(norm / "oil" / "rus" / "a.txt")]
        reg = read_registry(load_settings(cfg))
        assert reg[str(Path("rus/a.txt")).lower()]["status"] == "отменён"
    monkeypatch.undo()
    if why == "excel":                                                 # реестр закрыли — всё на своих местах
        rc, out = run_tool("ntd_index.py", "--config", cfg)
        assert rc == 0, out
        reg = read_registry(load_settings(cfg))
        assert reg[str(Path("oil/rus/a.txt")).lower()]["status"] == "отменён"
        assert reg[str(Path("rus/a.txt")).lower()]["status"] == ""
        assert sections_of(cfg) == {"oil": 1, "rus": 1}
