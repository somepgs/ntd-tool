# -*- coding: utf-8 -*-
"""
Надёжная индексация (спецификация 08): файл, на котором упал процесс индексации, пропускается; «Пересоздать
индекс» строит новый индекс в отдельном файле, и поиск до конца работает по прежнему; индекс другой версии
даёт понятное сообщение. Библиотеки — маленькие вымышленные TXT-файлы.
"""
from __future__ import annotations

import contextlib
import io
import os
import sqlite3
import sys
import threading
import time
from pathlib import Path

import pytest
from conftest import ROOT, run_tool, write_config

import ntd_index
from ntd_common import NtdError, SCHEMA_VERSION, connect_db, load_settings, parse_query, swap_mark_path
from ntd_search import run_search


def make(tmp_path, names) -> Path:
    lib = tmp_path / "lib"
    lib.mkdir(exist_ok=True)
    for n in names:
        (lib / n).write_text(f"Резервуары для нефтепродуктов. Документ {n}.", encoding="utf-8")
    work = tmp_path / "work"
    work.mkdir(exist_ok=True)
    return write_config(work / "config.ini", lib, work, ocr=False)


def index(cfg, *args) -> str:
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        ntd_index.main(["--config", str(cfg), *args])
    return out.getvalue()


def docs(cfg, db=None) -> list:
    st = load_settings(cfg)
    con = sqlite3.connect(db or st.index_db)
    try:
        return sorted(r[0] for r in con.execute("SELECT name FROM docs"))
    finally:
        con.close()


def new_file(cfg) -> Path:
    st = load_settings(cfg)
    return st.index_db.with_name(st.index_db.name + "-new")


def search(cfg, q="резервуары"):
    st = load_settings(cfg)
    con = connect_db(st)
    try:
        return sorted(h["name"] for h in run_search(con, parse_query(q), 50))
    finally:
        con.close()


# --- А. сбойный файл ---------------------------------------------------------------------------------
CRASH = """
import os, sys
sys.path.insert(0, {root!r})
import ntd_index
real = ntd_index.extract_document
def extract(path, *a, **kw):
    if path.name == "b.txt":
        os._exit(3)                      # процесс индексации «упал» на этом файле
    return real(path, *a, **kw)
ntd_index.extract_document = extract
sys.exit(ntd_index.main(["--config", {cfg!r}] + {args!r}))
"""


def crash_on_b(tmp_path, cfg, *args):
    script = tmp_path / "crash.py"
    script.write_text(CRASH.format(root=str(ROOT), cfg=str(cfg), args=list(args)), encoding="utf-8")
    import subprocess
    p = subprocess.run([sys.executable, str(script)], capture_output=True, timeout=300)
    assert p.returncode == 3


def test_file_that_crashes_indexing_is_skipped_next_time(tmp_path):
    cfg = make(tmp_path, ["a.txt", "b.txt", "c.txt"])
    crash_on_b(tmp_path, cfg)
    assert docs(cfg) == ["a.txt"]                                       # до сбоя успел только a.txt
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert "Индексация прервалась на этом файле" in out and "b.txt" in out, out
    assert docs(cfg) == ["a.txt", "c.txt"]
    con = connect_db(load_settings(cfg))
    (err,) = con.execute("SELECT error FROM failed WHERE path LIKE '%b.txt'").fetchone()
    assert con.execute("SELECT value FROM meta WHERE key='in_progress'").fetchone() is None
    con.close()
    assert "прервалась на этом файле" in err and "--only" in err
    rc, out = run_tool("ntd_index.py", "--config", cfg)                 # файл не менялся — его не мучаем
    assert "к индексации: 0" in out


def test_stop_by_user_does_not_mark_the_file_as_broken(tmp_path, monkeypatch):
    cfg = make(tmp_path, ["a.txt", "b.txt"])
    real = ntd_index.extract_document

    def extract(path, *a, **kw):
        if path.name == "b.txt":
            raise KeyboardInterrupt
        return real(path, *a, **kw)
    monkeypatch.setattr(ntd_index, "extract_document", extract)
    index(cfg)
    monkeypatch.undo()
    out = index(cfg)
    assert "прервалась" not in out and docs(cfg) == ["a.txt", "b.txt"]


# --- Б. пересоздание в новый файл --------------------------------------------------------------------
def test_search_works_on_the_old_index_while_rebuilding(tmp_path, monkeypatch):
    cfg = make(tmp_path, ["a.txt", "b.txt"])
    index(cfg)
    (tmp_path / "lib" / "c.txt").write_text("Резервуары. Новый документ c.txt.", encoding="utf-8")
    reached, release = threading.Event(), threading.Event()
    real = ntd_index.extract_document

    def extract(path, *a, **kw):
        if path.name == "b.txt":
            reached.set()
            release.wait(60)
        return real(path, *a, **kw)
    monkeypatch.setattr(ntd_index, "extract_document", extract)
    out = io.StringIO()

    def rebuild():
        with contextlib.redirect_stdout(out):
            ntd_index.main(["--config", str(cfg), "--force"])
    t = threading.Thread(target=rebuild)
    t.start()
    assert reached.wait(60)
    assert new_file(cfg).exists()
    assert search(cfg) == ["a.txt", "b.txt"]                            # поиск — по прежнему индексу
    release.set()
    t.join(120)
    assert search(cfg) == ["a.txt", "b.txt", "c.txt"]                   # после — по новому
    assert not new_file(cfg).exists()
    st = load_settings(cfg)
    assert not Path(str(st.index_db) + "-wal").exists() or Path(str(st.index_db) + "-wal").stat().st_size == 0


def test_index_busy_at_the_end_of_rebuild_keeps_the_old_one_and_the_next_try_finishes(tmp_path, monkeypatch):
    cfg = make(tmp_path, ["a.txt"])
    index(cfg)
    (tmp_path / "lib" / "b.txt").write_text("Резервуары. Новый документ b.txt.", encoding="utf-8")
    real_replace = ntd_index.os.replace

    def busy(src, dst):
        raise PermissionError("файл занят другим процессом")
    monkeypatch.setattr(ntd_index.os, "replace", busy)
    monkeypatch.setattr(ntd_index.time, "sleep", lambda s: None)
    with pytest.raises(NtdError, match="заменить им прежний не удалось.*Прежний индекс цел"):
        index(cfg, "--force")
    assert not swap_mark_path(load_settings(cfg)).exists()               # отметка замены убрана и при неудаче
    assert search(cfg) == ["a.txt"] and new_file(cfg).exists()          # прежний индекс цел и работает
    monkeypatch.setattr(ntd_index.os, "replace", real_replace)
    read = []
    real = ntd_index.extract_document

    def extract(path, *a, **kw):
        read.append(path.name)
        return real(path, *a, **kw)
    monkeypatch.setattr(ntd_index, "extract_document", extract)
    index(cfg, "--force")
    assert read == []                                                   # повтор не перечитывает файлы
    assert search(cfg) == ["a.txt", "b.txt"] and not new_file(cfg).exists()


def test_searches_wait_while_the_index_is_being_replaced(tmp_path):
    """В Windows файл, открытый поиском, заменить нельзя: пока идёт замена, новые поиски ждут (спецификация 08)."""
    cfg = make(tmp_path, ["a.txt"])
    index(cfg)
    st = load_settings(cfg)
    mark = swap_mark_path(st)
    mark.write_text("1", encoding="utf-8")
    got: list = []
    t = threading.Thread(target=lambda: got.append(search(cfg)))
    t.start()
    t.join(1.0)
    assert t.is_alive() and got == []                                  # ждёт, индекс не открыт
    mark.unlink()
    t.join(10)
    assert got == [["a.txt"]]                                          # замена кончилась — поиск прошёл


def test_when_another_program_holds_the_index_the_window_is_not_kept_waiting(tmp_path, monkeypatch):
    """Файл держит не окно, а другая программа: через SWAP_WAIT секунд отметка снимается — поиски не ждут
    все остальные попытки замены."""
    cfg = make(tmp_path, ["a.txt"])
    index(cfg)
    (tmp_path / "lib" / "b.txt").write_text("Резервуары. Новый документ b.txt.", encoding="utf-8")
    mark, seen = swap_mark_path(load_settings(cfg)), []

    def busy(src, dst):
        seen.append(mark.exists())
        raise PermissionError("файл занят другим процессом")
    monkeypatch.setattr(ntd_index.os, "replace", busy)
    monkeypatch.setattr(ntd_index, "SWAP_WAIT", 0)
    monkeypatch.setattr(ntd_index.time, "sleep", lambda s: None)
    with pytest.raises(NtdError, match="заменить им прежний не удалось"):
        index(cfg, "--force")
    assert seen[0] and not any(seen[1:]) and not mark.exists()


def test_mark_left_by_an_interrupted_replacement_is_not_waited_for(tmp_path):
    cfg = make(tmp_path, ["a.txt"])
    index(cfg)
    mark = swap_mark_path(load_settings(cfg))
    mark.write_text("1", encoding="utf-8")
    old = mark.stat().st_mtime - 3600
    os.utime(mark, (old, old))
    t0 = time.monotonic()
    assert search(cfg) == ["a.txt"] and time.monotonic() - t0 < 5
    index(cfg, "--force")                                              # следующая замена уберёт её сама
    assert not mark.exists()


def test_stopped_rebuild_keeps_the_old_index_and_continues_next_time(tmp_path, monkeypatch):
    cfg = make(tmp_path, ["a.txt", "b.txt", "c.txt"])
    index(cfg)
    before = docs(cfg)
    read = []
    real = ntd_index.extract_document

    def extract(path, *a, **kw):
        read.append(path.name)
        if path.name == "b.txt":
            raise KeyboardInterrupt
        return real(path, *a, **kw)
    monkeypatch.setattr(ntd_index, "extract_document", extract)
    out = index(cfg, "--force")
    assert "поиск работает по прежнему индексу" in out.lower()
    assert docs(cfg) == before and search(cfg) == before                # прежний индекс цел
    assert docs(cfg, new_file(cfg)) == ["a.txt"]
    read.clear()
    monkeypatch.setattr(ntd_index, "extract_document", lambda p, *a, **kw: read.append(p.name) or real(p, *a, **kw))
    out = index(cfg, "--force")
    assert read == ["b.txt", "c.txt"]                                   # продолжено с места остановки
    assert docs(cfg) == ["a.txt", "b.txt", "c.txt"] and not new_file(cfg).exists()


def test_crash_during_rebuild_does_not_loop(tmp_path):
    cfg = make(tmp_path, ["a.txt", "b.txt", "c.txt"])
    index(cfg)
    crash_on_b(tmp_path, cfg, "--force")
    assert docs(cfg) == ["a.txt", "b.txt", "c.txt"]                     # прежний индекс цел
    rc, out = run_tool("ntd_index.py", "--config", cfg, "--force")
    assert "Индексация прервалась на этом файле" in out, out
    assert docs(cfg) == ["a.txt", "c.txt"] and not new_file(cfg).exists()


def test_leftover_new_index_of_another_version_is_started_over(tmp_path):
    cfg = make(tmp_path, ["a.txt"])
    index(cfg)
    con = sqlite3.connect(new_file(cfg))
    con.executescript("CREATE TABLE meta(key TEXT PRIMARY KEY, value TEXT); INSERT INTO meta VALUES('schema', '0');")
    con.commit()
    con.close()
    index(cfg, "--force")
    assert docs(cfg) == ["a.txt"] and not new_file(cfg).exists()


# --- В. номер схемы при открытии индекса ---------------------------------------------------------------
def old_schema(cfg):
    con = sqlite3.connect(load_settings(cfg).index_db)
    con.execute("UPDATE meta SET value='0' WHERE key='schema'")
    con.commit()
    con.close()


def test_index_of_another_version_gives_a_clear_message(tmp_path):
    cfg = make(tmp_path, ["a.txt"])
    index(cfg)
    old_schema(cfg)
    with pytest.raises(NtdError, match="Индекс создан другой версией программы. Нажмите «Индекс» → «Пересоздать индекс»"):
        connect_db(load_settings(cfg))
    rc, out = run_tool("ntd_search.py", "--config", cfg, "резервуары")
    assert rc != 0 and "другой версией программы" in out
    from etalon_synthetic import write_etalon
    write_etalon(tmp_path / "эталон.xlsx")
    rc, out = run_tool("ntd_eval.py", "--config", cfg, "--etalon", tmp_path / "эталон.xlsx", "--no-open")
    assert rc != 0 and "другой версией программы" in out
    rc, out = run_tool("ntd_refs.py", "--config", cfg, "--no-open")
    assert rc != 0 and "другой версией программы" in out
    rc, out = run_tool("ntd_check.py", "--config", cfg)                # проверка установки
    assert "другой версией программы" in out
    new_file(cfg).write_bytes(b"")                                    # пересоздание начато
    with pytest.raises(NtdError, match="Идёт пересоздание индекса под новую версию программы"):
        connect_db(load_settings(cfg))
    index(cfg, "--force")
    assert search(cfg) == ["a.txt"]
    assert SCHEMA_VERSION != "0"


def test_window_explains_index_of_another_version(tmp_path):
    from test_web import jcall, start_server, stop_server
    cfg = make(tmp_path, ["a.txt"])
    index(cfg)
    old_schema(cfg)
    app = start_server(cfg)
    try:
        code, r = jcall(app, "POST", "/api/search", {"q": "резервуары"})
        assert "другой версией программы" in (r.get("error") or " ".join(r.get("errors") or []))
        code, s = jcall(app, "GET", "/api/state")
        assert "другой версией программы" in s["index_error"]
        code, r = jcall(app, "GET", "/api/docs")
        assert "другой версией программы" in (r.get("error") or "")
    finally:
        stop_server(app)
