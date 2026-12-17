# -*- coding: utf-8 -*-
"""
DjVu (спецификация 12, раздел Г): DjVuLibre → PDF-копия → обычный разбор PDF; без DjVuLibre — «Не прочитаны».
Везде (и в Windows без DjVuLibre) — на заготовках: страницы-картинки и вывод djvutxt из tests/make_test_docs.py
вместо программ DjVuLibre. Где DjVuLibre есть (автотест Linux: пакет djvulibre-bin) — ещё и настоящие .djvu.
"""
from __future__ import annotations

import json
import os
from pathlib import Path

import make_test_docs as mtd
import pytest
from conftest import write_config

import ntd_formats
import ntd_index
from ntd_common import NtdError, connect_db, load_settings, pdf_file
from ntd_formats import (BAD_DJVULIBRE, DJVU_INDIRECT, DJVU_PAGES_SKIPPED, DJVU_SOURCE, NO_DJVULIBRE, NOT_DJVU,
                         UNREAD_PAGES, UNREAD_PROGRAM, NeedProgram, djvu_kind, find_djvulibre, parse_djvutxt, unread_files)
from ntd_search import SearchRequest, build_html, search

REAL = mtd.djvulibre_tools()
needs_djvulibre = pytest.mark.skipif(not REAL, reason="нет программ DjVuLibre (cjb2, djvused, djvm, djvutxt, ddjvu)")


# ---- разбор вывода djvutxt ------------------------------------------------------------------------------
def test_djvutxt_lines_with_escapes_nesting_and_empty_pages():
    data = ('(page 0 0 1000 2000\n'
            ' (column 0 0 1000 2000 (region 0 0 1000 2000 (para 0 0 1000 2000\n'
            '  (line 10 1900 500 1950 "4.2.3 Пункт \\"в кавычках\\" \\\\ косая")\n'
            '  (line 10 1800 400 1850 "\\320\\221\\320\\276\\321\\200\\321\\202")))))\n'
            '()\n'
            '(page 0 0 800 600 "две\\nстроки")\n').encode("utf-8")
    pages = parse_djvutxt(data)
    assert len(pages) == 3 and pages[1] is None
    w, h, lines = pages[0]
    assert (w, h) == (1000, 2000)
    assert lines[0] == (10, 1900.0, 500, 1950.0, '4.2.3 Пункт "в кавычках" \\ косая')
    assert lines[1][4] == "Борт"                          # восьмеричная запись UTF-8 — как у DjVuLibre
    assert [x[4] for x in pages[2][2]] == ["две", "строки"]  # текст без строк — делится по высоте
    assert pages[2][2][0][1] > pages[2][2][1][1]            # первая строка — выше (DjVu считает снизу)


def test_djvutxt_from_generator_round_trip():
    _pdf, layer = mtd.djvu_page_pdf()
    pages = parse_djvutxt(mtd.djvutxt_output(layer))
    assert [p is None for p in pages] == [False, True, False]
    assert pages[2][2][0][4] == "Қазақша жол: қойманың ауданы 120 м2"


def test_djvu_kind_by_header(tmp_path):
    def f(name, data):
        p = tmp_path / name
        p.write_bytes(data)
        return djvu_kind(p)
    assert f("one.djvu", b"AT&TFORM\x00\x00\x10\x00DJVUINFO" + b"\x00" * 16) == "page"
    assert f("book.djvu", b"AT&TFORM\x00\x00\x10\x00DJVMDIRM\x00\x00\x00\x10\x81" + b"\x00" * 16) == "bundled"
    assert f("main.djvu", b"AT&TFORM\x00\x00\x10\x00DJVMDIRM\x00\x00\x00\x10\x01" + b"\x00" * 16) == "indirect"
    assert f("text.djvu", "просто текст".encode("utf-8")) == ""


# ---- где DjVuLibre ----------------------------------------------------------------------------------------
def _fake_tools(folder: Path) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    for name in ("djvutxt", "ddjvu"):
        (folder / (name + (".exe" if os.name == "nt" else ""))).write_bytes(b"")
    return folder


def test_find_djvulibre_setting_and_messages(tmp_path, monkeypatch):
    tools = _fake_tools(tmp_path / "Программы" / "DjVuLibre")
    assert find_djvulibre(str(tools)) == (tools, "")
    empty = tmp_path / "пусто"
    empty.mkdir()
    d, why = find_djvulibre(str(empty))
    assert d is None and why == BAD_DJVULIBRE.format(dir=empty)
    monkeypatch.setattr(ntd_formats.shutil, "which", lambda name: None)
    monkeypatch.setattr(ntd_formats, "DJVULIBRE_DIRS", (str(tmp_path / "нет"),))
    d, why = find_djvulibre("")
    assert d is None and why == NO_DJVULIBRE
    assert "администратор" in why and "[formats] djvulibre" in why


# ---- чтение на заготовках (везде) -----------------------------------------------------------------------
@pytest.fixture
def fake_djvulibre(tmp_path, monkeypatch):
    """Подмена DjVuLibre: картинки страниц и djvutxt — из генератора; считает, сколько раз «запускалась»."""
    tools = _fake_tools(tmp_path / "DjVuLibre")
    calls = {"images": 0, "text": 0}
    pdf, layer = mtd.djvu_page_pdf()
    data = pdf.tobytes()

    def images(_tools, _tmp):
        import pymupdf
        calls["images"] += 1
        return pymupdf.open("pdf", data)

    def text(_tools, _tmp):
        calls["text"] += 1
        return mtd.djvutxt_output(layer)
    monkeypatch.setattr(ntd_formats, "_djvu_images", images)
    monkeypatch.setattr(ntd_formats, "_djvu_text", text)
    return tools, calls


def _djvu_lib(tmp_path, tools: Path | None, name="ТЕСТ Қазақ кітабы.djvu"):
    lib, work = tmp_path / "lib", tmp_path / "work"
    lib.mkdir(exist_ok=True)
    work.mkdir(exist_ok=True)
    (lib / name).write_bytes(b"AT&TFORM\x00\x00\x10\x00DJVMDIRM\x00\x00\x00\x10\x81" + os.urandom(64))
    cfg = write_config(work / "config.ini", lib, work, ocr=False)
    if tools is not None:
        with open(cfg, "a", encoding="utf-8") as f:
            f.write(f"\n[formats]\ndjvulibre = {tools}\n")
    return lib, work, cfg


def test_djvu_is_read_through_pdf_copy(tmp_path, fake_djvulibre, capsys):
    tools, calls = fake_djvulibre
    lib, work, cfg = _djvu_lib(tmp_path, tools)
    assert ntd_index.main(["--config", str(cfg)]) == 0
    st = load_settings(cfg)
    con = connect_db(st)
    try:
        d = dict(con.execute("SELECT * FROM docs").fetchone())
        assert d["ext"] == ".djvu" and d["pages"] == 3
        copy = Path(d["copy"])
        assert copy.parent == work / "копии_для_чтения" and copy.suffix == ".pdf" and copy.is_file()
        assert pdf_file(d) == str(copy)
        assert d["warnings"].startswith("DjVu читается через PDF-копию")
        rows = [dict(r) for r in con.execute("SELECT * FROM chunks ORDER BY seq")]
        r = next(x for x in rows if x["text"].startswith("4.2.3"))
        assert r["clause"] == "4.2.3" and r["page"] == 1 and r["kind"] == "text"
        assert "1" in json.loads(r["spans"])                     # координаты на странице копии — для подсветки
        assert not any("[КАРТИНКА (стр. 1)" in x["text"] for x in rows)   # картинка страницы под текстом — не вставка
        assert any("[КАРТИНКА (стр. 2)" in x["text"] for x in rows)       # страница без текста, OCR выключен
        assert any("Қазақша жол" in x["text"] for x in rows)              # казахские буквы текстового слоя
        res = search(con, st, SearchRequest(text="ширина проезда вдоль навеса"))
        h = res.hits[0]
        assert h["name"].endswith(".djvu") and h["page"] == 1 and h["source"] == DJVU_SOURCE
        report = build_html(res, "ширина проезда вдоль навеса", st).read_text(encoding="utf-8")
        assert "Копия для чтения из DjVu, стр. 1:" in report and "Оригинал, стр." not in report
    finally:
        con.close()
    assert calls == {"images": 1, "text": 1}
    # «Пересоздать индекс»: копия неизменившегося файла берётся готовой — DjVuLibre не запускается
    assert ntd_index.main(["--config", str(cfg), "--force"]) == 0
    assert calls == {"images": 1, "text": 1}
    # файл убрали из библиотеки — его копия тоже убирается
    (lib / "ТЕСТ Қазақ кітабы.djvu").unlink()
    assert ntd_index.main(["--config", str(cfg)]) == 0
    assert not copy.exists()


def test_djvu_waits_for_djvulibre_and_is_read_when_it_appears(tmp_path, fake_djvulibre, monkeypatch, capsys):
    tools, calls = fake_djvulibre
    lib, work, cfg = _djvu_lib(tmp_path, None)
    monkeypatch.setattr(ntd_formats, "find_djvulibre", lambda setting="": (None, NO_DJVULIBRE))
    assert ntd_index.main(["--config", str(cfg)]) == 0
    assert "нужна программа или библиотека: 1" in capsys.readouterr().out
    st = load_settings(cfg)
    con = connect_db(st)
    try:
        assert [(x["name"], x["kind"]) for x in unread_files(con, st.library)] == \
            [("ТЕСТ Қазақ кітабы.djvu", UNREAD_PROGRAM)]
        assert unread_files(con, st.library)[0]["reason"] == NO_DJVULIBRE
    finally:
        con.close()
    monkeypatch.setattr(ntd_formats, "find_djvulibre", lambda setting="": (tools, ""))
    assert ntd_index.main(["--config", str(cfg)]) == 0                # обычное обновление, не «Пересоздать»
    con = connect_db(st)
    try:
        # DjVu прочитан; в «Не прочитаны» осталась только его страница-скан без OCR (спецификация 03, 03.5)
        (x,) = unread_files(con, st.library)
        assert x["kind"] == UNREAD_PAGES and x["reason"].startswith("стр. 2: OCR выключен")
        assert con.execute("SELECT pages FROM docs").fetchone()[0] == 3
    finally:
        con.close()


def test_indirect_djvu_is_explained(tmp_path):
    p = tmp_path / "главный.djvu"
    p.write_bytes(b"AT&TFORM\x00\x00\x10\x00DJVMDIRM\x00\x00\x00\x10\x01" + b"\x00" * 16)
    with pytest.raises(NtdError) as e:
        ntd_formats.extract_djvu(p, ntd_index.ExtractOptions(), extract_pdf=ntd_index.extract_pdf)
    assert str(e.value) == DJVU_INDIRECT.format(name="главный.djvu") and "djvmcvt -b" in str(e.value)
    bad = tmp_path / "не djvu.djvu"
    bad.write_text("просто текст", encoding="utf-8")
    with pytest.raises(NtdError, match="не удалось открыть файл DjVu"):
        ntd_formats.extract_djvu(bad, ntd_index.ExtractOptions(), extract_pdf=ntd_index.extract_pdf)


def test_djvu_without_djvulibre_needs_program(tmp_path, monkeypatch):
    monkeypatch.setattr(ntd_formats, "find_djvulibre", lambda setting="": (None, NO_DJVULIBRE))
    p = tmp_path / "книга.djvu"
    p.write_bytes(b"AT&TFORM\x00\x00\x10\x00DJVUINFO" + b"\x00" * 16)
    with pytest.raises(NeedProgram):
        ntd_formats.extract_djvu(p, ntd_index.ExtractOptions(), extract_pdf=ntd_index.extract_pdf)


def test_reused_copy_keeps_its_warnings(tmp_path, fake_djvulibre, monkeypatch):
    """Предупреждение о пропущенных страницах записано в копию: у готовой копии (при «Пересоздать индекс») оно
    остаётся, а не пропадает."""
    tools, calls = fake_djvulibre
    monkeypatch.setattr(ntd_formats, "_djvu_text", lambda _t, _tmp: b"()\n()\n")   # 2 страницы текста на 3 картинки
    lib, work, cfg = _djvu_lib(tmp_path, tools)
    for args in ([], ["--force"]):
        assert ntd_index.main(["--config", str(cfg), *args]) == 0
        con = connect_db(load_settings(cfg))
        try:
            warnings = con.execute("SELECT warnings FROM docs").fetchone()[0]
        finally:
            con.close()
        assert DJVU_PAGES_SKIPPED in warnings
    assert calls["images"] == 1                                # второй раз копия взята готовой


def test_copy_is_made_again_when_missing_and_unused_copies_are_removed(tmp_path, fake_djvulibre):
    tools, calls = fake_djvulibre
    lib, work, cfg = _djvu_lib(tmp_path, tools)
    assert ntd_index.main(["--config", str(cfg)]) == 0
    copies = work / "копии_для_чтения"
    copy = next(copies.glob("*.pdf"))
    # папку индекса перенесли без копий — обычное «Обновить индекс» делает копию заново
    copy.unlink()
    (copies / "чужая.pdf").write_bytes(b"%PDF-1.4")             # копия документа, которого больше нет
    (copies / "djvu_прерванный").mkdir()                       # временная папка прерванного перевода
    assert ntd_index.main(["--config", str(cfg)]) == 0
    assert calls["images"] == 2 and copy.is_file()
    assert sorted(x.name for x in copies.iterdir()) == [copy.name]
    con = connect_db(load_settings(cfg))
    try:
        assert con.execute("SELECT copy FROM docs").fetchone()[0] == str(copy)
    finally:
        con.close()


def test_copies_never_land_in_the_library(tmp_path, fake_djvulibre):
    """Индекс внутри папки библиотеки: копии для чтения не читаются как документы. Сравнение редакций DjVu
    кладёт копии рядом с индексом, а не рядом с файлами библиотеки."""
    import ntd_diff
    tools, _calls = fake_djvulibre
    lib, work, cfg = _djvu_lib(tmp_path, tools)
    _djvu_lib(tmp_path, tools, name="ТЕСТ новая редакция.djvu")
    inner = lib / "служебное"
    text = cfg.read_text(encoding="utf-8").replace(str(work / "ntd_index.sqlite"), str(inner / "ntd_index.sqlite"))
    cfg.write_text(text, encoding="utf-8")
    for _ in range(2):
        assert ntd_index.main(["--config", str(cfg)]) == 0
    con = connect_db(load_settings(cfg))
    try:
        paths = [r[0] for r in con.execute("SELECT path FROM docs")]
        assert sum(p.endswith(".djvu") for p in paths) == 2 and not any("копии_для_чтения" in p for p in paths)
    finally:
        con.close()
    assert len(list((inner / "копии_для_чтения").glob("*.pdf"))) == 2
    cfg.write_text(text.replace(str(inner / "ntd_index.sqlite"), str(work / "ntd_index.sqlite")), encoding="utf-8")
    assert ntd_diff.main([str(lib / "ТЕСТ Қазақ кітабы.djvu"), str(lib / "ТЕСТ новая редакция.djvu"),
                          "--config", str(cfg), "--no-open"]) == 0
    assert len(list((work / "копии_для_чтения").glob("*.pdf"))) == 2
    assert not (lib / "копии_для_чтения").exists()


def test_djvulibre_that_hangs_or_fails_is_explained(tmp_path, monkeypatch):
    import subprocess

    def hang(*a, **k):
        raise subprocess.TimeoutExpired(a[0], k.get("timeout"))
    monkeypatch.setattr(ntd_formats.subprocess, "run", hang)
    with pytest.raises(NtdError, match="не ответила за 60 мин"):
        ntd_formats._run(["ddjvu"], tmp_path)

    def fail(*a, **k):
        return subprocess.CompletedProcess(a[0], 10, b"", b"ddjvu: some warning\nddjvu: corrupted chunk\n")
    monkeypatch.setattr(ntd_formats.subprocess, "run", fail)
    with pytest.raises(NtdError) as e:
        ntd_formats._run(["ddjvu"], tmp_path)
    assert str(e.value).startswith(NOT_DJVU) and "corrupted chunk" in str(e.value)


def test_window_opens_djvu_copy(tmp_path, fake_djvulibre):
    """Окно: у результата из DjVu — PDF-копия (/file/<id> отдаёт её) и картинка участка страницы."""
    from test_web import jcall, start_server, stop_server
    tools, _calls = fake_djvulibre
    _lib, _work, cfg = _djvu_lib(tmp_path, tools)
    assert ntd_index.main(["--config", str(cfg)]) == 0
    app = start_server(cfg)
    try:
        _, d = jcall(app, "GET", "/api/docs")
        doc = d["docs"][0]
        assert doc["pdf"] is True and doc["copy"] is True
        _, r = jcall(app, "POST", "/api/search", {"q": "ширина проезда вдоль навеса", "answer": "best"})
        h = r["hits"][0]
        assert h["pdf"] is True and h["copy"] is True and h["images"][0] == 1 and h["source"] == DJVU_SOURCE
        import urllib.request
        url = f"http://127.0.0.1:{app.port}/file/{h['doc_id']}?t={app.token}"
        with urllib.request.urlopen(url) as resp:
            assert resp.headers["Content-Type"] == "application/pdf"
            assert "inline" in resp.headers["Content-Disposition"]
            assert resp.read(5) == b"%PDF-"
        url = (f"http://127.0.0.1:{app.port}/api/snapshot?chunk={h['id']}&i=0&q="
               f"{urllib.request.quote('ширина проезда')}&t={app.token}")
        with urllib.request.urlopen(url) as resp:
            assert resp.headers["Content-Type"] == "image/png"
    finally:
        stop_server(app)


def test_installation_check_says_where_djvulibre_is(tmp_path, monkeypatch):
    from ntd_formats import format_lines
    _lib, _work, cfg = _djvu_lib(tmp_path, None)
    st = load_settings(cfg)
    monkeypatch.setattr(ntd_formats, "find_djvulibre", lambda setting="": (None, NO_DJVULIBRE))
    lines = dict((t.split(":")[0], (lvl, t)) for lvl, t in format_lines(st))
    assert lines["DjVu"][0] == "warn" and "Не прочитаны" in lines["DjVu"][1]
    monkeypatch.setattr(ntd_formats, "find_djvulibre", lambda setting="": (Path("C:/DjVuLibre"), ""))
    lines = dict((t.split(":")[0], (lvl, t)) for lvl, t in format_lines(st))
    assert lines["DjVu"][0] == "ok"


# ---- настоящая DjVuLibre (автотест Linux) -----------------------------------------------------------------
@pytest.mark.skipif(not (os.environ.get("GITHUB_ACTIONS") and os.name == "posix"),
                    reason="только автотест Linux на GitHub: там DjVuLibre ставится шагом в tests.yml")
def test_ci_linux_has_djvulibre():
    """Чтобы тесты с настоящей DjVuLibre ниже не пропускались молча, если шаг установки сломается."""
    assert REAL, "в автотесте Linux нет программ DjVuLibre — проверьте шаг «Поставить DjVuLibre» в tests.yml"


@needs_djvulibre
def test_real_djvu_with_text_layer_and_kazakh_name(tmp_path):
    lib, work = tmp_path / "lib", tmp_path / "work"
    lib.mkdir()
    work.mkdir()
    mtd.build_djvu(lib / "ТЕСТ Қазақ кітабы.djvu")
    cfg = write_config(work / "config.ini", lib, work, ocr=False)
    assert ntd_index.main(["--config", str(cfg)]) == 0
    st = load_settings(cfg)
    con = connect_db(st)
    try:
        d = dict(con.execute("SELECT * FROM docs").fetchone())
        assert d["pages"] == 3 and Path(d["copy"]).is_file()
        texts = [r[0] for r in con.execute("SELECT text FROM chunks ORDER BY seq")]
        assert any(t.startswith("4.2.3 Расстояние от склада вымышленных изделий до бытовки 25 м") for t in texts)
        assert any("Қазақша жол: қойманың ауданы 120 м2" in t for t in texts)
    finally:
        con.close()


@needs_djvulibre
def test_real_indirect_djvu_pages_are_separate_documents(tmp_path):
    lib, work = tmp_path / "lib", tmp_path / "work"
    lib.mkdir()
    work.mkdir()
    mtd.build_djvu(lib / "главный.djvu", indirect=True)
    cfg = write_config(work / "config.ini", lib, work, ocr=False)
    assert ntd_index.main(["--config", str(cfg)]) == 2              # главный файл — «не открылся», с советом
    st = load_settings(cfg)
    con = connect_db(st)
    try:
        un = {x["name"]: x["reason"] for x in unread_files(con, st.library)}
        assert un["главный.djvu"] == DJVU_INDIRECT.format(name="главный.djvu")
        assert con.execute("SELECT COUNT(*) FROM docs").fetchone()[0] == 3     # страницы — отдельными документами
    finally:
        con.close()


@needs_djvulibre
def test_real_djvutxt_prints_every_page_even_without_text(tmp_path):
    """djvutxt печатает «()» и для страницы без текстового слоя, и в конце книги: число страниц текста совпадает
    с числом картинок, и текстовый слой не теряется из-за пустой последней страницы."""
    import subprocess
    lib = tmp_path / "lib"
    lib.mkdir()
    book = lib / "книга.djvu"
    mtd.build_djvu(book, lines_by_page=[["4.2.3 Первая страница 25 м"], ["вторая"], ["третья"]])
    subprocess.run(["djvused", "-e", "select 3; remove-txt", "-s", book.name], cwd=lib, check=True)
    pages = parse_djvutxt(subprocess.run(["djvutxt", "--detail=line", book.name], cwd=lib,
                                         capture_output=True, check=True).stdout)
    assert len(pages) == 3 and pages[2] is None and pages[0] is not None
    tools, _ = find_djvulibre()
    out = tmp_path / "копия.pdf"
    assert ntd_formats.djvu_to_pdf(book, out, tools) == []
    import pymupdf
    with pymupdf.open(out) as d:
        assert d.page_count == 3 and "4.2.3 Первая страница 25 м" in d[0].get_text()
