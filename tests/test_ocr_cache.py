# -*- coding: utf-8 -*-
"""
Кэш распознанного (спецификация 03, часть 03.6; ADR 0017): страница-скан распознаётся один раз, повторная
индексация и новая версия программы берут текст из кэша; другой вариант OCR — распознаёт заново; кэш без картинок
и не мешает индексации, если он недоступен.
"""
from __future__ import annotations

import re
import sqlite3
from pathlib import Path

import pymupdf
import pytest
from conftest import ROOT, run_tool, write_config

import make_test_docs as m
import ntd_cache
import ntd_index
from ntd_common import load_settings
from test_scans import LAYER_BLOCKS, TABLE_SCAN_HTML

TESSDATA = ROOT / "tessdata"
pytestmark = pytest.mark.skipif(not (TESSDATA / "rus.traineddata").exists(), reason="нет файлов языков OCR")


@pytest.fixture(scope="module")
def lib(tmp_path_factory):
    root = tmp_path_factory.mktemp("cache")
    lib = root / "library"
    lib.mkdir()
    src = root / "исходник.pdf"
    m.story_pdf(m.blocks_html(LAYER_BLOCKS), header="ТЕСТ 9.99-997-2026 (тестовый скан)").save(src)
    m.build_partly_scanned_pdf(src, lib / "ТЕСТ сканы вперемешку.pdf")
    m.story_pdf(TABLE_SCAN_HTML, header="ТЕСТ 9.99-996-2026 (тестовый скан с таблицей)").save(src)
    m.build_scan_pdf(src, lib / "ТЕСТ скан с таблицей.pdf", pages=1)
    return {"root": root, "library": lib}


def _opts(cache=None, **kw):
    return ntd_index.ExtractOptions(ocr=True, langs="rus+eng", tessdata=str(TESSDATA), ocr_cache=cache, **kw)


def _same(a: dict, b: dict) -> bool:
    keys = ("chunks", "page_stats", "tables", "unread_pages", "images")
    return all(a[k] == b[k] for k in keys)


def test_cached_page_gives_the_same_result(lib, tmp_path):
    """Из кэша — те же фрагменты, таблицы и пометки, что при распознавании и без кэша."""
    pdf = lib["library"] / "ТЕСТ скан с таблицей.pdf"
    plain = ntd_index.extract_pdf(pdf, _opts())
    cache = ntd_cache.OcrCache(tmp_path / "кэш", ntd_cache.ocr_variant("rus+eng", str(TESSDATA), 300))
    try:
        first = ntd_index.extract_pdf(pdf, _opts(cache))
        assert (cache.hits, cache.misses) == (0, 1)
        second = ntd_index.extract_pdf(pdf, _opts(cache))
        assert (cache.hits, cache.misses) == (1, 1)
    finally:
        cache.close()
    assert plain["tables"] and _same(plain, first) and _same(first, second)
    assert any("распознана с картинки (OCR) — сверить с оригиналом" == c.get("note") for c in second["chunks"])


def test_cache_keeps_text_without_pictures(lib, tmp_path):
    cache = ntd_cache.OcrCache(tmp_path, ntd_cache.ocr_variant("rus+eng", str(TESSDATA), 300))
    try:
        ntd_index.extract_pdf(lib["library"] / "ТЕСТ сканы вперемешку.pdf", _opts(cache))
    finally:
        cache.close()
    con = sqlite3.connect(tmp_path / ntd_cache.CACHE_FILE)
    try:
        rows = [r[0] for r in con.execute("SELECT pdf FROM ocr")]
    finally:
        con.close()
    assert len(rows) == 3                                       # три страницы-скана
    for data in rows:
        with pymupdf.open("pdf", data) as d:
            assert len(data) < 30_000 and all(img[2] <= 1 for img in d[0].get_images(full=True))
    n, size = ntd_cache.cache_info(tmp_path)
    assert n == 3 and size > 0


def test_other_ocr_variant_is_recognized_again(tmp_path):
    a = ntd_cache.ocr_variant("rus+eng", str(TESSDATA), 300)
    assert a != ntd_cache.ocr_variant("rus+eng", str(TESSDATA), 400)
    assert a != ntd_cache.ocr_variant("rus", str(TESSDATA), 300)
    best = tmp_path / "best"
    best.mkdir()
    for lang in ("rus", "eng"):
        (best / f"{lang}.traineddata").write_bytes(b"other model " + lang.encode())
    assert a != ntd_cache.ocr_variant("rus+eng", str(best), 300)          # модели best — другой ключ
    pix = pymupdf.Pixmap(pymupdf.csGRAY, pymupdf.IRect(0, 0, 20, 10), False)
    pix.clear_with(255)
    k1 = ntd_cache.OcrCache(tmp_path / "1", a)
    k2 = ntd_cache.OcrCache(tmp_path / "2", ntd_cache.ocr_variant("rus+eng", str(best), 300))
    try:
        assert k1.key(pix) != k2.key(pix)
        pix.set_pixel(3, 3, (0,))
        assert k1.key(pix) != k1.key(pymupdf.Pixmap(pymupdf.csGRAY, pymupdf.IRect(0, 0, 20, 10), False))
    finally:
        k1.close()
        k2.close()


def test_broken_cache_entry_is_recognized_again(lib, tmp_path):
    pdf = lib["library"] / "ТЕСТ скан с таблицей.pdf"
    cache = ntd_cache.OcrCache(tmp_path, ntd_cache.ocr_variant("rus+eng", str(TESSDATA), 300))
    try:
        first = ntd_index.extract_pdf(pdf, _opts(cache))
        cache.con.execute("UPDATE ocr SET pdf = ?", (b"not a pdf",))
        cache.con.commit()
        again = ntd_index.extract_pdf(pdf, _opts(cache))
        assert (cache.hits, cache.misses) == (0, 2) and _same(first, again)
        assert ntd_index.extract_pdf(pdf, _opts(cache)) and cache.hits == 1         # запись переписана
    finally:
        cache.close()


def test_cache_folder_setting_and_default(tmp_path, monkeypatch):
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))
    monkeypatch.setenv("XDG_CACHE_HOME", str(tmp_path / "local"))
    assert ntd_cache.default_cache_dir() == tmp_path / "local" / "ntd-tool" / "ocr_cache"
    cfg = write_config(tmp_path / "config.ini", tmp_path, tmp_path)
    assert ntd_cache.cache_dir(load_settings(cfg)) == tmp_path / "ocr_cache"
    for value, want in (("", tmp_path / "local" / "ntd-tool" / "ocr_cache"), ("no", None)):
        text = re.sub(r"(?m)^cache = .*$", lambda _: f"cache = {value}", cfg.read_text(encoding="utf-8"))
        cfg.write_text(text, encoding="utf-8")
        assert ntd_cache.cache_dir(load_settings(cfg)) == want
    assert load_settings(ROOT / "config.example.ini").ocr_cache_cfg == ""


def test_unavailable_cache_does_not_stop_indexing(tmp_path):
    blocker = tmp_path / "файл вместо папки"
    blocker.write_text("x", encoding="utf-8")
    st = load_settings(write_config(tmp_path / "config.ini", tmp_path, tmp_path))
    st.ocr_cache_cfg = str(blocker)
    cache, note = ntd_cache.open_cache(st, "rus+eng", str(TESSDATA))
    assert cache is None and "Кэш распознанного недоступен" in note and "[ocr] cache" in note


def test_rebuilt_index_takes_scans_from_cache(lib, tmp_path):
    """«Пересоздать индекс» (--force) и новая папка программы с тем же кэшем: сканы не распознаются заново."""
    cfg = write_config(tmp_path / "config.ini", lib["library"], tmp_path)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    assert f"Кэш распознанного: {tmp_path / 'ocr_cache'} (страниц в кэше: 0)" in out
    assert "OCR: взято из кэша — 0, распознано — 4" in out
    rc, again = run_tool("ntd_index.py", "--config", cfg, "--force")
    assert rc == 0, again
    assert "OCR: взято из кэша — 4, распознано — 0" in again
    other = tmp_path / "новая версия"                  # новая версия программы: другой индекс, тот же кэш
    other.mkdir()
    cfg2 = write_config(other / "config.ini", lib["library"], other)
    cfg2.write_text(cfg2.read_text(encoding="utf-8").replace(str(other / "ocr_cache"), str(tmp_path / "ocr_cache")),
                    encoding="utf-8")
    rc, third = run_tool("ntd_index.py", "--config", cfg2)
    assert rc == 0, third
    assert "OCR: взято из кэша — 4, распознано — 0" in third
    rc, check = run_tool("ntd_check.py", "--config", cfg)
    assert f"кэш распознанного: {tmp_path / 'ocr_cache'} — страниц и картинок: 4," in check


def test_ocr_all_recognizes_again_and_unavailable_cache_does_not_stop_indexing(lib, tmp_path):
    """--ocr-all — «распознать заново»: кэш не читается, только пополняется. Кэш недоступен — индексация идёт."""
    cfg = write_config(tmp_path / "config.ini", lib["library"], tmp_path)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0 and "OCR: взято из кэша — 0, распознано — 4" in out, out
    rc, again = run_tool("ntd_index.py", "--config", cfg, "--only", "с таблицей", "--ocr-all")
    assert rc == 0, again
    assert re.search(r"OCR: взято из кэша — 0, распознано — [1-9]", again), again
    blocker = tmp_path / "файл вместо папки"
    blocker.write_text("x", encoding="utf-8")
    cfg.write_text(re.sub(r"(?m)^cache = .*$", lambda _: f"cache = {blocker}", cfg.read_text(encoding="utf-8")),
                   encoding="utf-8")
    rc, third = run_tool("ntd_index.py", "--config", cfg, "--force")
    assert rc == 0, third
    assert "Кэш распознанного недоступен" in third and "удалите папку кэша" in third
    assert "OCR: взято из кэша" not in third and "ОШИБКА" not in third


class _FailingCon:
    """Соединение SQLite, которое падает на выбранной команде, — для проверки обработки ошибок кэша."""

    def __init__(self, fail_on: str):
        self.fail_on, self.calls, self.closed = fail_on, [], False

    def execute(self, sql, *args):
        self.calls.append(sql)
        if self.fail_on in sql:
            raise sqlite3.OperationalError("database is locked")
        return self

    def commit(self):
        pass

    def close(self):
        self.closed = True


def test_cache_that_cannot_open_closes_its_connection(tmp_path, monkeypatch):
    con = _FailingCon("journal_mode")
    monkeypatch.setattr(ntd_cache.sqlite3, "connect", lambda *a, **kw: con)
    with pytest.raises(sqlite3.OperationalError):
        ntd_cache.OcrCache(tmp_path / "кэш", "вариант")
    assert con.closed                                  # файл кэша не остаётся занятым


def test_cache_stops_writing_after_an_error(tmp_path):
    cache = ntd_cache.OcrCache(tmp_path / "кэш", "вариант")
    cache.con.close()
    cache.con = con = _FailingCon("INSERT")
    cache.put("a", b"x")
    cache.put("b", b"y")                               # после первой ошибки — не ждать блокировку на каждой странице
    assert cache.problem == "database is locked"
    assert sum("INSERT" in c for c in con.calls) == 1


def test_models_fingerprint_without_tessdata_folder_and_cache_info_in_any_folder(tmp_path, monkeypatch):
    monkeypatch.setenv("TESSDATA_PREFIX", str(TESSDATA))
    assert "rus=-" not in ntd_cache.ocr_variant("rus", None, 300)   # модели из TESSDATA_PREFIX — тоже в ключе
    folder = tmp_path / "кэш #1 %20"                   # знаки, которые в адресе file: значат другое
    cache = ntd_cache.OcrCache(folder, "вариант")
    cache.put("a", b"x")
    cache.close()
    n, size = ntd_cache.cache_info(folder)
    assert n == 1 and size > 0
