# -*- coding: utf-8 -*-
"""
ntd_cache.py — кэш распознанного (OCR) отдельно от индекса (спецификация 03, 03.6; ADR 0017)
==========================================================================================

Результат Tesseract для участка страницы хранится как PDF с распознанным текстом без картинки, ключ —
SHA-256 картинки, которую получает Tesseract, и варианта OCR (версия PyMuPDF, языки, отпечатки файлов
моделей, чёткость). При взятии из кэша картинка подкладывается под текст заново — разбор (строки, таблицы)
получается тот же, что при распознавании. Один файл SQLite в папке `[ocr] cache`; по умолчанию —
%LOCALAPPDATA%\\ntd-tool\\ocr_cache, чтобы новая версия программы в новой папке нашла кэш сама.
"""
from __future__ import annotations

import hashlib
import os
import sqlite3
from pathlib import Path

import pymupdf

from ntd_common import now_human

CACHE_FILE = "ocr_cache.sqlite"
CACHE_FORMAT = 1            # формат записи; поменялся — все ключи другие, страницы распознаются заново
_SCHEMA = """CREATE TABLE IF NOT EXISTS ocr(
    key TEXT PRIMARY KEY,        -- SHA-256 картинки и варианта OCR
    pdf BLOB NOT NULL,           -- распознанный текст с координатами: PDF без картинки
    at TEXT)"""


def file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def ocr_variant(langs: str, tessdata: str | None, dpi: int) -> str:
    """Вариант OCR для ключа: версии PyMuPDF и MuPDF (Tesseract собран в MuPDF), языки, отпечатки файлов моделей
    (папка не задана — та, которую возьмёт Tesseract: TESSDATA_PREFIX), чёткость."""
    folder = Path(tessdata or os.environ.get("TESSDATA_PREFIX") or "")
    models = []
    for lang in langs.split("+"):
        f = folder / f"{lang}.traineddata"
        models.append(f"{lang}={file_sha256(f)[:16] if f.is_file() else '-'}")
    return (f"ocr{CACHE_FORMAT}|pymupdf {pymupdf.VersionBind}|mupdf {pymupdf.VersionFitz}|{','.join(models)}"
            f"|dpi {dpi}")


def text_only_pdf(data: bytes) -> bytes:
    """Распознанная копия без картинки: только текст с координатами (5–10 КБ на страницу). delete_image
    оставляет на месте картинки прозрачную 1×1 точку; with_image кладёт настоящую картинку под неё — строки,
    таблицы и счёт картинок совпадают с распознанной копией (tests/test_ocr_cache.py)."""
    with pymupdf.open("pdf", data) as d:
        for page in d:
            for img in page.get_images(full=True):
                page.delete_image(img[0])
        return d.tobytes(garbage=4, deflate=True)


def with_image(text_pdf: bytes, pix) -> bytes:
    """Текст из кэша + та же картинка под ним — как распознанная копия от Tesseract."""
    with pymupdf.open("pdf", text_pdf) as d:
        page = d[0]
        page.insert_image(page.rect, pixmap=pix, overlay=False)
        return d.tobytes()


def default_cache_dir() -> Path:
    if os.name == "nt":
        base = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local")
    else:
        base = Path(os.environ.get("XDG_CACHE_HOME") or Path.home() / ".cache")
    return base / "ntd-tool" / "ocr_cache"


def cache_dir(st) -> Path | None:
    """Папка кэша из настройки [ocr] cache: пусто — папка данных программ, «no» — без кэша."""
    from ntd_common import resolve_path
    v = (st.ocr_cache_cfg or "").strip()
    if v.lower() in ("no", "нет", "off"):
        return None
    return resolve_path(v) if v else default_cache_dir()


def cache_info(folder: Path) -> tuple:
    """(страниц, байт) в кэше; кэша нет — (0, 0)."""
    db = folder / CACHE_FILE
    if not db.is_file():
        return 0, 0
    try:
        con = sqlite3.connect(db, timeout=5)
        try:
            n = con.execute("SELECT COUNT(*) FROM ocr").fetchone()[0]
        finally:
            con.close()
    except sqlite3.Error:
        n = 0
    return n, db.stat().st_size


class OcrCache:
    """Кэш распознанного. Ошибка кэша не мешает индексации: страница распознаётся, как без кэша."""

    def __init__(self, folder: Path, variant: str, read: bool = True):
        folder.mkdir(parents=True, exist_ok=True)
        self.folder, self.variant = folder, variant
        self.read = read            # False — «распознать заново» (--ocr-all): кэш только пополняется
        self.hits = self.misses = 0
        self.problem = ""
        self.broken = False         # запись не удалась — дальше не пишем (не ждать блокировку на каждой странице)
        self.con = sqlite3.connect(folder / CACHE_FILE, timeout=30)
        try:
            self.con.execute("PRAGMA journal_mode=WAL")
            self.con.execute(_SCHEMA)
            self.con.commit()
        except sqlite3.Error:
            self.con.close()        # файл кэша не должен остаться занятым
            raise

    def key(self, pix) -> str:
        h = hashlib.sha256(self.variant.encode("utf-8"))
        h.update(f"|{pix.width}x{pix.height}x{pix.n}|".encode("ascii"))
        h.update(pix.samples_mv)
        return h.hexdigest()

    def get(self, key: str) -> bytes | None:
        try:
            row = self.con.execute("SELECT pdf FROM ocr WHERE key=?", (key,)).fetchone()
        except sqlite3.Error as e:
            self.problem = self.problem or str(e)
            return None
        return bytes(row[0]) if row else None

    def put(self, key: str, text_pdf: bytes) -> None:
        if self.broken:
            return
        try:
            self.con.execute("INSERT OR REPLACE INTO ocr(key, pdf, at) VALUES(?,?,?)", (key, text_pdf, now_human()))
            self.con.commit()
        except sqlite3.Error as e:
            self.problem, self.broken = self.problem or str(e), True

    def close(self) -> None:
        try:
            self.con.close()
        except sqlite3.Error:
            pass


def open_cache(st, langs: str, tessdata: str | None, read: bool = True) -> tuple:
    """(кэш | None, строка для журнала). Кэш недоступен — None и причина: индексация идёт без кэша.
    read=False — «распознать заново» (--ocr-all): из кэша не берётся, распознанное записывается."""
    folder = cache_dir(st)
    if folder is None:
        return None, "Кэш распознанного: выключен ([ocr] cache = no)"
    try:
        cache = OcrCache(folder, ocr_variant(langs, tessdata, st.ocr_dpi), read)
    except (OSError, sqlite3.Error) as e:
        return None, (f"Кэш распознанного недоступен ({folder}: {e}) — сканы распознаются без кэша. Что сделать: "
                      "закройте другую индексацию или удалите папку кэша целиком (всё распознается заново); "
                      "другая папка — настройка [ocr] cache в config.ini")
    n, _size = cache_info(folder)
    how = "" if read else "; --ocr-all — распознаётся заново, кэш обновляется"
    return cache, f"Кэш распознанного: {folder} (страниц в кэше: {n}{how})"
