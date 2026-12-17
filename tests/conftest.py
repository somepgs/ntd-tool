# -*- coding: utf-8 -*-
"""
Общие заготовки тестов.

Тестовая библиотека (вымышленные документы) создаётся заново во временной папке
и индексируется один раз на весь прогон — это самая долгая часть (около 30 с, из них
большая часть — OCR сканов). Ни одного файла в папке программы тесты не создают.
"""
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
TESTS = Path(__file__).resolve().parent
for _p in (str(ROOT), str(TESTS)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import make_test_docs  # noqa: E402

# Пути внутри библиотеки — как их хранит индекс: с разделителем системы («\\» в Windows, «/» в Linux).
MAIN_PDF = str(Path("Пожарная безопасность/ТЕСТ 9.99-999-2026.pdf"))
EMPTY_PDF = str(Path("Ошибки/ТЕСТ пустой.pdf"))
INDEXED = {MAIN_PDF, "ТЕСТ 35 страниц.pdf", "ТЕСТ docx-версия.docx", "ТЕСТ кодировка 1251.txt",
           "ТЕСТ переносы.pdf", "ТЕСТ скан 3 стр.pdf", EMPTY_PDF, make_test_docs.RULES_NAME,
           make_test_docs.XLSX_NAME, make_test_docs.XLS_NAME}
FAILED = {"ТЕСТ битый.pdf", "ТЕСТ с паролем.pdf", "ТЕСТ Excel с паролем.xlsx"}
# Похожие форматы, которые программа не читает, — в списке «Не прочитаны» (спецификация 12)
SIMILAR = {"ТЕСТ двоичная книга.xlsb", "ТЕСТ письмо.rtf"}


def write_config(path: Path, library, work: Path, ocr: bool = True) -> Path:
    """config.ini для тестов: всё, что программа создаёт, — во временной папке work."""
    path.write_text(
        "[paths]\n"
        f"library = {library}\n"
        f"index_db = {work / 'ntd_index.sqlite'}\n"
        f"results = {work / 'results'}\n"
        f"tables = {work / 'tables'}\n"
        f"registry = {work / 'реестр_НТД.xlsx'}\n"
        "\n[ocr]\n"
        f"enabled = {'yes' if ocr else 'no'}\n"
        "languages = rus+kaz+eng\n"
        f"cache = {work / 'ocr_cache'}\n"                # кэш распознанного — тоже во временной папке (03.6)
        "\n[search]\n"
        "open_report = no\n",
        encoding="utf-8")
    return path


def run_tool(script: str, *args, timeout: int = 900):
    """Запустить скрипт программы как отдельный процесс. Возвращает (код выхода, вывод)."""
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
    p = subprocess.run([sys.executable, "-u", str(ROOT / script), *map(str, args)],
                       cwd=ROOT, env=env, capture_output=True, timeout=timeout)
    return p.returncode, (p.stdout + p.stderr).decode("utf-8", "replace")


@pytest.fixture(scope="session")
def lib(tmp_path_factory):
    """Тестовая библиотека: пути к папке library и к двум редакциям для сравнения."""
    return make_test_docs.build_library(tmp_path_factory.mktemp("lib"))


@pytest.fixture(scope="session")
def ws(lib, tmp_path_factory):
    """Проиндексированная тестовая библиотека: config.ini, вывод индексации, рабочая папка."""
    work = tmp_path_factory.mktemp("work")
    cfg = write_config(work / "config.ini", lib["library"], work)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    return {**lib, "work": work, "cfg": cfg, "index_rc": rc, "index_out": out}


@pytest.fixture
def st(ws):
    from ntd_common import load_settings
    return load_settings(ws["cfg"])


@pytest.fixture
def db(st):
    from ntd_common import connect_db
    con = connect_db(st)
    yield con
    con.close()
