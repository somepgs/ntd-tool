# -*- coding: utf-8 -*-
"""Перечень ссылок, сравнение редакций, отчёт по документу, проверка установки."""
import re
from pathlib import Path

import openpyxl
from conftest import MAIN_PDF, run_tool

from ntd_search import doc_report


def test_references_to_excel(ws):
    rc, out = run_tool("ntd_refs.py", "--no-open", "--config", ws["cfg"])
    assert rc == 0, out
    xlsx = Path(re.search(r"^Excel: (.+)$", out, re.M).group(1).strip())
    assert {"Сводка", "Упоминания", "По документам"} <= set(openpyxl.load_workbook(xlsx).sheetnames)
    assert "СП РК 2.02-101-2014" in out
    assert "СНиП 2.07.01-89*" in out and "проверить применимость в РК" in out


def test_compare_editions(ws):
    rc, out = run_tool("ntd_diff.py", ws["old"], ws["new"], "--no-open", "--config", ws["cfg"])
    assert rc == 0, out
    m = re.search(r"Изменено: (\d+), новых: (\d+), исключено: (\d+), перенумеровано: (\d+)", out)
    assert m and tuple(map(int, m.groups())) == (1, 1, 1, 2), out     # 4.2.3; 4.2.4; 5.3; 6.1→6.2 и таблица
    html = Path(re.search(r"^Отчёт: (.+)$", out, re.M).group(1).strip()).read_text(encoding="utf-8")
    assert "4.2.4" in html and "5.3" in html and "60" in html


def test_document_report(st, db):
    doc_id = db.execute("SELECT id FROM docs WHERE relpath = ?", (MAIN_PDF,)).fetchone()[0]
    path = doc_report(db, st, {}, "ТЕСТ 9.99-999-2026", ids=[doc_id])
    assert path and path.exists() and path.parent == st.results_dir
    html = path.read_text(encoding="utf-8")
    assert "статус не проверен" in html
    assert "обозначение по тексту (авто, проверить)" in html
    assert "Картинки без распознанного текста" in html and html.count("data:image/png;base64,") == 1
    assert "4.2.3 / Таблица 1" in html


def test_installation_check(ws):
    rc, out = run_tool("ntd_check.py", "--config", ws["cfg"])
    assert rc == 0, out
    assert "FTS5 есть" in out
    assert "пробное распознавание" in out
