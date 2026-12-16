# -*- coding: utf-8 -*-
"""Индексация тестовой библиотеки: что попало в индекс и в каком виде."""
import re
from pathlib import Path

import openpyxl
from conftest import EMPTY_PDF, FAILED, INDEXED, MAIN_PDF, run_tool
from ntd_index import OCR_TABLE_NOTE


def chunks(db, relpath, kind=None):
    sql = ("SELECT c.* FROM chunks c JOIN docs d ON d.id = c.doc_id WHERE d.relpath = ?"
           + (" AND c.kind = ?" if kind else "") + " ORDER BY c.seq")
    return [dict(r) for r in db.execute(sql, (relpath, kind) if kind else (relpath,))]


def doc(db, relpath):
    return dict(db.execute("SELECT * FROM docs WHERE relpath = ?", (relpath,)).fetchone())


def test_index_run_summary(ws):
    out = ws["index_out"]
    assert ws["index_rc"] == 2, out            # 2 — индекс готов, но часть файлов не открылась
    n = len(INDEXED) + len(FAILED)
    assert f"Файлов: {n} | к индексации: {n}" in out
    assert f"Обработано: {len(INDEXED)}, ошибок: {len(FAILED)}." in out


def test_indexed_documents(db):
    assert {r["relpath"] for r in db.execute("SELECT relpath FROM docs")} == INDEXED


def test_broken_and_password_files_are_recorded(db):
    errors = {Path(r["path"]).name: r["error"] for r in db.execute("SELECT path, error FROM failed")}
    assert set(errors) == FAILED
    assert "паролем" in errors["ТЕСТ с паролем.pdf"]
    assert "повреждён" in errors["ТЕСТ битый.pdf"]


def test_clauses_are_detected(db):
    by_clause = {c["clause"]: c["text"] for c in chunks(db, MAIN_PDF, "text")}
    for num in ("1", "1.1", "2.1", "3.8", "4.2", "5.3", "6.1", "6.8", "Приложение А", "А.1"):
        assert num in by_clause, num
    assert by_clause["4.2.3"].startswith("4.2.3 Противопожарные расстояния")
    assert "не менее 50 м" in by_clause["4.2.3"]


def test_running_headers_and_page_numbers_are_removed(db):
    text = "\n".join(r["text"] for r in db.execute("SELECT text FROM chunks"))
    assert "(тестовый документ)" not in text
    assert "(длинный тестовый документ)" not in text
    assert not re.search(r"Страница \d+", text)


def test_table_is_a_separate_fragment_and_saved_to_excel(ws, db):
    tables = chunks(db, MAIN_PDF, "table")
    assert len(tables) == 1
    assert tables[0]["clause"] == "4.2.3 / Таблица 1"
    assert "Сварочный пост | 30 | —" in tables[0]["text"]
    xlsx = ws["work"] / "tables" / "Пожарная безопасность - ТЕСТ 9.99-999-2026.xlsx"
    assert xlsx.exists()


def test_picture_with_text_is_recognized_and_formula_is_marked(db):
    ocr = chunks(db, MAIN_PDF, "ocr")
    assert len(ocr) == 1 and ocr[0]["clause"] == "5.2"
    assert "Резервуары для хранения топлива" in ocr[0]["text"] and "40 м" in ocr[0]["text"]
    by_clause = {c["clause"]: c["text"] for c in chunks(db, MAIN_PDF, "text")}
    assert "[КАРТИНКА" in by_clause["5.1"]                       # формула: текст не распознан — честная пометка
    assert doc(db, MAIN_PDF)["images_no_text"] == 1


def test_scanned_pdf_is_recognized(db):
    d = doc(db, "ТЕСТ скан 3 стр.pdf")
    assert d["pages"] == 3 and d["ocr_pages"] == 3
    rows = chunks(db, "ТЕСТ скан 3 стр.pdf")
    assert rows and all(r["kind"] == "ocr" for r in rows if r["kind"] != "table")
    by_clause = {r["clause"]: r["text"] for r in rows if r["kind"] == "ocr"}
    assert "нефтепродуктов" in by_clause["1.1"]
    # таблица 1 со скана — отдельным фрагментом, с пометкой «распознана с картинки» (спецификация 03, 03.3)
    tables = [r for r in rows if r["kind"] == "table"]
    assert len(tables) == 1 and tables[0]["note"] == OCR_TABLE_NOTE
    assert tables[0]["clause"] == "4.2.3 / Таблица 1" and "Ангар горной техники | 25" in tables[0]["text"]


def test_hyphenation_and_detached_clause_number(db):
    rows = chunks(db, "ТЕСТ переносы.pdf")
    assert [r["clause"] for r in rows] == ["7.1", "7.2"]
    assert rows[0]["text"] == ("7.1 Противопожарные мероприятия на складе должны обеспечивать безопасность "
                               "и включать противопожарные разрывы между резервуарами.")


def test_docx_text_table_and_picture_markers(db):
    rows = chunks(db, "ТЕСТ docx-версия.docx")
    by_clause = {r["clause"]: r["text"] for r in rows if r["kind"] == "text"}
    assert "не менее 50 м" in by_clause["4.2.3"]
    assert any(r["kind"] == "table" and "Ангар горной техники" in r["text"] for r in rows)
    assert "[КАРТИНКА в DOCX" in by_clause["5.2"]


def test_cp1251_text_file(db):
    text = " ".join(r["text"] for r in chunks(db, "ТЕСТ кодировка 1251.txt"))
    assert "ёлка, щётка, объём, подъезд" in text


def test_long_document(db):
    assert doc(db, "ТЕСТ 35 страниц.pdf")["pages"] == 35
    hit = [r for r in chunks(db, "ТЕСТ 35 страниц.pdf") if r["clause"] == "17.3"]
    assert hit and hit[0]["page"] == 17


def test_blank_pdf_is_indexed_without_fragments(db):
    assert doc(db, EMPTY_PDF)["chunks"] == 0


def test_registry_is_prefilled_for_checking(ws):
    wb = openpyxl.load_workbook(ws["work"] / "реестр_НТД.xlsx")
    rows = {r[0]: r for r in wb.active.iter_rows(min_row=2, values_only=True) if r[0]}
    assert set(rows) == INDEXED
    assert rows["ТЕСТ кодировка 1251.txt"][1] == "СН РК 3.02-07-2014 (авто)"   # «(авто)» — проверить вручную
    assert all(r[2] in (None, "") for r in rows.values())                       # статус никто не придумывает


def test_second_run_skips_unchanged_and_broken_files(ws):
    rc, out = run_tool("ntd_index.py", "--config", ws["cfg"])
    assert rc == 0, out
    assert "к индексации: 0" in out
    assert "Пропущено файлов, которые не открылись в прошлый раз" in out


def test_force_with_only_reindexes_one_file_and_keeps_others(ws, st):
    from ntd_common import connect_db
    rc, out = run_tool("ntd_index.py", "--force", "--only", "переносы", "--config", ws["cfg"])
    assert rc == 0, out
    assert "к индексации: 1" in out
    con = connect_db(st)
    try:
        assert {r["relpath"] for r in con.execute("SELECT relpath FROM docs")} == INDEXED
    finally:
        con.close()


def test_clause_numbers_above_999():
    """Правила пожарной безопасности и ПУЭ нумеруют пункты сплошь, больше 999 (1260., 2203.)."""
    from ntd_index import detect_clause
    assert detect_clause("1260. Склады для хранения баллонов с горючими газами размещаются") == "1260"
    assert detect_clause("2203. Классификация взрывоопасных зон приведена") == "2203"
    assert detect_clause("590. Склады ограждаются") == "590"          # трёхзначные — как раньше
    assert detect_clause("12345. Слишком длинный номер") is None       # пятизначный — не пункт
    assert detect_clause("2021. году внесены изменения") is None       # дата без заглавной буквы — не пункт
