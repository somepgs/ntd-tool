# -*- coding: utf-8 -*-
"""
Новые форматы (спецификация 12): Excel (.xlsx, .xlsm — openpyxl; .xls — xlrd) и список «Не прочитаны».
Тестовые файлы — вымышленные, из генератора tests/make_test_docs.py.
"""
from __future__ import annotations

import datetime
import json
import shutil
from pathlib import Path

import make_test_docs as mtd
import pytest
from conftest import SIMILAR, run_tool, write_config

from ntd_common import connect_db, load_settings
from ntd_formats import (EXCEL_SOURCE, HIDDEN_COL, HIDDEN_ROW, HIDDEN_SHEET, NO_VALUE, PASSWORD, cell_text,
                         cell_clause, extract_excel, number_text, unread_files)
from ntd_search import SearchRequest, search


def rows(db, name):
    sql = ("SELECT c.* FROM chunks c JOIN docs d ON d.id = c.doc_id WHERE d.name = ? ORDER BY c.seq")
    return [dict(r) for r in db.execute(sql, (name,))]


def by_text(db, name, start):
    return next(r for r in rows(db, name) if r["text"].startswith(start))


# ---- значение ячейки → текст (авто) -------------------------------------------------------------------
def test_numbers_follow_cell_format():
    assert number_text(12.5) == "12,5"
    assert number_text(15.0) == "15"
    assert number_text(0.1 + 0.2) == "0,3"                     # как «общий» формат Excel, без хвоста 0,30000000004
    assert number_text(3.14159, "0.00") == "3,14"
    assert number_text(2, "0.000") == "2,000"
    assert number_text(0.125, "0.0%") == "12,5%"
    assert number_text(0.25, "0%") == "25%"
    assert number_text(1500, '#,##0" м"') == "1500"            # текст в кавычках формата — не значение
    assert number_text(-0.001, "0.0") == "0,0"
    assert number_text(1e20) == "1E+20"


def test_numbers_round_half_away_from_zero_like_excel():
    """Excel округляет половину от нуля по десятичной записи числа, а не «к чётному» по двоичной."""
    assert number_text(2.5, "0") == "3"
    assert number_text(-2.5, "0") == "-3"
    assert number_text(0.125, "0.00") == "0,13"
    assert number_text(2.675, "0.00") == "2,68"
    assert number_text(0.005, "0%") == "1%"
    assert number_text(0.0125, "0.0%") == "1,3%"


def test_number_format_sections_and_optional_digits():
    assert number_text(0, '0.00;-0.00;"-"') == "-"                  # третья часть формата — для нуля
    assert number_text(0, '0.00;-0.00;"нет"') == "нет"
    assert number_text(-1.5, '0.00;-0.00;"-"') == "-1,50"
    assert number_text(1.5, "0.0#") == "1,5"                         # «#» — цифра, только если она не ноль
    assert number_text(1.234, "0.0#") == "1,23"
    assert number_text(3, "#,##0.##") == "3"


def test_cell_text_dates_booleans_and_text():
    assert cell_text(datetime.datetime(2026, 12, 15), "DD.MM.YYYY") == "15.12.2026"
    assert cell_text(datetime.datetime(2026, 12, 15, 9, 30), "DD.MM.YYYY hh:mm") == "15.12.2026 09:30"
    assert cell_text(datetime.datetime(2026, 12, 15, 9, 30), "DD.MM.YYYY") == "15.12.2026"   # формат без времени
    assert cell_text(datetime.date(2026, 3, 1)) == "01.03.2026"
    assert cell_text(datetime.time(8, 5)) == "08:05"
    assert cell_text(True) == "ИСТИНА" and cell_text(False) == "ЛОЖЬ"
    assert cell_text(None) == "" and cell_text("  ") == ""
    assert cell_text("две\nстроки") == "две строки"


def test_clause_from_first_cell():
    from ntd_index import detect_clause
    assert cell_clause("4.2.3") == "4.2.3"
    assert cell_clause("А.1.") == "А.1"
    assert cell_clause("Статья 5. Требования", detect_clause) == "Статья 5"
    assert cell_clause("4.2.7 Компрессорная станция", detect_clause) == "4.2.7"
    assert cell_clause("12") == ""                              # номер строки по порядку — не пункт
    assert cell_clause("Бокс горной техники", detect_clause) == ""


def test_place_of_article_in_first_cell_has_no_extra_p():
    from ntd_formats import Sheet, sheet_chunks
    from ntd_index import detect_clause
    sh = Sheet("Лист1", False)
    sh.rows = [(4, [(1, "Статья 5. Требования"), (2, "текст")], ["s", "s"]),
               (5, [(1, "4.2.3"), (2, "текст")], ["s", "s"])]
    ch = sheet_chunks(sh, 1, detect_clause)
    assert ch[0]["place"] == "лист «Лист1», строка 4, Статья 5"
    assert ch[1]["place"] == "лист «Лист1», строка 5, п. 4.2.3"


# ---- .xlsx в индексе ----------------------------------------------------------------------------------
def test_xlsx_row_is_a_fragment_with_sheet_row_and_headings(db):
    r = by_text(db, mtd.XLSX_NAME, "Бокс горной техники")
    assert r["text"].startswith("Бокс горной техники | 15 | без проёмов")
    assert r["place"] == "лист «Таблица 7», строка 3" and r["page"] == 0 and r["spans"] == ""
    heads = json.loads(r["heads"])
    assert heads == [mtd.XLSX_TITLE, " | ".join(mtd.XLSX_HEADER)]     # имя листа уже есть в названии таблицы
    # шапка таблицы и строка названия — сами тоже фрагменты
    head = by_text(db, mtd.XLSX_NAME, "Объект | Расстояние, м")
    assert head["place"] == "лист «Таблица 7», строка 2" and json.loads(head["heads"]) == [mtd.XLSX_TITLE]


def test_xlsx_merged_cells_formats_and_formulas(db):
    texts = [r["text"] for r in rows(db, mtd.XLSX_NAME)]
    assert "Вахтовый городок | 12,5 | от стены" in texts
    assert "Доля площади остекления | 12,5% | не более" in texts
    assert "Дата пересмотра таблицы | 15.12.2026" in texts
    assert "Шиномонтажная площадка | по расчёту" in texts             # объединённая ячейка — один раз
    assert "Мойка самосвалов | 30 | формула со значением" in texts     # значение, которое сохранил Excel
    assert f"Аккумуляторная | {NO_VALUE} | формула без значения" in texts
    r = by_text(db, mtd.XLSX_NAME, "4.2.7")
    assert r["clause"] == "4.2.7" and r["place"] == "лист «Таблица 7», строка 8, п. 4.2.7"


def test_xlsx_hidden_sheet_row_and_column_are_read_with_a_note(db):
    assert by_text(db, mtd.XLSX_NAME, "Резервный пост охраны")["note"] == HIDDEN_ROW
    assert by_text(db, mtd.XLSX_NAME, "Бокс горной техники")["note"] == HIDDEN_COL
    assert "внутренняя отметка рамп" in by_text(db, mtd.XLSX_NAME, "Бокс горной техники")["text"]
    r = by_text(db, mtd.XLSX_NAME, "Шифр учёта")
    assert r["note"] == HIDDEN_SHEET and r["place"] == "лист «Справочно», строка 2"
    assert json.loads(r["heads"]) == ["Справочно", "Пояснение | Значение"]
    assert by_text(db, mtd.XLSX_NAME, "Вахтовый городок")["note"] == ""


def test_xlsx_document_warnings_and_no_tables_copy(ws, db):
    d = dict(db.execute("SELECT * FROM docs WHERE name = ?", (mtd.XLSX_NAME,)).fetchone())
    assert d["pages"] == 0 and d["tables"] == 0
    w = d["warnings"]
    assert "числа — по формату ячейки (авто), сверить с оригиналом" in w
    assert "формул без сохранённого значения: 1" in w and "скрытые листы прочитаны" in w
    assert "картинки" not in w                                       # в этом файле картинок нет
    assert not list((ws["work"] / "tables").glob("*расстояния до боксов*"))   # таблицы Excel не копируются


# ---- .xls в индексе -----------------------------------------------------------------------------------
def test_xls_is_read_like_xlsx(db):
    texts = {r["text"]: r for r in rows(db, mtd.XLS_NAME)}
    assert "Диспетчерская карьера | 300 | рабочее освещение" in texts
    assert "Доля аварийного освещения | 25%" in texts
    assert "Дата утверждения перечня | 01.03.2026" in texts
    assert "Тамбур насосной | по проекту" in texts                    # объединённая ячейка — один раз
    assert texts["Кладовая инвентаря | 75"]["note"] == HIDDEN_ROW
    assert texts["Пометка служебного листа | ЗК-15"]["note"] == HIDDEN_SHEET
    r = texts["Диспетчерская карьера | 300 | рабочее освещение"]
    assert r["place"] == "лист «Перечень», строка 3"
    assert json.loads(r["heads"])[-1] == "Помещение | Освещённость, лк | Примечание"
    d = db.execute("SELECT warnings FROM docs WHERE name = ?", (mtd.XLS_NAME,)).fetchone()[0]
    assert "картинки, диаграммы, надписи и примечания к ячейкам в файлах .xls не читаются" in d


def test_password_xlsx_is_not_read_and_explained(db):
    err = {Path(r[0]).name: r[1] for r in db.execute("SELECT path, error FROM failed")}
    assert err["ТЕСТ Excel с паролем.xlsx"] == PASSWORD


def test_format_is_taken_from_content_not_extension(tmp_path):
    """Файл .xls, который на деле .xlsx (переименовали), читается; не Excel — понятная ошибка."""
    src = tmp_path / "a.xlsx"
    mtd.build_xlsx(src)
    renamed = tmp_path / "переименован.xls"
    shutil.copy(src, renamed)
    res = extract_excel(renamed)
    assert any(c["text"].startswith("Бокс горной техники") for c in res["chunks"])
    bad = tmp_path / "не excel.xlsx"
    bad.write_text("просто текст", encoding="utf-8")
    from ntd_common import NtdError
    with pytest.raises(NtdError, match="не удалось открыть файл Excel"):
        extract_excel(bad)


def _patch_sheet(path: Path, fn) -> None:
    """Поправить XML первого листа книги (как его сохранил бы Excel или другая программа)."""
    import zipfile
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            if info.filename == "xl/worksheets/sheet1.xml":
                data = fn(data.decode("utf-8")).encode("utf-8")
            z.writestr(info, data)


def test_formula_with_empty_text_result_is_empty_not_missing(tmp_path):
    """=ЕСЛИ(…;"далеко";"") дала пустую строку: Excel хранит её как <c t="str"><f>…</f><v></v></c>."""
    import re
    import openpyxl
    p = tmp_path / "пусто.xlsx"
    wb = openpyxl.Workbook()
    ws_ = wb.active
    ws_.append(["Объект", "Расстояние, м", "Оценка"])
    ws_.append(["Склад", 15, '=IF(B2>20,"далеко","")'])
    wb.save(p)
    _patch_sheet(p, lambda x: re.sub(r'<c r="C2"[^>]*>(<f>.*?</f>)<v\s*/?>(?:</v>)?', r'<c r="C2" t="str">\1<v></v>', x))
    res = extract_excel(p)
    assert [c["text"] for c in res["chunks"]][1] == "Склад | 15"
    assert not any("без сохранённого значения" in w for w in res["warnings"])


def test_formula_without_value_found_even_with_wrong_dimension(tmp_path):
    """Другая программа записала размер листа неверно (<dimension ref="A1"/>) — формула без значения всё равно видна."""
    import re
    import openpyxl
    p = tmp_path / "размер.xlsx"
    wb = openpyxl.Workbook()
    ws_ = wb.active
    for i in range(1, 10):
        ws_.append([f"Строка {i}", i])
    ws_.append(["Итого", "=SUM(B1:B9)"])
    wb.save(p)
    _patch_sheet(p, lambda x: re.sub(r'<dimension ref="[^"]*"\s*/>', '<dimension ref="A1"/>', x))
    res = extract_excel(p)
    assert res["chunks"][-1]["text"] == f"Итого | {NO_VALUE}"
    assert any("формул без сохранённого значения: 1" in w for w in res["warnings"])


def test_far_formatted_empty_cell_does_not_slow_reading(tmp_path):
    """Пустая, но оформленная ячейка далеко внизу (AD200000) не должна заставлять читать миллионы пустых клеток."""
    import time
    import openpyxl
    from openpyxl.styles import Font
    p = tmp_path / "далеко.xlsx"
    wb = openpyxl.Workbook()
    ws_ = wb.active
    for i in range(1, 21):
        ws_.append([f"Объект {i}", i])
    ws_["AD200000"].font = Font(bold=True)
    wb.save(p)
    t = time.time()
    res = extract_excel(p)
    assert len(res["chunks"]) == 20 and time.time() - t < 5


def test_far_formatted_empty_cell_in_xls_does_not_slow_reading(tmp_path):
    import time
    import xlwt
    p = tmp_path / "далеко.xls"
    wb = xlwt.Workbook()
    ws_ = wb.add_sheet("Лист1")
    for i in range(20):
        ws_.write(i, 0, f"Объект {i + 1}")
        ws_.write(i, 1, i + 1)
    ws_.write(65000, 250, None, xlwt.easyxf("font: bold on"))
    wb.save(str(p))
    t = time.time()
    res = extract_excel(p)
    assert len(res["chunks"]) == 20 and time.time() - t < 5


def test_empty_and_chart_only_workbooks(tmp_path):
    import openpyxl
    p = tmp_path / "пустая.xlsx"
    openpyxl.Workbook().save(p)
    res = extract_excel(p)
    assert res["chunks"] == [] and res["first_text"] == ""
    from openpyxl.chart import BarChart
    p2 = tmp_path / "диаграмма.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append([1, 2, 3])
    wb.create_chartsheet("Диаграмма").add_chart(BarChart())
    wb.save(p2)
    res = extract_excel(p2)
    assert [c["text"] for c in res["chunks"]] == ["1 | 2 | 3"]
    assert any("примечания к ячейкам" in w for w in res["warnings"])


def test_not_excel_messages_say_what_to_do(tmp_path):
    from ntd_common import NtdError
    html = tmp_path / "выгрузка.xls"
    html.write_text("<html><body><table><tr><td>1</td></tr></table></body></html>", encoding="utf-8")
    with pytest.raises(NtdError, match="веб-страница или XML.*сохраните как .xlsx"):
        extract_excel(html)
    bad = tmp_path / "битый.xlsx"
    bad.write_bytes(b"PK\x03\x04 not a zip archive")
    with pytest.raises(NtdError, match="откройте его в Excel и сохраните как .xlsx"):
        extract_excel(bad)


def test_xls_waits_for_library_and_is_read_when_it_appears(tmp_path, monkeypatch, capsys):
    """Нет библиотеки xlrd — .xls в «Не прочитаны» («нужна библиотека»), не в ошибках; появилась — читается
    при обычном обновлении индекса, без «Пересоздать»."""
    import sys
    import ntd_index
    from ntd_formats import NO_XLRD, UNREAD_PROGRAM
    lib, work = tmp_path / "lib", tmp_path / "work"
    lib.mkdir()
    work.mkdir()
    mtd.build_xls(lib / "старый.xls")
    cfg = write_config(work / "config.ini", lib, work, ocr=False)
    st = load_settings(cfg)
    monkeypatch.setitem(sys.modules, "xlrd", None)                  # import xlrd → ImportError
    assert ntd_index.main(["--config", str(cfg)]) == 0
    assert "нужна программа или библиотека: 1" in capsys.readouterr().out
    con = connect_db(st)
    try:
        assert [(x["name"], x["reason"], x["kind"]) for x in unread_files(con, st.library)] == \
            [("старый.xls", NO_XLRD, UNREAD_PROGRAM)]
        assert con.execute("SELECT COUNT(*) FROM failed").fetchone()[0] == 0
    finally:
        con.close()
    monkeypatch.delitem(sys.modules, "xlrd")
    assert ntd_index.main(["--config", str(cfg)]) == 0
    con = connect_db(st)
    try:
        assert unread_files(con, st.library) == []
        assert con.execute("SELECT COUNT(*) FROM docs WHERE name = 'старый.xls'").fetchone()[0] == 1
    finally:
        con.close()


def test_similar_format_counted_once_with_nested_library_folders(tmp_path, capsys):
    import ntd_index
    lib, work = tmp_path / "lib", tmp_path / "work"
    (lib / "раздел").mkdir(parents=True)
    work.mkdir()
    (lib / "раздел" / "письмо.rtf").write_text("{\\rtf1}", encoding="ascii")
    cfg = write_config(work / "config.ini", f"{lib} | {lib / 'раздел'}", work, ocr=False)
    assert ntd_index.main(["--config", str(cfg)]) == 0
    assert "(.rtf, .odt, .ods, .xlsb): 1 " in capsys.readouterr().out


# ---- поиск ---------------------------------------------------------------------------------------------
def test_excel_row_is_found_through_column_header(st, db):
    """«расстояние бокс горной техники»: «расстояние» только в шапке столбца — уровень «в заголовке»."""
    res = search(db, st, SearchRequest(text="расстояние бокс горной техники", answer="best"))
    first = next(h for h in res.hits if h["name"] == mtd.XLSX_NAME)
    assert first["text"] == mtd.XLSX_TITLE and first["tier"] == 1       # строка названия — все слова в тексте
    h = next(h for h in res.hits if h["name"] == mtd.XLSX_NAME and h["text"].startswith("Бокс горной техники | 15"))
    assert h["tier"] == 2 and h["loc"] == "лист «Таблица 7», строка 3"
    assert h["source"] == f"{EXCEL_SOURCE}; {HIDDEN_COL}"
    assert "лист «Таблица 7», строка 3" in h["cite"] and "Сверить с оригиналом" in h["cite"]


def test_hidden_row_is_marked_in_results(st, db):
    res = search(db, st, SearchRequest(text="резервный пост охраны"))
    h = next(h for h in res.hits if h["name"] == mtd.XLSX_NAME)
    assert h["source"] == f"{EXCEL_SOURCE}; {HIDDEN_ROW}"


# ---- «Не прочитаны» -----------------------------------------------------------------------------------
def test_unread_list_has_failed_and_similar_formats(st, db, ws):
    out = unread_files(db, st.library)
    names = {x["name"]: x for x in out}
    assert SIMILAR <= set(names)
    assert names["ТЕСТ двоичная книга.xlsb"]["reason"] == \
        "формат .xlsb не читается — откройте в Excel и сохраните как .xlsx"
    assert names["ТЕСТ письмо.rtf"]["reason"].endswith("откройте в Word и сохраните как .docx")
    assert names["ТЕСТ с паролем.pdf"]["kind"] == "error"
    assert names["ТЕСТ Excel с паролем.xlsx"]["relpath"] == str(Path("Ошибки/ТЕСТ Excel с паролем.xlsx"))
    assert not any(n.startswith("~$") for n in names)                # временные файлы Office — не в списке
    assert "Файлов в форматах, которые программа не читает (.rtf, .odt, .ods, .xlsb): 2" in ws["index_out"]


def test_unread_list_in_documents_api(app):
    from test_web import jcall
    _, d = jcall(app, "GET", "/api/docs")
    names = {x["name"] for x in d["unread"]}
    assert SIMILAR <= names and "ТЕСТ битый.pdf" in names
    assert all(set(x) == {"name", "relpath", "reason", "kind", "section"} for x in d["unread"])
    secs = {doc["section"] for doc in d["docs"]}
    err = next(x for x in d["unread"] if x["name"] == "ТЕСТ битый.pdf")
    assert err["section"] in secs and err["section"].endswith("::Ошибки")   # раздел — как у документов


@pytest.fixture
def app(ws):
    from test_web import start_server, stop_server
    a = start_server(ws["cfg"])
    yield a
    stop_server(a)


def test_unread_list_forgets_removed_files(tmp_path):
    """Файл убрали из библиотеки — при следующем обновлении его нет и в «Не прочитаны»."""
    lib, work = tmp_path / "lib", tmp_path / "work"
    lib.mkdir()
    work.mkdir()
    (lib / "книга.xlsb").write_bytes(b"PK\x03\x04")
    mtd.build_password_xlsx(lib / "с паролем.xlsx")
    mtd.build_xlsx(lib / "таблица.xlsx")
    cfg = write_config(work / "config.ini", lib, work, ocr=False)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 2, out                                             # файл с паролем — ошибка
    st = load_settings(cfg)
    con = connect_db(st)
    try:
        assert {x["name"] for x in unread_files(con, st.library)} == {"книга.xlsb", "с паролем.xlsx"}
    finally:
        con.close()
    (lib / "книга.xlsb").unlink()
    (lib / "с паролем.xlsx").unlink()
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    con = connect_db(st)
    try:
        assert unread_files(con, st.library) == []
        assert con.execute("SELECT COUNT(*) FROM docs").fetchone()[0] == 1
    finally:
        con.close()


# ---- «Проверить установку» ----------------------------------------------------------------------------
def test_installation_check_lists_formats(ws):
    rc, out = run_tool("ntd_check.py", "--config", ws["cfg"])
    assert rc == 0, out
    assert "Форматы файлов" in out
    assert "Excel .xlsx, .xlsm: читается" in out and "Excel .xls (старый): читается" in out
    assert "не читаются: .rtf, .odt, .ods, .xlsb" in out


# ---- эталон: место в Excel и цифры по видам документов (требование 7) ---------------------------------
def test_etalon_place_in_excel_is_sheet_and_row():
    from ntd_eval import answer_matches
    hit = {"relpath": mtd.XLSX_NAME, "name": mtd.XLSX_NAME, "clause": "", "place": "лист «Таблица 7», строка 3",
           "page": 0, "page_end": 0}
    assert answer_matches(hit, "расстояния до боксов", "лист «Таблица 7», строка 3")
    assert answer_matches(hit, "расстояния до боксов", "Лист «таблица 7» строка 3")
    assert not answer_matches(hit, "расстояния до боксов", "лист «Таблица 7», строка 4")
    assert not answer_matches(hit, "расстояния до боксов", "лист «Справочно», строка 3")
    with_clause = dict(hit, clause="4.2.7", place="лист «Таблица 7», строка 8, п. 4.2.7")
    assert answer_matches(with_clause, "боксов", "лист «Таблица 7», строка 8")
    assert answer_matches(with_clause, "боксов", "4.2.7")                    # и по номеру пункта, как в PDF


def test_etalon_doc_kind_of_question(db):
    from ntd_eval import answer_kind
    from conftest import MAIN_PDF
    assert answer_kind(db, [("расстояния до боксов", "лист «Таблица 7», строка 3")]) == "Excel"
    assert answer_kind(db, [("старый формат Excel", "")]) == "Excel"
    assert answer_kind(db, [("docx-версия", "4.1")]) == "DOCX"
    assert answer_kind(db, [("кодировка 1251", "")]) == "TXT"
    assert answer_kind(db, [(Path(MAIN_PDF).stem, "4.2.3")]) == "PDF с текстом"
    assert answer_kind(db, [("скан 3 стр", "стр. 2")]) == "скан без слоя"
    assert answer_kind(db, [("скан 3 стр", "1.1")]) == "скан без слоя"
    assert answer_kind(db, [("Excel с паролем", "")]) == "Excel"            # не прочитан — вид по расширению
    assert answer_kind(db, [("нет такого файла", "1.1"), ("docx-версия", "")]) == "DOCX"
    assert answer_kind(db, [("нет такого файла", "1.1")]) == "вид не определён"
    # файл есть в папке библиотеки, но его расширение не индексируется (DjVu без DjVuLibre) — вид по расширению
    names = ["Учебник 1991.djvu", "Нормы копия.doc", "~$Нормы копия.doc"]
    assert answer_kind(db, [("учебник", "стр. 28")], names) == "DjVu"
    assert answer_kind(db, [("нормы копия", "8.6")], names) == "DOC"
    assert answer_kind(db, [("нет такого файла", "1.1")], names) == "вид не определён"


def test_etalon_doc_kind_from_library_folder(st, tmp_path):
    import dataclasses
    from etalon_synthetic import write_etalon
    from ntd_eval import evaluate
    lib = tmp_path / "lib"
    lib.mkdir()
    (lib / "Учебник 1991.djvu").write_bytes(b"AT&TFORM")
    rows_ = [[1, "", "сопротивление стали", "слова", "Учебник 1991", "стр. 28", "", "", "", "", "DjVu"]]
    est = dataclasses.replace(st, results_dir=tmp_path / "results", library=list(st.library) + [lib])
    res = evaluate(est, write_etalon(tmp_path / "e.xlsx", rows=rows_))
    assert res["by_kind"]["DjVu"]["n"] == 1 and "вид не определён" not in res["by_kind"]


def test_etalon_report_by_doc_kind(st, tmp_path):
    import dataclasses
    from etalon_synthetic import write_etalon
    from ntd_eval import evaluate, summary_lines
    rows_ = [[1, "", "расстояние бокс горной техники", "слова", "расстояния до боксов",
              "лист «Таблица 7», строка 3", "", "", "", "", "Excel"],
             [2, "", "складов подветренной", "слова", "ТЕСТ 9.99-999", "4.1", "", "", "", "", "PDF"]]
    est = dataclasses.replace(st, results_dir=tmp_path / "results")
    res = evaluate(est, write_etalon(tmp_path / "e.xlsx", rows=rows_))
    k = res["by_kind"]
    assert k["Excel"]["n"] == 1 and k["Excel"]["found"] == 1
    assert k["PDF с текстом"]["n"] == 1 and k["PDF с текстом"]["found"] == 1
    assert k["DjVu"]["n"] == 0 and list(k)[:8] == ["PDF с текстом", "скан без слоя", "скан с текстовым слоем",
                                                        "DOCX", "DOC", "Excel", "DjVu", "TXT"]
    text = "\n".join(summary_lines(res))
    assert "По видам документов (авто):" in text
    assert "  DjVu: нет вопросов — не измерено" in text
    assert "  Excel: 1 вопрос, найдено 1, recall@10 1,000" in text
    import openpyxl
    wb = openpyxl.load_workbook(res["report"])
    first = [r for r in wb["Итог"].iter_rows(values_only=True)]
    assert ("DOC", 0, "нет вопросов — не измерено", None, None) in [tuple(r[:5]) for r in first]
    assert wb["По вопросам"].cell(row=2, column=12).value == "Excel"
