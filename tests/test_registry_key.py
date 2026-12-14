# -*- coding: utf-8 -*-
"""
Строка реестра находится по отпечатку файла (ADR 0011, спецификация 07, часть Б).

Отпечаток — SHA-256 содержимого файла. Статус, вписанный человеком, принадлежит документу, а не пути: смена
папок библиотеки, переименование и возвращение файла его не теряют; новая редакция под тем же именем помечается
«файл изменился — проверьте статус». Все документы — вымышленные TXT-файлы, созданные здесь же.
"""
from __future__ import annotations

import contextlib
import datetime as dt
import io
from pathlib import Path

import openpyxl
import pytest
from conftest import write_config

import ntd_index
import ntd_registry
from ntd_common import REG_HEADERS, connect_db, load_settings, path_key, read_registry, status_info
from ntd_web import add_library_folder

FP = "Отпечаток файла (служебный — не менять)"


def make(tmp_path, files: dict, library) -> Path:
    """Библиотека из TXT-файлов {путь от tmp_path: текст} и config.ini к ней."""
    for rel, text in files.items():
        write(tmp_path / rel, text)
    work = tmp_path / "work"
    work.mkdir(exist_ok=True)
    return write_config(work / "config.ini", library, work, ocr=False)


def write(path: Path, text: str):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("Резервуары для нефтепродуктов. " + text, encoding="utf-8")


def index(cfg, *args) -> str:
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        rc = ntd_index.main(["--config", str(cfg), *args])
    assert rc in (0, 2), out.getvalue()
    return out.getvalue()


def table(cfg) -> list:
    """Строки реестра: (путь, статус, наличие файла, отпечаток)."""
    ws = openpyxl.load_workbook(load_settings(cfg).registry).worksheets[0]
    head = [c.value for c in ws[1]]
    fpc = head.index(FP)
    return [(r[0].value, r[2].value, r[6].value, r[fpc].value) for r in ws.iter_rows(min_row=2)
            if r[0].value or r[fpc].value]


def set_cell(cfg, row: int, col: int, value):
    """Человек вписывает в реестр: строка row (с 1 — первая строка данных), столбец col (с 1)."""
    st = load_settings(cfg)
    wb = openpyxl.load_workbook(st.registry)
    wb.worksheets[0].cell(row=row + 1, column=col, value=value)
    wb.save(st.registry)


def status(cfg, file: Path):
    return (read_registry(load_settings(cfg)).get(path_key(file)) or {}).get("status")


def relpaths(cfg) -> dict:
    con = connect_db(load_settings(cfg))
    try:
        return {r["path"]: r["relpath"] for r in con.execute("SELECT path, relpath FROM docs")}
    finally:
        con.close()


@pytest.fixture
def day(monkeypatch):
    monkeypatch.setattr(ntd_registry, "_now", lambda: dt.datetime(2026, 12, 20, 9, 0, 0))


def test_registry_gets_a_fingerprint_column(tmp_path):
    cfg = make(tmp_path, {"lib/a.txt": "А"}, tmp_path / "lib")
    index(cfg)
    ws = openpyxl.load_workbook(load_settings(cfg).registry).worksheets[0]
    assert [c.value for c in ws[1]] == REG_HEADERS and REG_HEADERS[-1] == FP
    sha = ntd_registry.file_sha256(tmp_path / "lib" / "a.txt")
    assert table(cfg) == [("a.txt", None, "есть", sha)] and len(sha) == 64


@pytest.mark.parametrize("force", [False, True])
def test_status_follows_the_document_when_library_folders_change(tmp_path, force):
    norm = tmp_path / "norm"
    cfg = make(tmp_path, {"norm/oil/rus/a.txt": "А", "norm/general/g.txt": "Г"}, norm / "oil")
    index(cfg)
    set_cell(cfg, 1, 3, "отменён")
    add_library_folder(load_settings(cfg), str(norm))
    out = index(cfg, *(["--force"] if force else []))
    a = norm / "oil" / "rus" / "a.txt"
    assert relpaths(cfg)[str(a)] == str(Path("oil/rus/a.txt"))
    assert status(cfg, a) == "отменён"
    rows = table(cfg)
    assert [r[:3] for r in rows] == [(str(Path("oil/rus/a.txt")), "отменён", "есть"),
                                     (str(Path("general/g.txt")), None, "есть")]   # строка та же, путь новый
    if not force:
        assert "документы перенесены в новые разделы: 1" in out


def test_registry_open_in_excel_does_not_hold_documents_back(tmp_path, monkeypatch):
    norm = tmp_path / "norm"
    cfg = make(tmp_path, {"norm/oil/rus/a.txt": "А"}, norm / "oil")
    index(cfg)
    set_cell(cfg, 1, 3, "отменён")
    add_library_folder(load_settings(cfg), str(norm))
    monkeypatch.setattr(ntd_registry, "_locked", lambda path: True)
    out = index(cfg)
    assert "закройте его" in out
    a = norm / "oil" / "rus" / "a.txt"
    assert relpaths(cfg)[str(a)] == str(Path("oil/rus/a.txt"))        # документ в новом разделе сразу
    assert table(cfg)[0][0] == str(Path("rus/a.txt"))                 # реестр пока прежний,
    assert status(cfg, a) == "отменён"                                # но статус находится по отпечатку
    monkeypatch.undo()
    index(cfg)
    assert table(cfg)[0][:3] == (str(Path("oil/rus/a.txt")), "отменён", "есть")


def test_renamed_file_keeps_its_status(tmp_path):
    cfg = make(tmp_path, {"lib/СП 1.txt": "Свод правил"}, tmp_path / "lib")
    index(cfg)
    set_cell(cfg, 1, 3, "действует")
    (tmp_path / "lib" / "СП 1.txt").rename(tmp_path / "lib" / "СП 1 (ред. 2025).txt")
    index(cfg)
    assert status(cfg, tmp_path / "lib" / "СП 1 (ред. 2025).txt") == "действует"
    assert [r[:3] for r in table(cfg)] == [("СП 1 (ред. 2025).txt", "действует", "есть")]


def test_new_edition_under_the_same_name_is_marked_for_checking(tmp_path, day):
    cfg = make(tmp_path, {"lib/a.txt": "Первая редакция"}, tmp_path / "lib")
    index(cfg)
    set_cell(cfg, 1, 3, "действует")
    a = tmp_path / "lib" / "a.txt"
    write(a, "Вторая редакция, дополненная и исправленная")
    out = index(cfg)
    assert "файлов изменилось 1 — проверьте статус" in out
    mark = "файл изменился 20.12.2026 — проверьте статус"
    assert table(cfg) == [("a.txt", "действует", mark, ntd_registry.file_sha256(a))]
    entry = read_registry(load_settings(cfg))[path_key(a)]
    assert status_info(entry) == ("warn", "действует — файл изменился, проверьте статус")
    index(cfg)
    assert table(cfg)[0][2] == mark                                   # пометка держится, пока её не снимут
    set_cell(cfg, 1, 7, "есть")                                       # человек проверил статус
    index(cfg)
    assert table(cfg)[0][2] == "есть"
    assert status_info(read_registry(load_settings(cfg))[path_key(a)])[0] == "ok"


def test_same_file_in_two_folders_shares_one_row(tmp_path):
    files = {"A/general/x.txt": "Один и тот же файл", "B/general/x.txt": "Один и тот же файл", "B/y.txt": "Другой"}
    cfg = make(tmp_path, files, f"{tmp_path / 'A'} | {tmp_path / 'B'}")
    index(cfg)
    assert [r[0] for r in table(cfg)] == [str(Path("general/x.txt")), "y.txt"]
    set_cell(cfg, 1, 3, "действует")
    index(cfg)
    assert len(table(cfg)) == 2
    assert status(cfg, tmp_path / "A" / "general" / "x.txt") == "действует"
    assert status(cfg, tmp_path / "B" / "general" / "x.txt") == "действует"


def test_different_files_with_the_same_path_get_their_own_rows(tmp_path):
    files = {"A/general/x.txt": "Редакция из папки А", "B/general/x.txt": "Совсем другой документ из папки Б"}
    cfg = make(tmp_path, files, f"{tmp_path / 'A'} | {tmp_path / 'B'}")
    index(cfg)
    rows = table(cfg)
    assert [r[0] for r in rows] == [str(Path("general/x.txt"))] * 2 and rows[0][3] != rows[1][3]
    sha_a = ntd_registry.file_sha256(tmp_path / "A" / "general" / "x.txt")
    set_cell(cfg, 1 if rows[0][3] == sha_a else 2, 3, "отменён")
    set_cell(cfg, 2 if rows[0][3] == sha_a else 1, 3, "действует")
    index(cfg)
    assert status(cfg, tmp_path / "A" / "general" / "x.txt") == "отменён"
    assert status(cfg, tmp_path / "B" / "general" / "x.txt") == "действует"


def test_row_without_fingerprint_is_found_by_path(tmp_path):
    # Реестр без служебного столбца (прошлая версия или столбец стёрли) и со своим столбцом человека: строка
    # находится по пути, отпечаток пишется в первый свободный столбец справа, свой столбец не тронут.
    cfg = make(tmp_path, {"lib/a.txt": "А", "lib/b.txt": "Б"}, tmp_path / "lib")
    st = load_settings(cfg)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(REG_HEADERS[:7] + ["Мой столбец"])
    ws.append(["a.txt", "СП А", "действует", "01.12.2026", "сайт", "", "есть", "моё"])
    wb.save(st.registry)
    out = index(cfg)
    assert "добавлено 1" in out
    ws = openpyxl.load_workbook(st.registry).worksheets[0]
    assert [c.value for c in ws[1]] == REG_HEADERS[:7] + ["Мой столбец", FP]
    assert [c.value for c in ws[2]] == ["a.txt", "СП А", "действует", "01.12.2026", "сайт", None, "есть", "моё",
                                        ntd_registry.file_sha256(tmp_path / "lib" / "a.txt")]
    assert ws.cell(row=3, column=1).value == "b.txt" and ws.cell(row=3, column=8).value is None
    assert status(cfg, tmp_path / "lib" / "a.txt") == "действует"


def test_file_that_comes_back_under_another_name_gets_its_status_back(tmp_path):
    lib = tmp_path / "lib"
    cfg = make(tmp_path, {"lib/a.txt": "А", "lib/b.txt": "Б"}, lib)
    index(cfg)
    set_cell(cfg, 1, 3, "отменён")
    (lib / "a.txt").rename(tmp_path / "a.txt")                         # убрали из библиотеки
    out = index(cfg)
    assert "файлов не найдено 1" in out
    assert table(cfg)[0][:3] == ("a.txt", "отменён", "файл не найден")
    (lib / "архив").mkdir()
    (tmp_path / "a.txt").rename(lib / "архив" / "a-old.txt")         # вернули в другую папку и под другим именем
    index(cfg)
    assert table(cfg)[0][:3] == (str(Path("архив/a-old.txt")), "отменён", "есть")
    assert len(table(cfg)) == 2


def test_moved_and_changed_at_once_keeps_the_old_row(tmp_path):
    # Файл одновременно переехал и изменился: найти его строку не по чему — у документа новая строка,
    # прежняя остаётся со статусом и пометкой «файл не найден» (человек решает сам). Ничего не теряется.
    norm = tmp_path / "norm"
    cfg = make(tmp_path, {"norm/oil/rus/a.txt": "Первая редакция"}, norm / "oil")
    index(cfg)
    set_cell(cfg, 1, 3, "отменён")
    add_library_folder(load_settings(cfg), str(norm))
    write(norm / "oil" / "rus" / "a.txt", "Вторая редакция, совсем другая по длине")
    index(cfg)
    assert [r[:3] for r in table(cfg)] == [(str(Path("rus/a.txt")), "отменён", "файл не найден"),
                                           (str(Path("oil/rus/a.txt")), None, "есть")]


def test_links_in_registry_stay_with_their_rows(tmp_path):
    norm = tmp_path / "norm"
    cfg = make(tmp_path, {"norm/oil/a.txt": "А", "norm/oil/b.txt": "Б"}, norm / "oil")
    index(cfg)
    st = load_settings(cfg)
    wb = openpyxl.load_workbook(st.registry)
    ws = wb.worksheets[0]
    for r, (src, url) in ((2, ("источник A", "https://example.org/A")), (3, ("источник B", "https://example.org/B"))):
        ws.cell(row=r, column=5, value=src).hyperlink = url
    wb.save(st.registry)
    add_library_folder(st, str(norm))
    index(cfg)
    ws = openpyxl.load_workbook(st.registry).worksheets[0]
    links = {r[0].value: (r[4].value, r[4].hyperlink.target) for r in ws.iter_rows(min_row=2)}
    assert links == {str(Path("oil/a.txt")): ("источник A", "https://example.org/A"),
                     str(Path("oil/b.txt")): ("источник B", "https://example.org/B")}


def test_stopped_indexing_does_not_touch_registry(tmp_path, monkeypatch):
    cfg = make(tmp_path, {"lib/a.txt": "А", "lib/b.txt": "Б"}, tmp_path / "lib")
    index(cfg)
    set_cell(cfg, 1, 3, "отменён")
    before = load_settings(cfg).registry.read_bytes()
    real = ntd_index.extract_document

    def extract(path, *a, **kw):
        if path.name == "b.txt":
            raise KeyboardInterrupt
        return real(path, *a, **kw)
    monkeypatch.setattr(ntd_index, "extract_document", extract)
    out = index(cfg, "--force")
    assert "реестр не обновлён: индексация остановлена" in out.lower()
    assert load_settings(cfg).registry.read_bytes() == before
    monkeypatch.undo()
    index(cfg)
    assert [r[:3] for r in table(cfg)] == [("a.txt", "отменён", "есть"), ("b.txt", None, "есть")]


def test_fingerprints_are_counted_only_for_new_and_changed_files(tmp_path, monkeypatch):
    lib = tmp_path / "lib"
    cfg = make(tmp_path, {"lib/a.txt": "А", "lib/b.txt": "Б"}, lib)
    counted = []
    real = ntd_registry.file_sha256
    monkeypatch.setattr(ntd_registry, "file_sha256", lambda p: counted.append(Path(p).name) or real(p))
    assert "Отпечатки файлов посчитаны: 2" in index(cfg)
    counted.clear()
    out = index(cfg)
    assert counted == [] and "Отпечатки файлов" not in out
    write(lib / "b.txt", "Б, вторая редакция с другой длиной")
    index(cfg)
    assert counted == ["b.txt"]
    (lib / "a.txt").unlink()
    index(cfg)
    con = connect_db(load_settings(cfg))
    assert [r[0] for r in con.execute("SELECT path FROM fingerprints")] == [str(lib / "b.txt")]
    con.close()
