# -*- coding: utf-8 -*-
"""
Сохранность реестра (спецификация 07, часть А): копия перед каждой записью, запись через временный файл
с проверкой, отказ перезаписывать книгу с фигурами и рисунками, реестр открыт в Excel — не трогаем.

Все книги Excel — вымышленные, создаются здесь же.
"""
from __future__ import annotations

import datetime as dt
import os
from pathlib import Path

import openpyxl
import pytest

import ntd_registry
from ntd_common import load_settings
from ntd_registry import backup_dir, update_registry


def settings(tmp_path, backups=None):
    lines = ["[paths]", f"library = {tmp_path / 'lib'}", f"index_db = {tmp_path / 'idx.sqlite'}",
             f"registry = {tmp_path / 'реестр_НТД.xlsx'}"]
    if backups is not None:
        lines += ["", "[registry]", f"backups = {backups}"]
    cfg = tmp_path / "config.ini"
    cfg.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return load_settings(cfg)


def docs(*names):
    return [{"relpath": n, "title": ""} for n in names]


def set_status(st, relpath, status):
    wb = openpyxl.load_workbook(st.registry)
    ws = wb.worksheets[0]
    for row in ws.iter_rows(min_row=2):
        if row[0].value == relpath:
            row[2].value = status
    wb.save(st.registry)


def rows(path):
    ws = openpyxl.load_workbook(path).worksheets[0]
    return [tuple(c.value for c in r[:3]) for r in ws.iter_rows(min_row=2)]


def leftovers(st):
    """Всё, что лежит рядом с реестром, кроме самого реестра и папки копий (временные файлы)."""
    return sorted(p.name for p in st.registry.parent.iterdir()
                  if p.name not in (st.registry.name, backup_dir(st).name, "config.ini"))


@pytest.fixture
def clock(monkeypatch):
    """Часы программы: каждая запись — на минуту позже, чтобы имена копий различались."""
    t = [dt.datetime(2026, 12, 20, 9, 0, 0)]

    def now():
        t[0] += dt.timedelta(minutes=1)
        return t[0]
    monkeypatch.setattr(ntd_registry, "_now", now)
    return t


def test_backups_setting_has_default_and_lower_bound(tmp_path):
    assert settings(tmp_path).registry_backups == 20
    assert settings(tmp_path, 5).registry_backups == 5
    assert settings(tmp_path, 0).registry_backups == 1        # без копий реестр не пишется
    assert settings(tmp_path, "много").registry_backups == 20


def test_each_write_leaves_a_backup_and_at_most_n_are_kept(tmp_path, clock, capsys):
    st = settings(tmp_path, 3)
    update_registry(st, docs("a.pdf"))                         # реестр создан: копировать было нечего
    assert not backup_dir(st).exists()
    set_status(st, "a.pdf", "действует")
    names = ["a.pdf"]
    for n in "bcde":
        before = st.registry.read_bytes()
        names.append(f"{n}.pdf")
        msg = update_registry(st, docs(*names))
        assert "добавлено 1" in msg
        newest = sorted(backup_dir(st).iterdir())[-1]
        assert newest.read_bytes() == before                     # копия — реестр до этой записи
        shown = Path(backup_dir(st).name) / newest.name
        assert f"Реестр: копия сохранена ({shown})" in capsys.readouterr().out
    kept = sorted(p.name for p in backup_dir(st).iterdir())
    assert kept == ["реестр_НТД_2026-12-20_09-02-00.xlsx", "реестр_НТД_2026-12-20_09-03-00.xlsx",
                    "реестр_НТД_2026-12-20_09-04-00.xlsx"]
    assert rows(st.registry)[0] == ("a.pdf", None, "действует")
    assert leftovers(st) == []


def test_backups_in_the_same_second_do_not_overwrite_each_other(tmp_path, monkeypatch):
    st = settings(tmp_path, 5)
    monkeypatch.setattr(ntd_registry, "_now", lambda: dt.datetime(2026, 12, 20, 9, 0, 0))
    names = []
    for n in "abcdefghijkl":                                   # 12 записей: 11 копий в одну секунду
        names.append(f"{n}.pdf")
        update_registry(st, docs(*names))
    kept = {p.name for p in backup_dir(st).iterdir()}
    # остались пять самых новых: порядок — по номеру копии, а не по алфавиту (_10 новее _9)
    assert kept == {f"реестр_НТД_2026-12-20_09-00-00_{i}.xlsx" for i in range(7, 12)}


def test_newest_copy_survives_when_the_clock_goes_back(tmp_path, monkeypatch):
    st = settings(tmp_path, 2)
    times = iter([dt.datetime(2026, 12, 20, 9, 0), dt.datetime(2026, 12, 20, 9, 5), dt.datetime(2026, 12, 20, 8, 0)])
    monkeypatch.setattr(ntd_registry, "_now", lambda: next(times))
    names = ["a.pdf"]
    update_registry(st, docs(*names))
    for n in "bcd":
        names.append(f"{n}.pdf")
        update_registry(st, docs(*names))
    kept = sorted(p.name for p in backup_dir(st).iterdir())
    assert kept == ["реестр_НТД_2026-12-20_08-00-00.xlsx", "реестр_НТД_2026-12-20_09-05-00.xlsx"]


def test_only_copies_are_deleted_from_the_backup_folder(tmp_path, clock):
    st = settings(tmp_path, 1)
    update_registry(st, docs("a.pdf"))
    backup_dir(st).mkdir()
    (backup_dir(st) / "мои заметки.xlsx").write_text("не трогать", encoding="utf-8")
    (backup_dir(st) / "реестр_НТД_старый.xlsx").write_text("не трогать", encoding="utf-8")
    update_registry(st, docs("a.pdf", "b.pdf"))
    update_registry(st, docs("a.pdf", "b.pdf", "c.pdf"))
    kept = sorted(p.name for p in backup_dir(st).iterdir())
    assert kept == ["мои заметки.xlsx", "реестр_НТД_2026-12-20_09-02-00.xlsx", "реестр_НТД_старый.xlsx"]


def test_nothing_changed_means_no_write_and_no_backup(tmp_path, clock):
    st = settings(tmp_path)
    update_registry(st, docs("a.pdf", "b.pdf"))
    before = st.registry.stat().st_mtime_ns, st.registry.read_bytes()
    msg = update_registry(st, docs("a.pdf", "b.pdf"))
    assert "добавлено 0" in msg
    assert (st.registry.stat().st_mtime_ns, st.registry.read_bytes()) == before
    assert not backup_dir(st).exists()


def test_save_that_crashes_leaves_registry_intact_and_no_temp_file(tmp_path, clock, monkeypatch):
    st = settings(tmp_path)
    update_registry(st, docs("a.pdf"))
    set_status(st, "a.pdf", "действует")
    before = st.registry.read_bytes()
    real = openpyxl.Workbook.save

    def crash(self, filename):
        Path(filename).write_bytes(b"PK\x03\x04 half written")   # сбой посреди записи
        raise OSError(28, "No space left on device")
    monkeypatch.setattr(openpyxl.Workbook, "save", crash)
    msg = update_registry(st, docs("a.pdf", "b.pdf"))
    monkeypatch.setattr(openpyxl.Workbook, "save", real)
    assert msg.startswith("реестр НЕ обновлён") and "No space left" in msg
    assert st.registry.read_bytes() == before
    assert leftovers(st) == []


def test_written_file_that_lost_data_is_not_used(tmp_path, clock, monkeypatch):
    # Сохранение «прошло», но в записанном файле нет строк с данными человека: реестр не заменяется.
    st = settings(tmp_path)
    update_registry(st, docs("a.pdf", "b.pdf"))
    set_status(st, "a.pdf", "действует")
    before = st.registry.read_bytes()
    real = openpyxl.Workbook.save

    def lossy(self, filename):
        wb = openpyxl.Workbook()
        wb.active.append(ntd_registry.REG_HEADERS)
        real(wb, filename)
    monkeypatch.setattr(openpyxl.Workbook, "save", lossy)
    msg = update_registry(st, docs("a.pdf", "b.pdf", "c.pdf"))
    monkeypatch.setattr(openpyxl.Workbook, "save", real)
    assert msg.startswith("реестр НЕ обновлён") and "проверк" in msg
    assert st.registry.read_bytes() == before
    assert leftovers(st) == []


def make_registry_with_chart(st):
    from openpyxl.chart import BarChart, Reference
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(ntd_registry.REG_HEADERS)
    ws.append(["a.pdf", "", "действует", "", "", "", "есть"])
    ws["J1"], ws["J2"] = "Документов", 1
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=10, min_row=1, max_row=2), titles_from_data=True)
    ws.add_chart(chart, "J4")
    wb.save(st.registry)


def test_registry_with_chart_or_picture_is_not_rewritten(tmp_path, clock):
    st = settings(tmp_path)
    make_registry_with_chart(st)
    before = st.registry.read_bytes()
    msg = update_registry(st, docs("a.pdf", "b.pdf"))
    assert "В реестре есть фигуры или рисунки, которые программа не умеет сохранять" in msg
    assert "Перенесите их в отдельный файл" in msg
    assert st.registry.read_bytes() == before
    assert not backup_dir(st).exists() and leftovers(st) == []


def test_registry_open_in_excel_is_not_touched_and_not_copied(tmp_path, clock, monkeypatch):
    st = settings(tmp_path)
    update_registry(st, docs("a.pdf"))
    before = st.registry.read_bytes()
    monkeypatch.setattr(ntd_registry, "_locked", lambda path: True)   # как файл, открытый в Excel
    msg = update_registry(st, docs("a.pdf", "b.pdf"))
    assert msg.startswith("реестр НЕ обновлён") and "закройте его" in msg and "ещё раз" in msg
    assert st.registry.read_bytes() == before
    assert not backup_dir(st).exists() and leftovers(st) == []


@pytest.mark.skipif(hasattr(os, "geteuid") and os.geteuid() == 0, reason="администратору «только чтение» не мешает")
def test_read_only_registry_is_not_touched(tmp_path, clock):
    st = settings(tmp_path)
    update_registry(st, docs("a.pdf"))
    before = st.registry.read_bytes()
    os.chmod(st.registry, 0o444)
    try:
        msg = update_registry(st, docs("a.pdf", "b.pdf"))
    finally:
        os.chmod(st.registry, 0o644)
    assert msg.startswith("реестр НЕ обновлён") and "только для чтения" in msg
    assert st.registry.read_bytes() == before
    assert not backup_dir(st).exists()


def test_moving_rows_is_also_saved_safely(tmp_path, clock, capsys):
    st = settings(tmp_path)
    update_registry(st, docs("a.pdf"))
    set_status(st, "a.pdf", "действует")
    before = st.registry.read_bytes()
    res = ntd_registry.rename_registry_rows(st, {"a.pdf": "x/a.pdf"})
    assert res["moved"] == 1 and not res["error"]
    assert rows(st.registry)[0] == ("x/a.pdf", None, "действует")
    (copy,) = backup_dir(st).iterdir()
    assert copy.read_bytes() == before
    assert "Реестр: копия сохранена" in capsys.readouterr().out


def test_moving_rows_in_registry_with_chart_is_refused(tmp_path, clock):
    st = settings(tmp_path)
    make_registry_with_chart(st)
    before = st.registry.read_bytes()
    res = ntd_registry.rename_registry_rows(st, {"a.pdf": "x/a.pdf"})
    assert res["moved"] == 0 and "фигуры или рисунки" in res["error"]
    assert st.registry.read_bytes() == before
