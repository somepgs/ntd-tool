# -*- coding: utf-8 -*-
"""Папки библиотеки: запись строки library в config.ini, добавить / убрать папку."""
from __future__ import annotations

import os
import re
import sqlite3

from ntd_common import CONFIG_EXAMPLE, NtdError, connect_db, resolve_path


def save_library(st, value, check=None) -> list:
    """
    Записать папки с нормативами в config.ini (остальные строки файла не трогаются).
    value — список папок или строка «A | B». check — какие папки проверить на существование
    (по умолчанию все).
    """
    items = value if isinstance(value, (list, tuple)) else str(value).split("|")
    parts = [str(x).strip().strip('"') for x in items if str(x).strip().strip('"')]
    if not parts:
        raise NtdError("Укажите папку с нормативами.")
    missing = [x for x in (parts if check is None else check) if not resolve_path(x).is_dir()]
    if missing:
        raise NtdError("Папка не найдена: " + "; ".join(missing) +
                       ". Проверьте путь или выберите папку кнопкой «Добавить папку…».")
    line = "library = " + " | ".join(parts)
    path = st.config_path
    src = path if path.exists() else path.with_name(CONFIG_EXAMPLE)   # нет config.ini — берём шаблон с пояснениями
    text = src.read_text(encoding="utf-8-sig") if src.exists() else "[paths]\n"
    lines = text.split("\n")
    lay = _paths_layout(lines)
    if lay["library"]:
        first, last, indent = lay["library"]
        # Строки значения заменяются одной; пустые строки и комментарии между ними остаются как были.
        lines[first:last + 1] = [indent + line] + [x for x in lines[first + 1:last + 1] if _is_blank_or_comment(x)]
        text = "\n".join(lines)
    elif lay["header"] is not None:
        # Строки library нет — вставляем сразу после [paths] с отступом следующей значимой строки: тогда та
        # не станет продолжением значения library (продолжение — только строка с бо́льшим отступом).
        after = next((x for x in lines[lay["header"] + 1:] if not _is_blank_or_comment(x)), "")
        lines.insert(lay["header"] + 1, after[:len(after) - len(after.lstrip())] + line)
        text = "\n".join(lines)
    else:
        # Раздела [paths] нет — дописываем его в конец: строка без отступа не может оказаться продолжением значения.
        text = (text.rstrip("\n") + "\n\n" if text.strip() else "") + "[paths]\n" + line + "\n"
    path.write_text(text, encoding="utf-8")
    return parts


_SECTION_RE = re.compile(r"\[(?P<name>.+)\]")
_OPTION_RE = re.compile(r"(?P<name>.*?)\s*[=:]")


def _is_blank_or_comment(raw: str) -> bool:
    s = raw.strip()
    return not s or s[0] in "#;"


def _paths_layout(lines: list) -> dict:
    """
    Разбор config.ini так, как его читает configparser: имя параметра в любом регистре, «=» или «:», значение
    может продолжаться на следующих строках с бо́льшим отступом, пустые строки и комментарии его не прерывают.
    → {"library": (первая строка, последняя строка, отступ) или None, "header": строка [paths] или None}.
    """
    out = {"library": None, "header": None}
    section, opt_indent = None, None
    for i, raw in enumerate(lines):
        if _is_blank_or_comment(raw):
            continue
        indent = len(raw) - len(raw.lstrip())
        if opt_indent is not None and indent > opt_indent:
            continue                           # продолжение значения предыдущего параметра
        opt_indent = None
        m = _SECTION_RE.match(raw.strip())
        if m:
            section = m.group("name")
            if section == "paths" and out["header"] is None:
                out["header"] = i
            continue
        m = _OPTION_RE.match(raw.strip())
        if m:
            opt_indent = indent
            if section == "paths" and out["library"] is None and m.group("name").strip().lower() == "library":
                out["library"] = (i, _last_value_line(lines, i), raw[:indent])
    return out


def _last_value_line(lines: list, first: int) -> int:
    """Последняя непустая строка значения, начинающегося в строке first (без хвостовых пустых и комментариев)."""
    indent = len(lines[first]) - len(lines[first].lstrip())
    last = first
    for i in range(first + 1, len(lines)):
        if _is_blank_or_comment(lines[i]):
            continue
        if len(lines[i]) - len(lines[i].lstrip()) > indent:
            last = i
        else:
            break
    return last


def _same_folder_key(p) -> str:
    return os.path.normcase(os.path.normpath(str(p)))


def _is_inside(child, parent) -> bool:
    """child лежит внутри parent (на любой глубине) и не совпадает с ним."""
    c, p = _same_folder_key(child), _same_folder_key(parent)
    return c != p and c.startswith(p.rstrip("\\/") + os.sep)


def add_library_folder(st, folder: str) -> tuple:
    """
    Добавить папку в список папок библиотеки. Возвращает (папки, пояснение).
    Папка внутри уже добавленной не нужна: она и так просматривается, а её подпапки — разделы.
    Если добавить папку, в которой лежит уже добавленная, та убирается из списка (иначе документы
    попали бы в индекс дважды).
    """
    new = str(folder or "").strip().strip('"')
    if not new:
        raise NtdError("Укажите папку: выберите её кнопкой «Добавить папку…» или впишите путь.")
    path = resolve_path(new)
    if not path.is_dir():
        raise NtdError(f"Папка не найдена: {new}. Проверьте путь или выберите папку кнопкой «Добавить папку…».")
    keep, dropped = [], []
    for raw in st.library_raw:
        cur = resolve_path(raw)
        if _same_folder_key(cur) == _same_folder_key(path):
            raise NtdError(f"Эта папка уже есть в списке: {raw}")
        if _is_inside(path, cur):
            raise NtdError(f"Папка {new} уже входит в папку библиотеки {raw}: её документы и так просматриваются, "
                           "а подпапки первого уровня становятся разделами. Добавлять её не нужно.")
        (dropped if _is_inside(cur, path) else keep).append(raw)
    # Ни одной папки из списка нет на диске и из них ничего не прочитано в индекс — это папка-пример
    # из шаблона (первый запуск) или опечатка: новая папка её заменяет, иначе индекс не обновится.
    # Папку, из которой документы уже в индексе, не трогаем (сетевой диск мог быть временно отключён).
    absent = [raw for raw in keep if not resolve_path(raw).is_dir()]
    replaced = []
    if keep and len(absent) == len(keep) and not (_indexed_roots(st) & {_same_folder_key(resolve_path(x)) for x in absent}):
        replaced, keep, absent = keep, [], []
    parts = save_library(st, keep + [new], check=[new])
    notes = []
    if replaced:
        notes.append("Заменена папка, которой нет на диске: " + "; ".join(replaced))
    if dropped:
        notes.append("Убрано из списка, потому что входит в добавленную папку: " + "; ".join(dropped))
    if absent:
        notes.append("Сейчас нет на диске: " + "; ".join(absent) + ". Пока такая папка в списке, индекс не "
                     "обновится: подключите её (сетевой диск, флешка) или нажмите у неё «Убрать», если она "
                     "больше не нужна")
    return parts, ". ".join(notes)


def _indexed_roots(st) -> set:
    """Папки библиотеки, из которых в индексе есть документы (в виде _same_folder_key)."""
    if not st.index_db.exists():
        return set()
    try:
        con = connect_db(st)
        try:
            return {_same_folder_key(r[0]) for r in con.execute("SELECT DISTINCT root FROM docs")}
        finally:
            con.close()
    except (NtdError, sqlite3.Error):
        return set()


def remove_library_folder(st, folder: str) -> list:
    """Убрать папку из списка папок библиотеки (сами файлы не трогаются)."""
    target = _same_folder_key(resolve_path(str(folder or "").strip().strip('"')))
    keep = [raw for raw in st.library_raw if _same_folder_key(resolve_path(raw)) != target]
    if len(keep) == len(st.library_raw):
        raise NtdError("Такой папки нет в списке. Закройте и откройте раздел «Настройки» заново.")
    if not keep:
        raise NtdError("Нельзя убрать единственную папку: программе нужна хотя бы одна. "
                       "Сначала добавьте другую папку, потом уберите эту.")
    return save_library(st, keep, check=[])
