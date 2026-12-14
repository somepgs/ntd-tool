# -*- coding: utf-8 -*-
"""Адреса API: папки библиотеки, выбор пути, «открыть», ярлыки, выход."""
from __future__ import annotations

import threading
from pathlib import Path

import ntd_eval
from ntd_common import TOOL_DIR, NtdError
from ntd_query import dictionary_path, ensure_dictionary
from ntd_registry import backup_dir

from .library import add_library_folder, remove_library_folder, save_library
from .windows import make_shortcuts, open_with_system, pick_path


def api_settings(req, b):
    """Папки библиотеки: add — добавить одну, remove — убрать одну, library — записать весь список."""
    note = ""
    if "add" in b:
        parts, note = add_library_folder(req.app.st, b.get("add"))
    elif "remove" in b:
        parts = remove_library_folder(req.app.st, b.get("remove"))
    else:
        parts = save_library(req.app.st, b.get("library", ""))
    req.app.reload_settings()
    return req.reply({"ok": True, "library": [str(p) for p in req.app.st.library], "saved": parts,
                      "note": note, "missing": any(not p.is_dir() for p in req.app.st.library)})


def api_pick(req, b):
    kind = "folder" if b.get("kind") == "folder" else "file"
    title = "Папка с нормативами" if kind == "folder" else str(b.get("title") or "Выберите файл")
    return req.reply({"path": pick_path(kind, title, str(b.get("initial") or ""))})


def api_open(req, b):
    st, what = req.app.st, b.get("what")
    if what == "registry":
        if not st.registry.exists():
            raise NtdError("Реестра ещё нет — он появится после первой индексации.")
        open_with_system(st.registry)
    elif what == "dictionary":                # словарь поиска (спецификация 11, 11.3): нет — создаётся из шаблона
        note = ensure_dictionary(st)
        path = dictionary_path(st)
        if not path.exists():
            raise NtdError(note[0].upper() + note[1:] + "." if note else "Словарь поиска не создан.")
        open_with_system(path)
    elif what == "backups":                   # копии реестра (спецификация 07)
        if not backup_dir(st).is_dir():
            raise NtdError("Копий реестра ещё нет — первая появится, когда программа в следующий раз изменит реестр.")
        open_with_system(backup_dir(st))
    elif what == "tables":
        st.tables_dir.mkdir(parents=True, exist_ok=True)
        open_with_system(st.tables_dir)
    elif what == "folder":
        open_with_system(TOOL_DIR)
    elif what == "etalon":                    # нет эталона — создаётся шаблон
        ntd_eval.create_template(st.etalon)
        open_with_system(st.etalon)
    elif what == "result":
        name = Path(str(b.get("name") or "")).name
        open_with_system(st.results_dir / name)
    elif what == "doc":
        con = req.app.db()
        row = con.execute("SELECT path FROM docs WHERE id = ?", (int(b.get("doc_id") or 0),)).fetchone()
        con.close()
        if not row:
            raise NtdError("Документ не найден в индексе.")
        open_with_system(Path(row["path"]))
    else:
        raise NtdError("Неизвестное действие.")
    return req.reply({"ok": True})


def api_shortcut(req, b):
    return req.reply({"created": make_shortcuts(req.app.config_arg)})


def api_quit(req, b):
    if req.app.job.running:
        raise NtdError("Идёт индексация — дождитесь окончания.")
    threading.Timer(0.5, req.app.shutdown, args=("завершено пользователем",)).start()
    return req.reply({"ok": True})
