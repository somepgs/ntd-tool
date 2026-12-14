# -*- coding: utf-8 -*-
"""Адреса API: индексация, отчёт по документу, перечень ссылок, сравнение, качество поиска, проверка установки."""
from __future__ import annotations

import re
import urllib.parse
from pathlib import Path

import ntd_eval
from ntd_common import NtdError
from ntd_search import doc_report


def file_result(req, name: str):
    base = req.app.st.results_dir.resolve()
    p = (base / name).resolve()
    if p.parent != base or not p.is_file():
        return req.reply_error(404, "Файл не найден.")
    if p.suffix.lower() == ".html":
        return req.reply_bytes(200, p.read_bytes(), "text/html; charset=utf-8")
    return req.reply_file(p, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                          if p.suffix.lower() == ".xlsx" else "application/octet-stream", "attachment")


def api_index_status(req, qs):
    return req.reply(req.app.job.status(int((qs.get("from") or ["0"])[0])))


def api_index_start(req, b):
    req.app.job.start(bool(b.get("force")))
    return req.reply({"ok": True})


def api_report(req, b):
    doc_id = int(b.get("doc_id") or 0)
    token = req.app.token

    def link(_path, page):
        return f"/file/{doc_id}?t={token}" + (f"#page={page}" if page else "")
    con = req.app.db()
    try:
        row = con.execute("SELECT name FROM docs WHERE id = ?", (doc_id,)).fetchone()
        if not row:
            raise NtdError("Документ не найден в индексе.")
        with req.app.render_lock:
            path = doc_report(con, req.app.st, req.app.registry(), Path(row["name"]).stem,
                              ids=[doc_id], link=link)
    finally:
        con.close()
    if not path:
        raise NtdError("Документ не найден в индексе.")
    return req.reply({"url": f"/results/{urllib.parse.quote(path.name)}"})


def api_refs(req, b):
    args = ["--no-open"]
    if b.get("doc"):
        args += ["--doc", str(b["doc"])]
    code, out = req.app.run_tool("ntd_refs.py", *args, timeout=1800)
    m = re.search(r"^Excel: (.+)$", out, re.M)
    if code != 0 or not m:
        raise NtdError(out.strip().splitlines()[-1] if out.strip() else "Перечень не составлен.")
    name = Path(m.group(1).strip()).name
    lines = [x for x in out.splitlines() if x.strip()][:28]
    return req.reply({"url": f"/results/{urllib.parse.quote(name)}", "name": name, "summary": lines})


def api_diff(req, b):
    old, new = str(b.get("old") or "").strip().strip('"'), str(b.get("new") or "").strip().strip('"')
    if not old or not new:
        raise NtdError("Укажите оба файла: старую и новую редакцию.")
    for p in (old, new):
        if not Path(p).is_file():
            raise NtdError(f"Файл не найден: {p}")
    code, out = req.app.run_tool("ntd_diff.py", old, new, "--no-open", timeout=3600)
    m = re.search(r"^Отчёт: (.+)$", out, re.M)
    if code != 0 or not m:
        raise NtdError(out.strip().splitlines()[-1] if out.strip() else "Сравнение не выполнено.")
    summary = next((x for x in out.splitlines() if x.startswith("Изменено")), "")
    return req.reply({"url": f"/results/{urllib.parse.quote(Path(m.group(1).strip()).name)}",
                      "summary": summary})


def api_eval(req, b):
    """Проверка качества поиска по эталону (спецификация 00): итог для окна и отчёт Excel."""
    st = req.app.st
    if not st.index_db.exists():
        raise NtdError("Индекс ещё не создан — сначала нажмите «Обновить индекс».")
    con = req.app.db()
    try:
        res = ntd_eval.evaluate(st, con=con)
    finally:
        con.close()
    if res["created"]:
        return req.reply({"created": True, "etalon": str(res["etalon"])})
    name = res["report"].name
    return req.reply({"created": False, "etalon": str(res["etalon"]), "lines": ntd_eval.summary_lines(res),
                      "warnings": res["warnings"], "name": name,
                      "url": f"/results/{urllib.parse.quote(name)}"})


def api_check(req, b):
    code, out = req.app.run_tool("ntd_check.py", timeout=600)
    return req.reply({"ok": code == 0, "output": out.strip()})
