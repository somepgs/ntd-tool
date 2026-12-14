# -*- coding: utf-8 -*-
"""Адреса API: состояние, документы, поиск, картинка участка страницы, файл документа."""
from __future__ import annotations

import os
import sqlite3
import sys
from pathlib import Path

from ntd_common import (TOOL_DIR, NtdError, doc_labels, highlight_ranges, latest_indexed, list_sections,
                        make_snippet, ocr_plan, parse_query, path_key, section_doc_ids, section_label, spans_list,
                        status_info, token_matcher, version_label)
from ntd_search import KIND_LABEL, esc_hl, location, render_region, run_search

try:
    import pymupdf
except ImportError:
    pymupdf = None


def api_state(req, qs):
    st = req.app.st
    on, _langs, _td, note = ocr_plan(st)
    d = {"library": [str(p) for p in st.library], "library_ok": [p.is_dir() for p in st.library],
         "index_exists": st.index_db.exists(), "docs": 0, "chunks": 0, "last_indexed": "",
         "windows": os.name == "nt", "job": req.app.job.brief(), "ocr": {"on": on, "note": note},
         "config": str(st.config_path), "tool_dir": str(TOOL_DIR), "python": sys.version.split()[0],
         "port": req.app.port, "pdf_ok": pymupdf is not None, "registry": str(st.registry),
         "registry_exists": st.registry.exists(), "sections": [], "version": version_label()}
    if d["index_exists"]:
        try:
            con = req.app.db()
            d["docs"] = con.execute("SELECT COUNT(*) FROM docs").fetchone()[0]
            d["chunks"] = con.execute("SELECT COUNT(*) FROM chunks").fetchone()[0]
            d["last_indexed"] = latest_indexed(con)
            d["sections"] = [{k: s[k] for k in ("key", "name", "path", "root", "folder", "docs", "chunks")}
                             for s in list_sections(con, st.library)]
            con.close()
        except (NtdError, sqlite3.Error) as e:
            d["index_error"] = str(e)
    return req.reply(d)


def api_docs(req, qs):
    con = req.app.db()
    reg = req.app.registry()
    sec_of = {i: s["key"] for s in list_sections(con, req.app.st.library) for i in s["ids"]}
    out = []
    for r in con.execute("SELECT id, path, relpath, name, title, ext, pages, chunks, tables, ocr_pages, "
                         "images_no_text, indexed_at, warnings FROM docs ORDER BY relpath"):
        entry = reg.get(path_key(r["path"]))
        lvl, label = status_info(entry)
        main, sub = doc_labels(r["name"], r["title"], entry)
        out.append({"id": r["id"], "label": main, "sub": sub, "relpath": r["relpath"], "ext": r["ext"],
                    "pages": r["pages"] or 0, "chunks": r["chunks"] or 0, "tables": r["tables"] or 0,
                    "ocr_pages": r["ocr_pages"] or 0, "images": r["images_no_text"] or 0,
                    "indexed_at": r["indexed_at"] or "", "warnings": r["warnings"] or "",
                    "status": {"level": lvl, "label": label}, "section": sec_of.get(r["id"], "")})
    con.close()
    return req.reply({"docs": out})


def api_search(req, b):
    text = str(b.get("q") or "").strip()
    mode = "re" if b.get("mode") == "re" else "words"
    clause = str(b.get("clause") or "").strip() or None
    q = parse_query("" if mode == "re" else text, regex=(text or None) if mode == "re" else None,
                    clause=clause)
    if q.errors:
        return req.reply({"errors": q.errors, "hits": []})
    if q.is_empty():
        return req.reply({"errors": ["Введите, что найти: слова, фразу в кавычках или номер пункта."],
                          "hits": []})
    ids = b.get("doc_ids")
    ids = [int(x) for x in ids] if isinstance(ids, list) and ids else None
    kind = b.get("kind") if b.get("kind") in ("text", "ocr", "table") else None
    limit = max(5, min(int(b.get("limit") or req.app.st.max_results), 500))
    wanted = b.get("sections")
    wanted = [str(x) for x in wanted if str(x).strip()] if isinstance(wanted, list) else []
    con = req.app.db()
    try:
        sections = list_sections(con, req.app.st.library)
        sec_ids, unknown = section_doc_ids(con, wanted, sections)
        if sec_ids is not None and not sec_ids:
            names = ", ".join(dict.fromkeys(section_label(x) for x in unknown))
            msg = (f"Выбранные разделы ещё не прочитаны: {names}. Идёт обновление индекса — дождитесь его "
                   "окончания или нажмите «Все» в строке «Где искать»." if req.app.job.running else
                   f"Выбранных разделов нет в индексе: {names}. Нажмите «Все» в строке «Где искать» "
                   "или отметьте разделы заново.")
            return req.reply({"errors": [msg], "hits": []})
        note = ""
        if sec_ids is not None and unknown:
            # Часть выбранных разделов есть, часть — нет: ищем в тех, что есть, и говорим, где не искали.
            names = list(dict.fromkeys(section_label(x) for x in unknown))
            one, listed = len(names) == 1, ", ".join(names)
            if req.app.job.running:
                note = (f"Раздел «{listed}» ещё не прочитан, в нём не искали" if one else
                        f"Разделы ещё не прочитаны, в них не искали: {listed}") + \
                    " — поиск повторится после обновления индекса."
            else:
                note = (f"Раздела «{listed}» нет в индексе, в нём не искали." if one else
                        f"Разделов нет в индексе, в них не искали: {listed}.")
        if sec_ids is not None:
            ids = sec_ids if ids is None else [i for i in ids if i in set(sec_ids)]
        hits = run_search(con, q, limit, kind, ids=ids)
    except sqlite3.OperationalError as e:
        return req.reply({"errors": [f"Запрос не разобран ({e}). Проверьте кавычки и знаки."], "hits": []})
    finally:
        con.close()
    reg = req.app.registry()
    sec_of = {i: {"key": s["key"], "name": s["name"]} for s in sections for i in s["ids"]}
    out = []
    for h in hits:
        t = h["text"]
        rng = highlight_ranges(t, q)
        a, z = make_snippet(t, rng, 420)
        snip = ("…" if a else "") + esc_hl(t[a:z], [(x - a, y - a) for x, y in rng if x >= a and y <= z]) + \
               ("…" if z < len(t) else "")
        entry = reg.get(path_key(h["path"])) or {}
        lvl, label = status_info(entry)
        main, sub = doc_labels(h["name"], h["title"], entry)
        loc = location(h)
        if h["kind"] in KIND_LABEL:
            source = {"ocr": "распознано с картинки (OCR) — сверить с оригиналом",
                      "table": "таблица, извлечена автоматически — сверить"}[h["kind"]]
        else:
            source = {".pdf": "текстовый слой PDF", ".docx": "текст DOCX"}.get(h["ext"], "текстовый файл")
        cite = (f"«{t}»\n— файл «{main}»" + (f" ({sub})" if sub else "") + f", {loc}.\n"
                f"[Сверить с оригиналом. Статус документа: {label}.]")
        spans = spans_list(h["spans"]) if h["ext"] == ".pdf" else []
        out.append({"id": h["id"], "doc_id": h["doc_id"], "label": main, "sub": sub, "relpath": h["relpath"],
                    "ext": h["ext"], "page": h["page"] or 0, "page_end": h["page_end"] or 0,
                    "clause": h["clause"] or "", "loc": loc, "kind": h["kind"], "source": source,
                    "status": {"level": lvl, "label": label, "text": entry.get("status") or "не проверен",
                               "date": entry.get("date", ""), "from": entry.get("source", "")},
                    "snippet": snip, "full": esc_hl(t, rng), "cut": (z - a) < len(t), "cite": cite,
                    "images": [s[0] for s in spans[:2]],
                    "section": sec_of.get(h["doc_id"], {"key": "", "name": ""})})
    return req.reply({"hits": out, "limited": len(hits) >= limit,
                      "docs": len({h["doc_id"] for h in hits}), "note": note})


def api_snapshot(req, qs):
    if pymupdf is None:
        return req.reply_error(404, "PyMuPDF не установлен.")
    cid = int((qs.get("chunk") or ["0"])[0])
    i = int((qs.get("i") or ["0"])[0])
    text = (qs.get("q") or [""])[0]
    mode = (qs.get("mode") or ["words"])[0]
    key = (cid, i, text, mode)
    with req.app.render_lock:
        png = req.app.pngs.pop(key, None)
        if png is None:
            con = req.app.db()
            row = con.execute("SELECT c.text, c.spans, d.path, d.ext FROM chunks c JOIN docs d ON d.id = c.doc_id "
                              "WHERE c.id = ?", (cid,)).fetchone()
            con.close()
            if not row or row["ext"] != ".pdf":
                return req.reply_error(404, "Нет картинки для этого фрагмента.")
            spans = spans_list(row["spans"])
            if i >= len(spans):
                return req.reply_error(404, "Нет такого участка.")
            q = parse_query("" if mode == "re" else text, regex=text if mode == "re" else None)
            try:
                doc = req.app.open_pdf(row["path"])
            except Exception:
                return req.reply_error(404, "Файл документа не открывается — обновите индекс.")
            png = render_region(doc, spans[i][0], spans[i][1], token_matcher(q, row["text"]), dpi=110)
            if not png:
                return req.reply_error(404, "Не удалось показать страницу.")
        req.app.pngs[key] = png
        while len(req.app.pngs) > 120:
            req.app.pngs.popitem(last=False)
    return req.reply_bytes(200, png, "image/png", {"Cache-Control": "private, max-age=600"})


def file_doc(req, doc_id: int):
    con = req.app.db()
    row = con.execute("SELECT path, ext FROM docs WHERE id = ?", (doc_id,)).fetchone()
    con.close()
    if not row or not Path(row["path"]).is_file():
        return req.reply_error(404, "Файл не найден. Возможно, его переместили — обновите индекс.")
    ctype = {".pdf": "application/pdf"}.get(row["ext"], "application/octet-stream")
    return req.reply_file(Path(row["path"]), ctype, "inline" if row["ext"] == ".pdf" else "attachment")
