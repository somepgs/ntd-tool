# -*- coding: utf-8 -*-
"""Адреса API: состояние, документы, поиск, картинка участка страницы, файл документа."""
from __future__ import annotations

import os
import sqlite3
import sys
import urllib.parse
from pathlib import Path

from ntd_common import (KK, RU, TOOL_DIR, NtdError, doc_labels, latest_indexed, list_sections, make_snippet,
                        ocr_plan, parse_query, path_key, pdf_file, section_folder, spans_list, status_info,
                        token_matcher, version_label)
from ntd_formats import unread_files
from ntd_search import (BEST, LIST, LIST_LIMIT, SearchRequest, build_places_html, esc_hl, grade_name, grade_note,
                        places_text, places_xlsx, query_line, render_region, search)

try:
    import pymupdf
except ImportError:
    pymupdf = None


def api_state(req, qs):
    st = req.app.st
    plan = ocr_plan(st)
    on, note = plan.on, plan.note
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
                         "images_no_text, indexed_at, warnings, copy FROM docs ORDER BY relpath"):
        entry = reg.get(path_key(r["path"]))
        lvl, label = status_info(entry)
        main, sub = doc_labels(r["name"], r["title"], entry)
        out.append({"id": r["id"], "label": main, "sub": sub, "relpath": r["relpath"], "ext": r["ext"],
                    "pages": r["pages"] or 0, "chunks": r["chunks"] or 0, "tables": r["tables"] or 0,
                    "ocr_pages": r["ocr_pages"] or 0, "images": r["images_no_text"] or 0,
                    "indexed_at": r["indexed_at"] or "", "warnings": r["warnings"] or "",
                    "status": {"level": lvl, "label": label}, "section": sec_of.get(r["id"], ""),
                    "pdf": bool(pdf_file(r)),
                    "copy": bool(r["copy"]) and pdf_file(r) == r["copy"]})   # copy — PDF-копия DjVu (спец. 12)
    unread = [{"name": x["name"], "relpath": x["relpath"], "reason": x["reason"], "kind": x["kind"],
               "section": f"{x['root']}::{section_folder(x['relpath'])}" if x["root"] else ""}
              for x in unread_files(con, req.app.st.library)]                # «Не прочитаны» (спецификация 12)
    con.close()
    return req.reply({"docs": out, "unread": unread})


def _request(req, b) -> SearchRequest:
    """JSON окна → SearchRequest (одни правила для поиска и выгрузки мест)."""
    text = str(b.get("q") or "").strip()
    regex_mode = b.get("mode") == "re"
    ids = b.get("doc_ids")
    wanted = b.get("sections")
    answer = BEST if b.get("answer") == BEST else LIST       # «Все места по документам» — по умолчанию (11.5)
    r = SearchRequest(
        text="" if regex_mode else text, regex=(text or None) if regex_mode else None,
        clause=str(b.get("clause") or "").strip() or None,
        sections=[str(x) for x in wanted if str(x).strip()] if isinstance(wanted, list) else [],
        doc_ids=[int(x) for x in ids] if isinstance(ids, list) and ids else None,
        kind=b.get("kind") if b.get("kind") in ("text", "ocr", "table") else None,
        lang=b.get("lang") if b.get("lang") in (KK, RU) else None,
        limit=max(5, min(int(b.get("limit") or req.app.st.max_results), 500)),
        all_words=b.get("all_words") is True, synonyms=b.get("synonyms") is not False,
        smart=b.get("smart") is not False,
        keep=[str(x) for x in b.get("keep") if str(x).strip()][:50] if isinstance(b.get("keep"), list) else [],
        answer=answer,
        # «Ещё условия» (спецификация 02, 02.0): из полей берутся только слова (compose_query)
        phrase=_field(b, "phrase"), any_words=_field(b, "any"), exclude=_field(b, "exclude"),
        prefix=b.get("prefix") is True,
        # «Число: от … до … [единица]» (02.8): строки как вписаны, разбирает number_filter
        num_from=_field(b, "num_from")[:40] or None, num_to=_field(b, "num_to")[:40] or None,
        unit=_field(b, "unit")[:20])
    return r


def _field(b, name: str) -> str:
    """Поле «Ещё условия» из JSON окна: строка, не длиннее 500 знаков."""
    v = b.get(name)
    return v.strip()[:500] if isinstance(v, str) else ""


def _search(req, r: SearchRequest):
    con = req.app.db()
    try:
        return search(con, req.app.st, r, reg=req.app.registry(), indexing=req.app.job.running)
    finally:
        con.close()


def api_search(req, b):
    """JSON окна → SearchRequest → единый поиск (спецификация 10) → JSON. HTML-разметка подсветки — здесь."""
    r = _request(req, b)
    answer = r.answer
    res = _search(req, r)
    if res.empty:
        return req.reply({"errors": ["Введите, что найти: слова, фразу в кавычках, номер пункта или число."], "hits": [],
                          "phrase": res.phrase})
    if res.errors:
        return req.reply({"errors": res.errors, "hits": [], "phrase": res.phrase})
    out = []
    for h in res.hits:
        t, rng = h["text"], h["ranges"]
        a, z = make_snippet(t, rng, 420)
        snip = _cut_hl(t, rng, a, z)
        sa, sz = h["sentence"]
        entry = h["entry"]
        spans = spans_list(h["spans"]) if pdf_file(h) else []
        out.append({"id": h["id"], "doc_id": h["doc_id"], "label": h["label"], "sub": h["sub"],
                    "relpath": h["relpath"], "ext": h["ext"], "pdf": bool(pdf_file(h)),
                    "copy": bool(h.get("copy")) and pdf_file(h) == h["copy"],
                    "page": h["page"] or 0, "page_end": h["page_end"] or 0,
                    "clause": h["clause"] or "", "loc": h["loc"], "kind": h["kind"], "lang": h["lang"] or RU,
                    "source": h["source"], "scan": h["scan"],
                    "status": {"level": h["level"], "label": h["status"], "text": entry.get("status") or "не проверен",
                               "date": entry.get("date", ""), "from": entry.get("source", "")},
                    "snippet": snip, "full": esc_hl(t, rng), "cut": (z - a) < len(t), "cite": h["cite"],
                    "images": [s[0] for s in spans[:2]], "section": h["section"],
                    "tier": h["tier"], "missing": h["missing"], "in_head": h["in_head"], "related": h["related"],
                    "place": h["place"] or "", "heads": h["heads"],
                    "grade": h["grade"], "grade_name": grade_name(h), "grade_note": grade_note(h), "apart": h["apart"],
                    "how": h["how"], "quote": _cut_hl(t, rng, sa, sz), "refs": h["refs"]})
    return req.reply({"hits": out, "limited": res.limited, "docs": res.docs, "note": res.note, "soft": res.soft,
                      "absent": res.absent, "suggest": res.suggest, "expansions": res.expansions, "phrase": res.phrase,
                      "answer": answer, "graded": res.graded, "limit": LIST_LIMIT if answer == LIST else r.limit,
                      "searched": res.searched, "words": res.words,
                      "groups": [{k: g[k] for k in ("doc_id", "label", "sub", "relpath", "level", "status", "counts",
                                                    "whole_doc", "hits")} for g in res.groups]})


def _cut_hl(t: str, rng, a: int, z: int) -> str:
    """Кусок текста [a, z) с подсветкой найденного (HTML) и «…», если он не с начала или не до конца."""
    return ("…" if a else "") + esc_hl(t[a:z], [(x - a, y - a) for x, y in rng if x >= a and y <= z]) + \
        ("…" if z < len(t) else "")


def api_snapshot(req, qs):
    if pymupdf is None:
        return req.reply_error(404, "PyMuPDF не установлен.")
    cid = int((qs.get("chunk") or ["0"])[0])
    i = int((qs.get("i") or ["0"])[0])
    text = (qs.get("q") or [""])[0]
    mode = (qs.get("mode") or ["words"])[0]
    words = (qs.get("w") or [""])[0]         # в режиме «Шаблон» — слова «Ещё условий» (02.0), их тоже выделить
    key = (cid, i, text, mode, words)
    with req.app.render_lock:
        png = req.app.pngs.pop(key, None)
        if png is None:
            con = req.app.db()
            row = con.execute("SELECT c.text, c.spans, d.path, d.ext, d.copy FROM chunks c "
                              "JOIN docs d ON d.id = c.doc_id WHERE c.id = ?", (cid,)).fetchone()
            con.close()
            if not row or not pdf_file(row):
                return req.reply_error(404, "Нет картинки для этого фрагмента.")
            spans = spans_list(row["spans"])
            if i >= len(spans):
                return req.reply_error(404, "Нет такого участка.")
            q = parse_query(words if mode == "re" else text, regex=text if mode == "re" else None)
            try:
                doc = req.app.open_pdf(pdf_file(row))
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
    """Файл документа по номеру из индекса: PDF (или PDF-копия DjVu — спецификация 12) — для показа в окне,
    остальное — для сохранения. Путь берётся только из индекса."""
    con = req.app.db()
    row = con.execute("SELECT path, ext, copy FROM docs WHERE id = ?", (doc_id,)).fetchone()
    con.close()
    pdf = pdf_file(row) if row else ""
    if pdf and Path(pdf).is_file():
        copy_name = f"{Path(row['path']).stem} (копия для чтения).pdf" if pdf != row["path"] else None
        return req.reply_file(Path(pdf), "application/pdf", "inline", copy_name)
    if not row or not Path(row["path"]).is_file() or pdf:
        return req.reply_error(404, "Файл не найден. Возможно, его переместили — обновите индекс.")
    return req.reply_file(Path(row["path"]), "application/octet-stream", "attachment")


def api_places(req, b):
    """
    Выгрузка «Все места по документам» (спецификация 11, 11.5): тот же поиск, что в окне, — текст для «Копировать
    список» (format=text), файл Excel (xlsx) или HTML-отчёт (html) в папке результатов.
    """
    fmt = b.get("format")
    if fmt not in ("text", "xlsx", "html"):
        raise NtdError("Неизвестный вид выгрузки.")
    r = _request(req, dict(b, answer=LIST))
    res = _search(req, r)
    if res.empty or res.errors or not res.hits:
        raise NtdError(" ".join(res.errors) or "Нечего выгружать: ничего не найдено.")
    shown = query_line(r)
    if fmt == "text":
        return req.reply({"text": places_text(res, shown)})
    st = req.app.st
    if fmt == "xlsx":
        path = places_xlsx(res, st, shown)
    else:
        token = req.app.token

        def link(h):
            page = h["page"] if pdf_file(h) else None
            return f"/file/{h['doc_id']}?t={token}" + (f"#page={page}" if page else "")
        with req.app.render_lock:
            path = build_places_html(res, shown, st, link=link)
    return req.reply({"name": path.name, "url": f"/results/{urllib.parse.quote(path.name)}"})
