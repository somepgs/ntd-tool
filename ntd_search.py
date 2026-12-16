# -*- coding: utf-8 -*-
"""
ntd_search.py — поиск по индексу НТД
====================================

Запуск без параметров — интерактивный режим (вводите запросы один за другим):
    python ntd_search.py

Разовый запрос:
    python ntd_search.py противопожарное расстояние склад
    python ntd_search.py "\"категория помещения\" ИЛИ взрывопожароопасность"
    python ntd_search.py --regex "не менее\\s+\\d+(,\\d+)?\\s*м" --doc "2.02"
    python ntd_search.py --doc "СП РК 2.04" --clause 4.2.3     (показать пункт целиком)
    python ntd_search.py --section general,oil резервуар         (искать только в этих разделах)
    python ntd_search.py --answer best склад ГСМ                 (лучшие совпадения списком, а не по документам)
    python ntd_search.py --excel найди все места, где упоминается склад нефтепродуктов   (и в Excel)
    python ntd_search.py --list                                  (список документов в индексе)
    python ntd_search.py --report "СП РК 2.04"                   (отчёт: где формулы-картинки, сканы, таблицы)

Результат: все места по документам (или лучшие совпадения) в терминале и HTML-отчёт (папка results): дословный текст
фрагмента, документ, страница, номер пункта, статус документа из реестра, кнопка
«Копировать цитату», картинка участка страницы оригинала с подсветкой найденных слов
и ссылка, открывающая PDF на нужной странице.
"""
from __future__ import annotations

import argparse
import base64
import difflib
import html
import json
import math
import re
import sqlite3
import sys
from collections import OrderedDict
from dataclasses import dataclass, field, replace
from pathlib import Path

from ntd_common import (ANSI_BOLD, ANSI_DIM, ANSI_GREEN, ANSI_HL, ANSI_RED, ANSI_RESET, ANY, KK, LANG_NAMES,
                        LAYER_TABLE_NOTE, OCR_TABLE_NOTE,
                        NUMBER, PHRASE, WORD_RE, NtdError, Query, compose_query, connect_db, doc_labels, highlight_ranges,
                        list_sections, load_settings, make_snippet, match_sections, norm_token, normalize_text,
                        now_human, now_stamp, open_file, parse_query, path_key, pdf_file, pdf_link, read_registry,
                        safe_filename, searched_text, section_doc_ids, section_label, section_names,
                        sentence_bounds, setup_console, spans_list, status_info, stem_text, token_matcher)
from ntd_formats import DJVU_EXTS, DJVU_SOURCE, DOC_EXTS, DOC_SOURCE, EXCEL_EXTS, EXCEL_SOURCE
from ntd_measures import NUMBER_NOTE, UNIT_CHOICES, number_filter
from ntd_query import (FORM, HEAD, REL, SAME, TEXT, Span, key_fts, load_dictionary, match, parse_phrase, plan_query,
                       understood_text)
from ntd_refs import IN_LIB, OTHER_EDITION, library_docs, match_designation, referring_docs

try:
    import pymupdf
except ImportError:
    pymupdf = None
try:                        # подсказки при опечатках (02.6); без библиотеки — difflib, медленнее
    import rapidfuzz as _fuzz
except ImportError:
    _fuzz = None

HELP_TEXT = """
Как писать запрос:
  склад резервуар            сначала пункты со всеми словами, ниже — где есть не все слова;
                             окончания не важны (склада, складов…); --all-words — только все слова;
                             сокращения и связанные слова — из словаря поиска (--no-synonyms — без них)
  найди нормы, где упоминается склад ГСМ в ПУЭ
                             фраза: служебные слова («найди», «нормы») не ищутся, «в ПУЭ», «п. 7.4»,
                             «в разделе …» — фильтры, «требования» — желательно (--no-smart — как написано)
  "категория помещения"      точная фраза подряд
  склад ИЛИ хранилище        любое из слов
  молниезащита -здание       исключить пункты со словом «здание»
  молниезащит*               слова, начинающиеся так
  док:"СП РК 2.04"           искать только в документах, где в имени/обозначении есть этот текст
  п:4.2.3 док:"2.04"         показать пункт 4.2.3 (и подпункты) из документа
  re: не менее\\s+\\d+\\s*м     регулярное выражение — числа, размеры, шаблоны
  ?                          эта подсказка;  Enter на пустой строке — выход
"""
MARKER_RE = re.compile(r"\[(?:КАРТИНКА|ВСТАВКА-КАРТИНКА|ТАБЛИЦА|Таблица)[^\]]*\]")
KIND_LABEL = {"ocr": "OCR — сверить с оригиналом", "layer": "слой скана — сверить с оригиналом", "table": "таблица"}
# Фильтр «Что показывать»: «распознанное со сканов» — и свой OCR, и текстовый слой скана (спецификация 03, 03.2)
KIND_GROUPS = {"ocr": ("ocr", "layer")}
LANG_BADGE = f"<span class='badge'>{LANG_NAMES[KK]}</span>"    # фрагмент на казахском (авто, 02.7)


# ---------------------------------------------------------------------------
# Поиск
# ---------------------------------------------------------------------------
def doc_ids_for(con, filt: str):
    if not filt:
        return None
    f = filt.casefold()
    return [r["id"] for r in con.execute("SELECT id, relpath, title FROM docs")
            if f in f"{r['relpath']} {r['title'] or ''}".casefold()]


COLS = ("c.id, c.doc_id, c.seq, c.page, c.page_end, c.clause, c.kind, c.lang, c.text, c.spans, c.place, c.heads, c.note, "
        "d.path, d.relpath, d.name, d.title, d.ext, d.copy")


def _filters(con, q, kind: str | None, ids, lang: str | None = None):
    """
    Условия WHERE для документов, вида фрагмента, языка (02.7) и пункта. None — искать негде (пустой список
    документов).
    """
    fids = doc_ids_for(con, q.doc_filter)
    if fids is not None:
        ids = fids if ids is None else [i for i in ids if i in set(fids)]
    if ids is not None and not ids:
        return None
    where, params = [], []
    if ids is not None:
        where.append(f"c.doc_id IN ({','.join('?' * len(ids))})")
        params += ids
    if kind:
        kinds = KIND_GROUPS.get(kind, (kind,))
        where.append(f"c.kind IN ({','.join('?' * len(kinds))})")
        params += kinds
    if lang:
        where.append("c.lang = ?")
        params.append(lang)
    if q.number is not None:                # «Число: от … до …» (02.8)
        sql, p = q.number.sql()
        where.append(sql)
        params += p
    if q.clause:
        where.append("(c.clause = ? OR c.clause LIKE ? OR c.clause LIKE ?)")
        params += [q.clause, q.clause + ".%", q.clause + " /%"]
    return where, params


def run_search(con, q, limit: int, kind: str | None = None, ids=None, lang: str | None = None):
    """
    Строгий поиск — только по тексту фрагмента (chunks_fts), без заголовков над ним (chunks_ctx): ярус 1.
    ids — список id документов (None — все); фильтр «док:» из запроса сужает его. lang — только фрагменты
    на этом языке (02.7).
    """
    f = _filters(con, q, kind, ids, lang)
    if f is None:
        return []
    where, params = f
    cols = COLS
    if q.fts:
        sql = (f"SELECT {cols}, bm25(chunks_fts) AS score FROM chunks_fts "
               f"JOIN chunks c ON c.id = chunks_fts.rowid JOIN docs d ON d.id = c.doc_id "
               f"WHERE chunks_fts MATCH ?" + "".join(" AND " + w for w in where) +
               " ORDER BY score LIMIT ?")
        rows = con.execute(sql, [q.fts] + params + [limit if q.regex is None else 20000])
    else:
        sql = (f"SELECT {cols}, 0 AS score FROM chunks c JOIN docs d ON d.id = c.doc_id" +
               (" WHERE " + " AND ".join(where) if where else "") + " ORDER BY d.relpath, c.seq")
        rows = con.execute(sql, params)
    hits = []
    for r in rows:
        if q.regex is not None and not q.regex.search(r["text"]):
            continue
        hits.append(dict(r))
        if len(hits) >= limit:
            break
    return hits


# ---------------------------------------------------------------------------
# Мягкое совпадение: ярусы вместо «все слова обязательны» (спецификация 11, часть 11.4)
# ---------------------------------------------------------------------------
SOFT_CAP = 20000            # сколько кандидатов (фрагментов хотя бы с одним важным словом) просматривать


def _fts_phrase(stems) -> str:
    return '"' + " ".join(stems) + '"'


def term_weights(con, terms, plan=None) -> tuple:
    """
    Вес понятия — его редкость в тексте фрагментов (idf, как в BM25): чем реже слово, тем важнее. Понятия,
    которых нет ни в одном фрагменте, веса не получают — они возвращаются отдельно (absent). Заголовки над
    пунктом (chunks_ctx) в счёт не идут: слово главы повторено у каждого её пункта и иначе казалось бы частым.
    plan — план со словарём поиска (11.3): понятие встречается, если есть оно само или его «то же».
    """
    n = con.execute("SELECT COUNT(*) FROM chunks").fetchone()[0] or 1
    weights, absent = {}, []
    for i, (word, stems) in enumerate(terms):
        df = con.execute("SELECT COUNT(*) FROM chunks_fts WHERE chunks_fts MATCH ?",
                         [plan.term_fts(i) if plan is not None else _fts_phrase(stems)]).fetchone()[0]
        if df:
            weights[stems] = math.log(1 + (n - df + 0.5) / (df + 0.5))
        else:
            absent.append(word)
    return weights, absent


def _has(stems_text: str, stems: tuple) -> bool:
    return f" {' '.join(stems)} " in stems_text


def _tier_rows(con, picked: list) -> list:
    """Строки фрагментов по списку (ярус, оценка, id, missing, в заголовке, по связанному слову) в том же порядке."""
    if not picked:
        return []
    byid = {r["id"]: dict(r) for r in con.execute(
        f"SELECT {COLS} FROM chunks c JOIN docs d ON d.id = c.doc_id "
        f"WHERE c.id IN ({','.join('?' * len(picked))})", [p[2] for p in picked])}
    out = []
    for tier, score, cid, missing, heads, rel in picked:
        h = byid[cid]
        h.update(score=score, tier=tier, missing=missing, head_words=heads, rel=rel)
        out.append(h)
    return out


def _candidates(con, q, kind, ids, keys: list, lang: str | None = None) -> dict:
    """
    Фрагменты, где хотя бы один из ключей (основы слова или фразы из словаря) есть в тексте (chunks_fts) или в
    заголовках над ним (chunks_ctx): {id: (оценка BM25 по тексту, основы текста, основы заголовков)}. У
    найденных только по заголовку оценки нет (0 — ниже всех). Не больше SOFT_CAP с каждой стороны.
    """
    f = _filters(con, q, kind, ids, lang)
    if f is None or not keys:
        return {}
    where, params = f
    w = "".join(" AND " + x for x in where)
    match_ = " OR ".join(key_fts(k) for k in keys)
    out = {}
    for r in con.execute("SELECT c.id, bm25(chunks_fts) AS score, chunks_fts.stems AS stems, x.context AS context "
                         "FROM chunks_fts JOIN chunks c ON c.id = chunks_fts.rowid "
                         "LEFT JOIN chunks_ctx x ON x.rowid = c.id "
                         f"WHERE chunks_fts MATCH ?{w} ORDER BY score LIMIT ?", [match_] + params + [SOFT_CAP]):
        out[r["id"]] = (r["score"], r["stems"] or "", r["context"] or "")
    for r in con.execute("SELECT c.id, t.stems AS stems, chunks_ctx.context AS context FROM chunks_ctx "
                         "JOIN chunks c ON c.id = chunks_ctx.rowid JOIN chunks_fts t ON t.rowid = c.id "
                         f"WHERE chunks_ctx MATCH ?{w} LIMIT ?", [match_] + params + [SOFT_CAP]):
        out.setdefault(r["id"], (0.0, r["stems"] or "", r["context"] or ""))
    return out


def tier_hits(con, q, plan, kind, ids, exclude: set, need: int, share: float, weights: dict,
              soft: bool = True, lang: str | None = None) -> list:
    """
    Ярусы ниже первого (спецификация 11):
      2 — все понятия запроса есть, но часть — только в заголовке над пунктом (глава, раздел, 4.2 над 4.2.3; 11.2);
      3 — все понятия есть, но часть — только через частный случай или связанное слово из словаря (11.3);
      4 — есть не все понятия, но не меньше доли share их общего веса (11.4; soft=False — без этого яруса).
    Понятие найдено, если есть оно само или его «то же» из словаря. Ярусы 2 и 3 — по оценке BM25 текста пункта;
    ярус 4 — выше, где нашлись более редкие и потому более важные слова, при равенстве — по BM25.
    """
    if need <= 0 or not plan.terms:
        return []
    t2, t3, t4 = [], [], []
    # Ярусы 2 и 3: кандидаты — фрагменты хотя бы с одним понятием запроса или его вариантом из словаря.
    for cid, (score, stems, context) in _candidates(con, q, kind, ids, plan.keys(), lang).items():
        if cid in exclude:
            continue
        status, head_form, rel = match(plan, stems, context)
        if all(status) and not all(x == TEXT for x in status):     # все в тексте — ярус 1, его даёт строгий поиск
            heads = [(w, head_form[i]) for i, (w, _st) in enumerate(plan.terms) if status[i] == HEAD]
            (t3 if REL in status else t2).append((score, cid, [], heads, rel))
    if soft:
        # Ярус 4: кандидат обязан содержать хотя бы одно «тяжёлое» понятие (или его вариант): без них веса не
        # хватит до порога. Оценка BM25 — по этим понятиям.
        total = sum(weights.values())
        bar = share * total - 1e-9
        heavy, rest = [], total
        for i in sorted(range(len(plan.terms)), key=lambda i: weights.get(plan.terms[i][1], 0.0), reverse=True):
            if plan.terms[i][1] not in weights:
                break
            heavy.append(i)
            rest -= weights[plan.terms[i][1]]
            if rest < bar:
                break
        for cid, (score, stems, context) in _candidates(con, q, kind, ids, plan.keys(heavy), lang).items():
            if cid in exclude:
                continue
            status, head_form, rel = match(plan, stems, context)
            if all(status):
                continue
            cover = sum(weights.get(st_, 0.0) for i, (_w, st_) in enumerate(plan.terms) if status[i])
            if cover >= bar:
                heads = [(w, head_form[i]) for i, (w, _st) in enumerate(plan.terms) if status[i] == HEAD]
                missing = [w for i, (w, _st) in enumerate(plan.terms) if status[i] is None]
                t4.append((round(-cover, 9), score, cid, missing, heads, rel))
    t2.sort(key=lambda t: (t[0], t[1]))
    t3.sort(key=lambda t: (t[0], t[1]))
    t4.sort(key=lambda t: (t[0], t[1], t[2]))
    picked = [(2, *x) for x in t2] + [(3, *x) for x in t3] + [(4, *x[1:]) for x in t4]
    return _tier_rows(con, picked[:need])


def pick_sections(con, st, values) -> tuple:
    """
    Ключ --section: названия разделов через запятую (можно повторять ключ).
    Возвращает (id документов, выбранные разделы); без ключа — (None, []).
    """
    if not values:
        return None, []
    sections = list_sections(con, st.library)
    wanted = []
    for v in values:
        whole, _ = match_sections(sections, [v])          # имя папки может само содержать запятую
        wanted += [v] if whole else [x.strip() for x in v.split(",") if x.strip()]
    found, unknown = match_sections(sections, wanted)
    if unknown or not found:
        raise NtdError(f"Раздел не найден: {', '.join(unknown) or '—'}.\n"
                       f"Разделы в индексе: {section_names(sections)}.")
    return sorted(i for s in found for i in s["ids"]), found


def pages_of(h) -> str:
    """Страница или страницы фрагмента: «99», «12–13»; нет страниц (DOCX, TXT) — ""."""
    if not h["page"]:
        return ""
    return str(h["page"]) + (f"–{h['page_end']}" if h["page_end"] and h["page_end"] != h["page"] else "")


def place_of(h) -> str:
    """Полное место пункта без страницы: «Глава 24, параграф 1, п. 590» (авто, спецификация 11.2); нет — ""."""
    if h.get("place"):
        return h["place"]
    c = h["clause"]
    if not c:
        return ""
    return c if c.startswith(("Статья", "Глава", "Параграф", "Раздел", "Приложение", "Таблица")) or "бап" in c \
        else f"п. {c}"


def location(h) -> str:
    """Страница и полное место пункта: «стр. 99, Глава 24, параграф 1, п. 590» (место — авто, спецификация 11.2)."""
    parts = [f"стр. {pages_of(h)}"] if pages_of(h) else []
    if place_of(h):
        parts.append(place_of(h))
    return ", ".join(parts) or "место не определено"


def _heads_list(v) -> list:
    """Заголовки над фрагментом из индекса (JSON-список); пусто или не читается — []."""
    if isinstance(v, list):
        return v
    try:
        out = json.loads(v or "[]")
    except ValueError:
        return []
    return [x for x in out if isinstance(x, str)] if isinstance(out, list) else []


def head_of(heads: list, word: str) -> str:
    """Ближайший к пункту заголовок, в котором есть слово запроса (по основам)."""
    stems = tuple(norm_token(w) for w in WORD_RE.findall(word))
    for h in reversed(heads):
        if stems and _has(f" {stem_text(h)} ", stems):
            return h
    return heads[-1] if heads else ""


# ---------------------------------------------------------------------------
# «Все места по документам»: уровни и группы (спецификация 11, часть 11.5)
# ---------------------------------------------------------------------------
LIST, BEST = "list", "best"         # вид ответа: все места по документам / лучшие совпадения
LIST_LIMIT = 1000                   # «Все места по документам» — не больше стольких мест
GRADE_NAMES = {1: "упоминается", 2: "в заголовке", 3: "по связанному слову", 4: "не все слова или не рядом",
               5: "по смыслу"}
CHECK_NOTE = "проверить, касается ли вашего вопроса"      # места уровней 3–5
WHOLE_DOC = "Весь документ о теме вопроса"
MAX_CONCEPT = 4                     # предмет фразы длиннее — не одно понятие: «рядом» не проверяется


def concepts(plan, phrase=None) -> list:
    """
    Понятия из нескольких слов, слова которых должны стоять рядом, чтобы место «упоминалось» (11.5): фразы
    словаря («склад нефтепродуктов») и предмет просьбы из 2–4 слов («найди, где упоминается сварочный пост»).
    """
    out = [s for s in plan.spans if s.end - s.start > 1]
    n = len(plan.terms)
    if phrase is not None and phrase.parsed and phrase.removed and 2 <= n <= MAX_CONCEPT \
            and not any(s.start == 0 and s.end == n for s in out):
        out.append(Span(0, n, " ".join(w for w, _st in plan.terms)))
    return out


def grade_hits(con, plan, spans: list, rows: list, near: int) -> None:
    """
    Уровень места (11.5): 1 — упоминается, 2 — в заголовке, 3 — по связанному слову, 4 — не все слова или не рядом,
    5 — по смыслу (этап 4). Уровень — ярус, но место яруса 1, где слова понятия из нескольких слов стоят дальше
    near других слов друг от друга, — уровень 4; apart — такие понятия.
    """
    for h in rows:
        h["grade"], h["apart"] = h.get("tier", 1), []
    t1 = [h for h in rows if h["grade"] == 1]
    if plan is None or not spans or not t1:
        return
    ids = ",".join(str(int(h["id"])) for h in t1)
    for s in spans:
        expr = plan.near_fts(s, near)
        if expr == "()":
            continue
        got = {r[0] for r in con.execute(f"SELECT rowid FROM chunks_fts WHERE chunks_fts MATCH ? AND rowid IN ({ids})",
                                         (expr,))}
        for h in t1:
            if h["id"] not in got:
                h["grade"] = 4
                h["apart"].append(s.text)


def grade_name(h) -> str:
    g = h.get("grade") or h.get("tier") or 1
    if g == 4:
        return "не все слова" if h.get("missing") or not h.get("apart") else "не рядом"
    return GRADE_NAMES.get(g, "")


def grade_note(h) -> str:
    """
    Пояснение к уровню места (11.5): какие слова в заголовке, какими словами словаря найдено, каких слов нет, какие
    далеко друг от друга; у уровней 3–5 — напоминание «проверить, касается ли вашего вопроса» (у уровня 3 —
    «проверить применимость»: найдено словом из словаря).
    """
    g = h.get("grade") or h.get("tier") or 1
    notes = [f"«{x['word']}» — " + ("" if g == 2 else "в заголовке: ") + x["head"] for x in h.get("in_head") or []]
    notes += [f"«{x['word']}» найдено как «{x['text']}» ({x['kind']}: {x['of'] or x['word']})"
              for x in h.get("related") or []]
    if h.get("missing"):
        notes.append("нет в пункте: " + ", ".join(h["missing"]))
    notes += [f"слова «{x}» далеко друг от друга" for x in h.get("apart") or []]
    check = "проверить применимость: касается ли вашего вопроса" if g == 3 else CHECK_NOTE
    return "; ".join(notes) + (("; " if notes else "") + check if g >= 3 else "")


def grade_text(h) -> str:
    """«Чем найдено» место (11.5) — одна подпись для окна, выгрузки и терминала: уровень и пояснение к нему."""
    note = grade_note(h)
    return grade_name(h) + (": " + note if note else "")


def title_has(plan, h) -> bool:
    """Тема вопроса — в названии документа (имя файла, обозначение): все понятия запроса (11.2, п. 11)."""
    status, _f, _r = match(plan, stem_text(f"{Path(h['name']).stem} {h.get('title') or ''}"), "")
    return bool(status) and all(x == TEXT for x in status)


def group_by_doc(hits: list, plan=None) -> list:
    """
    Места по документам (11.5): документы — по числу мест уровней 1–2, затем остальных; внутри документа —
    по уровню, внутри уровня — как в общем списке (по оценке). [{doc_id, label, sub, relpath, level, status,
    counts: [мест уровня 1, …, 5], whole_doc — тема в названии документа, hits: [номера мест в hits]}].
    """
    groups = {}
    for i, h in enumerate(hits):
        g = groups.get(h["doc_id"])
        if g is None:
            g = groups[h["doc_id"]] = {
                "doc_id": h["doc_id"], "label": h["label"], "sub": h["sub"], "relpath": h["relpath"],
                "level": h["level"], "status": h["status"], "counts": [0] * len(GRADE_NAMES),
                "whole_doc": plan is not None and title_has(plan, h), "hits": [], "first": i}
        g["hits"].append(i)
        g["counts"][(h.get("grade") or 1) - 1] += 1
    out = sorted(groups.values(), key=lambda g: (-(g["counts"][0] + g["counts"][1]), -sum(g["counts"][2:]), g["first"]))
    for g in out:
        g["hits"].sort(key=lambda i: (hits[i].get("grade") or 1, i))
        del g["first"]
    return out


# ---------------------------------------------------------------------------
# Подсказки при опечатках (спецификация 02, часть 02.6)
# ---------------------------------------------------------------------------
SUGGEST_MIN = 4             # слова короче не проверяются: у коротких слишком много «соседей»
SUGGEST_TOP = 3             # не больше стольких подсказок на слово


def suggest_cutoff(word: str) -> int:
    """Сколько опечаток допускается: 1 — в слове до 5 букв, 2 — до 10, 3 — в более длинном."""
    return 1 if len(word) <= 5 else 2 if len(word) <= 10 else 3


def _osa(a: str, b: str) -> int:
    """Опечатки между словами: вставка, удаление, замена буквы, две соседние буквы местами — по одной."""
    prev2, prev = None, list(range(len(b) + 1))
    for i in range(1, len(a) + 1):
        cur = [i] + [0] * len(b)
        for j in range(1, len(b) + 1):
            cur[j] = min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] != b[j - 1]))
            if i > 1 and j > 1 and a[i - 1] == b[j - 2] and a[i - 2] == b[j - 1]:
                cur[j] = min(cur[j], prev2[j - 2] + 1)
        prev2, prev = prev, cur
    return prev[-1]


def _close_words(word: str, words: list, cut: int) -> list:
    """[(слово, опечаток)] — слова не дальше cut опечаток от word."""
    if _fuzz is not None:
        return [(w, int(d)) for w, d, _i in _fuzz.process.extract(word, words, scorer=_fuzz.distance.OSA.distance,
                                                                   score_cutoff=cut, limit=None)]
    near = difflib.get_close_matches(word, words, n=50, cutoff=0.6)    # грубый отбор, затем точный счёт
    return [(w, d) for w, d in ((w, _osa(word, w)) for w in near) if d <= cut]


def suggest_words(con, words) -> dict:
    """
    {слово запроса: [похожие слова из текста документов]} — для слов, которых нет ни в одном документе.
    Подсказки — настоящие слова текста (таблица vocab): сначала с меньшим числом опечаток, затем более частые;
    от одного слова (одной основы) — одна подсказка. Подставляет подсказку только человек, нажатием.
    """
    out = {}
    for word in words:
        w = normalize_text(word).lower()
        if len(w) < SUGGEST_MIN or not w.isalpha():
            continue
        cut = suggest_cutoff(w)
        freq = dict(con.execute("SELECT word, n FROM vocab WHERE length(word) BETWEEN ? AND ?",
                                (len(w) - cut, len(w) + cut)).fetchall())
        own, seen, best = norm_token(w), set(), []
        for c, _d in sorted(_close_words(w, list(freq), cut), key=lambda x: (x[1], -freq[x[0]], x[0])):
            stem = norm_token(c)
            if stem == own or stem in seen:
                continue
            seen.add(stem)
            best.append(c)
            if len(best) >= SUGGEST_TOP:
                break
        if best:
            out[word] = best
    return out


def checked_terms(q) -> list:
    """
    Слова запроса со знаками или полями, которые проверяются на «нет ни в одном документе»: отдельные слова
    и слова точных фраз. Слова «по началу» и «без слов» не проверяются.
    """
    terms = list(q.terms)
    have = {stems for _w, stems in terms}
    for kind, shown in q.parts:
        for s in shown if kind in (PHRASE, ANY) else []:
            if not s.startswith("«"):          # фраза показана в кавычках-ёлочках
                continue
            for w in WORD_RE.findall(s):
                stems = (norm_token(w),)
                if stems not in have:
                    have.add(stems)
                    terms.append((w, stems))
    return terms


def suggest_text(suggest: dict) -> str:
    """«Возможно, вы имели в виду: противопожарные (вместо «противопожраные»).» — для терминала и отчёта."""
    if not suggest:
        return ""
    return "Возможно, вы имели в виду: " + "; ".join(f"{', '.join(v)} (вместо «{w}»)" for w, v in suggest.items()) + "."


# ---------------------------------------------------------------------------
# Единый поиск: окно, терминал и эталон (спецификация 10)
# ---------------------------------------------------------------------------
SOURCE = {"ocr": "распознано с картинки (OCR) — сверить с оригиналом",
          "layer": "текстовый слой скана: распознан не программой, качество неизвестно — сверить с оригиналом",
          "table": "таблица, извлечена автоматически — сверить"}
EXT_SOURCE = {".pdf": "текстовый слой PDF", ".docx": "текст DOCX",
              **{e: EXCEL_SOURCE for e in EXCEL_EXTS},       # Excel — спецификация 12
              **{e: DJVU_SOURCE for e in DJVU_EXTS},         # DjVu — спецификация 12
              **{e: DOC_SOURCE for e in DOC_EXTS}}           # старый Word .doc — спецификация 12


@dataclass
class SearchRequest:
    """Запрос поиска — одно описание для окна, терминала и эталона."""
    text: str = ""                      # слова, фразы, ИЛИ, исключения, «док:», «п:», «re:»
    regex: str | None = None            # шаблон (режим «шаблон» окна и эталона, ключ --regex)
    doc: str | None = None              # текст в имени или обозначении документа (ключ --doc)
    clause: str | None = None           # номер пункта
    sections: list = field(default_factory=list)   # разделы — ключи или названия; пусто — вся библиотека
    doc_ids: list | None = None         # только эти документы (None — все)
    kind: str | None = None             # text / ocr / table
    lang: str | None = None             # язык фрагмента: kk / ru; None — все (спецификация 02, 02.7)
    limit: int = 50
    all_words: bool = False             # «Все слова обязательно»: без яруса «не все слова» (спецификация 11, 11.4)
    synonyms: bool = True               # словарь поиска (спецификация 11, 11.3); False — «Без синонимов»
    smart: bool = True                  # «Понимать фразу» (спецификация 11, 11.1); False — искать как написано
    keep: list = field(default_factory=list)   # служебные слова, которые человек вернул («вернуть»)
    answer: str = BEST                  # LIST — «Все места по документам» (11.5): не меньше LIST_LIMIT мест
    # «Ещё условия» (спецификация 02, 02.0): поля окна → тот же запрос, что знаками (compose_query)
    phrase: str = ""                    # «Точная фраза» — как "…" в строке
    any_words: str = ""                 # «Любое из слов» — как ИЛИ
    exclude: str = ""                   # «Без слов» — как -слово
    prefix: bool = False                # «Слова по началу» — как слово* у слов строки и поля «Любое из слов»
    # «Число: от … до … [единица]» (спецификация 02, 02.8): числа или строки («0,5»); обе границы пусты — без фильтра
    num_from: float | str | None = None
    num_to: float | str | None = None
    unit: str = ""


@dataclass
class SearchResult:
    """
    Результат поиска — данные, а не HTML. Найденный фрагмент (hits[i]) — строка индекса (id, doc_id, page,
    page_end, clause, kind, text, spans, path, relpath, name, title, ext, score) и то, что из неё следует:
    ranges — позиции подсветки в text; label, sub — подписи документа; entry — строка реестра; level,
    status — статус в РК; loc — место (страница, пункт); source — откуда текст и пометка «сверить»; scan — текст
    со скана: «ocr» (распознан программой), «layer» (текстовый слой скана) или «» (спецификация 03);
    cite — текст цитаты; section — {key, name}; place — полное место (авто, спецификация 11, 11.2); heads —
    заголовки над пунктом; tier — ярус (1 — все слова в тексте пункта, 2 — часть слов только в заголовке над
    ним, 3 — часть слов только через частный случай или связанное слово из словаря, 4 — не все слова;
    спецификация 11); missing — каких слов запроса нет ни в пункте, ни в заголовке; in_head — слова, которые
    есть только в заголовке: [{word, head}]; related — чем нашлись слова яруса 3: [{word, text, kind, of, basis}].
    expansions — что добавил словарь поиска (для строки «Также искал»): [{word, text, kind, of, basis}].
    phrase — как понята фраза («Понимать фразу», 11.1): предмет, слабые и убранные слова, уточнения.
    Для «Все места по документам» (11.5): у места grade — уровень (1 упоминается, 2 в заголовке, 3 по связанному
    слову, 4 не все слова или не рядом), apart — понятия, слова которых далеко друг от друга, how — чем найдено
    (grade_text), sentence — (начало, конец) предложения с найденными словами в text; groups — места
    по документам (group_by_doc); graded — уровни осмыслены (запрос из простых слов).
    """
    query: Query | None = None
    hits: list = field(default_factory=list)
    errors: list = field(default_factory=list)   # поиска не было: ошибка в запросе или нет разделов
    note: str = ""                              # искали, но не во всех выбранных разделах
    missing: list = field(default_factory=list)  # выбранные разделы, которых нет в индексе
    empty: bool = False                         # пустой запрос
    limited: bool = False                       # найдено не меньше limit — показаны лучшие
    soft: bool = False                          # были ярусы: запрос из простых слов без «Все слова обязательно»
    absent: list = field(default_factory=list)  # слова запроса, которых нет ни в одном документе
    suggest: dict = field(default_factory=dict)  # подсказки к ним: {слово: [похожие слова текста]} (02.6)
    expansions: list = field(default_factory=list)  # добавлено словарём поиска (спецификация 11, 11.3)
    phrase: dict | None = None                  # разбор фразы для «Понял так» (11.1; Phrase.to_dict)
    groups: list = field(default_factory=list)  # места по документам (11.5)
    graded: bool = False                        # уровни мест осмыслены (запрос из простых слов, 11.5)
    searched: str = ""                          # «Искал: …» — запрос со знаками или полями словами (02.0)
    words: str = ""                             # искомые слова (со знаками) — для подсветки на картинке страницы

    @property
    def docs(self) -> int:
        return len({h["doc_id"] for h in self.hits})


def hit_refs(con, rows, reg) -> None:
    """
    «Ссылки в пункте» (спецификация 02, 02.5): обозначения документов во фрагменте (таблица refs, найдены
    автоматически) и есть ли такой документ в библиотеке — h["refs"] = [{desig, kind, flag, lib, auto, docs}].
    Ссылка документа на самого себя не показывается.
    """
    found = {}
    ids = [h["id"] for h in rows]
    for k in range(0, len(ids), 500):
        part = ids[k:k + 500]
        for r in con.execute(f"SELECT chunk_id, desig, kind, flag FROM refs WHERE chunk_id IN "
                             f"({','.join('?' * len(part))}) ORDER BY rowid", part):
            found.setdefault(r["chunk_id"], []).append((r["desig"], r["kind"], r["flag"] or ""))
    lib, cache = None, {}
    for h in rows:
        h["refs"] = []
        for desig, kind, flag in found.get(h["id"], []):
            if (desig, kind) not in cache:
                lib = library_docs(con, reg) if lib is None else lib
                cache[(desig, kind)] = match_designation(desig, kind, lib)
            m = cache[(desig, kind)]
            if m["lib"] == IN_LIB and h["doc_id"] in {d["id"] for d in m["docs"]}:
                continue
            h["refs"].append({"desig": desig, "kind": kind, "flag": flag, "lib": m["lib"], "auto": m["auto"],
                              "docs": [{"doc_id": d["id"], "label": Path(d["name"]).stem, "relpath": d["relpath"],
                                        "ext": d["ext"]} for d in m["docs"][:3]]})


def cite_text(text: str, label: str, sub: str, loc: str, status: str) -> str:
    """Текст цитаты — один для окна, HTML-отчёта и терминала: с файлом, местом и напоминанием сверить."""
    return (f"«{text}»\n— файл «{label}»" + (f" ({sub})" if sub else "") + f", {loc}.\n"
            f"[Сверить с оригиналом. Статус документа: {status}.]")


def source_of(h) -> str:
    """Откуда текст фрагмента; у распознанного и извлечённого автоматически — «сверить»; пометка фрагмента
    (Excel: «скрытая строка», спецификация 12) — через «;»."""
    src = SOURCE.get(h["kind"]) or EXT_SOURCE.get(h["ext"], "текстовый файл")
    note = h.get("note") or ""
    return f"{src}; {note}" if note else src


def scan_of(h) -> str:
    """Откуда текст со скана: «ocr» — распознан программой, «layer» — текстовый слой скана (спецификация 03),
    «» — не со скана. Таблица со скана — по своей пометке (03.3)."""
    if h["kind"] in ("ocr", "layer"):
        return h["kind"]
    return {OCR_TABLE_NOTE: "ocr", LAYER_TABLE_NOTE: "layer"}.get(h.get("note") or "", "")


def missing_sections_text(names: list, indexing: bool, searched: bool) -> str:
    """Пояснение про выбранные разделы, которых нет в индексе. indexing — идёт обновление индекса (окно)."""
    listed, one = ", ".join(names), len(names) == 1
    if not searched:
        return (f"Выбранные разделы ещё не прочитаны: {listed}. Идёт обновление индекса — дождитесь его "
                "окончания или нажмите «Все» в строке «Где искать»." if indexing else
                f"Выбранных разделов нет в индексе: {listed}. Нажмите «Все» в строке «Где искать» "
                "или отметьте разделы заново.")
    if indexing:
        return (f"Раздел «{listed}» ещё не прочитан, в нём не искали" if one else
                f"Разделы ещё не прочитаны, в них не искали: {listed}") + " — поиск повторится после обновления индекса."
    return (f"Раздела «{listed}» нет в индексе, в нём не искали." if one else
            f"Разделов нет в индексе, в них не искали: {listed}.")


def _variant_dict(word: str, v) -> dict:
    """Вариант из словаря поиска для окна и отчёта: слово запроса, найденное слово, вид связи, с чем, основание."""
    return {"word": word, "text": v.text, "kind": v.kind, "of": v.of, "basis": v.basis}


def _use_plan(q, d):
    """План запроса со словарём d (None — без словаря); ярус 1 — слова запроса или их «то же» (11.3)."""
    plan = plan_query(q.terms, d)
    if not plan.empty:
        q.fts = plan.fts()
        q.stems |= plan.stems((SAME, FORM))
    return plan


def search(con, st, req: SearchRequest, reg=None, indexing: bool = False) -> SearchResult:
    """
    Поиск целиком: разбор запроса, разделы → документы (отсутствующие разделы — по одним правилам),
    поиск (run_search), подсветка, подписи и статус документа, место, пометка источника, текст цитаты.
    reg — статусы из реестра (None — прочитать); indexing — идёт обновление индекса (меняет только текст
    пояснения про разделы).
    """
    text, doc, clause, wanted = req.text or "", req.doc or None, req.clause or None, list(req.sections)
    limit = max(req.limit, LIST_LIMIT) if req.answer == LIST else req.limit
    sections = list_sections(con, st.library)
    phrase = None
    if req.smart and not req.regex and text.strip():   # «Понимать фразу» (спецификация 11, 11.1)
        phrase = parse_phrase(text, load_dictionary(st).service, docs=lambda s: len(doc_ids_for(con, s) or []),
                              sections=[(x["key"], x["name"]) for x in sections], keep=req.keep)
        if phrase.parsed:
            text = phrase.required
            doc, clause = doc or phrase.doc or None, clause or phrase.clause or None
            wanted = wanted or ([phrase.section] if phrase.section else [])
    fields = (req.phrase, req.any_words, req.exclude, req.prefix)
    shown = phrase.subject if phrase is not None and phrase.parsed else text
    text = compose_query(text, *fields)          # условия полей и строки складываются (02.0)
    q = parse_query(text, regex=req.regex or None, doc=doc, clause=clause)
    try:
        q.number = number_filter(req.num_from, req.num_to, req.unit)
    except ValueError as e:
        q.errors.append(str(e))
    if q.number is not None:
        q.parts.append((NUMBER, [q.number.shown()]))
    res = SearchResult(query=q, phrase=phrase.to_dict() if phrase else None, searched=searched_text(q),
                       words=compose_query(shown, *fields))
    if res.phrase is not None:          # для кнопки «Изменить» окна: документ из фразы → поле «Документ»
        res.phrase["doc_ids"] = (doc_ids_for(con, phrase.doc) or []) if phrase.parsed and phrase.doc else []
    if q.errors:
        res.errors = list(q.errors)
        return res
    if q.is_empty():
        res.empty = True
        return res
    if q.number is not None:
        res.note = NUMBER_NOTE
    sec_ids, unknown = section_doc_ids(con, wanted, sections)
    res.missing = list(dict.fromkeys(section_label(x) for x in unknown))
    if sec_ids is not None and not sec_ids:
        res.errors = [missing_sections_text(res.missing, indexing, searched=False)]
        return res
    if sec_ids is not None and res.missing:
        res.note = " ".join(x for x in [missing_sections_text(res.missing, indexing, searched=True), res.note] if x)
    ids = req.doc_ids
    if sec_ids is not None:
        ids = sec_ids if ids is None else [i for i in ids if i in set(sec_ids)]
    plan, wq = None, None
    if q.plain and q.terms and q.regex is None:
        d = load_dictionary(st) if req.synonyms else None
        plan = _use_plan(q, d)
        if d is not None and d.errors:
            res.note = " ".join(x for x in [res.note, "; ".join(d.errors) + "."] if x)
        res.expansions = [_variant_dict(w, v) for w, v in plan.variants()]
        if phrase is not None and phrase.parsed and phrase.required != phrase.subject:
            # слабые слова («требования») — ищутся, но не обязательны: сначала пункты и с ними
            wq = parse_query(phrase.subject, doc=doc, clause=clause)
            wq.number = q.number
            wplan = _use_plan(wq, d)
            q.stems |= wq.stems
            seen = {(x["word"], x["text"], x["kind"]) for x in res.expansions}
            res.expansions += [x for x in (_variant_dict(w, v) for w, v in wplan.variants())
                               if (x["word"], x["text"], x["kind"]) not in seen]
    try:
        rows = run_search(con, wq, limit, req.kind, ids=ids, lang=req.lang) if wq is not None else []
        got = {h["id"] for h in rows}
        rows += [h for h in run_search(con, q, limit, req.kind, ids=ids, lang=req.lang) if h["id"] not in got][
            :max(0, limit - len(rows))]
        for h in rows:
            h.update(tier=1, missing=[], head_words=[], rel=[])
        # Ярусы (спецификация 11): ярус 1 — ровно то, что дал строгий поиск по тексту пункта (со словарём —
        # с «то же»); ниже — часть слов в заголовке над пунктом (2), через частный случай или связанное слово
        # (3), не все слова (4). Только для запроса из простых слов: старый синтаксис работает как раньше.
        if plan is not None and not req.all_words:
            res.soft = True
            weights, res.absent = term_weights(con, q.terms, plan)
            rows += tier_hits(con, q, plan, req.kind, ids, {h["id"] for h in rows}, limit - len(rows),
                              st.soft_share, weights, soft=len(q.terms) >= 2, lang=req.lang)
        elif plan is not None and not rows:
            res.absent = term_weights(con, q.terms, plan)[1]   # ничего не нашлось — каких слов нет совсем
        elif plan is None and not rows and q.regex is None:  # запрос со знаками или полями (02.6)
            res.absent = term_weights(con, checked_terms(q))[1]
        if res.absent:
            res.suggest = suggest_words(con, res.absent)       # подсказки при опечатках (02.6)
        # уровни мест (11.5): ярус, но слова понятия из нескольких слов далеко друг от друга — «не рядом»
        grade_hits(con, plan, concepts(plan, phrase) if plan is not None else [], rows, st.near)
        res.graded = plan is not None
    except sqlite3.OperationalError as e:
        res.errors = [f"Запрос не разобран ({e}). Проверьте кавычки и знаки или задайте то же полями «Ещё условия»: "
                      "«Точная фраза», «Любое из слов», «Без слов»."]
        return res
    reg = read_registry(st) if reg is None else reg
    sec_of = {i: {"key": s["key"], "name": s["name"]} for s in sections for i in s["ids"]}
    for h in rows:
        h["heads"] = _heads_list(h.get("heads"))
        h["in_head"] = [{"word": w, "head": head_of(h["heads"], form or w)} for w, form in h.pop("head_words", [])]
        rel = h.pop("rel", [])
        h["related"] = [_variant_dict(w, v) for w, v in rel]
        # подсветить и слово из словаря, которым нашёлся пункт яруса 3
        hq = replace(q, stems=q.stems | {x for _w, v in rel for tok in v.key for x in tok if len(x) > 1}) if rel else q
        entry = reg.get(path_key(h["path"])) or {}
        level, status = status_info(entry)
        label, sub = doc_labels(h["name"], h["title"], entry)
        loc = location(h)
        ranges = highlight_ranges(h["text"], hq)
        h.update(ranges=ranges, entry=entry, level=level, status=status, label=label, sub=sub, loc=loc,
                 source=source_of(h), scan=scan_of(h), cite=cite_text(h["text"], label, sub, loc, status),
                 section=sec_of.get(h["doc_id"], {"key": "", "name": ""}), how=grade_text(h),
                 sentence=sentence_bounds(h["text"], ranges))
    hit_refs(con, rows, reg)
    res.hits = rows
    res.limited = len(rows) >= limit
    res.groups = group_by_doc(rows, plan)
    return res


# ---------------------------------------------------------------------------
# Вывод в терминал
# ---------------------------------------------------------------------------
def colorize(text: str, ranges, a: int, b: int) -> str:
    out, pos = [], a
    for x, y in ranges:
        if y <= a or x >= b:
            continue
        x, y = max(x, a), min(y, b)
        out.append(text[pos:x])
        out.append(ANSI_HL + text[x:y] + ANSI_RESET)
        pos = y
    out.append(text[pos:b])
    return "".join(out)


TIER_LINE = "Ниже — пункты, где есть не все слова запроса"
TIER_LINES = {2: "Ниже — пункты, где часть слов запроса — в заголовке над пунктом",
              3: "Ниже — пункты, найденные по связанному слову из словаря — проверить применимость", 4: TIER_LINE}


def tier_line(hits: list, i: int) -> str:
    """Подпись черты перед i-м фрагментом (с 0), если с него начинается новый ярус; иначе ""."""
    t = hits[i].get("tier", 1)
    return TIER_LINES.get(t, "") if t > 1 and (i == 0 or hits[i - 1].get("tier", 1) != t) else ""


def missing_text(h) -> str:
    """Подпись пункта яруса «не все слова» (спецификация 11, 11.4)."""
    return "Нет в пункте: " + ", ".join(h["missing"]) if h.get("missing") else ""


def in_head_text(h) -> str:
    """Подпись слов, которые есть только в заголовке над пунктом (спецификация 11, 11.2)."""
    return "; ".join(f"«{x['word']}» — в заголовке: {x['head']}" for x in h.get("in_head") or [])


def related_text(h) -> str:
    """Подпись пункта яруса 3: каким словом из словаря он найден (спецификация 11, 11.3)."""
    return "; ".join(f"«{x['word']}» найдено как «{x['text']}» ({x['kind']}: {x['of'] or x['word']}) — "
                     "проверить применимость" for x in h.get("related") or [])


def expansions_text(items) -> str:
    """Строка «Также искал по словарю: …» — что добавил словарь поиска, по словам запроса."""
    by = OrderedDict()
    for x in items:
        by.setdefault(x["word"], OrderedDict()).setdefault(x["kind"], []).append(x["text"])
    parts = []
    for word, kinds in by.items():
        parts.append(f"«{word}» — " + "; ".join(f"{k}: {', '.join(v)}" for k, v in kinds.items()))
    return "Также искал по словарю поиска: " + ". ".join(parts) + "." if parts else ""


def heads_path(h) -> str:
    """Путь пункта: заголовки над ним через «›» (спецификация 02.4)."""
    return " › ".join(h.get("heads") or [])


TIER_COUNTS = ((1, "со всеми словами"), (2, "часть слов в заголовке"), (3, "по связанному слову"),
               (4, "с частью слов"))


def tier_counts(hits: list) -> str:
    """«со всеми словами — 3, часть слов в заголовке — 2, …» (пустые ярусы ниже первого не называются)."""
    out = []
    for t, name in TIER_COUNTS:
        n = sum(1 for h in hits if h.get("tier", 1) == t)
        if n or t == 1:
            out.append(f"{name} — {n}")
    return ", ".join(out)


def absent_text(words) -> str:
    return ("Этого слова нет ни в одном документе: " if len(words) == 1 else
            "Этих слов нет ни в одном документе: ") + ", ".join(words) + "." if words else ""


def print_hits(res: SearchResult, show: int = 10) -> None:
    hits = res.hits
    for i, h in enumerate(hits[:show], 1):
        if tier_line(hits, i - 1):
            print(f"\n{ANSI_DIM}——— {tier_line(hits, i - 1)} ———{ANSI_RESET}")
        text, rng = h["text"], h["ranges"]
        a, b = make_snippet(text, rng, 360)
        snip = ("…" if a > 0 else "") + colorize(text, rng, a, b) + ("…" if b < len(text) else "")
        col = {"ok": ANSI_GREEN, "bad": ANSI_RED}.get(h["level"], ANSI_DIM)
        kind = f"  [{KIND_LABEL[h['kind']]}]" if h["kind"] in KIND_LABEL else ""
        kind += f"  [{LANG_NAMES[KK]}]" if h.get("lang") == KK else ""
        print(f"\n{ANSI_BOLD}[{i}] {h['label']}{ANSI_RESET} — {h['loc']}{kind}  "
              f"{col}({h['status']}){ANSI_RESET}")
        print(f"{ANSI_DIM}    {h['relpath']}" + (f" · {h['sub']}" if h["sub"] else "") + ANSI_RESET)
        for note in (in_head_text(h), related_text(h), missing_text(h)):
            if note:
                print(f"    {ANSI_DIM}{note}{ANSI_RESET}")
        print("    " + snip.replace("\n", "\n    "))
    if len(hits) > show:
        print(f"\n… и ещё {len(hits) - show}. Все результаты — в HTML-отчёте.")


# ---------------------------------------------------------------------------
# HTML-отчёт
# ---------------------------------------------------------------------------
CSS = """
body{font-family:"Segoe UI",Arial,sans-serif;margin:0;background:#f3f4f6;color:#1d1f23}
header{background:#1f3a5f;color:#fff;padding:14px 24px}
header h1{font-size:19px;margin:0 0 4px} header div{font-size:13.5px;opacity:.9}
.wrap{max-width:1120px;margin:0 auto;padding:12px 24px 40px}
.note{background:#fff7e0;border:1px solid #f0d58a;padding:9px 14px;border-radius:6px;font-size:13.5px;line-height:1.45}
.box{background:#fff;border:1px solid #dde1e6;border-radius:8px;padding:10px 16px;margin:12px 0;font-size:14px}
.box ol{margin:4px 0;padding-left:22px} .box a{color:#1f4fbf;text-decoration:none}
.hit{background:#fff;border:1px solid #dde1e6;border-radius:8px;padding:12px 16px;margin:14px 0}
.meta{font-size:14px;margin-bottom:4px} .meta b{font-size:15px}
.meta a{color:#1f4fbf;text-decoration:none} .file{font-size:12.5px;color:#666;margin-bottom:6px}
.badge{display:inline-block;padding:1px 8px;border-radius:10px;font-size:12px;margin-left:6px;vertical-align:1px}
.b-ocr,.b-layer{background:#fde2e2;color:#9b1c1c}.b-table{background:#e3effd;color:#1c4b9b}
.st-ok{background:#e1f5e5;color:#17692c}.st-bad{background:#d92d2d;color:#fff;font-weight:700}
.st-warn{background:#fff1d6;color:#8a5a00}.st-unknown{background:#eceef1;color:#555}
.snip,.full{white-space:pre-wrap;line-height:1.55}
.snip{font-size:15px} .full{font-size:14px;margin-top:6px;border-left:3px solid #c9d3e0;padding-left:10px}
mark{background:#ffe066;padding:0 1px;border-radius:2px} .mk{color:#b42318;font-weight:600}
details{margin-top:6px} summary{cursor:pointer;color:#1f4fbf;font-size:13.5px}
.snap{margin-top:8px} .snap div{font-size:12.5px;color:#666}
.snap img{max-width:100%;border:1px solid #c8ccd4;border-radius:3px}
button{font-size:12.5px;padding:3px 10px;margin-top:8px;cursor:pointer;border:1px solid #9aa4b2;border-radius:4px;background:#f8fafc}
.tier{margin:22px 0 4px;padding-top:8px;border-top:2px dashed #9aa4b2;color:#555;font-size:14px}
.miss{font-size:13px;color:#8a5a00;margin-bottom:4px}
h2{font-size:17px;margin:26px 0 2px;padding-top:10px;border-top:2px solid #c8ccd4}
.lvl-1{background:#e1f5e5;color:#17692c}.lvl-2{background:#e3effd;color:#1c4b9b}
.lvl-3,.lvl-4,.lvl-5{background:#fff1d6;color:#8a5a00}
table.t{border-collapse:collapse;font-size:13.5px} table.t td,table.t th{border:1px solid #d5d9e0;padding:3px 8px;text-align:left;vertical-align:top}
"""
JS = """
function copyCite(i){var t=document.getElementById('cite'+i).value;
 function ok(){var b=document.getElementById('btn'+i);b.textContent='Скопировано ✓';setTimeout(function(){b.textContent='Копировать цитату';},1500);}
 function fb(){var a=document.createElement('textarea');a.value=t;document.body.appendChild(a);a.select();
  try{document.execCommand('copy');ok();}catch(e){alert('Не удалось скопировать');} a.remove();}
 if(navigator.clipboard&&window.isSecureContext){navigator.clipboard.writeText(t).then(ok,fb);}else{fb();}}
"""


def esc_hl(text: str, ranges) -> str:
    out, pos = [], 0
    for x, y in ranges:
        out.append(html.escape(text[pos:x]))
        out.append("<mark>" + html.escape(text[x:y]) + "</mark>")
        pos = y
    out.append(html.escape(text[pos:]))
    return MARKER_RE.sub(lambda m: f'<span class="mk">{m.group()}</span>', "".join(out))


def render_region(doc, pno: int, bbox, matcher=None, dpi: int = 100):
    """PNG участка страницы pno (на всю ширину листа) с подсветкой подходящих слов. None — не вышло."""
    if not (1 <= pno <= len(doc)):
        return None
    page = doc[pno - 1]
    pr = page.rect
    r = pymupdf.Rect(pr.x0 + 18, max(pr.y0, bbox[1] - 5), pr.x1 - 18, min(pr.y1, bbox[3] + 5))
    if r.height > 700:
        r.y1 = r.y0 + 700
    if r.is_empty:
        return None
    annots = []
    try:
        if matcher:
            for w in page.get_text("words", clip=r):
                if matcher(w[4]):
                    annots.append(page.add_highlight_annot(pymupdf.Rect(w[:4])))
    except Exception:
        pass
    try:
        return page.get_pixmap(clip=r, dpi=dpi).tobytes("png")
    except Exception:
        return None
    finally:
        for a in annots:
            try:
                page.delete_annot(a)
            except Exception:
                pass


def render_snapshots(h, matcher, cache, max_regions: int = 2, dpi: int = 100):
    """Картинки участков страницы оригинала с подсветкой найденных слов (base64 для HTML)."""
    pdf = pdf_file(h)                       # PDF или PDF-копия DjVu (спецификация 12)
    if pymupdf is None or not pdf:
        return []
    spans = spans_list(h["spans"])
    if not spans:
        return []
    doc = cache.get(pdf)
    if doc is None:
        try:
            doc = pymupdf.open(pdf)
        except Exception:
            return []
        cache[pdf] = doc
    out = []
    for pno, bbox in spans[:max_regions]:
        png = render_region(doc, pno, bbox, matcher, dpi)
        if png:
            out.append((pno, base64.b64encode(png).decode("ascii")))
    return out


def html_page(title: str, subtitle: str, body: str) -> str:
    return (f"<!DOCTYPE html><html lang='ru'><head><meta charset='utf-8'><title>{html.escape(title)}</title>"
            f"<style>{CSS}</style><script>{JS}</script></head><body><header><h1>{html.escape(title)}</h1>"
            f"<div>{subtitle}</div></header><div class='wrap'>{body}</div></body></html>")


def build_html(res: SearchResult, query_text: str, st, with_images: bool = True) -> Path:
    hits, q = res.hits, res.query
    cache, parts = {}, []
    parts.append("<div class='note'><b>Это автоматический поиск.</b> Цитату для работы сверяйте по "
                 "оригиналу (картинка страницы ниже и ссылка открывают PDF). Номер пункта и место (глава, "
                 "статья, приложение) определены программой — проверьте. Фрагменты с пометкой <b>OCR</b> "
                 "распознаны с картинки и могут содержать ошибки. Статус документа берётся из вашего реестра: "
                 "<b>«статус не проверен»</b> "
                 "означает, что действие документа в РК ещё не подтверждено.</div>")
    by_doc = OrderedDict()
    for i, h in enumerate(hits, 1):
        by_doc.setdefault(h["relpath"], [i, 0, h])
        by_doc[h["relpath"]][1] += 1
    if by_doc:
        items = "".join(f"<li><a href='#h{first}'>{html.escape(Path(h['name']).stem)}</a> — "
                        f"{cnt} <span style='color:#777'>({html.escape(rel)})</span></li>"
                        for rel, (first, cnt, h) in by_doc.items())
        parts.append(f"<div class='box'><b>Найдено в документах:</b><ol>{items}</ol></div>")
    else:
        parts.append("<div class='box'>Ничего не найдено. Попробуйте меньше слов, другое слово или "
                     "окончание со звёздочкой (молниезащит*).</div>")
    for t in (understood_text(res.phrase), res.searched, number_note(res)):
        if t:
            parts.append(f"<div class='box'>{html.escape(t)}</div>")
    if res.absent:
        parts.append(f"<div class='box'>{html.escape(absent_text(res.absent))} "
                     f"{html.escape(suggest_text(res.suggest))}</div>")
    if res.expansions:
        parts.append(f"<div class='box'>{html.escape(expansions_text(res.expansions))} Найденное по частному "
                     "случаю и связанному слову — проверить применимость.</div>")
    for i, h in enumerate(hits, 1):
        if tier_line(hits, i - 1):
            parts.append(f"<div class='tier'>{html.escape(tier_line(hits, i - 1))}</div>")
        a, b = make_snippet(h["text"], h["ranges"], 700)
        lvl, label, title, sub, loc = h["level"], h["status"], h["label"], h["sub"], h["loc"]
        link = pdf_link(pdf_file(h) or h["path"], h["page"] if pdf_file(h) else None)
        kind = (f"<span class='badge b-{h['kind']}'>{KIND_LABEL[h['kind']]}</span>"
                if h["kind"] in KIND_LABEL else "") + (LANG_BADGE if h.get("lang") == KK else "")
        parts.append(f"<div class='hit' id='h{i}'><div class='meta'><b>{i}.</b> "
                     f"<a href='{html.escape(link)}' title='Открыть файл'><b>{html.escape(title)}</b></a>"
                     f" — {html.escape(loc)}{kind}<span class='badge st-{lvl}'>{html.escape(label)}</span></div>"
                     f"<div class='file'>{html.escape(h['relpath'])}" + (f" · {html.escape(sub)}" if sub else "") +
                     "</div>" + (f"<div class='file'>Над пунктом: {html.escape(heads_path(h))}</div>"
                                 if h.get("heads") else "") + "".join(f"<div class='miss'>{html.escape(t)}</div>"
                                        for t in (in_head_text(h), related_text(h), missing_text(h)) if t))
        parts += _hit_body(h, i, q, st, cache, with_images, a, b)
        parts.append("</div>")
    for d in cache.values():
        d.close()
    sub = (f"Запрос: <b>{html.escape(query_text)}</b> · найдено: {len(hits)} · {now_human()}")
    st.results_dir.mkdir(parents=True, exist_ok=True)
    path = st.results_dir / f"поиск_{now_stamp()}_{safe_filename(query_text, 40)}.html"
    path.write_text(html_page("Поиск по НТД", sub, "".join(parts)), encoding="utf-8")
    return path


def _hit_body(h, i: int, q, st, cache, with_images: bool, a: int, b: int, quoted: bool = False) -> list:
    """Части HTML фрагмента: текст [a, b) с подсветкой, полный текст (если показан не весь), «Копировать цитату»,
    картинка участка страницы (для первых report_images)."""
    text, rng = h["text"], h["ranges"]
    snip = ("…" if a else "") + esc_hl(text[a:b], [(x - a, y - a) for x, y in rng if x >= a and y <= b]) + \
        ("…" if b < len(text) else "")
    out = [f"<div class='snip'>{'«' + snip + '»' if quoted else snip}</div>"]
    if b - a < len(text):
        out.append(f"<details><summary>Полный текст фрагмента ({len(text)} симв.)</summary>"
                   f"<div class='full'>{esc_hl(text, rng)}</div></details>")
    out.append(f"<textarea id='cite{i}' hidden>{html.escape(h['cite'])}</textarea>"
               f"<button id='btn{i}' onclick='copyCite({i})'>Копировать цитату</button>")
    if with_images and i <= st.report_images:
        for pno, b64 in render_snapshots(h, token_matcher(q, text), cache):
            src = "Копия для чтения из DjVu" if h["ext"] in DJVU_EXTS else "Оригинал"
            out.append(f"<div class='snap'><div>{src}, стр. {pno}:</div>"
                       f"<img src='data:image/png;base64,{b64}' alt='стр. {pno}'></div>")
    return out


# ---------------------------------------------------------------------------
# «Все места по документам»: список, Excel, HTML-отчёт, терминал (спецификация 11, часть 11.5)
# ---------------------------------------------------------------------------
PLACES_NOTE = ("Цитаты — дословно из индекса. Места, номера пунктов и обозначения определены автоматически — "
               "сверить с оригиналом. Статус документа в РК — по вашему реестру.")
PLACES_COLS = ["Документ", "Статус в реестре", "Место (авто, проверить)", "Стр.", "Уровень", "Чем найдено",
               "Цитата (дословно из индекса — сверить с оригиналом)", "Файл"]


def quote_text(h) -> str:
    """Цитата места — предложение с найденными словами, дословно; «…», если это не весь фрагмент."""
    a, b = h["sentence"]
    t = h["text"]
    return ("…" if a else "") + t[a:b] + ("…" if b < len(t) else "")


def doc_title(g) -> str:
    """Подпись документа группы: имя файла и обозначение (подтверждённое в реестре или «авто, проверить»)."""
    return g["label"] + (f" · {g['sub']}" if g["sub"] else "")


def query_line(req: SearchRequest) -> str:
    """Запрос одной строкой — для «Запрос:» в выгрузках окна: строка поиска с условиями полей «Ещё условия»
    (знаками, как их набрать в терминале), шаблон, иначе пункт."""
    words = compose_query(req.text, req.phrase, req.any_words, req.exclude, req.prefix)
    line = " ".join(x for x in (words, f"re: {req.regex}" if req.regex else "") if x)
    num = query_line_number(req)
    line = f"{line}  [{num}]" if line and num else line or num
    return (line or (f"п. {req.clause}" if req.clause else "")).strip()


def number_note(res: SearchResult) -> str:
    """Пояснение для выгрузок, если искали с «Числом» (02.8): величины найдены автоматически."""
    return NUMBER_NOTE if res.query is not None and res.query.number is not None else ""


def query_line_number(req: SearchRequest) -> str:
    """«число: от 40 до 60 м» для «Запрос:» выгрузок; пусто — «Числа» нет или оно с ошибкой."""
    try:
        f = number_filter(req.num_from, req.num_to, req.unit)
    except ValueError:
        return ""
    return f"число: {f.shown()}" if f is not None else ""


def places_subject(res: SearchResult, query_text: str) -> str:
    """Предмет поиска — для имени файла выгрузки: фраза без служебных слов, иначе запрос как есть."""
    ph = res.phrase or {}
    return ph["required"] if ph.get("parsed") and ph.get("required") else query_text


def found_text(res: SearchResult) -> str:
    n = len(res.hits)
    return (f"Найдено мест: {n}, документов: {len(res.groups)}"
            + (f" (показаны первые {n} — уточните запрос, чтобы увидеть остальные)" if res.limited else ""))


def level_counts(counts) -> str:
    """«упоминается — 52 · по связанному слову — 57» (пустые уровни не называются)."""
    return " · ".join(f"{GRADE_NAMES[k + 1]} — {c}" for k, c in enumerate(counts) if c)


def levels_text(res: SearchResult) -> str:
    counts = [0] * len(GRADE_NAMES)
    for h in res.hits:
        counts[(h.get("grade") or 1) - 1] += 1
    return "Уровни: " + level_counts(counts) if res.graded and res.hits else ""


def group_line(g, graded: bool) -> str:
    """Строка группы: документ, статус из реестра, число мест по уровням."""
    n = len(g["hits"])
    return (f"{doc_title(g)} — {g['status']} — "
            + (level_counts(g["counts"]) if graded else f"{n} {'место' if n == 1 else 'мест(а)'}"))


def places_text(res: SearchResult, query_text: str) -> str:
    """«Копировать список» (11.5): по документам — место, уровень и чем найдено, цитата; «сверить с оригиналом»."""
    lines = [f"Запрос: {query_text}"]
    lines += [t for t in (understood_text(res.phrase), res.searched, number_note(res)) if t]
    lines.append(found_text(res) + ".")
    if levels_text(res):
        lines.append(levels_text(res) + ".")
    for g in res.groups:
        lines += ["", group_line(g, res.graded)]
        if g["whole_doc"]:
            lines.append(f"{WHOLE_DOC} (авто, проверить).")
        for i in g["hits"]:
            h = res.hits[i]
            lines.append(f"— {location(h)} (авто, проверить)" + (f"; {h['how']}" if res.graded else "") + ":")
            lines.append(f"  «{quote_text(h)}»")
    lines += ["", PLACES_NOTE]
    return "\n".join(lines)


def places_xlsx(res: SearchResult, st, query_text: str) -> Path:
    """«Сохранить в Excel» (11.5): results/места_<предмет>_<дата>.xlsx — одна строка — одно место."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font
        from openpyxl.utils import get_column_letter
    except ImportError:
        raise NtdError("Не установлена библиотека openpyxl: python -m pip install -r requirements.txt")
    wb = Workbook()
    ws = wb.active
    ws.title = "Места"
    ws.append(PLACES_COLS)
    for c in ws[1]:
        c.font = Font(bold=True)
    for g in res.groups:
        for i in g["hits"]:
            h = res.hits[i]
            ws.append([doc_title(g), g["status"], place_of(h) or "—", pages_of(h),
                       grade_name(h) if res.graded else "", grade_note(h) if res.graded else "", quote_text(h),
                       h["relpath"]])
    for k, w in enumerate((36, 22, 30, 8, 20, 40, 80, 40), 1):
        ws.column_dimensions[get_column_letter(k)].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    info = wb.create_sheet("О выгрузке")
    for row in (["Запрос", query_text], ["Как понята фраза", understood_text(res.phrase) or "—"],
                ["Искал", res.searched[len("Искал: "):] if res.searched else "—"],
                ["Найдено", found_text(res)], ["Уровни", levels_text(res)[len("Уровни: "):] or "—"],
                ["Словарь поиска", expansions_text(res.expansions) if res.expansions else "—"], ["Дата", now_human()],
                ["Важно", " ".join(x for x in (PLACES_NOTE, number_note(res)) if x)],
                ["Уровни 3–4", f"{GRADE_NAMES[3]}, {GRADE_NAMES[4]}: {CHECK_NOTE}."]):
        info.append(row)
    info.column_dimensions["A"].width = 20
    info.column_dimensions["B"].width = 110
    for row in info.iter_rows():
        row[0].font = Font(bold=True)
        row[1].alignment = Alignment(wrap_text=True, vertical="top")
    st.results_dir.mkdir(parents=True, exist_ok=True)
    path = st.results_dir / f"места_{safe_filename(places_subject(res, query_text), 40)}_{now_stamp()}.xlsx"
    try:
        wb.save(path)
    except PermissionError:
        raise NtdError(f"Не удалось сохранить {path.name}: нет доступа к папке {path.parent}.")
    return path


def build_places_html(res: SearchResult, query_text: str, st, with_images: bool = True, link=None) -> Path:
    """
    HTML-отчёт «Все места по документам» (11.5): документы, в них места по уровням, цитаты, картинки страниц.
    link(место) → адрес файла (окно: /file/<id>); по умолчанию — ссылка на файл на диске.
    """
    hits, q = res.hits, res.query
    cache, parts = {}, []
    parts.append("<div class='note'><b>Это автоматический поиск: все места, которые могут касаться вопроса, по "
                 f"документам.</b> {html.escape(PLACES_NOTE)} Места уровней 3–4 — "
                 f"{html.escape(CHECK_NOTE)}. Фрагменты с пометкой <b>OCR</b> распознаны с картинки и могут "
                 "содержать ошибки.</div>")
    for t in (understood_text(res.phrase), res.searched, number_note(res), found_text(res) + ". " + levels_text(res),
              absent_text(res.absent), suggest_text(res.suggest), expansions_text(res.expansions)):
        if t.strip(". "):
            parts.append(f"<div class='box'>{html.escape(t)}</div>")
    if res.groups:
        items = "".join(f"<li><a href='#d{k}'>{html.escape(doc_title(g))}</a> — "
                        f"{html.escape(level_counts(g['counts']) if res.graded else str(len(g['hits'])))}</li>"
                        for k, g in enumerate(res.groups, 1))
        parts.append(f"<div class='box'><b>Документы:</b><ol>{items}</ol></div>")
    else:
        parts.append("<div class='box'>Ничего не найдено. Попробуйте меньше слов или другое слово.</div>")
    n = 0
    for k, g in enumerate(res.groups, 1):
        parts.append(f"<h2 id='d{k}'>{html.escape(doc_title(g))} <span class='badge st-{g['level']}'>"
                     f"{html.escape(g['status'])}</span></h2><div class='file'>{html.escape(g['relpath'])} · "
                     f"{html.escape(level_counts(g['counts']) if res.graded else str(len(g['hits'])))}</div>"
                     + (f"<div class='box'>{WHOLE_DOC} (авто, проверить)</div>" if g["whole_doc"] else ""))
        for i in g["hits"]:
            n += 1
            h = hits[i]
            href = link(h) if link else pdf_link(pdf_file(h) or h["path"], h["page"] if pdf_file(h) else None)
            kind = (f"<span class='badge b-{h['kind']}'>{KIND_LABEL[h['kind']]}</span>"
                    if h["kind"] in KIND_LABEL else "") + (LANG_BADGE if h.get("lang") == KK else "")
            a, b = h["sentence"]
            parts.append(f"<div class='hit' id='h{n}'><div class='meta'><b>{n}.</b> "
                         f"<a href='{html.escape(href)}' title='Открыть файл'>{html.escape(location(h))}</a> "
                         "(авто, проверить)" + kind
                         + (f"<span class='badge lvl-{h['grade']}'>{html.escape(grade_name(h))}</span>"
                            if res.graded else "") + "</div>"
                         + (f"<div class='file'>Над пунктом: {html.escape(heads_path(h))}</div>"
                            if h.get("heads") else "")
                         + (f"<div class='miss'>{html.escape(grade_note(h))}</div>"
                            if res.graded and grade_note(h) else ""))
            parts += _hit_body(h, n, q, st, cache, with_images, a, b, quoted=True)
            parts.append("</div>")
    for d in cache.values():
        d.close()
    sub = f"Запрос: <b>{html.escape(query_text)}</b> · мест: {len(hits)} · {now_human()}"
    st.results_dir.mkdir(parents=True, exist_ok=True)
    path = st.results_dir / f"места_{safe_filename(places_subject(res, query_text), 40)}_{now_stamp()}.html"
    path.write_text(html_page("Поиск по НТД — все места по документам", sub, "".join(parts)), encoding="utf-8")
    return path


def print_groups(res: SearchResult, per_doc: int = 5) -> None:
    """Терминал: «Все места по документам» — по документам, в каждом первые per_doc мест (все — в HTML-отчёте)."""
    for g in res.groups:
        col = {"ok": ANSI_GREEN, "bad": ANSI_RED}.get(g["level"], ANSI_DIM)
        print(f"\n{ANSI_BOLD}{doc_title(g)}{ANSI_RESET} {col}({g['status']}){ANSI_RESET}")
        print(f"{ANSI_DIM}    {g['relpath']} · "
              + (level_counts(g["counts"]) if res.graded else f"мест: {len(g['hits'])}") + ANSI_RESET)
        if g["whole_doc"]:
            print(f"    {WHOLE_DOC} (авто, проверить)")
        for i in g["hits"][:per_doc]:
            h = res.hits[i]
            a, b = h["sentence"]
            kind = f"  [{KIND_LABEL[h['kind']]}]" if h["kind"] in KIND_LABEL else ""
            kind += f"  [{LANG_NAMES[KK]}]" if h.get("lang") == KK else ""
            print(f"  — {location(h)} (авто, проверить){kind}"
                  + (f"  {ANSI_DIM}{h['how']}{ANSI_RESET}" if res.graded else ""))
            print("    «" + ("…" if a else "") + colorize(h["text"], h["ranges"], a, b).replace("\n", " ")
                  + ("…" if b < len(h["text"]) else "") + "»")
        if len(g["hits"]) > per_doc:
            print(f"    … и ещё {len(g['hits']) - per_doc} — в HTML-отчёте")


# ---------------------------------------------------------------------------
# Список документов и отчёт по документу
# ---------------------------------------------------------------------------
def list_docs(con, reg, ids=None, st=None) -> None:
    rows = [r for r in con.execute("SELECT * FROM docs ORDER BY relpath").fetchall()
            if ids is None or r["id"] in set(ids)]
    if not rows:
        print("Индекс пуст." if ids is None else "В выбранных разделах документов нет.")
        return
    sections = list_sections(con, st.library if st else None)
    if len(sections) > 1:
        print(f"Разделы библиотеки: {section_names(sections)}\n")
    print(f"{'№':>3}  {'Файл':<44} {'Обозначение':<28} {'Стр':>4} {'Фрг':>5} {'Табл':>4} "
          f"{'OCR':>4} {'Карт':>4}  Статус")
    for i, r in enumerate(rows, 1):
        name = r["relpath"][-44:]
        entry = reg.get(path_key(r["path"]))
        lvl, label = status_info(entry)
        col = {"ok": ANSI_GREEN, "bad": ANSI_RED}.get(lvl, ANSI_DIM)
        desig = (entry or {}).get("designation", "")
        if not desig or desig.endswith("(авто)"):
            desig = f"{r['title']} (авто)" if r["title"] and r["title"] != Path(r["name"]).stem else "—"
        print(f"{i:>3}  {name:<44} {desig[:28]:<28} {r['pages'] or 0:>4} {r['chunks'] or 0:>5} "
              f"{r['tables'] or 0:>4} {r['ocr_pages'] or 0:>4} {r['images_no_text'] or 0:>4}  "
              f"{col}{label}{ANSI_RESET}")
    print("\nФрг — фрагментов; OCR — страниц распознано; Карт — картинок без текста (формулы, рисунки).")


def referring_html(con, reg, doc_id: int) -> str:
    """«На этот документ ссылаются» (02.5) — блок отчёта по документу; обозначения найдены автоматически."""
    refs = referring_docs(con, reg, doc_id)
    if not refs:
        return ("<div class='box'><b>На этот документ ссылаются:</b> в других документах библиотеки ссылок на него "
                "не найдено (обозначения ищутся автоматически — возможны пропуски).</div>")
    items = []
    for e in refs:
        places = "; ".join(", ".join(x for x in (f"стр. {p}" if p else "", f"п. {c}" if c else "") if x) or "—"
                           for p, c in e["places"][:12]) + ("; …" if len(e["places"]) > 12 else "")
        note = (" — <i>на другую редакцию? проверить</i>" if e["lib"] == OTHER_EDITION else "") + \
               (" <i>(сопоставлено по обозначению из текста — авто, проверить)</i>" if e["auto"] else "")
        items.append(f"<li><b>{html.escape(Path(e['doc']['name']).stem)}</b> — «{html.escape(e['desig'])}»: "
                     f"{html.escape(places)}{note}</li>")
    return (f"<div class='box'><b>На этот документ ссылаются</b> ({len(refs)}; обозначения найдены автоматически — "
            f"сверить с оригиналом):<ul>{''.join(items)}</ul></div>")


def doc_report(con, st, reg, filt: str, with_images: bool = True, ids=None, link=None) -> Path | None:
    """HTML-отчёт по документу. link(path, page) — как строить ссылки на страницы (по умолчанию file://)."""
    link = link or pdf_link
    if ids is None:
        ids = doc_ids_for(con, filt)
    if not ids:
        print(f"Документ «{filt}» не найден в индексе. Список: python ntd_search.py --list")
        return None
    cache, parts = {}, []
    for doc_id in ids[:5]:
        d = con.execute("SELECT * FROM docs WHERE id=?", (doc_id,)).fetchone()
        lvl, label = status_info(reg.get(path_key(d["path"])))
        ocr = [r["page"] for r in con.execute("SELECT page FROM pages WHERE doc_id=? AND ocr<>'' ORDER BY page",
                                              (doc_id,))]
        layer = [r["page"] for r in con.execute(           # скан с текстовым слоем, прочитан по слою (03.2)
            "SELECT page FROM pages WHERE doc_id=? AND layer=1 AND ocr='' ORDER BY page", (doc_id,))]
        main_label, sub = doc_labels(d["name"], d["title"], reg.get(path_key(d["path"])))
        parts.append(f"<div class='box'><h2 style='margin:4px 0'>{html.escape(main_label)}</h2>"
                     f"<a href='{html.escape(link(d['path'], None))}'>{html.escape(d['relpath'])}</a> "
                     f"<span class='badge st-{lvl}'>{html.escape(label)}</span><br>"
                     + (f"<i>{html.escape(sub)}</i><br>" if sub else "") +
                     f"Страниц: {d['pages']}, фрагментов: {d['chunks']}, таблиц: {d['tables']}, "
                     f"страниц с OCR: {len(ocr)}{' (' + ', '.join(map(str, ocr)) + ')' if ocr else ''}, "
                     + (f"страниц со слоем скана (сверить с оригиналом): {len(layer)} "
                        f"({', '.join(map(str, layer))}), " if layer else "") +
                     f"картинок без текста: {d['images_no_text']}. Проиндексирован: {d['indexed_at']}.")
        if d["warnings"]:
            parts.append("<ul>" + "".join(f"<li>{html.escape(w)}</li>" for w in d["warnings"].split("\n")) + "</ul>")
        parts.append("</div>")
        parts.append(referring_html(con, reg, doc_id))
        imgs = con.execute("SELECT * FROM images WHERE doc_id=? AND status<>'ocr' ORDER BY page, y0",
                           (doc_id,)).fetchall()
        if imgs:
            parts.append(f"<div class='box'><b>Картинки без распознанного текста</b> (формулы, рисунки, схемы) — "
                         f"их содержание есть только в оригинале: {len(imgs)}</div>")
            if with_images and pymupdf is not None and pdf_file(d):
                try:
                    pdf = cache.get(pdf_file(d)) or pymupdf.open(pdf_file(d))
                    cache[pdf_file(d)] = pdf
                    for im in imgs[:60]:
                        page = pdf[im["page"] - 1]
                        r = pymupdf.Rect(im["x0"] - 6, im["y0"] - 6, im["x1"] + 6, im["y1"] + 6) & page.rect
                        b64 = base64.b64encode(page.get_pixmap(clip=r, dpi=110).tobytes("png")).decode()
                        parts.append(f"<div class='hit'><a href='{html.escape(link(d['path'], im['page']))}'>"
                                     f"стр. {im['page']}</a><div class='snap'><img src='data:image/png;base64,{b64}'>"
                                     f"</div></div>")
                except Exception as e:
                    parts.append(f"<div class='box'>Не удалось показать картинки: {html.escape(str(e))}</div>")
        tabs = con.execute("SELECT page, clause FROM chunks WHERE doc_id=? AND kind='table' ORDER BY seq",
                           (doc_id,)).fetchall()
        if tabs:
            rows = "".join(f"<tr><td>{t['page'] or '—'}</td><td>{html.escape(t['clause'] or '')}</td></tr>" for t in tabs)
            parts.append(f"<div class='box'><b>Таблицы</b> (копии — в папке {html.escape(str(st.tables_dir))}):"
                         f"<table class='t'><tr><th>Стр.</th><th>Пункт / таблица</th></tr>{rows}</table></div>")
        cl = con.execute("SELECT clause, MIN(page) AS page, COUNT(*) AS n FROM chunks WHERE doc_id=? AND clause<>'' "
                         "AND kind='text' GROUP BY clause ORDER BY MIN(seq)", (doc_id,)).fetchall()
        if cl:
            rows = "".join(f"<tr><td>{html.escape(c['clause'])}</td><td>{c['page'] or '—'}</td></tr>" for c in cl[:800])
            parts.append(f"<div class='box'><details><summary>Пункты, найденные программой ({len(cl)}) — "
                         f"проверьте, правильно ли определена нумерация</summary>"
                         f"<table class='t'><tr><th>Пункт</th><th>Стр.</th></tr>{rows}</table></details></div>")
    for p in cache.values():
        p.close()
    st.results_dir.mkdir(parents=True, exist_ok=True)
    path = st.results_dir / f"отчёт_{now_stamp()}_{safe_filename(filt, 40)}.html"
    path.write_text(html_page("Отчёт по документу", html.escape(filt) + " · " + now_human(), "".join(parts)),
                    encoding="utf-8")
    return path


# ---------------------------------------------------------------------------
# Основная логика
# ---------------------------------------------------------------------------
def do_search(con, st, text: str, args, reg, sections=None) -> None:
    """Поиск из терминала: аргументы → SearchRequest → единый поиск → вывод и HTML-отчёт."""
    limit = args.limit or st.max_results
    answer = BEST if getattr(args, "answer", LIST) == BEST else LIST
    res = search(con, st, SearchRequest(text=text, regex=args.regex, doc=args.doc, clause=args.clause,
                                        sections=list(sections or []), kind=args.kind,
                                        lang=getattr(args, "lang", None), limit=limit,
                                        num_from=getattr(args, "num_from", None),
                                        num_to=getattr(args, "num_to", None),
                                        unit=getattr(args, "unit", "") or "",
                                        all_words=bool(getattr(args, "all_words", False)),
                                        synonyms=not getattr(args, "no_synonyms", False),
                                        smart=not getattr(args, "no_smart", False), answer=answer), reg=reg)
    for t in (understood_text(res.phrase), res.searched):
        if t:
            print(t)
    for e in res.errors:
        print("! " + e)
    if res.errors:
        return
    if res.empty:
        print("Пустой запрос. Подсказка: ?")
        return
    q = res.query
    shown = text or (f"re: {args.regex}" if args.regex else "") or ""
    if q.doc_filter and "док:" not in shown:
        shown += f"  [док: {q.doc_filter}]"
    if q.clause and "п:" not in shown:
        shown += f"  [п. {q.clause}]"
    if getattr(args, "section_names", ""):
        shown += f"  [разделы: {args.section_names}]"
    if q.number is not None:
        shown += f"  [число: {q.number.shown()}]"
    if res.note:
        print("! " + res.note)
    if res.absent:
        print("! " + absent_text(res.absent))
    if res.suggest:
        print("? " + suggest_text(res.suggest))
    if res.expansions:
        print(expansions_text(res.expansions))
    if answer == LIST:                  # «Все места по документам» (спецификация 11, 11.5)
        print(f"\n{found_text(res)}." + (f" {levels_text(res)}." if levels_text(res) else ""))
        print_groups(res)
        if res.hits:
            print(f"\n{PLACES_NOTE}")
    else:
        print(f"\nНайдено: {len(res.hits)}" + (" (показаны лучшие)" if res.limited else "")
              + (f" — {tier_counts(res.hits)}" if res.soft and res.hits else ""))
        print_hits(res)
    if getattr(args, "excel", False) and res.hits:
        print(f"\nExcel: {places_xlsx(res, st, shown.strip())}")
    if not args.no_html:
        path = (build_places_html if answer == LIST else build_html)(res, shown.strip(), st,
                                                                      with_images=not args.no_images)
        print(f"\nHTML-отчёт: {path}")
        if st.open_report and not args.no_open:
            open_file(path)


def cli_args(argv=None):
    """Ключи командной строки терминала."""
    ap = argparse.ArgumentParser(description="Поиск по индексу НТД. Без параметров — интерактивный режим.")
    ap.add_argument("query", nargs="*", help="поисковый запрос")
    ap.add_argument("-r", "--regex", help="регулярное выражение (числа, шаблоны)")
    ap.add_argument("-d", "--doc", help="искать только в документах с этим текстом в имени/обозначении")
    ap.add_argument("-p", "--clause", help="номер пункта, например 4.2.3")
    ap.add_argument("-k", "--kind", choices=["text", "ocr", "table"],
                    help="только такие фрагменты: text — текст, table — таблицы, ocr — распознанное со сканов "
                         "(OCR программы и текстовый слой сканов)")
    ap.add_argument("--lang", choices=["ru", "kk"], help="только фрагменты на этом языке: ru — русский, "
                    "kk — казахский (определяется автоматически, по казахским буквам)")
    ap.add_argument("--num-from", metavar="ЧИСЛО", help="число в тексте не меньше этого, например 40 или 0,5 "
                    "(вместе с --unit; величины находятся автоматически — сверяйте с оригиналом)")
    ap.add_argument("--num-to", metavar="ЧИСЛО", help="число в тексте не больше этого (вместе с --unit)")
    ap.add_argument("--unit", choices=UNIT_CHOICES, metavar="ЕДИНИЦА",
                    help="единица числа: " + ", ".join(UNIT_CHOICES).replace("%", "%%") + " (мм и м, МПа и кгс/см² "
                         "и т. п. пересчитываются друг в друга)")
    ap.add_argument("-s", "--section", action="append", metavar="РАЗДЕЛЫ",
                    help="искать только в этих разделах библиотеки (папках), через запятую: general,oil")
    ap.add_argument("-n", "--limit", type=int, help="сколько результатов (по умолчанию из config.ini)")
    ap.add_argument("--all-words", action="store_true",
                    help="только пункты, где есть все слова запроса (без пунктов с частью слов)")
    ap.add_argument("--no-synonyms", action="store_true",
                    help="без словаря поиска: не искать сокращения, равнозначные и связанные слова")
    ap.add_argument("--no-smart", action="store_true",
                    help="не разбирать фразу: искать все слова как написано (без «Понимать фразу»)")
    ap.add_argument("--answer", choices=[LIST, BEST], default=LIST,
                    help="list — все места по документам (по умолчанию), best — лучшие совпадения списком")
    ap.add_argument("--excel", action="store_true",
                    help="сохранить места в Excel: results/места_<предмет>_<дата>.xlsx "
                         "(с --answer best — только показанные)")
    ap.add_argument("--list", action="store_true", help="список документов в индексе")
    ap.add_argument("--report", metavar="ДОКУМЕНТ", help="HTML-отчёт по документу")
    ap.add_argument("--no-html", action="store_true", help="не создавать HTML-отчёт")
    ap.add_argument("--no-open", action="store_true", help="не открывать отчёт автоматически")
    ap.add_argument("--no-images", action="store_true", help="без картинок страниц (быстрее)")
    ap.add_argument("--config", help="другой файл настроек вместо config.ini")
    args, unknown = ap.parse_known_args(argv)
    bad = [u for u in unknown if u.startswith("--")]
    if bad:
        ap.error("неизвестные параметры: " + " ".join(bad))
    args.query = list(args.query) + unknown     # «-слово» (исключение) попадает сюда
    return args


def main(argv=None) -> int:
    setup_console()
    args = cli_args(argv)

    st = load_settings(args.config)
    con = connect_db(st)
    reg = read_registry(st)
    ids, chosen = pick_sections(con, st, args.section)
    args.section_names = ", ".join(s["name"] for s in chosen)
    keys = [s["key"] for s in chosen]
    if args.list:
        list_docs(con, reg, ids, st)
        return 0
    if args.report:
        path = doc_report(con, st, reg, args.report, with_images=not args.no_images)
        if path:
            print(f"Отчёт: {path}")
            if st.open_report and not args.no_open:
                open_file(path)
        return 0
    text = " ".join(args.query).strip()
    if text or args.regex or args.clause:
        do_search(con, st, text, args, reg, keys)
        return 0
    n_docs = con.execute("SELECT COUNT(*) FROM docs").fetchone()[0]
    print(f"Поиск по НТД — в индексе документов: {n_docs}.")
    if chosen:
        print(f"Ищу только в разделах: {args.section_names} (документов: {len(ids)}).")
    print(HELP_TEXT)
    while True:
        try:
            s = input("Запрос> ").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            break
        if not s:
            break
        if s in ("?", "help", "помощь"):
            print(HELP_TEXT)
            continue
        reg = read_registry(st)          # реестр могли поправить в Excel — перечитываем
        do_search(con, st, s, args, reg, keys)
        print()
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except NtdError as e:
        print(f"\n{e}")
        sys.exit(1)
