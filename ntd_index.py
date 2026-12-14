# -*- coding: utf-8 -*-
"""
ntd_index.py — индексация библиотеки НТД
========================================

Запуск (из папки со скриптами):
    python ntd_index.py              — только новые и изменённые файлы (обычный режим)
    python ntd_index.py --force      — пересоздать индекс полностью
    python ntd_index.py --only 2.02  — только файлы, в имени которых есть «2.02»
    python ntd_index.py --no-ocr     — без распознавания сканов (быстрее)
    python ntd_index.py --only 2.02 --ocr-all — распознать заново все страницы документа
                                       (если текстовый слой есть, но в поиске «кракозябры»)

Что делается с каждым документом:
  1. Берётся текстовый слой PDF постранично, с координатами строк
     (чтобы потом показать место на странице).
  2. Убираются колонтитулы и номера страниц (строки, повторяющиеся вверху/внизу).
  3. Текст делится на фрагменты по пунктам: «4.2.3 …», «12. …», «Статья 5», «Приложение А».
     Номер пункта определяется автоматически — это подсказка, а не гарантия.
  4. Таблицы — отдельными фрагментами и в Excel (папка tables).
  5. Картинки внутри текста (вставки-сканы, формулы) распознаются OCR. Если текста
     на картинке нет (формула, рисунок), в текст ставится метка «[КАРТИНКА …]» —
     значит, здесь надо смотреть оригинал.
  6. Страницы-сканы и страницы с «битым» текстовым слоем — OCR всей страницы.
  7. Всё складывается в базу ntd_index.sqlite (поиск с учётом окончаний слов).
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sqlite3
import sys
import time
import traceback
from collections import Counter
from dataclasses import dataclass
from pathlib import Path

from ntd_common import (NtdError, connect_db, delete_doc, find_designations, load_settings,
                        now_human, ocr_plan, rename_registry_rows, safe_filename, setup_console, stem_text,
                        update_registry)

try:
    import pymupdf
except ImportError:  # сообщим понятно при запуске
    pymupdf = None

# ---------------------------------------------------------------------------
# Параметры разбора (менять обычно не нужно)
# ---------------------------------------------------------------------------
MARGIN = 0.08            # верхние/нижние 8 % страницы — зона колонтитулов
MAX_CHUNK = 3000         # длинный пункт делится на части примерно такого размера (символов)
MIN_IMG_W, MIN_IMG_H = 40, 14   # картинки меньше (в пунктах, 1 пт = 0,35 мм) не распознаём
ROW_GAP = 40             # строки на одной высоте с зазором до 40 пт склеиваются в одну

_UP = "А-ЯЁA-ZӘҒҚҢӨҰҮҺІ«\"(\\["
CLAUSE_RES = [
    re.compile(rf"^(?P<num>\d{{1,2}}(?:\.\d{{1,3}}){{1,5}})\.?\s+(?=[{_UP}])"),      # 4.2 / 4.2.3 / 4.2.3.1
    re.compile(rf"^(?P<num>[А-ЯЁA-Z]\.\d{{1,3}}(?:\.\d{{1,3}}){{0,4}})\.?\s+(?=[{_UP}])"),  # А.1 / Б.2.3
    re.compile(rf"^(?P<num>\d{{1,3}})\.\s+(?=[{_UP}])"),                             # 12. Текст (правила, приказы)
    re.compile(r"^(?P<num>(?:Статья|Глава|Параграф|Раздел)\s+\d{1,3}(?:-\d{1,2})?)(?:\.|\s|$)"),
    re.compile(r"^(?P<num>\d{1,3}-(?:бап|тарау|параграф))(?:\.|\s|$)"),               # каз.: 5-бап
    re.compile(r"^(?P<num>(?:Приложение|ПРИЛОЖЕНИЕ)\s+[А-ЯЁA-Z\d]{1,3})(?:\s|$|\()"),
]
HEADING_RE = re.compile(r"^(?P<num>\d{1,2})\s+(?=[А-ЯЁA-ZӘҒҚҢӨҰҮҺІ])")   # «4 Общие положения» (жирным)
CAPTION_RE = re.compile(r"^(?P<cont>Продолжение\s+таблицы|Окончание\s+таблицы|Таблица)\s+"
                        r"(?P<num>[А-ЯЁA-Z]?\.?\d+(?:\.\d+)*)", re.I)
PAGE_NUM_RE = re.compile(r"^[-–—\s]*(?:(?:стр|страница|бет|page)\.?\s*)?\d{1,4}"
                         r"(?:\s*(?:из|of|/)\s*\d{1,4})?[-–—\s]*$|^[IVXLC]{1,7}$", re.I)
SUBITEM_RE = re.compile(r"^\s*(?:\d{1,2}\)|[а-яa-zәғқңөұүһі]\)|[-–—•·▪]\s)")


@dataclass
class ExtractOptions:
    ocr: bool = False
    langs: str = "rus+eng"
    tessdata: str | None = None
    dpi: int = 300
    ocr_bad: bool = True
    tables: bool = True
    ocr_all: bool = False       # распознавать все страницы заново (для PDF с плохим текстовым слоем)


class Line:
    __slots__ = ("text", "bbox", "bold", "kind")

    def __init__(self, text, bbox, bold=False, kind="text"):
        self.text, self.bbox, self.bold, self.kind = text, tuple(bbox), bold, kind


# ---------------------------------------------------------------------------
# Сборка фрагментов (пунктов)
# ---------------------------------------------------------------------------
def join_lines(lines) -> str:
    """Строки → абзац: переносы слов склеиваются, подпункты «1)», «а)», «–» — с новой строки."""
    out = ""
    for ln in lines:
        s = ln.strip()
        if not s:
            continue
        if not out:
            out = s
        elif out.endswith(("-", "­", "¬")) and s[:1].islower():
            out = out[:-1] + s                       # перенос слова: «противопо-» + «жарный»
        elif SUBITEM_RE.match(s) or s.startswith("[") or out.endswith("]"):
            out += "\n" + s
        else:
            out += " " + s
    return out.replace("­", "")


class ChunkBuilder:
    def __init__(self):
        self.chunks, self.cur = [], None

    def current_clause(self) -> str:
        return self.cur["clause"] if self.cur else ""

    def _new(self, clause, kind, page):
        self.cur = {"clause": clause or "", "kind": kind, "page": page, "page_end": page,
                    "lines": [], "spans": {}, "size": 0}
        self.chunks.append(self.cur)

    @staticmethod
    def _extend(ch, page, bbox):
        if not page:
            return
        sp = ch["spans"].get(page)
        b = [round(float(x), 1) for x in bbox]
        ch["spans"][page] = b if sp is None else [min(sp[0], b[0]), min(sp[1], b[1]),
                                                   max(sp[2], b[2]), max(sp[3], b[3])]
        ch["page_end"] = max(ch["page_end"], page)

    def add_line(self, text, page, bbox, kind="text", clause=None):
        if clause is not None:
            self._new(clause, kind, page)
        elif self.cur is None or self.cur["kind"] != kind or self.cur["size"] > MAX_CHUNK:
            self._new(self.current_clause(), kind, page)
        self.cur["lines"].append(text)
        self.cur["size"] += len(text) + 1
        self._extend(self.cur, page, bbox)

    def add_marker(self, text, page, bbox):
        if self.cur is None or self.cur["kind"] != "text":
            self._new(self.current_clause(), "text", page)
        self.cur["lines"].append(text)
        self._extend(self.cur, page, bbox)

    def add_separate(self, kind, clause, text, page, bbox):
        ch = {"clause": clause or "", "kind": kind, "page": page, "page_end": page,
              "lines": [text], "spans": {}, "size": len(text), "raw": True}
        self._extend(ch, page, bbox)
        self.chunks.append(ch)          # основной текст пункта продолжается в self.cur

    def result(self):
        out = []
        for ch in self.chunks:
            text = ch["lines"][0] if ch.get("raw") else join_lines(ch["lines"])
            if not text.strip():
                continue
            out.append({"seq": len(out) + 1, "clause": ch["clause"], "kind": ch["kind"],
                        "page": ch["page"], "page_end": ch["page_end"], "text": text,
                        "spans": json.dumps(ch["spans"]) if ch["spans"] else ""})
        return out


def detect_clause(text: str, bold: bool = False, kind: str = "text"):
    for rx in CLAUSE_RES:
        m = rx.match(text)
        if m:
            return m.group("num").replace("ПРИЛОЖЕНИЕ", "Приложение")
    m = HEADING_RE.match(text)
    if m:
        if bold and len(text) <= 120:
            return m.group("num")
        # у распознанного (OCR) текста нет признака «жирный»: короткая строка без цифр и знаков в конце
        if kind == "ocr" and len(text) <= 60 and not re.search(r"\d", text[m.end():]) \
                and not text.rstrip().endswith((",", ";", ":", "-")):
            return m.group("num")
    return None


# ---------------------------------------------------------------------------
# Проверки качества текста
# ---------------------------------------------------------------------------
_GOOD_CH = set("абвгдеёжзийклмнопрстуфхцчшщъыьэюяәғқңөұүһі"
               "abcdefghijklmnopqrstuvwxyz0123456789.,;:()-–—«»\"'%№/*+=<>[]°±≤≥×")


def text_layer_is_bad(text: str) -> bool:
    """«Битый» текстовый слой (кракозябры вместо букв) → лучше распознать страницу заново."""
    s = [ch.lower() for ch in text if not ch.isspace()]
    if len(s) < 80:
        return False
    good = sum(ch in _GOOD_CH for ch in s)
    weird = sum(("À" <= ch <= "ÿ") or ch == "�" or ("" <= ch <= "") for ch in s)
    return good / len(s) < 0.6 or weird / len(s) > 0.15


def ocr_text_is_meaningful(text: str) -> bool:
    words = re.findall(r"[^\W\d_]{3,}", text)
    letters = sum(ch.isalpha() for ch in text)
    nonspace = sum(not ch.isspace() for ch in text) or 1
    return len(words) >= 3 and letters / nonspace >= 0.6


def hf_key(text: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"\d+", "#", text.strip().lower()))


# ---------------------------------------------------------------------------
# PDF: извлечение
# ---------------------------------------------------------------------------
def _text_flags():
    return (pymupdf.TEXTFLAGS_DICT & ~pymupdf.TEXT_PRESERVE_IMAGES & ~pymupdf.TEXT_PRESERVE_LIGATURES)


def page_lines(page, flags) -> list:
    d = page.get_text("dict", flags=flags, sort=True)
    out = []
    for b in d.get("blocks", []):
        if b.get("type", 0) != 0:
            continue
        for ln in b.get("lines", []):
            dx, dy = ln.get("dir", (1, 0))
            if abs(dy) > 0.1:                     # вертикальный текст на полях — пропускаем
                continue
            spans = [s for s in ln.get("spans", []) if s.get("text")]
            text = "".join(s["text"] for s in spans)
            if not text.strip():
                continue
            vis = [s for s in spans if s["text"].strip()]
            bold = bool(vis) and all((s.get("flags", 0) & 16) or "bold" in s.get("font", "").lower()
                                     for s in vis)
            out.append(Line(text, ln["bbox"], bold))
    return out


def merge_rows(lines) -> list:
    """Склеивает куски одной строки (например, номер пункта и текст в разных блоках)."""
    if not lines:
        return []
    hs = sorted(max(1.0, l.bbox[3] - l.bbox[1]) for l in lines)
    tol = hs[len(hs) // 2] * 0.5
    ordered = sorted(lines, key=lambda l: ((l.bbox[1] + l.bbox[3]) / 2, l.bbox[0]))
    rows = []
    for ln in ordered:
        yc = (ln.bbox[1] + ln.bbox[3]) / 2
        if rows and abs(yc - rows[-1][0]) <= tol:
            rows[-1][1].append(ln)
        else:
            rows.append([yc, [ln]])
    out = []
    for _, row in rows:
        row.sort(key=lambda l: l.bbox[0])
        cur = row[0]
        for ln in row[1:]:
            gap = ln.bbox[0] - cur.bbox[2]
            if -3 <= gap <= ROW_GAP and ln.kind == cur.kind:
                cur = Line(cur.text.rstrip() + " " + ln.text.lstrip(),
                           (min(cur.bbox[0], ln.bbox[0]), min(cur.bbox[1], ln.bbox[1]),
                            max(cur.bbox[2], ln.bbox[2]), max(cur.bbox[3], ln.bbox[3])),
                           cur.bold and ln.bold, cur.kind)
            else:
                out.append(cur)
                cur = ln
        out.append(cur)
    return out


def find_running_lines(all_lines, heights) -> set:
    """Колонтитулы: строки у верхнего/нижнего края, повторяющиеся на многих страницах."""
    n = len(all_lines)
    if n < 3:
        return set()
    cnt = Counter()
    for lines, h in zip(all_lines, heights):
        seen = set()
        for ln in lines:
            yc = (ln.bbox[1] + ln.bbox[3]) / 2
            if yc < h * MARGIN or yc > h * (1 - MARGIN):
                seen.add(hf_key(ln.text))
        cnt.update(seen)
    thr = max(2, int(n * 0.3))
    return {k for k, c in cnt.items() if k and c >= thr}


def page_images(page):
    """Растровые картинки на странице (без логотипов в колонтитулах и мелочи)."""
    h = page.rect.height
    out, seen = [], set()
    for info in page.get_image_info():
        r = pymupdf.Rect(info["bbox"]) & page.rect
        if r.is_empty or r.width < MIN_IMG_W or r.height < MIN_IMG_H:
            continue
        if r.y1 < h * MARGIN or r.y0 > h * (1 - MARGIN):
            continue
        key = tuple(round(v) for v in r)
        if key in seen:
            continue
        seen.add(key)
        out.append(r)
    return out


def _inside(bbox, rect, tol=2.0) -> bool:
    xc, yc = (bbox[0] + bbox[2]) / 2, (bbox[1] + bbox[3]) / 2
    return rect[0] - tol <= xc <= rect[2] + tol and rect[1] - tol <= yc <= rect[3] + tol


def extract_tables(page) -> list:
    out = []
    try:
        finder = page.find_tables()
    except Exception:
        return out
    parea = page.rect.width * page.rect.height
    for t in getattr(finder, "tables", []):
        try:
            raw = t.extract()
        except Exception:
            continue
        raw = [[(c or "") for c in r] for r in raw]
        raw = [r for r in raw if any(c.strip() for c in r)]
        ncols = max((len(r) for r in raw), default=0)
        nonempty = sum(1 for r in raw for c in r if c.strip())
        if len(raw) < 2 or ncols < 2 or nonempty < 3:
            continue
        cells = [c for c in getattr(t, "cells", []) if c]
        if any((c[2] - c[0]) * (c[3] - c[1]) > 0.4 * parea for c in cells):
            continue                               # это рамка листа, а не таблица
        clean = [[join_lines(c.split("\n")) for c in r] for r in raw]
        out.append({"bbox": tuple(t.bbox), "rows": clean, "raw": raw})
    return out


def ocr_region(page, rect, opts: ExtractOptions) -> list:
    """OCR участка страницы. Строки возвращаются в координатах исходной страницы."""
    pix = page.get_pixmap(clip=rect, dpi=opts.dpi)
    data = pix.pdfocr_tobytes(language=opts.langs, tessdata=opts.tessdata)
    lines = []
    with pymupdf.open("pdf", data) as od:
        op = od[0]
        sx, sy = rect.width / op.rect.width, rect.height / op.rect.height
        for ln in page_lines(op, _text_flags()):
            x0, y0, x1, y1 = ln.bbox
            lines.append(Line(ln.text, (rect.x0 + x0 * sx, rect.y0 + y0 * sy,
                                        rect.x0 + x1 * sx, rect.y0 + y1 * sy), kind="ocr"))
    return lines


def _has_vector_text(page) -> bool:
    try:
        return len(page.get_drawings()) > 300      # текст, переведённый в кривые
    except Exception:
        return False


def _find_caption(t, lines) -> str:
    best = None
    for ln in lines:
        if ln.bbox[3] <= t["bbox"][1] + 3 and t["bbox"][1] - ln.bbox[3] < 80:
            m = CAPTION_RE.match(ln.text.strip())
            if m and (best is None or ln.bbox[3] > best[0]):
                cont = m.group("cont").lower()
                label = f"Таблица {m.group('num')}"
                if cont.startswith(("продолж", "оконч")):
                    label += " (продолжение)"
                best = (ln.bbox[3], label)
    return best[1] if best else ""


def _in_margin(ln, h) -> bool:
    yc = (ln.bbox[1] + ln.bbox[3]) / 2
    return yc < h * MARGIN or yc > h * (1 - MARGIN)


def extract_pdf(path: Path, opts: ExtractOptions, progress=None) -> dict:
    flags = _text_flags()
    warnings, tables_out, images_out, page_stats = [], [], [], []
    try:
        doc = pymupdf.open(str(path))
    except Exception as e:
        raise NtdError(f"не удалось открыть PDF — файл повреждён или это не PDF ({e})")
    with doc:
        if doc.needs_pass:
            raise NtdError("PDF защищён паролем на открытие — пропущен")
        n = len(doc)
        # Проход 1: текст каждой страницы; страницы-сканы и «битый» текст — OCR целиком
        pages, no_ocr_scans = [], []
        for pno, page in enumerate(doc, 1):
            if progress:
                progress(pno, n)
            W, H = page.rect.width, page.rect.height
            lines = page_lines(page, flags)
            imgs = page_images(page)
            body_text = "\n".join(l.text for l in lines if not _in_margin(l, H))
            chars = len(re.sub(r"\s", "", body_text))
            img_area = sum(r.width * r.height for r in imgs)
            full = ""
            if opts.ocr_all:
                full = "OCR по запросу"
            elif chars < 25 and (img_area >= 0.3 * W * H or (not imgs and _has_vector_text(page))):
                full = "скан"
            elif opts.ocr_bad and text_layer_is_bad(body_text):
                full = "битый текстовый слой"
            if full and not opts.ocr:
                no_ocr_scans.append(pno)
                full = ""
            if full:
                try:
                    lines, imgs = ocr_region(page, page.rect, opts), []
                except Exception as e:
                    warnings.append(f"стр. {pno}: ошибка OCR страницы: {e}")
                    full = ""
            pages.append({"lines": lines, "imgs": imgs, "ocr": full})
        # Колонтитулы ищем по всем страницам, включая распознанные
        hf = find_running_lines([p["lines"] for p in pages], [p.rect.height for p in doc])
        # для определения обозначения: колонтитулы и верх первой страницы
        header_text = "\n".join(ln.text for p in pages[:6] for ln in p["lines"]
                                if hf_key(ln.text) in hf)[:3000]
        first_text = header_text + "\n" + "\n".join(
            ln.text for ln in sorted(pages[0]["lines"], key=lambda l: l.bbox[1])[:12]) if pages else ""
        b = ChunkBuilder()
        # Проход 2: пункты, таблицы, картинки
        for pno, page in enumerate(doc, 1):
            W, H = page.rect.width, page.rect.height
            P = pages[pno - 1]
            body = [ln for ln in P["lines"] if not (_in_margin(ln, H) and (
                hf_key(ln.text) in hf or PAGE_NUM_RE.match(ln.text.strip())))]
            imgs = P["imgs"]
            st = {"page": pno, "chars": len(re.sub(r"\s", "", "".join(l.text for l in body))),
                  "ocr": P["ocr"], "images": 0, "images_no_text": 0, "tables": 0}
            if P["ocr"]:
                tables = []
                body = merge_rows(body)
            else:
                tables = extract_tables(page) if opts.tables else []
                if tables:
                    body = [l for l in body if not any(_inside(l.bbox, t["bbox"]) for t in tables)]
                imgs = [r for r in imgs if not any(_inside(tuple(r), t["bbox"]) for t in tables)]
                body = merge_rows(body)

            events = [(l.bbox[1], l.bbox[0], 0, l) for l in body]
            events += [(r.y0, r.x0, 1, r) for r in imgs]
            events += [(t["bbox"][1], t["bbox"][0], 2, t) for t in tables]
            events.sort(key=lambda e: (round(e[0], 1), e[1]))
            for _, _, typ, obj in events:
                if typ == 0:
                    text = obj.text.strip()
                    b.add_line(text, pno, obj.bbox, obj.kind, clause=detect_clause(text, obj.bold, obj.kind))
                elif typ == 1:
                    st["images"] += 1
                    status, txt = "not_ocr", ""
                    if opts.ocr:
                        try:
                            txt = join_lines(l.text for l in merge_rows(ocr_region(page, obj, opts)))
                            status = "ocr" if ocr_text_is_meaningful(txt) else "no_text"
                        except Exception as e:
                            warnings.append(f"стр. {pno}: ошибка OCR картинки: {e}")
                            status = "no_text"
                    if status == "ocr":
                        b.add_marker(f"[ВСТАВКА-КАРТИНКА С ТЕКСТОМ (стр. {pno}): текст распознан OCR "
                                     f"и вынесен в отдельный фрагмент — сверять с оригиналом]", pno, obj)
                        b.add_separate("ocr", b.current_clause(), txt, pno, obj)
                    else:
                        st["images_no_text"] += 1
                        why = "OCR выключен" if status == "not_ocr" else "текст не распознан"
                        b.add_marker(f"[КАРТИНКА (стр. {pno}): формула, рисунок или схема — {why}; "
                                     f"смотреть оригинал]", pno, obj)
                    images_out.append((pno, obj.x0, obj.y0, obj.x1, obj.y1, status))
                else:
                    st["tables"] += 1
                    label = _find_caption(obj, body)
                    clause = " / ".join(x for x in (b.current_clause(), label) if x)
                    head = f"{label or 'Таблица'} (стр. {pno})"
                    text = head + "\n" + "\n".join(" | ".join(r) for r in obj["rows"])
                    b.add_marker(f"[{label or 'ТАБЛИЦА'} (стр. {pno}) — вынесена в отдельный фрагмент "
                                 f"и в Excel]", pno, obj["bbox"])
                    b.add_separate("table", clause, text, pno, obj["bbox"])
                    tables_out.append({"page": pno, "label": label, "rows": obj["raw"]})
            page_stats.append(st)
        if no_ocr_scans:
            warnings.append("страницы-сканы без OCR (нет файлов языков или OCR выключен): "
                            + _ranges(no_ocr_scans))
    return {"pages": n, "chunks": b.result(), "page_stats": page_stats, "images": images_out,
            "tables": tables_out, "warnings": warnings, "first_text": first_text}


# ---------------------------------------------------------------------------
# DOCX и TXT
# ---------------------------------------------------------------------------
def extract_docx(path: Path, opts: ExtractOptions, progress=None) -> dict:
    import docx
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    d = docx.Document(str(path))
    b, tables_out, first, last_caption = ChunkBuilder(), [], [], ""
    try:
        first += [p.text for p in d.sections[0].header.paragraphs if p.text.strip()]
    except Exception:
        pass
    for item in d.iter_inner_content():
        if isinstance(item, Paragraph):
            text = item.text.strip()
            try:
                has_pic = bool(item._p.xpath(".//w:drawing | .//w:pict"))
            except Exception:
                has_pic = False
            if not text:
                if has_pic:
                    b.add_marker("[КАРТИНКА в DOCX: формула, рисунок или скан — смотреть оригинал]",
                                 0, (0, 0, 0, 0))
                continue
            if len(first) < 8:
                first.append(text)
            runs = [r for r in item.runs if r.text.strip()]
            bold = bool(runs) and all(r.bold for r in runs)
            try:
                bold = bold or item.style.name.lower().startswith(("heading", "заголовок"))
            except Exception:
                pass
            m = CAPTION_RE.match(text)
            if m:
                last_caption = f"Таблица {m.group('num')}"
            b.add_line(text, 0, (0, 0, 0, 0), "text", clause=detect_clause(text, bold))
        elif isinstance(item, Table):
            rows = []
            for r in item.rows:
                cells, prev = [], None
                for c in r.cells:
                    cells.append("" if c._tc is prev else c.text.strip())
                    prev = c._tc
                rows.append(cells)
            rows = [r for r in rows if any(c.strip() for c in r)]
            if len(rows) < 2 or max(len(r) for r in rows) < 2:
                continue
            label, last_caption = last_caption, ""
            clause = " / ".join(x for x in (b.current_clause(), label) if x)
            text = (label or "Таблица") + "\n" + "\n".join(
                " | ".join(c.replace("\n", " ") for c in r) for r in rows)
            b.add_marker(f"[{label or 'ТАБЛИЦА'} — вынесена в отдельный фрагмент и в Excel]", 0, (0, 0, 0, 0))
            b.add_separate("table", clause, text, 0, (0, 0, 0, 0))
            tables_out.append({"page": 0, "label": label, "rows": rows})
    return {"pages": 0, "chunks": b.result(), "page_stats": [], "images": [], "tables": tables_out,
            "warnings": ["DOCX: автонумерация Word не извлекается — номера пунктов могут отсутствовать"],
            "first_text": "\n".join(first)}


def extract_txt(path: Path, opts: ExtractOptions, progress=None) -> dict:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "cp1251"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        text = raw.decode("utf-8", errors="replace")
    b = ChunkBuilder()
    for line in text.splitlines():
        s = line.strip()
        if s:
            b.add_line(s, 0, (0, 0, 0, 0), "text", clause=detect_clause(s))
    return {"pages": 0, "chunks": b.result(), "page_stats": [], "images": [], "tables": [],
            "warnings": [], "first_text": "\n".join(text.splitlines()[:8])}


def extract_document(path: Path, opts: ExtractOptions, progress=None) -> dict:
    ext = path.suffix.lower()
    if ext == ".pdf":
        if pymupdf is None:
            raise NtdError("не установлена библиотека pymupdf (pip install -r requirements.txt)")
        res = extract_pdf(path, opts, progress)
    elif ext == ".docx":
        res = extract_docx(path, opts, progress)
    elif ext in (".txt", ".md"):
        res = extract_txt(path, opts, progress)
    else:
        raise NtdError(f"формат {ext} не поддерживается")
    res["title"] = guess_title(path, res.get("first_text", ""))
    return res


def guess_title(path: Path, first_text: str) -> str:
    """Обозначение документа: сначала из имени файла, затем из первых страниц."""
    kinds = ("НТД РК", "ГОСТ", "ГОСТ Р", "МСН/МСП", "СНиП", "СП (РФ?)", "ТР ТС/ЕАЭС")
    for source in (path.stem.replace("_", " "), first_text):
        for desig, kind, _flag, _a, _b in find_designations(source):
            if kind in kinds:
                return desig
    return path.stem


def _ranges(nums) -> str:
    """[1,2,3,7,9,10] → «1–3, 7, 9–10»."""
    nums, out, i = sorted(set(nums)), [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        out.append(str(nums[i]) if i == j else f"{nums[i]}–{nums[j]}")
        i = j + 1
    return ", ".join(out)


# ---------------------------------------------------------------------------
# Excel с таблицами
# ---------------------------------------------------------------------------
def save_tables_xlsx(tables, out_path: Path, src_name: str) -> None:
    import openpyxl
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    from openpyxl.styles import Alignment, Font

    def clean(v):
        return ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for i, t in enumerate(tables, 1):
        ws = wb.create_sheet(f"с{t['page']}_{i}" if t["page"] else f"т{i}")
        src = f"Источник: {src_name}" + (f", стр. {t['page']}" if t["page"] else "") + \
              (f", {t['label']}" if t["label"] else "")
        ws.append([clean(src)])
        ws.append(["Извлечено автоматически: объединённые ячейки и многострочные заголовки могут "
                   "быть разбиты — значения сверять с оригиналом."])
        ws["A1"].font = Font(bold=True)
        ws["A2"].font = Font(italic=True, color="C00000")
        ws.append([])
        for r in t["rows"]:
            ws.append([clean(c) for c in r])
        for row in ws.iter_rows(min_row=4):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        for col in ws.columns:
            letter = col[0].column_letter
            width = max((len(str(c.value or "")) for c in col[3:]), default=10)
            ws.column_dimensions[letter].width = max(8, min(60, width + 2))
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


# ---------------------------------------------------------------------------
# Индексация
# ---------------------------------------------------------------------------
def collect_files(st, only: str | None = None):
    files, seen = [], set()
    # Если одна папка библиотеки лежит внутри другой, файл учитывается один раз — от внешней папки
    # (иначе при каждом обновлении документ «перескакивал» бы из раздела в раздел).
    for root in sorted(st.library, key=lambda r: len(r.parts)):
        if not root.is_dir():
            continue
        for dirpath, _dirs, names in os.walk(root, onerror=lambda e: None):
            for nm in names:
                p = Path(dirpath) / nm
                if p.suffix.lower() not in st.extensions or nm.startswith(("~$", ".")):
                    continue
                if only and only.lower() not in nm.lower():
                    continue
                key = path_key(p)
                if key in seen:
                    continue
                seen.add(key)
                files.append((root, p))
    files.sort(key=lambda x: str(x[1]).lower())
    return files


def path_key(p) -> str:
    """Путь файла для сравнения: в Windows регистр букв в пути не важен."""
    return os.path.normcase(str(p))


def previous_docs(st) -> dict:
    """{path_key: (папка библиотеки, путь в библиотеке)} из существующего индекса (перед пересозданием)."""
    if not st.index_db.exists():
        return {}
    try:
        con = sqlite3.connect(st.index_db)
        try:
            return {path_key(p): (r, rel) for p, r, rel in con.execute("SELECT path, root, relpath FROM docs")}
        finally:
            con.close()
    except sqlite3.Error:
        return {}


def _pairs(pairs) -> str:
    text = "; ".join(f"«{old}» → «{new}»" for old, new in pairs[:5])
    return text + (f" и ещё {len(pairs) - 5}" if len(pairs) > 5 else "")


def move_registry_rows(st, moving: dict) -> tuple:
    """
    moving — {path_key: (прежняя папка библиотеки, прежний путь в библиотеке, новый путь в библиотеке)}.
    Переносит строки реестра. → (ключи документов, которые остаются на прежнем месте, текст для журнала).
    """
    if not moving:
        return set(), ""
    res = rename_registry_rows(st, {old: new for _, old, new in moving.values()})
    if res["error"]:
        stay = {key for key, (_, old, new) in moving.items() if old.lower() != new.lower()}
        return stay, (f"Папки библиотеки изменились, но документы пока остаются в прежних разделах ({len(stay)}): "
                      f"{res['error']}. Закройте реестр (или снимите с него «только чтение») и обновите индекс "
                      "ещё раз — статусы перенесутся вместе с документами.") if stay else ""
    held = {old.lower() for old, _new, _why in res["conflicts"]}
    stay = {key for key, (_, old, _new) in moving.items() if old.lower() in held}
    n = len(moving) - len(stay)
    lines = []
    if n:
        lines.append(f"Папки библиотеки изменились — документы перенесены в новые разделы: {n}"
                     + (f"; строки реестра перенесены вместе с ними: {res['moved']}" if res["moved"] else ""))
    why = {w: [(o, nw) for o, nw, x in res["conflicts"] if x == w] for w in ("строка", "два", "очередь")}
    if why["строка"]:
        lines.append(f"Реестр: на новом пути уже есть другая строка со статусом или примечанием — документы "
                     f"остаются в прежних разделах ({len(why['строка'])}), пока в реестре не останется одна строка "
                     f"из двух (лишнюю удалите): {_pairs(why['строка'])}.")
    if why["два"]:
        lines.append(f"Реестр: на один и тот же путь переходят два документа из разных папок библиотеки — они "
                     f"остаются в прежних разделах ({len(why['два'])}); переименуйте файл или папку у одного из них: "
                     f"{_pairs(why['два'])}.")
    if why["очередь"]:
        lines.append(f"Ждут своей очереди ({len(why['очередь'])}): новый путь пока занят документом, который сам "
                     f"остаётся на месте, — эти документы перенесутся сами вслед за ним, удалять ничего не нужно: "
                     f"{_pairs(why['очередь'])}.")
    return stay, "\n".join(lines)


def hold_back(stay: set, moving: dict, fresh: dict) -> tuple:
    """
    Документ, который остаётся в прежней папке библиотеки, сохраняет прежний путь в библиотеке. Этот путь не
    должен достаться другому документу (иначе у двух документов будет одна строка реестра и один статус):
    переезжающий туда документ тоже остаётся на месте, новый — пока не добавляется в индекс.
    moving — {ключ: (прежняя папка, прежний путь, новый путь)}, fresh — {ключ: путь} новых документов.
    → (все остающиеся, сколько из них добавилось здесь, ключи отложенных новых документов).
    """
    stay, extra = set(stay), 0
    while stay:
        taken = {moving[k][1].lower() for k in stay}
        more = {k for k, (_, old, new) in moving.items()
                if k not in stay and old.lower() != new.lower() and new.lower() in taken}
        if not more:
            break
        stay |= more
        extra += len(more)
    taken = {moving[k][1].lower() for k in stay}
    return stay, extra, {k for k, rel in fresh.items() if rel.lower() in taken}


def hold_back_note(extra: int, wait: list) -> str:
    lines = []
    if extra:
        lines.append(f"Ещё документы остаются в прежних разделах ({extra}): их новый путь в библиотеке пока занят "
                     "документом, который сам остаётся на месте, — перенесутся вслед за ним.")
    if wait:
        lines.append(f"Новые документы пока не добавлены в индекс ({len(wait)}): путь в библиотеке у них такой же, "
                     "как у документа, который ещё остаётся в прежнем разделе, — добавятся, когда он переедет: "
                     + "; ".join(f"«{rel}»" for rel in sorted(wait)[:5])
                     + (f" и ещё {len(wait) - 5}" if len(wait) > 5 else "") + ".")
    return "\n".join(lines)


def write_doc(con, root: Path, path: Path, res: dict, size: int, mtime: int) -> int:
    old = con.execute("SELECT id FROM docs WHERE path=?", (str(path),)).fetchone()
    if old:
        delete_doc(con, old["id"])
    ocr_pages = sum(1 for p in res["page_stats"] if p["ocr"])
    no_text = sum(1 for im in res["images"] if im[5] != "ocr")
    cur = con.execute(
        "INSERT INTO docs(path, root, relpath, name, title, ext, size, mtime, pages, chunks, tables, "
        "ocr_pages, images_no_text, indexed_at, warnings) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
        (str(path), str(root), str(path.relative_to(root)), path.name, res["title"], path.suffix.lower(),
         size, mtime, res["pages"], len(res["chunks"]), len(res["tables"]), ocr_pages, no_text,
         now_human(), "\n".join(res["warnings"])))
    doc_id = cur.lastrowid
    for ch in res["chunks"]:
        c = con.execute("INSERT INTO chunks(doc_id, seq, page, page_end, clause, kind, text, spans) "
                        "VALUES(?,?,?,?,?,?,?,?)",
                        (doc_id, ch["seq"], ch["page"], ch["page_end"], ch["clause"], ch["kind"],
                         ch["text"], ch["spans"]))
        con.execute("INSERT INTO chunks_fts(rowid, stems) VALUES(?, ?)", (c.lastrowid, stem_text(ch["text"])))
    con.executemany("INSERT OR REPLACE INTO pages(doc_id, page, chars, ocr, images, images_no_text, tables) "
                    "VALUES(?,?,?,?,?,?,?)",
                    [(doc_id, p["page"], p["chars"], p["ocr"], p["images"], p["images_no_text"], p["tables"])
                     for p in res["page_stats"]])
    con.executemany("INSERT INTO images(doc_id, page, x0, y0, x1, y1, status) VALUES(?,?,?,?,?,?,?)",
                    [(doc_id, *im) for im in res["images"]])
    return doc_id


def tables_xlsx_path(st, root: Path, path: Path) -> Path:
    rel = path.relative_to(root).with_suffix("")
    name = " - ".join(rel.parts)
    return st.tables_dir / (safe_filename(name, 120) + ".xlsx")


def main(argv=None) -> int:
    setup_console()
    ap = argparse.ArgumentParser(description="Индексация библиотеки НТД (PDF, DOCX, TXT).")
    ap.add_argument("--force", action="store_true",
                    help="пересоздать индекс полностью (вместе с --only — переиндексировать только эти файлы)")
    ap.add_argument("--only", help="индексировать только файлы, в имени которых есть этот текст")
    ap.add_argument("--no-ocr", action="store_true", help="не распознавать сканы и картинки")
    ap.add_argument("--no-tables", action="store_true", help="не искать таблицы (быстрее)")
    ap.add_argument("--ocr-all", action="store_true",
                    help="распознать все страницы заново (вместе с --only — для одного документа)")
    ap.add_argument("--config", help="другой файл настроек вместо config.ini")
    args = ap.parse_args(argv)

    st = load_settings(args.config)
    if pymupdf is None:
        raise NtdError("Не установлена библиотека PyMuPDF. В терминале VS Code выполните:\n"
                       "    python -m pip install -r requirements.txt")
    if not st.library:
        raise NtdError(f"В {st.config_path.name} не указана папка с нормативами (строка library = ...).")
    bad = [str(p) for p in st.library if not p.is_dir()]
    if bad:
        raise NtdError("Папка с нормативами не найдена: " + "; ".join(bad) +
                       "\nУберите её в окне программы («Настройки» → «Папки библиотеки» → «Убрать») "
                       f"или исправьте путь в {st.config_path.name} (строка library = ...).")

    ocr_on, langs, tessdata, ocr_note = ocr_plan(st)
    if args.no_ocr:
        ocr_on, ocr_note = False, "OCR выключен ключом --no-ocr"
    if args.ocr_all and not ocr_on:
        raise NtdError("--ocr-all невозможен: OCR недоступен (" + ocr_note + ")")
    opts = ExtractOptions(ocr=ocr_on, langs=langs or "eng", tessdata=tessdata, dpi=st.ocr_dpi,
                          ocr_bad=st.ocr_bad_text_layer, tables=st.tables_enabled and not args.no_tables,
                          ocr_all=args.ocr_all)

    # --force без --only пересоздаёт индекс целиком; с --only — переиндексирует только выбранные файлы
    rebuild = args.force and not args.only
    files = collect_files(st, args.only)
    # Документ, у которого изменилась папка библиотеки (а с ней — путь в библиотеке и раздел), переносится
    # вместе со своей строкой реестра Excel: статус, вписанный человеком, привязан к этому пути.
    stay_old, wait, move_note = {}, set(), ""
    if rebuild:
        # Перед пересозданием: старый индекс ещё есть — переносим строки реестра заранее. Что перенести нельзя,
        # пишется под прежней папкой библиотеки (путь в библиотеке не меняется) — перенесём в следующий раз.
        prev = previous_docs(st)
        moving, fresh = {}, {}
        for root, p in files:
            key, rel = path_key(p), str(p.relative_to(root))
            old = prev.get(key)
            if old is None:
                fresh[key] = rel
            elif old[1].lower() != rel.lower():
                moving[key] = (old[0], old[1], rel)
        stay, move_note = move_registry_rows(st, moving)
        stay, extra, wait = hold_back(stay, moving, fresh)
        move_note = "\n".join(x for x in (move_note, hold_back_note(extra, [fresh[k] for k in wait])) if x)
        stay_old = {key: (Path(moving[key][0]), moving[key][1]) for key in stay}
    con = connect_db(st, create=True, rebuild=rebuild)
    known = {path_key(r["path"]): r for r in con.execute("SELECT id, path, root, relpath, size, mtime FROM docs")}
    failed = {path_key(r["path"]): r for r in con.execute("SELECT path, size, mtime, error FROM failed")}
    todo, skipped_failed, moving, fresh = [], [], {}, {}
    for root, p in files:
        try:
            s = p.stat()
        except OSError:
            continue
        key = path_key(p)
        k, f = known.get(key), failed.get(key)
        rel = str(p.relative_to(root))
        if key in wait:
            continue                                        # новый документ подождёт (см. hold_back)
        if f and f["size"] == s.st_size and f["mtime"] == int(s.st_mtime) and not (args.force or args.only):
            skipped_failed.append(f"{p}: {f['error']}")     # файл с ошибкой не менялся — не мучаем его снова
        elif (args.force or args.ocr_all or k is None or k["size"] != s.st_size
              or k["mtime"] != int(s.st_mtime)):
            todo.append((stay_old[key][0] if key in stay_old else root, p, s.st_size, int(s.st_mtime)))
        if k is None:
            fresh[key] = rel
        elif (k["path"], k["root"], k["relpath"]) != (str(p), str(root), rel):
            # Список папок библиотеки изменился (или путь записан в другом регистре): документ теперь в другой
            # папке и, возможно, в другом разделе. Неизменённый файл не перечитываем — только запоминаем это.
            moving[key] = (k["root"], k["relpath"], rel, k["id"], str(p), str(root))
    if moving:
        stay, move_note = move_registry_rows(st, {key: m[:3] for key, m in moving.items()})
        stay, extra, wait = hold_back(stay, {key: m[:3] for key, m in moving.items()}, fresh)
        move_note = "\n".join(x for x in (move_note, hold_back_note(extra, [fresh[k] for k in wait])) if x)
        for key, (old_root, _old_rel, rel, doc_id, path_s, root_s) in moving.items():
            if key in stay:      # остаётся в прежней папке библиотеки; обновляется только написание пути
                con.execute("UPDATE docs SET path=? WHERE id=?", (path_s, doc_id))
            else:                # переносим сразу, до перечитывания: сбой при чтении не разлучит его с реестром
                con.execute("UPDATE docs SET path=?, root=?, relpath=? WHERE id=?", (path_s, root_s, rel, doc_id))
        todo = [(Path(moving[path_key(p)][0]) if path_key(p) in stay else root, p, size, mtime)
                for root, p, size, mtime in todo if path_key(p) not in wait]
    file_of = {path_key(p): p for _r, p in files} if stay_old else {}
    for key, (old_root, old_rel) in stay_old.items():
        # Пересоздание: документ, оставленный в прежнем разделе, сразу записывается в индекс под прежним путём
        # (пока без текста). Если пересоздание прервут или файл не прочитается, в следующий раз программа
        # увидит прежний путь и перенесёт документ вместе с его строкой реестра.
        p = file_of[key]
        con.execute("INSERT INTO docs(path, root, relpath, name, title, ext, size, mtime, pages, chunks, tables, "
                    "ocr_pages, images_no_text, indexed_at, warnings) VALUES(?,?,?,?,?,?,-1,-1,0,0,0,0,0,?,?)",
                    (str(p), str(old_root), old_rel, p.name, "", p.suffix.lower(), now_human(),
                     "Документ ещё не прочитан — обновите индекс (если не поможет, см. журнал индексации)."))
    con.commit()
    removed = []
    if not args.only:
        present = {path_key(p) for _, p in files}
        removed = [k for k in known if k not in present]
        for k in removed:
            delete_doc(con, known[k]["id"])
        con.commit()

    print(f"Библиотека: {'; '.join(str(p) for p in st.library)}")
    print(f"Файлов: {len(files)} | к индексации: {len(todo)} | удалено из индекса: {len(removed)}")
    if move_note:
        print(move_note)
    if skipped_failed:
        print(f"Пропущено файлов, которые не открылись в прошлый раз и с тех пор не менялись: "
              f"{len(skipped_failed)} (список — в index_log.txt; повторить: ключ --force)")
    print(ocr_note)
    print("Таблицы: " + ("ищутся" if opts.tables else "не ищутся"))
    log = [f"Индексация {now_human()}", ocr_note, ""]
    t_all, errors, done = time.time(), [], 0

    for i, (root, path, size, mtime) in enumerate(todo, 1):
        t0 = time.time()
        label = f"[{i}/{len(todo)}] {path.relative_to(root)}"
        print(label, flush=True)

        def progress(pno, n):
            if n >= 30 and (pno % 10 == 0 or pno == n):
                print(f"\r    страница {pno}/{n}", end="", flush=True)
        try:
            res = extract_document(path, opts, progress)
            write_doc(con, root, path, res, size, mtime)
            old_failed = failed.get(path_key(path))
            for fp in {str(path), old_failed["path"] if old_failed else str(path)}:
                con.execute("DELETE FROM failed WHERE path=?", (fp,))
            con.commit()
            xlsx = tables_xlsx_path(st, root, path)
            if res["tables"]:
                try:
                    save_tables_xlsx(res["tables"], xlsx, path.name)
                except PermissionError:
                    res["warnings"].append(f"Excel с таблицами не сохранён (открыт?): {xlsx.name}")
            elif xlsx.exists():
                xlsx.unlink(missing_ok=True)
            done += 1
            ocr_pages = [p["page"] for p in res["page_stats"] if p["ocr"]]
            no_text = sum(1 for im in res["images"] if im[5] != "ocr")
            parts = [f"{res['pages']} стр." if res["pages"] else "без страниц",
                     f"фрагментов {len(res['chunks'])}", f"таблиц {len(res['tables'])}"]
            if ocr_pages:
                parts.append(f"OCR стр.: {_ranges(ocr_pages)}")
            if no_text:
                parts.append(f"картинок без текста {no_text}")
            if res["pages"] >= 30:
                print("\r" + " " * 40 + "\r", end="")      # стереть строку «страница N/M»
            print("    " + ", ".join(parts) + f" — {time.time() - t0:.1f} с")
            for w in res["warnings"]:
                print(f"    ! {w}")
            log.append(f"{path}\n    обозначение: {res['title']}\n    " + ", ".join(parts))
            log += [f"    ! {w}" for w in res["warnings"]]
        except KeyboardInterrupt:
            con.rollback()
            print("\nОстановлено. Уже обработанные документы сохранены — при следующем запуске "
                  "индексация продолжится с места остановки.")
            break
        except Exception as e:
            con.rollback()
            errors.append(f"{path}: {e}")
            if isinstance(e, NtdError):
                print(f"    ! {e}")
            else:
                print(f"    ОШИБКА: {e}")
                log.append(f"{path}\n    ОШИБКА:\n{traceback.format_exc()}")
            con.execute("INSERT OR REPLACE INTO failed(path, size, mtime, error, at) VALUES(?,?,?,?,?)",
                        (str(path), size, mtime, str(e), now_human()))
            con.commit()

    if done:
        con.execute("INSERT INTO chunks_fts(chunks_fts) VALUES('optimize')")
        con.commit()
    docs = [dict(r) for r in con.execute("SELECT relpath, title FROM docs ORDER BY relpath")]
    total = con.execute("SELECT COUNT(*) FROM chunks").fetchone()[0]
    con.close()
    reg_msg = update_registry(st, docs)

    print()
    print(f"Готово за {time.time() - t_all:.0f} с. Обработано: {done}, ошибок: {len(errors)}.")
    print(f"В индексе документов: {len(docs)}, фрагментов: {total}.")
    print(f"Таблицы в Excel: {st.tables_dir}")
    print(reg_msg[0].upper() + reg_msg[1:])
    if errors:
        print("Ошибки:")
        for e in errors:
            print("  - " + e)
    log += ["", f"Обработано: {done}, ошибок: {len(errors)}"] + [f"ОШИБКА: {e}" for e in errors]
    if skipped_failed:
        log += ["", "Пропущены (не открылись раньше и не менялись):"] + [f"  {x}" for x in skipped_failed]
    log_path = st.index_db.parent / "index_log.txt"        # рядом с индексом (по умолчанию — папка программы)
    log_path.write_text("\n".join(log), encoding="utf-8")
    print(f"Подробный журнал: {log_path}")
    return 0 if not errors else 2


if __name__ == "__main__":
    try:
        sys.exit(main())
    except NtdError as e:
        print(f"\n{e}")
        sys.exit(1)
