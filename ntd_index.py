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

Excel (.xlsx, .xlsm, .xls) читает ntd_formats.py: строка листа — фрагмент (спецификация 12). Файлы похожих
форматов, которые программа не читает (.rtf, .odt, .ods, .xlsb), и файлы, которые не открылись, видны
во вкладке «Документы» в списке «Не прочитаны».
"""
from __future__ import annotations

import argparse
import contextlib
import json
import os
import re
import shutil
import sqlite3
import sys
import time
import traceback
from collections import Counter
from dataclasses import dataclass
from pathlib import Path

from ntd_common import (LAYER_TABLE_NOTE, OCR_TABLE_NOTE, NtdError, connect_db, delete_doc, find_designations,
                        load_settings, new_index_path, pdf_file,
                        now_human, ocr_plan, safe_filename, setup_console, stem_text, SWAP_WAIT, swap_mark_path,
                        text_lang, vocab_words)
from ntd_formats import (COPIES_DIR, DJVU_EXTS, DOC_EXTS, EXCEL_EXTS, SIMILAR, UNREAD_FORMAT, UNREAD_PAGES, UNREAD_PROGRAM,
                         NeedProgram, close_word, copies_dir, extract_djvu, extract_doc, extract_excel,
                         similar_reason)
from ntd_cache import open_cache, text_only_pdf, with_image
from ntd_measures import find_measures
from ntd_places import assign_places
from ntd_query import ensure_dictionary, find_definitions, update_proposals
from ntd_registry import path_key, update_fingerprints, update_registry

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
    re.compile(rf"^(?P<num>\d{{1,4}})\.\s+(?=[{_UP}])"),                             # 12. / 1260. Текст (правила, ПУЭ)
    re.compile(r"^(?P<num>(?:Статья|Глава|Параграф|Раздел)\s+\d{1,3}(?:-\d{1,2})?)(?:\.|\s|$)"),
    re.compile(r"^(?P<num>\d{1,3}-(?:бап|тарау|параграф|бөлім))(?:\.|\s|$)"),         # каз.: 5-бап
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
    djvulibre: str = ""         # папка DjVuLibre из настройки [formats] djvulibre (пусто — искать самой)
    copies: str = ""            # папка копий для чтения: DjVu → PDF, DOC → DOCX (спецификация 12)
    word_timeout: int = 120     # с: сколько ждать Word на один файл .doc (спецификация 12)
    page_is_scan: bool = False  # PDF-копия DjVu: каждая страница — картинка во всю страницу (спецификация 12)
    scan_layer: str = "keep"    # скан с текстовым слоем: keep — брать слой, reocr — распознать заново (03.2)
    strip_rules: bool = True    # страница-скан: убрать рамки таблиц перед OCR (03.3; сравнение OCR 03.4 — ADR 0016)
    no_ocr_why: str = ""        # почему скан не распознан без OCR и что делать — для «Не прочитаны» (03.5)
    ocr_cache: object = None    # кэш распознанного ntd_cache.OcrCache (03.6, ADR 0017); None — без кэша

    def __post_init__(self):
        self.no_ocr_why = self.no_ocr_why or NO_OCR_WHY


# Нераспознанные страницы-сканы — в «Не прочитаны» с причиной и советом (спецификация 03, 03.5)
LANGS_HINT = ("файлы языков идут с программой в папке tessdata; скачать заново: .venv\\Scripts\\python ntd_check.py "
              "--download-tessdata fast (README, «Установка», шаг 4)")
NO_OCR_WHY = ("скан не распознан: OCR выключен или нет файлов языков — включите OCR в config.ini ([ocr] enabled = yes); "
              + LANGS_HINT + "; затем «Пересоздать индекс»")
OCR_OFF_WHY = "OCR выключен — включите его в config.ini ([ocr] enabled = yes), затем «Пересоздать индекс»"
OCR_KEY_WHY = "OCR выключен ключом --no-ocr — «Пересоздать индекс» (или ключ --force без --no-ocr)"
NO_LANGS_WHY = "скан не распознан: нет файлов языков Tesseract — " + LANGS_HINT + "; затем «Пересоздать индекс»"
OCR_MIN_CHARS = 10          # меньше букв и цифр распознано на странице-скане — «текст не распознан» (03.5)
PAGE_NO_TEXT = "текст не распознан (возможно, пустой лист, рисунок или чертёж) — смотреть оригинал"
PAGE_OCR_ERROR = "ошибка распознавания — смотреть оригинал; повторить: «Пересоздать индекс»"
TURNED_NOTE = "страница напечатана вдоль листа — распознана с поворотом (авто, сверить с оригиналом)"
PASS2_STAGE = "картинки и таблицы, страница"     # второй проход по страницам — для строки хода индексации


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

    def add_marker(self, text, page, bbox, kind="text"):
        """Пометка программы в тексте пункта. kind — вид текста страницы: на скане пометка идёт в распознанный
        текст, а не отдельным фрагментом «текст PDF»."""
        if self.cur is None or self.cur["kind"] != kind:
            self._new(self.current_clause(), kind, page)
        self.cur["lines"].append(text)
        self._extend(self.cur, page, bbox)

    def add_separate(self, kind, clause, text, page, bbox, note=""):
        ch = {"clause": clause or "", "kind": kind, "page": page, "page_end": page,
              "lines": [text], "spans": {}, "size": len(text), "raw": True, "note": note}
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
                        "spans": json.dumps(ch["spans"]) if ch["spans"] else "", "note": ch.get("note", "")})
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
        # у распознанного (OCR) текста и слоя скана нет признака «жирный»: короткая строка без цифр и знаков в конце
        if kind in ("ocr", "layer") and len(text) <= 60 and not re.search(r"\d", text[m.end():]) \
                and not text.rstrip().endswith((",", ";", ":", "-")):
            return m.group("num")
    return None


# ---------------------------------------------------------------------------
# Проверки качества текста
# ---------------------------------------------------------------------------
_GOOD_CH = set("абвгдеёжзийклмнопрстуфхцчшщъыьэюяәғқңөұүһі"
               "abcdefghijklmnopqrstuvwxyz0123456789.,;:()-–—«»\"'%№/*+=<>[]°±≤≥×")


_PRIVATE_USE_WORD_RE = re.compile("[\ue000-\uf8ff]{3,}")


def text_layer_is_bad(text: str) -> bool:
    """«Битый» текстовый слой (кракозябры вместо букв) → лучше распознать страницу заново.

    Не признак «битого» слоя (проба на библиотеке, спецификация 03): линейки «____» бланков — не учитываются
    вовсе; знаки формул шрифтом Symbol (скобки, «×», «≤» в области частного использования Юникода) — они
    стоят по одному, а буквы «битого» шрифта в этой области идут словами."""
    s = [ch.lower() for ch in text if not ch.isspace() and ch != "_"]
    if len(s) < 80:
        return False
    good = sum(ch in _GOOD_CH for ch in s)
    weird = sum(("\u00c0" <= ch <= "\u00ff") or ch == "\ufffd" for ch in s)
    weird += sum(len(w) for w in _PRIVATE_USE_WORD_RE.findall(text))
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
            # невидимый текст (режим вывода 3: alpha 0) — так пишут текстовый слой программы сканирования
            hidden = bool(vis) and all(s.get("alpha", 255) == 0 for s in vis)
            out.append(Line(text, ln["bbox"], bold, "layer" if hidden else "text"))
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


def mark_text_under_page_image(page, lines, imgs) -> None:
    """Текст, закрытый картинкой во весь лист, — тоже текстовый слой скана (спецификация 03, 03.2).

    Программы сканирования пишут распознанный текст под картинку страницы либо невидимым (режим вывода 3),
    либо обычным шрифтом, а картинку кладут поверх — текста не видно (проверка 0.5.0 на ПК: так 33 PDF из 118
    в библиотеке). Полупрозрачная картинка во весь лист поверх видимого текста (редко) тоже сделает его «слоем»:
    текст остаётся в поиске, меняется только пометка «сверить с оригиналом». Без этого страница читалась по тексту, а картинка-скан распознавалась ещё раз «вставкой»:
    в индексе дубли, индексация в разы дольше. Порядок рисования — из журнала страницы (get_bboxlog): строка
    закрыта, если её текст нарисован раньше последней картинки во весь лист и не нарисован заново поверх."""
    W, H = page.rect.width, page.rect.height
    if not lines or not any(r.width * r.height >= 0.9 * W * H for r in imgs):
        return
    try:
        log = page.get_bboxlog()
    except Exception:
        return
    area = abs(page.rect)
    last = max((i for i, (k, r) in enumerate(log)
                if k == "fill-image" and abs(pymupdf.Rect(r) & page.rect) >= 0.9 * area), default=-1)
    if last < 0:
        return
    under = [pymupdf.Rect(r) + (-1, -1, 1, 1) for k, r in log[:last] if "text" in k]
    over = [pymupdf.Rect(r) + (-1, -1, 1, 1) for k, r in log[last + 1:] if "text" in k]
    for ln in lines:
        if ln.kind != "text":
            continue
        c = pymupdf.Point((ln.bbox[0] + ln.bbox[2]) / 2, (ln.bbox[1] + ln.bbox[3]) / 2)
        if any(c in r for r in under) and not any(c in r for r in over):
            ln.kind = "layer"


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




def tables_from_layout(page) -> list:
    """Таблицы страницы-скана, которые find_tables не собрал: рамка таблицы — из анализа страницы PyMuPDF
    (layout), строки — строки текста в ней, столбцы — по вертикальным просветам между словами, общим для строк.
    Формат — как у extract_tables. Сбой на одной рамке не мешает остальным и тексту страницы."""
    try:
        if page.layout_information is None:
            page.get_layout()
        boxes = [pymupdf.Rect(b[:4]) for b in (page.layout_information or []) if b[-1] == "table"]
        words = [w for w in page.get_text("words") if w[4].strip()] if boxes else []
    except Exception:
        return []
    out = []
    for box in boxes:
        try:
            t = _table_from_words(_table_words(words, box))
        except Exception:
            t = None
        if t:
            out.append(t)
    return out


def _table_words(words, box) -> list:
    """Слова строк, которые целиком внутри рамки таблицы. Строка, выходящая за рамку, — текст пункта: её слова
    в таблицу не берутся, иначе часть строки пропала бы из текста (строки внутри таблицы из текста убираются)."""
    def inside(w):
        xc, yc = (w[0] + w[2]) / 2, (w[1] + w[3]) / 2
        return box.x0 <= xc <= box.x1 and box.y0 <= yc <= box.y1
    crossing = {(w[5], w[6]) for w in words if not inside(w)}
    return [w for w in words if inside(w) and (w[5], w[6]) not in crossing]


def _table_from_words(words) -> dict | None:
    """Таблица из слов одной рамки: строки — по высоте слов, столбцы — по просветам, общим почти для всех строк.
    None — если это не таблица: меньше 2 строк, меньше 2 столбцов (после склейки) или почти пустая."""
    if len(words) < 4:
        return None
    hs = sorted(w[3] - w[1] for w in words)
    hmed = max(1.0, hs[len(hs) // 2])
    rows = []
    for w in sorted(words, key=lambda w: ((w[1] + w[3]) / 2, w[0])):
        yc = (w[1] + w[3]) / 2
        if rows and abs(yc - rows[-1]["yc"]) <= hmed * 0.5:
            rows[-1]["w"].append(w)
        else:
            rows.append({"yc": yc, "w": [w]})
    if len(rows) < 2:
        return None
    x0 = int(min(w[0] for w in words))
    cov = [0] * (int(max(w[2] for w in words)) - x0 + 2)     # сколько строк занимают каждую точку по горизонтали
    for r in rows:
        seen = set()
        for w in r["w"]:
            seen.update(range(max(0, int(w[0]) - x0), min(len(cov), int(w[2]) - x0 + 1)))
        for x in seen:
            cov[x] += 1
    thr, cuts, start = len(rows) // 10, [], None
    for i, c in enumerate(cov + [len(rows)]):
        if c <= thr:
            start = i if start is None else start
        else:
            if start is not None and start > 2 and i - start >= 8:
                cuts.append(x0 + (start + i) / 2)
            start = None
    if not cuts:
        return None
    raw = []
    for r in rows:
        cells = [""] * (len(cuts) + 1)
        for w in sorted(r["w"], key=lambda w: w[0]):
            k = sum(1 for c in cuts if (w[0] + w[2]) / 2 > c)
            cells[k] = (cells[k] + " " + w[4]).strip()
        raw.append(cells)
    for k in range(len(cuts), 0, -1):           # столбец, где текст почти только в шапке, — часть соседнего
        if sum(1 for r in raw if r[k]) <= max(1, len(raw) // 10):
            for r in raw:
                r[k - 1] = (r[k - 1] + " " + r.pop(k)).strip()
    filled = [k for k in range(len(raw[0])) if any(r[k] for r in raw)]
    if len(filled) < 2 or sum(1 for r in raw for c in r if c) < 3:
        return None
    bbox = (min(w[0] for w in words), min(w[1] for w in words), max(w[2] for w in words), max(w[3] for w in words))
    return {"bbox": bbox, "rows": raw, "raw": raw}


def _without_rules(pix):
    """Картинка страницы без длинных линеек (рамок таблиц) — для OCR: с рамками Tesseract не читает строки
    таблицы скана (проба 16.12.2026, спецификация 03, 03.3). Линейка — тёмная серия по горизонтали не короче 6 %
    ширины страницы или по вертикали не короче 3 % высоты (и не короче 20 точек); убирается вместе с краями
    в 1 точку. Тёмная заливка (плашка, чёрное поле скана) убирается так же. Строки, где тёмных точек меньше
    длины линейки, не разбираются (так 0,04–0,09 с на лист A4 при 200 dpi)."""
    import numpy as np
    if pix.alpha:
        pix = pymupdf.Pixmap(pix, 0)                              # без прозрачности: в байтах только цвет
    g = pymupdf.Pixmap(pymupdf.csGRAY, pix) if pix.n != 1 else pix
    a = np.frombuffer(g.samples, dtype=np.uint8).reshape(g.height, g.stride)[:, :g.width].copy()
    dark = a < 160
    mask = np.zeros_like(dark)
    for d, m, minlen in ((dark, mask, max(20, int(g.width * 0.06))), (dark.T, mask.T, max(20, int(g.height * 0.03)))):
        for i in np.flatnonzero(d.sum(axis=1) >= minlen):
            edges = np.flatnonzero(np.diff(np.concatenate(([0], d[i].astype(np.int8), [0]))))
            for s0, s1 in zip(edges[::2], edges[1::2]):
                if s1 - s0 >= minlen:
                    m[max(0, i - 1):i + 2, s0:s1] = True
    a[mask] = 255
    out = pymupdf.Pixmap(pymupdf.csGRAY, g.width, g.height, a.tobytes(), False)
    out.set_dpi(pix.xres, pix.yres)
    return pymupdf.Pixmap(pymupdf.csRGB, out)


@contextlib.contextmanager
def quiet_native_stderr():
    """Tesseract пишет в консоль служебные строки по-английски («Line cannot be recognized!!», «Image too small
    to scale!!») — это не ошибки, а человеку непонятно, что с ними делать (проверка 0.5.0 на ПК). На время
    распознавания поток ошибок (2) уходит в никуда; не получилось (нет консоли) — всё как было."""
    saved = None
    try:
        if sys.stderr is not None:
            sys.stderr.flush()
        saved = os.dup(2)
        null = os.open(os.devnull, os.O_WRONLY)
        try:
            os.dup2(null, 2)
        finally:
            os.close(null)
    except (OSError, ValueError):
        if saved is not None:
            os.close(saved)
        saved = None
    try:
        yield
    finally:
        if saved is not None:
            os.dup2(saved, 2)
            os.close(saved)


def _ocr_pdf(page, rect, opts: ExtractOptions, strip_rules: bool = False, turn: int = 0) -> bytes:
    """Распознанная копия участка страницы (PDF с текстом OCR). strip_rules — убрать линейки перед OCR;
    turn — повернуть картинку на 90/270° перед OCR (страница, напечатанная вдоль листа).
    С кэшем (03.6, ADR 0017): текст той же картинки берётся из кэша, картинка подкладывается под него заново."""
    if turn:
        pix = page.get_pixmap(matrix=_turn_matrix(opts.dpi, turn), clip=rect)
        pix.set_dpi(opts.dpi, opts.dpi)
    else:
        pix = page.get_pixmap(clip=rect, dpi=opts.dpi)
    if strip_rules:
        pix = _without_rules(pix)
    cache = opts.ocr_cache
    key = cache.key(pix) if cache is not None else ""
    if key and cache.read:
        text = cache.get(key)
        if text is not None:
            try:
                data = with_image(text, pix)
                cache.hits += 1
                return data
            except Exception:                   # испорченная запись (не открылась как PDF) — распознать заново
                pass                                # и переписать её
    with quiet_native_stderr():
        data = pix.pdfocr_tobytes(language=opts.langs, tessdata=opts.tessdata)
    if key:
        cache.misses += 1
        try:
            cache.put(key, text_only_pdf(data))
        except Exception as e:
            cache.problem = cache.problem or str(e)
    return data


def _turn_matrix(dpi: int, turn: int):
    return pymupdf.Matrix(dpi / 72, dpi / 72).prerotate(turn)


def _ocr_lines(op, rect, to_page=None) -> list:
    """Строки распознанной копии в координатах исходной страницы. to_page — матрица для повёрнутой страницы."""
    lines = []
    if to_page is not None:
        for ln in page_lines(op, _text_flags()):
            lines.append(Line(ln.text, tuple(pymupdf.Rect(ln.bbox) * to_page), kind="ocr"))
        return lines
    sx, sy = rect.width / op.rect.width, rect.height / op.rect.height
    for ln in page_lines(op, _text_flags()):
        x0, y0, x1, y1 = ln.bbox
        lines.append(Line(ln.text, (rect.x0 + x0 * sx, rect.y0 + y0 * sy,
                                    rect.x0 + x1 * sx, rect.y0 + y1 * sy), kind="ocr"))
    return lines


def ocr_region(page, rect, opts: ExtractOptions) -> list:
    """OCR участка страницы. Строки возвращаются в координатах исходной страницы."""
    with pymupdf.open("pdf", _ocr_pdf(page, rect, opts)) as od:
        return _ocr_lines(od[0], rect)


# Страница, напечатанная вдоль листа (таблица «лёжа»): распознанное — набор обрывков букв. Тогда страница
# распознаётся ещё раз с поворотом и берётся тот вариант, где больше похожего на слова (проверка 0.5.0 на ПК).
OCR_TURN_MIN_LETTERS = 100   # меньше букв — не проверяем (пустой лист, чертёж, числа)
OCR_TURN_BAD = 0.3           # доля букв в «словах» ниже — пробуем повернуть
OCR_TURN_GOOD = 0.85         # после поворота на 90° доля выше — 270° не пробуем
OCR_TURN_GAIN = 0.3          # поворот берётся, только если он лучше на столько
_VOWELS = set("аеёиоуыэюяaeiouyәіөүұ")


def words_share(text: str) -> tuple:
    """(доля букв в «словах», всего букв): слово — от 4 букв, с гласной и согласной, в обычном написании
    (строчными, ПРОПИСНЫМИ или с прописной). У страницы, распознанной боком, — одиночные буквы и обрывки."""
    toks = re.findall(r"[^\W\d_]+", text)
    letters = sum(len(t) for t in toks)
    good = sum(len(t) for t in toks if len(t) >= 4 and (t.islower() or t.isupper() or t.istitle())
               and any(c in _VOWELS for c in t.lower()) and any(c not in _VOWELS for c in t.lower()))
    return (good / letters if letters else 0.0), letters


LAYER_BAD_SHARE = 0.5        # слой программы сканирования с долей «слов» ниже — обрывки (страница «лёжа»)


def layer_is_scrambled(text: str) -> bool:
    """Текстовый слой скана из обрывков букв: программа сканирования прочитала страницу «лёжа» боком
    (проверка 0.5.0 на ПК, ГОСТ 1510-2022). Такую страницу лучше распознать своим OCR — с поворотом."""
    share, letters = words_share(text)
    return letters >= OCR_TURN_MIN_LETTERS and share < LAYER_BAD_SHARE


def _ocr_page_once(page, opts: ExtractOptions, turn: int = 0) -> tuple:
    """(строки, таблицы, пометка, сведения о повороте) — одно распознавание страницы. У повёрнутой страницы
    строки и таблицы — в координатах повёрнутой копии (там строки горизонтальны и идут по порядку чтения),
    turned — {"turn": угол, "W": ширина, "H": высота копии, "to_page": матрица в координаты страницы}."""
    rect = page.rect
    tables, note, turned = [], "", None
    with pymupdf.open("pdf", _ocr_pdf(page, rect, opts, strip_rules=opts.strip_rules, turn=turn)) as od:
        op = od[0]
        if turn:
            m = _turn_matrix(opts.dpi, turn)
            box = (rect * m).irect
            to_page = pymupdf.Matrix(opts.dpi / 72, opts.dpi / 72) * pymupdf.Matrix(1, 0, 0, 1, box.x0, box.y0) * ~m
            turned = {"turn": turn, "W": op.rect.width, "H": op.rect.height, "to_page": to_page}
            lines = _ocr_lines(op, op.rect)
        else:
            lines = _ocr_lines(op, rect)
        if opts.tables:
            try:
                tables = extract_tables(op) or tables_from_layout(op)
                if not turn:
                    sx, sy = rect.width / op.rect.width, rect.height / op.rect.height
                    for t in tables:
                        b = t["bbox"]
                        t["bbox"] = (rect.x0 + b[0] * sx, rect.y0 + b[1] * sy, rect.x0 + b[2] * sx, rect.y0 + b[3] * sy)
            except Exception as e:
                tables, note = [], f"таблицы не найдены (ошибка разбора распознанной страницы: {e}) — строки таблиц остались в тексте"
    return lines, tables, note, turned


def _seen_text(lines, tables) -> str:
    return "\n".join([l.text for l in lines] + [" ".join(c for r in t["rows"] for c in r) for t in tables])


def ocr_page(page, opts: ExtractOptions) -> tuple:
    """OCR страницы целиком (рамки таблиц убираются перед OCR, если opts.strip_rules): (строки, таблицы, пометка,
    поворот). Таблицы ищутся на распознанной странице так же, как на текстовой (спецификация 03, 03.3); сбой
    поиска таблиц не отменяет распознанный текст — пометка говорит о нём, строки таблиц остаются в тексте.
    Страница, распознанная боком (обрывки букв), распознаётся ещё раз с поворотом на 90° и 270°; поворот —
    None или сведения о нём (см. _ocr_page_once)."""
    best = _ocr_page_once(page, opts)
    share, letters = words_share(_seen_text(best[0], best[1]))
    if letters < OCR_TURN_MIN_LETTERS or share >= OCR_TURN_BAD:
        return best
    best_share = share
    for turn in (90, 270):
        res = _ocr_page_once(page, opts, turn)
        s, _ = words_share(_seen_text(res[0], res[1]))
        if s >= share + OCR_TURN_GAIN and s > best_share:
            best, best_share = res, s
        if best_share >= OCR_TURN_GOOD:
            break
    return best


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
        pages, no_ocr_scans, turned_pages = [], [], []
        unread = {}                         # причина → страницы-сканы без распознанного текста (03.5)
        for pno, page in enumerate(doc, 1):
            if progress:
                progress(pno, n)
            W, H = page.rect.width, page.rect.height
            lines = page_lines(page, flags)
            imgs = page_images(page)
            if not opts.page_is_scan:
                mark_text_under_page_image(page, lines, imgs)
            body_text = "\n".join(l.text for l in lines if not _in_margin(l, H))
            chars = len(re.sub(r"\s", "", body_text))
            img_area = sum(r.width * r.height for r in imgs)
            # скан с текстовым слоем (спецификация 03, 03.2): картинка во всю страницу, под ней невидимый текст
            # или текст, закрытый этой картинкой
            layer_chars = sum(len(re.sub(r"\s", "", l.text)) for l in lines
                              if l.kind == "layer" and not _in_margin(l, H))
            layer = (not opts.page_is_scan and layer_chars >= 25
                     and any(r.width * r.height >= 0.9 * W * H for r in imgs))
            if not layer:                       # невидимый текст без картинки страницы — обычный текст, как раньше
                for l in lines:
                    l.kind = "text"
            full, scrambled = "", False
            if opts.ocr_all:
                full = "OCR по запросу"
            elif chars < 25 and (img_area >= 0.3 * W * H or (not imgs and _has_vector_text(page))):
                full = "скан"
            elif opts.ocr_bad and text_layer_is_bad(body_text):
                full = "битый текстовый слой"
            elif opts.ocr_bad and layer and layer_is_scrambled(body_text):     # слой сканера из обрывков букв
                full, scrambled = "битый текстовый слой", True
            elif layer and opts.scan_layer == "reocr" and opts.ocr:     # без OCR — по слою: страница прочитана
                full = "скан с текстовым слоем: распознан заново (настройка scan_text_layer)"
            if full and not opts.ocr:
                no_ocr_scans.append(pno)
                if full == "скан":                      # страница без текста; «битый» слой — его текст остаётся
                    unread.setdefault(opts.no_ocr_why, []).append(pno)
                full = ""
            ocr_tables, turned = [], None
            if full:
                try:
                    o_lines, o_tables, note, o_turned = ocr_page(page, opts)
                    if scrambled and (words_share(_seen_text(o_lines, o_tables))[0]
                                      < words_share(body_text)[0] + OCR_TURN_GAIN):
                        full = ""       # свой OCR не лучше слоя сканера (таблица из чисел и сокращений) — слой остаётся
                    else:
                        (lines, ocr_tables, turned), imgs = (o_lines, o_tables, o_turned), []
                        if note:
                            warnings.append(f"стр. {pno}: {note}")
                        if turned:
                            turned_pages.append(pno)
                            W, H = turned["W"], turned["H"]     # строки и таблицы — в координатах повёрнутой копии
                        if len(re.findall(r"[^\W_]", _seen_text(lines, ocr_tables))) < OCR_MIN_CHARS:
                            unread.setdefault(PAGE_NO_TEXT, []).append(pno)  # почти ничего: лист, рисунок, чертёж
                except Exception as e:
                    warnings.append(f"стр. {pno}: ошибка OCR страницы: {e}")
                    unread.setdefault(PAGE_OCR_ERROR, []).append(pno)
                    full = ""
            if (opts.page_is_scan or layer) and not full and chars >= 25:
                # PDF-копия DjVu и скан с текстовым слоем: картинка во всю страницу под слоем — сама страница,
                # а не вставка, распознавать её ещё раз не нужно
                imgs = [r for r in imgs if r.width * r.height < 0.9 * W * H]
            pages.append({"lines": lines, "imgs": imgs, "ocr": full, "layer": layer, "tables": ocr_tables,
                          "W": W, "H": H, "turned": turned})
        # Колонтитулы ищем по всем страницам, включая распознанные
        hf = find_running_lines([p["lines"] for p in pages], [p["H"] for p in pages])
        # для определения обозначения: колонтитулы и верх первой страницы
        header_text = "\n".join(ln.text for p in pages[:6] for ln in p["lines"]
                                if hf_key(ln.text) in hf)[:3000]
        first_text = header_text + "\n" + "\n".join(
            ln.text for ln in sorted(pages[0]["lines"], key=lambda l: l.bbox[1])[:12]) if pages else ""
        b = ChunkBuilder()
        # Проход 2: пункты, таблицы, картинки
        for pno, page in enumerate(doc, 1):
            if progress:
                progress(pno, n, PASS2_STAGE)
            P = pages[pno - 1]
            W, H = P["W"], P["H"]
            at = _to_page(P["turned"])          # повёрнутая страница: места — в координаты исходной страницы
            body = [ln for ln in P["lines"] if not (_in_margin(ln, H) and (
                hf_key(ln.text) in hf or PAGE_NUM_RE.match(ln.text.strip())))]
            imgs = P["imgs"]
            st = {"page": pno, "chars": len(re.sub(r"\s", "", "".join(l.text for l in body))),
                  "ocr": P["ocr"], "images": 0, "images_no_text": 0, "tables": 0, "layer": int(P["layer"])}
            page_kind = "ocr" if P["ocr"] else "layer" if P["layer"] else "text"     # для пометок программы
            if P["ocr"]:                    # распознанная страница: таблицы найдены на ней при OCR (03.3)
                tables, table_note = P["tables"], OCR_TABLE_NOTE
                if tables:
                    body = [l for l in body if not any(_inside(l.bbox, t["bbox"]) for t in tables)]
                body = merge_rows(body)
            else:
                tables, table_note = (extract_tables(page) if opts.tables else []), ""
                if P["layer"] and opts.tables:      # скан с текстовым слоем: таблица — по тексту слоя (03.3)
                    tables, table_note = tables or tables_from_layout(page), LAYER_TABLE_NOTE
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
                    b.add_line(text, pno, at(obj.bbox), obj.kind, clause=detect_clause(text, obj.bold, obj.kind))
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
                                     f"и вынесен в отдельный фрагмент — сверять с оригиналом]", pno, at(obj), page_kind)
                        b.add_separate("ocr", b.current_clause(), txt, pno, at(obj))
                    else:
                        st["images_no_text"] += 1
                        why = "OCR выключен" if status == "not_ocr" else "текст не распознан"
                        b.add_marker(f"[КАРТИНКА (стр. {pno}): формула, рисунок или схема — {why}; "
                                     f"смотреть оригинал]", pno, at(obj), page_kind)
                    images_out.append((pno, obj.x0, obj.y0, obj.x1, obj.y1, status))
                else:
                    st["tables"] += 1
                    label = _find_caption(obj, body)
                    clause = " / ".join(x for x in (b.current_clause(), label) if x)
                    head = f"{label or 'Таблица'} (стр. {pno})"
                    text = head + "\n" + "\n".join(" | ".join(r) for r in obj["rows"])
                    b.add_marker(f"[{label or 'ТАБЛИЦА'} (стр. {pno}) — вынесена в отдельный фрагмент "
                                 f"и в Excel]", pno, at(obj["bbox"]), page_kind)
                    b.add_separate("table", clause, text, pno, at(obj["bbox"]), note=table_note)
                    tables_out.append({"page": pno, "label": label, "rows": obj["raw"]})
            page_stats.append(st)
        if no_ocr_scans:
            warnings.append("страницы-сканы без OCR (нет файлов языков или OCR выключен): "
                            + _ranges(no_ocr_scans))
        if PAGE_NO_TEXT in unread:
            warnings.append(f"стр. {_ranges(unread[PAGE_NO_TEXT])}: {PAGE_NO_TEXT}")
        if turned_pages:
            warnings.append(f"стр. {_ranges(turned_pages)}: {TURNED_NOTE}")
    return {"pages": n, "chunks": b.result(), "page_stats": page_stats, "images": images_out,
            "tables": tables_out, "warnings": warnings, "first_text": first_text,
            "unread_pages": unread_pages_text(unread, n)}


def _to_page(turned):
    """Места на повёрнутой копии → места на исходной странице (для подсветки и картинки участка)."""
    if not turned:
        return lambda bbox: bbox
    m = turned["to_page"]
    return lambda bbox: tuple(pymupdf.Rect(bbox) * m)


def unread_pages_text(unread: dict, n: int) -> str:
    """Строка для «Не прочитаны»: «стр. 3–4: причина — совет; остальные страницы — в поиске» (03.5)."""
    if not unread:
        return ""
    groups = sorted(unread.items(), key=lambda kv: min(kv[1]))
    text = "; ".join(f"стр. {_ranges(pages)}: {why}" for why, pages in groups)
    return text + ("; остальные страницы — в поиске" if sum(len(p) for _w, p in groups) < n else "")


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
    elif ext in EXCEL_EXTS:
        res = extract_excel(path, opts, progress, detect=detect_clause)
    elif ext in DOC_EXTS:
        res = extract_doc(path, opts, progress, extract_docx=extract_docx)
    elif ext in DJVU_EXTS:
        if pymupdf is None:
            raise NtdError("не установлена библиотека pymupdf (pip install -r requirements.txt)")
        res = extract_djvu(path, opts, progress, extract_pdf=extract_pdf)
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
def collect_files(st, only: str | None = None, unsupported: list | None = None):
    """Файлы библиотеки [(папка библиотеки, путь)]. unsupported — сюда добавляются файлы похожих форматов,
    которые программа не читает (ntd_formats.SIMILAR): (папка библиотеки, путь) — для списка «Не прочитаны»."""
    files, seen = [], set()
    # Если одна папка библиотеки лежит внутри другой, файл учитывается один раз — от внешней папки
    # (иначе при каждом обновлении документ «перескакивал» бы из раздела в раздел).
    for root in sorted(st.library, key=lambda r: len(r.parts)):
        if not root.is_dir():
            continue
        for dirpath, dirs, names in os.walk(root, onerror=lambda e: None):
            dirs[:] = [d for d in dirs if d != COPIES_DIR]   # копии для чтения (индекс внутри библиотеки) — не документы
            for nm in names:
                p = Path(dirpath) / nm
                if nm.startswith(("~$", ".")):
                    continue
                if only and only.lower() not in nm.lower():
                    continue
                key = path_key(p)
                if key in seen:
                    continue
                seen.add(key)
                if p.suffix.lower() not in st.extensions:
                    if unsupported is not None and p.suffix.lower() in SIMILAR:
                        unsupported.append((root, p))
                    continue
                files.append((root, p))
    files.sort(key=lambda x: str(x[1]).lower())
    return files


def write_doc(con, root: Path, path: Path, res: dict, size: int, mtime: int) -> int:
    old = con.execute("SELECT id FROM docs WHERE path=?", (str(path),)).fetchone()
    if old:
        delete_doc(con, old["id"])
    ocr_pages = sum(1 for p in res["page_stats"] if p["ocr"])
    no_text = sum(1 for im in res["images"] if im[5] != "ocr")
    cur = con.execute(
        "INSERT INTO docs(path, root, relpath, name, title, ext, size, mtime, pages, chunks, tables, "
        "ocr_pages, images_no_text, indexed_at, warnings, copy) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
        (str(path), str(root), str(path.relative_to(root)), path.name, res["title"], path.suffix.lower(),
         size, mtime, res["pages"], len(res["chunks"]), len(res["tables"]), ocr_pages, no_text,
         now_human(), "\n".join(res["warnings"]), res.get("copy") or None))
    doc_id = cur.lastrowid
    if not res.get("placed"):               # у Excel место и заголовки уже есть (спецификация 12)
        assign_places(res["chunks"])        # заголовки над пунктом и полное место (спецификация 11, 11.2)
    words = Counter()                       # слова текста — для подсказок при опечатках (02.6)
    for ch in res["chunks"]:
        words.update(vocab_words(ch["text"]))
        c = con.execute("INSERT INTO chunks(doc_id, seq, page, page_end, clause, kind, text, spans, place, heads, "
                        "lang, note) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
                        (doc_id, ch["seq"], ch["page"], ch["page_end"], ch["clause"], ch["kind"], ch["text"],
                         ch["spans"], ch["place"], json.dumps(ch["heads"], ensure_ascii=False), text_lang(ch["text"]),
                         ch.get("note") or ""))
        con.execute("INSERT INTO chunks_fts(rowid, stems) VALUES(?, ?)", (c.lastrowid, stem_text(ch["text"])))
        if ch["heads"]:
            con.execute("INSERT INTO chunks_ctx(rowid, context) VALUES(?, ?)",
                        (c.lastrowid, stem_text(" ".join(ch["heads"]))))
        if ch["kind"] != "table":            # «(далее – ВМ)» — для «Предложений программы» (спецификация 11, 11.3)
            con.executemany("INSERT INTO definitions(doc_id, chunk_id, abbr, full) VALUES(?,?,?,?)",
                            [(doc_id, c.lastrowid, a, f) for a, f in find_definitions(ch["text"])])
        # обозначения документов во фрагменте — «Ссылки в пункте» и «На этот документ ссылаются» (02.5)
        con.executemany("INSERT INTO refs(doc_id, chunk_id, desig, kind, flag) VALUES(?,?,?,?,?)",
                        [(doc_id, c.lastrowid, d, k, f) for d, k, f in
                         dict.fromkeys((d, k, f) for d, k, f, _a, _b in find_designations(ch["text"]))])
        # величины: «не менее 50 м» — для фильтра «Число» (02.8)
        con.executemany("INSERT INTO measures(doc_id, chunk_id, value, unit, qty, base, cond, start, stop) "
                        "VALUES(?,?,?,?,?,?,?,?,?)",
                        [(doc_id, c.lastrowid, m.value, m.unit, m.qty, m.base, m.cond, m.start, m.end)
                         for m in find_measures(ch["text"])])
    con.executemany("INSERT INTO vocab(word, n) VALUES(?, ?) ON CONFLICT(word) DO UPDATE SET n = n + excluded.n",
                    words.items())
    con.executemany("INSERT OR REPLACE INTO pages(doc_id, page, chars, ocr, images, images_no_text, tables, layer) "
                    "VALUES(?,?,?,?,?,?,?,?)",
                    [(doc_id, p["page"], p["chars"], p["ocr"], p["images"], p["images_no_text"], p["tables"],
                      p.get("layer", 0)) for p in res["page_stats"]])
    con.executemany("INSERT INTO images(doc_id, page, x0, y0, x1, y1, status) VALUES(?,?,?,?,?,?,?)",
                    [(doc_id, *im) for im in res["images"]])
    return doc_id


def prune_copies(folder: Path, keep: set) -> int:
    """Убрать копии для чтения, на которые не ссылается ни один документ индекса, и временные папки
    прерванного перевода DjVu → PDF. Возвращает, сколько файлов убрано."""
    n = 0
    if not folder.is_dir():
        return 0
    for f in folder.iterdir():
        try:
            if f.is_dir() and f.name.startswith("djvu_"):
                shutil.rmtree(f, ignore_errors=True)
            elif f.is_file() and f.name not in keep:
                f.unlink()
                n += 1
        except OSError:
            pass                                    # копия занята (открыта в окне) — уберётся в следующий раз
    return n


def forget_unread(con, path: Path) -> None:
    """Убрать файл из таблицы unread — и записанный путём в другом регистре букв (Windows)."""
    key = path_key(path)
    con.executemany("DELETE FROM unread WHERE path=?",
                    [(r[0],) for r in con.execute("SELECT path FROM unread") if path_key(r[0]) == key])


def record_similar(con, similar: list) -> int:
    """Файлы похожих форматов, которые программа не читает, — в список «Не прочитаны» (спецификация 12)."""
    rows = []
    for _root, p in similar:
        try:
            s = p.stat()
        except OSError:
            continue
        rows.append((str(p), s.st_size, int(s.st_mtime), similar_reason(p.suffix.lower()), UNREAD_FORMAT, now_human()))
    con.executemany("INSERT OR REPLACE INTO unread(path, size, mtime, reason, kind, at) VALUES(?,?,?,?,?,?)", rows)
    con.commit()
    return len(rows)


def tables_xlsx_path(st, root: Path, path: Path) -> Path:
    rel = path.relative_to(root).with_suffix("")
    name = " - ".join(rel.parts)
    return st.tables_dir / (safe_filename(name, 120) + ".xlsx")


# ---------------------------------------------------------------------------
# Надёжность (спецификация 08): сбойный файл, пересоздание в новый файл
# ---------------------------------------------------------------------------
IN_PROGRESS = "in_progress"      # отметка «начат файл» в таблице meta
CRASH_NOTE = ("Индексация прервалась на этом файле (возможно, он повреждён или слишком велик). Файл пропущен. "
              "Повторить: «Пересоздать индекс» или python ntd_index.py --only \"{name}\" --force")


def mark_started(con, path: Path, size: int, mtime: int) -> None:
    """Перед разбором файла: отметка «начат файл» — сразу на диск. Если процесс упадёт, она останется."""
    con.execute("INSERT OR REPLACE INTO meta(key, value) VALUES(?, ?)",
                (IN_PROGRESS, json.dumps([str(path), size, mtime], ensure_ascii=False)))
    con.commit()


def clear_mark(con) -> None:
    """Файл разобран (или ошибка разбора записана, или остановил человек): отметка не нужна. Без commit —
    вместе с записью документа или ошибки."""
    con.execute("DELETE FROM meta WHERE key=?", (IN_PROGRESS,))


def take_crash_mark(con) -> str:
    """Отметка от прошлого запуска значит: процесс упал на этом файле. Файл — в failed (пока не изменится,
    его не трогаем). → путь файла или ''."""
    row = con.execute("SELECT value FROM meta WHERE key=?", (IN_PROGRESS,)).fetchone()
    if not row:
        return ""
    clear_mark(con)
    try:
        path, size, mtime = json.loads(row[0])
    except (ValueError, TypeError):
        con.commit()
        return ""
    con.execute("INSERT OR REPLACE INTO failed(path, size, mtime, error, at) VALUES(?,?,?,?,?)",
                (path, size, mtime, CRASH_NOTE.format(name=Path(path).name), now_human()))
    con.commit()
    return path


def remove_index_file(db: Path) -> None:
    for f in (db, Path(str(db) + "-wal"), Path(str(db) + "-shm")):
        f.unlink(missing_ok=True)


def open_new_index(st):
    """«Пересоздать индекс»: новый индекс — в отдельном файле рядом с прежним. Прерванное пересоздание
    продолжается в том же файле; файл другой версии или испорченный — начинается заново."""
    db = new_index_path(st)
    try:
        return connect_db(st, create=True, db=db)
    except (NtdError, sqlite3.DatabaseError):
        remove_index_file(db)
        return connect_db(st, create=True, db=db)


def _single_file(db: Path) -> None:
    """Перевести индекс из режима WAL в обычный: всё — в одном файле, без «-wal» (иначе после замены файла
    SQLite мог бы применить к новому индексу журнал прежнего)."""
    con = sqlite3.connect(db, timeout=2)
    try:
        con.execute("PRAGMA journal_mode=DELETE")
    finally:
        con.close()
    wal = Path(str(db) + "-wal")
    if wal.exists() and wal.stat().st_size:
        raise sqlite3.OperationalError(f"{wal.name} ещё занят")


def replace_index(st, new: Path, tries: int = 20, pause: float = 0.5) -> None:
    """Новый индекс готов: заменить им прежний одной операцией (os.replace); прежний при этом удаляется.
    В Windows файл, открытый хотя бы одним поиском, заменить нельзя, а окно открывает индекс на каждый запрос.
    Поэтому на первые SWAP_WAIT секунд ставится отметка (swap_mark_path): новые поиски ждут, начатые успевают
    закончиться. Не вышло — файл держит другая программа: отметка снимается (окно работает как обычно),
    попытки с паузой продолжаются."""
    last = None
    mark = swap_mark_path(st)
    with contextlib.suppress(OSError):                    # отметка — только помощь: без неё замена тоже пробует
        mark.write_text(str(os.getpid()), encoding="utf-8")
    until = time.monotonic() + SWAP_WAIT
    try:
        for _ in range(tries):
            try:
                _single_file(new)
                if st.index_db.exists():
                    _single_file(st.index_db)
                os.replace(new, st.index_db)
                return
            except (OSError, sqlite3.Error) as e:
                last = e
                if time.monotonic() > until:
                    with contextlib.suppress(OSError):
                        mark.unlink(missing_ok=True)
                time.sleep(pause)
    finally:
        with contextlib.suppress(OSError):
            mark.unlink(missing_ok=True)
    raise NtdError(f"Новый индекс готов, но заменить им прежний не удалось ({last}): файл индекса занят другой "
                   "программой (второе окно программы, поиск в терминале, антивирус, синхронизация OneDrive). "
                   "Подождите минуту и запустите «Пересоздать индекс» ещё раз — оно закончится сразу, без "
                   "перечитывания файлов. Прежний индекс цел.")


def main(argv=None) -> int:
    setup_console()
    ap = argparse.ArgumentParser(description="Индексация библиотеки НТД (PDF, DOCX, TXT, Excel).")
    ap.add_argument("--force", action="store_true",
                    help="пересоздать индекс полностью (вместе с --only — переиндексировать только эти файлы)")
    ap.add_argument("--only", help="индексировать только файлы, в имени которых есть этот текст")
    ap.add_argument("--no-ocr", action="store_true", help="не распознавать сканы и картинки")
    ap.add_argument("--no-tables", action="store_true", help="не искать таблицы (быстрее)")
    ap.add_argument("--ocr-all", action="store_true",
                    help="распознать все страницы заново, не беря текст из кэша распознанного "
                         "(вместе с --only — для одного документа)")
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

    plan = ocr_plan(st)
    ocr_on, langs, tessdata, ocr_note = plan.on, plan.langs, plan.tessdata, plan.note
    if args.no_ocr:
        ocr_on, ocr_note = False, "OCR выключен ключом --no-ocr"
    if args.ocr_all and not ocr_on:
        raise NtdError("--ocr-all невозможен: OCR недоступен (" + ocr_note + ")")
    no_ocr_why = (OCR_KEY_WHY if args.no_ocr else OCR_OFF_WHY if not st.ocr_enabled
                  else NO_LANGS_WHY if not ocr_on else "")
    opts = ExtractOptions(ocr=ocr_on, langs=langs or "eng", tessdata=tessdata, dpi=st.ocr_dpi,
                          ocr_bad=st.ocr_bad_text_layer, tables=st.tables_enabled and not args.no_tables,
                          ocr_all=args.ocr_all, djvulibre=st.djvulibre, copies=str(copies_dir(st)),
                          word_timeout=st.word_timeout, scan_layer=st.ocr_scan_text_layer, no_ocr_why=no_ocr_why)

    # --force без --only пересоздаёт индекс целиком — в новом файле, поиск до конца идёт по прежнему
    # (спецификация 08); --force с --only — переиндексирует только выбранные файлы
    rebuild = args.force and not args.only
    force = args.force and not rebuild
    similar = []
    files = collect_files(st, args.only, similar)
    con = open_new_index(st) if rebuild else connect_db(st, create=True)
    if rebuild:
        n_ready = con.execute("SELECT COUNT(*) FROM docs").fetchone()[0]
        print("Пересоздание индекса продолжается с места остановки: уже прочитано документов: " + str(n_ready)
              if n_ready else "Пересоздание индекса: новый индекс строится в отдельном файле.")
        print("Поиск работает по прежнему индексу до окончания.")
    crashed = take_crash_mark(con)
    if crashed:
        print(f"  ! {crashed}: {CRASH_NOTE.format(name=Path(crashed).name)}")
    # Отпечатки файлов (SHA-256) — ключ строки реестра (ADR 0011): только у новых и изменённых файлов
    fp_done, fp_errors = update_fingerprints(con, files, prune=not args.only)
    known = {path_key(r["path"]): r
             for r in con.execute("SELECT id, path, root, relpath, size, mtime, ext, copy FROM docs")}
    failed = {path_key(r["path"]): r for r in con.execute("SELECT path, size, mtime, error FROM failed")}
    todo, skipped_failed, moved = [], [], 0
    for root, p in files:
        try:
            s = p.stat()
        except OSError:
            continue
        key = path_key(p)
        k, f = known.get(key), failed.get(key)
        rel = str(p.relative_to(root))
        if f and f["size"] == s.st_size and f["mtime"] == int(s.st_mtime) and not (force or args.only):
            skipped_failed.append(f"{p}: {f['error']}")     # файл с ошибкой не менялся — не мучаем его снова
        elif (force or args.ocr_all or k is None or k["size"] != s.st_size
              or k["mtime"] != int(s.st_mtime)
              or (pdf_file(k) and not Path(pdf_file(k)).is_file())):   # нет PDF-копии DjVu (папку индекса перенесли)
            todo.append((root, p, s.st_size, int(s.st_mtime)))
        if k is not None and (k["path"], k["root"], k["relpath"]) != (str(p), str(root), rel):
            moved += (path_key(k["root"]), k["relpath"].lower()) != (path_key(root), rel.lower())
            # Список папок библиотеки изменился (или путь записан в другом регистре): документ теперь в другой
            # папке и, возможно, в другом разделе. Неизменённый файл не перечитываем — только обновляем путь.
            # Строку реестра переносить не нужно: она находится по отпечатку файла.
            con.execute("UPDATE docs SET path=?, root=?, relpath=? WHERE id=?", (str(p), str(root), rel, k["id"]))
    con.commit()
    removed = []
    if not args.only:
        present = {path_key(p) for _, p in files}
        removed = [k for k in known if k not in present]
        for k in removed:
            delete_doc(con, known[k]["id"])
        # файла больше нет в библиотеке — и в списке «Не прочитаны» его нет (спецификация 12)
        con.executemany("DELETE FROM failed WHERE path=?", [(f["path"],) for k, f in failed.items() if k not in present])
        con.execute("DELETE FROM unread WHERE kind=?", (UNREAD_FORMAT,))
        con.executemany("DELETE FROM unread WHERE path=?",
                        [(r[0],) for r in con.execute("SELECT path FROM unread WHERE kind IN (?, ?)",
                                                      (UNREAD_PROGRAM, UNREAD_PAGES))
                         if path_key(r[0]) not in present])
        con.commit()
    n_similar = record_similar(con, similar)

    print(f"Библиотека: {'; '.join(str(p) for p in st.library)}")
    print(f"Файлов: {len(files)} | к индексации: {len(todo)} | удалено из индекса: {len(removed)}")
    if moved:
        print(f"Папки библиотеки изменились — документы перенесены в новые разделы: {moved}")
    if fp_done:
        print(f"Отпечатки файлов посчитаны: {fp_done} (новые и изменённые файлы)")
    for e in fp_errors:
        print(f"  ! отпечаток не посчитан (строка реестра найдётся по пути): {e}")
    if skipped_failed:
        print(f"Пропущено файлов, которые не открылись в прошлый раз и с тех пор не менялись: "
              f"{len(skipped_failed)} (список — в index_log.txt; повторить: ключ --force)")
    if n_similar:
        print(f"Файлов в форматах, которые программа не читает (.rtf, .odt, .ods, .xlsb): {n_similar} — список "
              "«Не прочитаны» во вкладке «Документы»")
    print(ocr_note)
    cache_note = ""
    if ocr_on and todo:                       # кэш распознанного (спецификация 03, 03.6; ADR 0017)
        opts.ocr_cache, cache_note = open_cache(st, opts.langs, opts.tessdata, read=not args.ocr_all)
        print(cache_note)
    print("Таблицы: " + ("ищутся" if opts.tables else "не ищутся"))
    log = [f"Индексация {now_human()}", ocr_note] + ([cache_note] if cache_note else []) + [""]
    t_all, errors, done, stopped = time.time(), [], 0, False
    waiting = []          # нет нужной программы или библиотеки — файл в «Не прочитаны», прочитается, когда появится

    for i, (root, path, size, mtime) in enumerate(todo, 1):
        t0 = time.time()
        label = f"[{i}/{len(todo)}] {path.relative_to(root)}"
        print(label, flush=True)

        def progress(pno, n, stage="страница"):
            # второй проход (картинки, таблицы) идёт без нового «страница N/N» — иначе похоже на зависание
            if n >= 30 and (pno % 10 == 0 or pno == n):
                print(f"\r    {stage} {pno}/{n}    ", end="", flush=True)
        try:
            mark_started(con, path, size, mtime)
            res = extract_document(path, opts, progress)
            write_doc(con, root, path, res, size, mtime)
            old_failed = failed.get(path_key(path))
            for fp in {str(path), old_failed["path"] if old_failed else str(path)}:
                con.execute("DELETE FROM failed WHERE path=?", (fp,))
            forget_unread(con, path)
            if res.get("unread_pages"):          # документ в поиске, но страницы-сканы не распознаны (03.5)
                con.execute("INSERT INTO unread(path, size, mtime, reason, kind, at) VALUES(?,?,?,?,?,?)",
                            (str(path), size, mtime, res["unread_pages"], UNREAD_PAGES, now_human()))
            clear_mark(con)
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
            layer_pages = [p["page"] for p in res["page_stats"] if p.get("layer") and not p["ocr"]]
            if layer_pages:                                   # скан с текстовым слоем (спецификация 03, 03.2)
                parts.append(f"текстовый слой скана стр.: {_ranges(layer_pages)}")
            if no_text:
                parts.append(f"картинок без текста {no_text}")
            if res.get("unread_pages"):
                parts.append("не распознаны стр.: " + res["unread_pages"].split(":")[0].removeprefix("стр. ")
                             + (" и др. — «Не прочитаны»" if res["unread_pages"].count("стр. ") > 1
                                else " — «Не прочитаны»"))
            if res["pages"] >= 30:
                print("\r" + " " * 40 + "\r", end="")      # стереть строку «страница N/M»
            print("    " + ", ".join(parts) + f" — {time.time() - t0:.1f} с")
            for w in res["warnings"]:
                print(f"    ! {w}")
            log.append(f"{path}\n    обозначение: {res['title']}\n    " + ", ".join(parts))
            log += [f"    ! {w}" for w in res["warnings"]]
        except KeyboardInterrupt:
            con.rollback()
            clear_mark(con)                                # остановил человек — файл не сбойный
            con.commit()
            print("\nОстановлено. Уже обработанные документы сохранены — при следующем запуске "
                  "индексация продолжится с места остановки.")
            stopped = True
            break
        except NeedProgram as e:
            con.rollback()
            waiting.append(f"{path}: {e}")
            print(f"    ! {e}")
            con.execute("DELETE FROM failed WHERE path=?", (str(path),))
            con.execute("INSERT OR REPLACE INTO unread(path, size, mtime, reason, kind, at) VALUES(?,?,?,?,?,?)",
                        (str(path), size, mtime, str(e), UNREAD_PROGRAM, now_human()))
            clear_mark(con)
            con.commit()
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
            forget_unread(con, path)                       # файл — в failed, в «Не прочитаны» он один раз
            clear_mark(con)
            con.commit()

    close_word()                                  # свой Word (если запускался для .doc) — закрыть
    cache = opts.ocr_cache
    if cache is not None:
        cache.close()
        if cache.hits or cache.misses:
            cache_note = (f"OCR: взято из кэша — {cache.hits}, распознано — {cache.misses} "
                          "(страницы-сканы и картинки с текстом)")
            if cache.problem:
                cache_note += f" (кэш не всё сохранил: {cache.problem})"
            print(cache_note)
            log.append(cache_note)
    if done:
        con.execute("INSERT INTO chunks_fts(chunks_fts) VALUES('optimize')")
        con.execute("INSERT INTO chunks_ctx(chunks_ctx) VALUES('optimize')")
        con.commit()
    docs = [dict(r) for r in con.execute("SELECT d.path, d.relpath, d.title, IFNULL(f.sha256, '') AS sha256 "
                                         "FROM docs d LEFT JOIN fingerprints f ON f.path = d.path")]
    total = con.execute("SELECT COUNT(*) FROM chunks").fetchone()[0]
    copies_in_use = {Path(r[0]).name for r in con.execute("SELECT copy FROM docs WHERE IFNULL(copy, '') != ''")}
    con.close()
    if not stopped and not args.only:
        prune_copies(copies_dir(st), copies_in_use)      # копия удалённого документа удаляется (спецификация 12)
    if rebuild and stopped:
        print("Пересоздание остановлено. Поиск работает по прежнему индексу; «Пересоздать индекс» продолжит "
              "с места остановки.")
    elif rebuild:
        replace_index(st, new_index_path(st))             # прежний индекс заменён новым и удалён
        print("Новый индекс готов и заменил прежний.")
    # Индекс неполный (остановили) — реестр не трогаем, иначе непрочитанные документы стали бы «файл не найден»
    reg_msg = ("реестр не обновлён: индексация остановлена — он обновится при следующем запуске" if stopped
               else update_registry(st, docs))

    print()
    print(f"Готово за {time.time() - t_all:.0f} с. Обработано: {done}, ошибок: {len(errors)}.")
    print(f"В индексе документов: {len(docs)}, фрагментов: {total}.")
    print(f"Таблицы в Excel: {st.tables_dir}")
    print(reg_msg[0].upper() + reg_msg[1:])
    dict_msg = ensure_dictionary(st)          # словарь поиска — рядом с реестром, один раз из шаблона (11.3)
    if dict_msg:
        print(dict_msg[0].upper() + dict_msg[1:])
    if not stopped:                           # лист «Предложения программы» — сокращения «(далее – …)» из норм
        con = connect_db(st)
        try:
            prop_msg = update_proposals(st, con)
        finally:
            con.close()
        if prop_msg:
            print(prop_msg[0].upper() + prop_msg[1:])
    if waiting:
        print(f"Не прочитаны — нужна программа или библиотека: {len(waiting)} (список «Не прочитаны» во вкладке "
              "«Документы»; файлы прочитаются при следующем обновлении индекса, когда она появится)")
    if errors:
        print("Ошибки:")
        for e in errors:
            print("  - " + e)
    log += ["", f"Обработано: {done}, ошибок: {len(errors)}"] + [f"ОШИБКА: {e}" for e in errors]
    log += [f"НУЖНА ПРОГРАММА: {w}" for w in waiting]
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
