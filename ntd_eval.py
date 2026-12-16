# -*- coding: utf-8 -*-
"""
ntd_eval.py — проверка качества поиска по вашему эталону
=========================================================

Эталон — файл Excel (по умолчанию «эталон_поиска.xlsx» рядом со скриптами, другой путь — в config.ini,
раздел [eval]): ваши рабочие вопросы и правильные места (файл и пункт) для каждого. Программа ищет
каждый вопрос тем же поиском, что и окно, берёт первые 10 результатов и считает:
  • recall@10 — доля вопросов, где правильное место есть в первой десятке;
  • MRR@10    — среднее 1/место первого правильного результата (1 — первое место, 0,5 — второе, 0 — нет).
Показатели — всего и по разделам, с разницей против прошлого прогона.

Вопросы-перечни (лист «Перечни», спецификация 11, часть 11.7): одна строка — одно правильное место. Для них
программа берёт все найденные места (до 1000) и считает полноту (доля правильных мест, которые нашлись; главная
цифра), полноту по документам и точность (доля найденных мест, которые правильные). Найденные места, которых нет
в списке, выписываются в отчёт — «проверить: может быть, тоже правильное».

Запуск:
    python ntd_eval.py                      — прогнать эталон (если файла нет — создать шаблон)
    python ntd_eval.py --template           — только создать шаблон (заполненный файл не затирается)
    python ntd_eval.py --etalon файл.xlsx   — другой файл эталона
    python ntd_eval.py --top 10 --mode слова

Результат — results/качество_поиска_<дата>.xlsx (листы «Итог» и «По вопросам», для перечней — ещё «Перечни —
места» и «Перечни — проверить») и строки в results/качество_поиска_история.csv.

Номера пунктов во фрагментах определены автоматически: если вопрос «не находится», проверьте и сам
эталон, и то, как пункт распознан в индексе (поиск «п:4.2.3 док:имя файла»). Спецификация 00, ADR 0006.
"""
from __future__ import annotations

import argparse
import csv
import os
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

from ntd_common import (NtdError, connect_db, load_settings, now_human, now_stamp, open_file, read_registry,
                        setup_console)
from ntd_places import split_place
from ntd_search import LIST, LIST_LIMIT, SearchRequest, grade_name, location, search

HEADERS = ["№", "Раздел", "Вопрос — как вы бы искали", "Режим", "Файл 1", "Пункт 1", "Файл 2", "Пункт 2",
           "Файл 3", "Пункт 3", "Комментарий"]
MODES = {"слова": "слова", "шаблон": "шаблон"}       # позже: смысл, вместе (спецификация 04)
LATER_MODES = {"смысл", "вместе"}
EXAMPLE_MARK = "пример"
ALL_LIBRARY = "вся библиотека"
HISTORY_NAME = "качество_поиска_история.csv"
HISTORY_COLS = ["Прогон", "Эталон", "Режим", "Топ", "Строка", "Группа", "Вопрос", "Вопросов", "recall",
                "MRR", "Место", "Точность", "Документы"]
# Вопросы-перечни (спецификация 11, часть 11.7): одна строка — одно правильное место.
LIST_SHEET = "Перечни"
LIST_HEADERS = ["№", "Раздел", "Вопрос — как вы бы искали", "Файл", "Место", "Начало текста", "Вид", "Комментарий"]
KINDS = ("прямое", "частный случай", "связано")
LIST_EXAMPLE = [EXAMPLE_MARK, "", "склад нефтепродуктов", "ТЕСТ 9.99-999", "1.1", "", "прямое",
                "Пример: строки «пример» не считаются. Одна строка — одно правильное место; строки с одним № — "
                "один вопрос."]

EXAMPLES = [
    [EXAMPLE_MARK, "general", "противопожарные расстояния от резервуаров до зданий", "слова",
     "ТЕСТ 9.99-999", "4.2", "ТЕСТ docx-версия", "4.2.3", "", "",
     "Пример на вымышленном документе: строки «пример» не считаются. Удалите их или впишите ниже свои."],
    [EXAMPLE_MARK, "", r"не менее \d+ м", "шаблон", "ТЕСТ 9.99-999", "стр. 3", "", "", "", "",
     "Пример: если у места нет номера пункта, в «Пункт» пишется страница — «стр. 3»."],
]

HOWTO = [
    "Как заполнять эталон",
    "",
    "Одна строка — один рабочий вопрос. Для начала хватит 20–30 вопросов, потом — 50–100, по 10–20 на раздел, "
    "несколько — на казахском.",
    "№ — любой номер, чтобы находить вопрос в отчёте. Строки с № «пример» не считаются.",
    "Раздел — где искать: имя папки раздела (general, oil…), несколько — через запятую. Пусто — во всей "
    "библиотеке.",
    "Вопрос — как вы бы искали в окне программы: слова, «фраза в кавычках», -исключить, док:…, п:….",
    "Режим — «слова» (по умолчанию) или «шаблон» (регулярное выражение). Режимы «смысл» и «вместе» "
    "появятся позже.",
    "Файл 1–3 — имя файла или его часть (без учёта регистра, ё = е). Пункт 1–3 — номер пункта: 4.2.3, А.1, "
    "Статья 5. Пункт «4.2» засчитывает и 4.2.3, и «4.2.3 / Таблица 1». Если номера нет — «стр. 12». "
    "Пустой пункт — подходит любое место в этом файле.",
    "Правильный ответ засчитывается, если хотя бы одно из мест (1, 2 или 3) есть в первой десятке результатов.",
    "Столбцы «Пункт» имеют текстовый формат, чтобы Excel не превратил 4.10 в 4,1. Не меняйте его.",
    "",
    "Лист «Перечни» — вопросы, на которые нужен полный список мест («все нормы, где упоминается склад "
    "нефтепродуктов»). Одна строка — одно правильное место; строки с одним № — один вопрос (сам вопрос достаточно "
    "написать в первой строке номера).",
    "Файл — имя файла или его часть. Место — номер пункта (как в «Пункт» выше) или «стр. N». Начало текста — "
    "необязательно: первые слова места; если заполнено, место засчитывается, только если найденный фрагмент "
    "содержит этот текст. Нужно для мест без номера и страницы (в DOCX страниц нет) и когда номер в документе "
    "повторяется («Параграф 1»).",
    "Вид — «прямое» (предмет вопроса прямо упоминается; пусто — тоже «прямое»), «частный случай» (вид предмета: "
    "нефтебаза для склада нефтепродуктов) или «связано» (касается темы другими словами). Засчитываются все три.",
    "Для перечня программа смотрит все найденные места (до 1000) и считает полноту — долю правильных мест, "
    "которые нашлись (главная цифра), полноту по документам и точность — долю найденных мест, которые правильные. "
    "Найденные места, которых нет в списке, попадают в отчёт на лист «Перечни — проверить»: если место подходит, "
    "допишите его в список.",
    "Файл эталона — ваши данные: он хранится только на вашем компьютере.",
]

_LAT2CYR = str.maketrans("abcehkmoptxy", "авсенкмортху")


# ---------------------------------------------------------------------------
# Эталон: шаблон и чтение
# ---------------------------------------------------------------------------
@dataclass
class Question:
    row: int                        # строка в Excel
    no: str
    section: str                    # как написано в эталоне ("" — вся библиотека)
    text: str
    mode: str
    answers: list                   # [(файл, пункт)]
    comment: str = ""


@dataclass
class Place:
    """Правильное место вопроса-перечня — строка листа «Перечни»."""
    row: int
    file: str
    clause: str                     # пункт или «стр. N»; "" — любое место файла (с учётом start)
    start: str                      # начало текста; "" — не проверяется
    kind: str                       # прямое / частный случай / связано
    comment: str = ""


@dataclass
class ListQuestion:
    no: str
    section: str
    text: str
    places: list = field(default_factory=list)


@dataclass
class Etalon:
    path: Path
    questions: list = field(default_factory=list)
    lists: list = field(default_factory=list)       # вопросы-перечни (ListQuestion)
    skipped: list = field(default_factory=list)     # [(строка, №, причина)]
    open_in_excel: bool = False


def _openpyxl():
    try:
        import openpyxl
        return openpyxl
    except ImportError:
        raise NtdError("Не установлена библиотека openpyxl: python -m pip install -r requirements.txt")


def create_template(path: Path) -> bool:
    """Создать пустой эталон с примерами. Уже существующий файл не трогается (возвращает False)."""
    path = Path(path)
    if path.exists():
        return False
    openpyxl = _openpyxl()
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Эталон"
    ws.append(HEADERS)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    grey = PatternFill("solid", fgColor="EEEEEE")
    for r in EXAMPLES:
        ws.append(r)
        for c in ws[ws.max_row]:
            c.fill = grey
            c.font = Font(italic=True, color="666666")
    for i, w in enumerate((7, 16, 50, 10, 26, 12, 26, 12, 26, 12, 50), 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for col in ("F", "H", "J"):          # «Пункт»: текст, иначе Excel превратит 4.10 в 4,1
        for r in range(2, 501):
            ws[f"{col}{r}"].number_format = "@"
    dv = DataValidation(type="list", formula1='"слова,шаблон"', allow_blank=True,
                        error="Режим: «слова» или «шаблон».", errorTitle="Режим поиска")
    dv.add("D2:D500")
    ws.add_data_validation(dv)
    ws.freeze_panes = "A2"
    wl = wb.create_sheet(LIST_SHEET)
    wl.append(LIST_HEADERS)
    for c in wl[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    wl.append(LIST_EXAMPLE)
    for c in wl[2]:
        c.fill = grey
        c.font = Font(italic=True, color="666666")
    for i, w in enumerate((7, 16, 44, 26, 14, 40, 16, 50), 1):
        wl.column_dimensions[get_column_letter(i)].width = w
    for r in range(2, 2001):              # «Место»: текст, как «Пункт»
        wl[f"E{r}"].number_format = "@"
    dvk = DataValidation(type="list", formula1='"' + ",".join(KINDS) + '"', allow_blank=True,
                         error="Вид: «прямое», «частный случай» или «связано».", errorTitle="Вид места")
    dvk.add("G2:G2000")
    wl.add_data_validation(dvk)
    wl.freeze_panes = "A2"
    h = wb.create_sheet("Как заполнять")
    for line in HOWTO:
        h.append([line])
    h["A1"].font = Font(bold=True, size=13)
    h.column_dimensions["A"].width = 120
    for row in h.iter_rows(min_row=2):
        row[0].alignment = Alignment(wrap_text=True, vertical="top")
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path)
    except PermissionError:
        raise NtdError(f"Не удалось создать шаблон эталона: нет доступа к {path}. "
                       "Укажите другую папку в config.ini, раздел [eval].")
    return True


def _cell(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", str(v)).strip()


def _fold(s: str) -> str:
    return (s or "").strip().casefold().replace("ё", "е")


def read_etalon(path: Path) -> Etalon:
    path = Path(path)
    if not path.exists():
        raise NtdError(f"Файла эталона нет: {path}")
    openpyxl = _openpyxl()
    et = Etalon(path=path, open_in_excel=path.with_name("~$" + path.name).exists())
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except PermissionError:
        raise NtdError(f"Эталон {path.name} сейчас нельзя прочитать: он занят другой программой. "
                       "Сохраните и закройте его в Excel и запустите проверку снова.")
    except Exception as e:     # не Excel, битый файл
        raise NtdError(f"Эталон {path.name} не читается как файл Excel ({e}). "
                       "Откройте его в Excel и сохраните как «Книга Excel (.xlsx)».")
    try:
        first = wb.worksheets[0] if wb.worksheets else None
        if first is not None and first.title in (LIST_SHEET, "Как заполнять"):
            first = None
        ws = wb["Эталон"] if "Эталон" in wb.sheetnames else first
        rows = list(ws.iter_rows(values_only=True)) if ws is not None else []
        lrows = list(wb[LIST_SHEET].iter_rows(values_only=True)) if LIST_SHEET in wb.sheetnames else []
    finally:
        wb.close()
    if not rows and not lrows:
        raise NtdError(f"Эталон {path.name} пуст: нет строки заголовков. Удалите файл — программа создаст шаблон.")
    if rows:
        _read_questions(et, rows)
    if lrows:
        _read_lists(et, lrows)
    return et


def _column_finder(header_row):
    """Поиск столбца по началу заголовка: «Вопрос» находит «Вопрос — как вы бы искали»."""
    head = [_fold(_cell(x)) for x in header_row]

    def col(name: str):
        f = _fold(name)
        return next((i for i, h in enumerate(head) if h == f or (h and h.startswith(f))), None)
    return col


def _getter(r, i) -> str:
    return _cell(r[i]) if i is not None and i < len(r) else ""


def _read_questions(et: Etalon, rows: list) -> None:
    """Лист «Эталон»: обычные вопросы."""
    path, get = et.path, _getter
    col = _column_finder(rows[0])
    c_no, c_sec, c_q, c_mode, c_com = col("№"), col("Раздел"), col("Вопрос"), col("Режим"), col("Комментарий")
    pairs = [(col(f"Файл {k}"), col(f"Пункт {k}")) for k in (1, 2, 3)]
    if c_q is None or pairs[0][0] is None:
        raise NtdError(f"В эталоне {path.name} нет столбцов «Вопрос» и «Файл 1» в первой строке. "
                       "Сверьте заголовки с шаблоном (удалите или переименуйте файл — программа создаст новый).")
    for n, r in enumerate(rows[1:], start=2):
        no, text = get(r, c_no), get(r, c_q)
        answers = [(get(r, f), get(r, p)) for f, p in pairs if get(r, f)]
        if not text and not answers:
            continue
        if _fold(no) == EXAMPLE_MARK:
            continue
        label = no or f"строка {n}"
        if not text:
            et.skipped.append((n, label, "нет вопроса"))
            continue
        if not answers:
            et.skipped.append((n, label, "не указан правильный файл (столбец «Файл 1»)"))
            continue
        mode = _fold(get(r, c_mode)) or "слова"
        if mode in LATER_MODES:
            et.skipped.append((n, label, f"режим «{mode}» появится позже — строка пропущена"))
            continue
        if mode not in MODES:
            et.skipped.append((n, label, f"неизвестный режим «{get(r, c_mode)}» — нужен «слова» или «шаблон»"))
            continue
        et.questions.append(Question(row=n, no=no or str(n - 1), section=get(r, c_sec), text=text,
                                     mode=MODES[mode], answers=answers, comment=get(r, c_com)))


def _read_lists(et: Etalon, rows: list) -> None:
    """Лист «Перечни»: одна строка — одно правильное место; строки с одним № — один вопрос."""
    get = _getter
    col = _column_finder(rows[0])
    c_no, c_sec, c_q, c_file = col("№"), col("Раздел"), col("Вопрос"), col("Файл")
    c_place, c_start, c_kind, c_com = col("Место"), col("Начало текста"), col("Вид"), col("Комментарий")
    if c_q is None or c_file is None:
        raise NtdError(f"На листе «{LIST_SHEET}» эталона {et.path.name} нет столбцов «Вопрос» и «Файл» в первой "
                       "строке. Сверьте заголовки с шаблоном (лист «Как заполнять»).")
    groups: dict = {}
    for n, r in enumerate(rows[1:], start=2):
        no, text, file = get(r, c_no), get(r, c_q), get(r, c_file)
        clause, start, kind = get(r, c_place), get(r, c_start), _fold(get(r, c_kind)) or KINDS[0]
        if not any((no, text, file, clause, start)):
            continue
        if _fold(no) == EXAMPLE_MARK:
            continue
        key = no or text
        label = f"{LIST_SHEET}, №{key}" if key else LIST_SHEET
        if not key:
            et.skipped.append((n, label, "нет номера и вопроса"))
            continue
        lq = groups.get(key)
        if lq is None and not text:
            et.skipped.append((n, label, "нет вопроса: напишите его в первой строке этого номера"))
            continue
        if not file:
            et.skipped.append((n, label, "не указан файл (столбец «Файл»)"))
            continue
        if kind not in KINDS:
            et.skipped.append((n, label, f"неизвестный вид «{get(r, c_kind)}» — нужен «прямое», «частный случай» "
                                         "или «связано»"))
            continue
        if lq is None:
            lq = groups[key] = ListQuestion(no=key, section=get(r, c_sec), text=text)
        lq.places.append(Place(row=n, file=file, clause=clause, start=start, kind=kind, comment=get(r, c_com)))
    et.lists = list(groups.values())


# ---------------------------------------------------------------------------
# Совпадение найденного фрагмента с правильным местом
# ---------------------------------------------------------------------------
_PAGE_RE = re.compile(r"^(?:стр|страница|с|page|p)\.?\s*(\d+)$")
# Место в Excel (спецификация 12): «лист «Таблица 1», строка 12» — после norm_clause (строчные, буквы-двойники)
_SHEET_ROW_RE = re.compile(r"^лист\s*«(.+?)»,?\s*строка\s*(\d+)")
_CLAUSE_PREFIX_RE = re.compile(r"^(?:п\.|пп\.|пункт|подпункт)\s*")


def norm_clause(s: str) -> str:
    """«п. 4.2.3.» → «4.2.3»; латинские буквы-двойники → русские (A.1 = А.1); регистр не важен."""
    s = _fold(s).translate(_LAT2CYR)
    s = _CLAUSE_PREFIX_RE.sub("", s)
    s = re.sub(r"\s*/\s*", " / ", s)
    return re.sub(r"\s+", " ", s).strip().rstrip(".")


def answer_matches(hit: dict, file_part: str, clause: str) -> bool:
    """
    Фрагмент hit — правильный, если его файл содержит file_part и пункт совпадает или вложен в clause.
    Место можно указать полностью (спецификация 11, 11.2): «Приложение 1, п. 47», «Статья 70, п. 2»,
    «Статья 70» — тогда приложение, раздел, глава, параграф и статья должны быть в полном месте фрагмента.
    """
    path = _fold(hit.get("relpath") or "").replace("\\", "/")
    name = _fold(hit.get("name") or "")
    fp = _fold(file_part).replace("\\", "/")
    if not fp or (fp not in path and fp not in name):
        return False
    labels, clause = split_place(clause)
    if labels:
        own = (hit.get("clause") or "").split(" / ")[0]          # метка самого фрагмента: «Статья 5»
        have = {norm_clause(x) for x in split_place(hit.get("place") or "")[0] + split_place(own)[0]}
        if not {norm_clause(x) for x in labels} <= have:
            return False
    want = norm_clause(clause)
    if not want:
        return True
    m = _SHEET_ROW_RE.match(want)
    if m:                                   # Excel: тот же лист и та же строка (спецификация 12)
        hm = _SHEET_ROW_RE.match(norm_clause(hit.get("place") or ""))
        return bool(hm) and hm.groups() == m.groups()
    m = _PAGE_RE.match(want)
    if m:
        p = int(m.group(1))
        a = hit.get("page") or 0
        b = hit.get("page_end") or a
        return bool(a) and a <= p <= max(a, b)
    have = norm_clause(hit.get("clause") or "")
    return bool(have) and (have == want or have.startswith(want + ".") or have.startswith(want + " /"))


# Виды документов для цифр эталона (спецификация 12, требование 7; спецификация 03, требование 5): определяются
# по документу первого правильного места (авто). PDF — «скан с текстовым слоем», если страница места (или большая
# часть страниц) — картинка с невидимым текстом программы сканирования; «скан без слоя» — если распознана OCR
# программы или без текста.
SCAN_NO_LAYER, SCAN_LAYER = "скан без слоя", "скан с текстовым слоем"
DOC_KINDS = ("PDF с текстом", SCAN_NO_LAYER, SCAN_LAYER, "DOCX", "DOC", "Excel", "DjVu", "TXT")
NO_KIND = "вид не определён"
_EXT_KIND = {".docx": "DOCX", ".doc": "DOC", ".xlsx": "Excel", ".xlsm": "Excel", ".xls": "Excel",
             ".djvu": "DjVu", ".djv": "DjVu", ".txt": "TXT", ".md": "TXT", ".pdf": "PDF с текстом"}
NOT_MEASURED = "нет вопросов — не измерено"


def _pdf_kind(con, doc_id: int, pages: int, clause: str) -> str:
    """PDF: «скан с текстовым слоем» (место — на картинке страницы с невидимым текстом программы сканирования),
    «скан без слоя» (на странице, распознанной OCR программы или без текста) или «PDF с текстом»."""
    layer_sql = "IFNULL(layer, 0) = 1"
    scan_sql = f"NOT ({layer_sql}) AND (IFNULL(ocr, '') != '' OR IFNULL(chars, 0) < 25)"
    m = _PAGE_RE.match(norm_clause(split_place(clause)[1]))
    if m:
        row = con.execute(f"SELECT ({layer_sql}) AS layer, ({scan_sql}) AS scan FROM pages WHERE doc_id=? AND page=?",
                          (doc_id, int(m.group(1)))).fetchone()
        if row is not None:
            return SCAN_LAYER if row["layer"] else SCAN_NO_LAYER if row["scan"] else "PDF с текстом"
    n_layer, n_scan = con.execute(f"SELECT SUM({layer_sql}), SUM({scan_sql}) FROM pages WHERE doc_id=?",
                                  (doc_id,)).fetchone()
    n_layer, n_scan = n_layer or 0, n_scan or 0
    if pages and (n_layer + n_scan) * 2 >= pages:
        return SCAN_LAYER if n_layer >= n_scan else SCAN_NO_LAYER
    return "PDF с текстом"


def kind_sources(con) -> tuple:
    """Документы индекса и файлы «Не прочитаны» — один раз на прогон эталона (для answer_kind)."""
    return ([dict(r) for r in con.execute("SELECT id, relpath, name, ext, pages FROM docs")],
            [r[0] for r in con.execute("SELECT path FROM failed UNION ALL SELECT path FROM unread")])


def answer_kind(con, answers: list, library_names: list | None = None, sources: tuple | None = None) -> str:
    """Вид документа вопроса (авто): по первому правильному месту, файл которого есть в индексе или в списке
    «Не прочитаны»; иначе — по расширению файла с таким именем в папках библиотеки (library_names: имена
    файлов; так считается, например, DjVu, пока его расширения нет в настройке «extensions»); не нашёлся —
    NO_KIND. sources — готовый kind_sources(con)."""
    docs, gone = sources or kind_sources(con)
    names = [n for n in (library_names or []) if not n.startswith(("~$", "."))]
    for file_part, clause in answers:
        fp = _fold(file_part).replace("\\", "/")
        if not fp:
            continue
        for d in docs:
            if fp in _fold(d["relpath"]).replace("\\", "/") or fp in _fold(d["name"]):
                if d["ext"] == ".pdf":
                    return _pdf_kind(con, d["id"], d["pages"] or 0, clause)
                return _EXT_KIND.get(d["ext"], NO_KIND)
        for path in gone:
            if fp in _fold(Path(path).name):
                return _EXT_KIND.get(Path(path).suffix.lower(), NO_KIND)
        for nm in names:
            kind = _EXT_KIND.get(Path(nm).suffix.lower())
            if kind and fp in _fold(nm):
                return kind
    return NO_KIND


def library_file_names(st) -> list:
    """Имена всех файлов в папках библиотеки (любые расширения) — для вида документа вопроса эталона."""
    out = []
    for root in st.library:
        if root.is_dir():
            for _dirpath, _dirs, names in os.walk(root, onerror=lambda e: None):
                out.extend(names)
    return out


def metrics_by_kind(results: list) -> dict:
    """{вид документа: {"n", "found", "recall", "mrr"}} — все виды DOC_KINDS по порядку (n = 0 — не измерено)."""
    out = {}
    for k in DOC_KINDS + (NO_KIND,):
        rs = [r for r in results if r.get("doc_kind") == k]
        if not rs and k == NO_KIND:
            continue
        n = len(rs)
        out[k] = {"n": n, "found": sum(1 for r in rs if r["rank"]),
                  "recall": sum(1 for r in rs if r["rank"]) / n if n else 0.0,
                  "mrr": sum(1 / r["rank"] for r in rs if r["rank"]) / n if n else 0.0}
    return out


def kinds_lines(by_kind: dict, top: int) -> list:
    """Строки «по видам документов» для терминала и окна."""
    out = []
    for k, v in by_kind.items():
        out.append(f"  {k}: " + (NOT_MEASURED if not v["n"] else
                                 f"{_count(v['n'], 'вопрос', 'вопроса', 'вопросов')}, найдено {v['found']}, "
                                 f"recall@{top} {_fmt(v['recall'])}, MRR@{top} {_fmt(v['mrr'])}"))
    return out


def first_correct(hits: list, answers: list):
    """Место (с 1) первого правильного результата или None."""
    for i, h in enumerate(hits, 1):
        if any(answer_matches(h, f, c) for f, c in answers):
            return i
    return None


def _flat(s: str) -> str:
    return re.sub(r"\s+", " ", _fold(s)).strip()


def place_matches(hit: dict, place: Place) -> bool:
    """Фрагмент — это место перечня: файл и пункт — как у обычного вопроса, начало текста (если есть) — внутри."""
    if not answer_matches(hit, place.file, place.clause):
        return False
    return not place.start or _flat(place.start) in _flat(hit.get("text") or "")


# ---------------------------------------------------------------------------
# Прогон
# ---------------------------------------------------------------------------
def _sections(section: str) -> list:
    return [x.strip() for x in (section or "").split(",") if x.strip()]


def run_question(con, st, q: Question, top: int, mode: str | None = None, reg=None, all_words: bool = False,
                 synonyms: bool = True, smart: bool = True) -> dict:
    """Найти вопрос так же, как окно: та же функция поиска (спецификация 10), те же правила для разделов."""
    mode = mode or q.mode
    res = {"q": q, "mode": mode, "rank": None, "hits": [], "note": ""}
    pattern = mode == "шаблон"
    r = search(con, st, SearchRequest(text="" if pattern else q.text, regex=q.text if pattern else None,
                                      sections=_sections(q.section), limit=top, all_words=all_words,
                                      synonyms=synonyms, smart=smart and not pattern), reg=reg)
    if r.empty:
        res["note"] = "пустой запрос"
    elif r.missing:
        res["note"] = f"раздела нет в индексе: {', '.join(r.missing)}"
    elif r.errors:
        res["note"] = "; ".join(r.errors)
    res["hits"] = r.hits
    res["rank"] = first_correct(r.hits, q.answers) if r.hits else None
    return res


def run_list(con, st, lq: ListQuestion, reg=None, all_words: bool = False, synonyms: bool = True,
             smart: bool = True) -> dict:
    """Вопрос-перечень: все найденные места (до LIST_LIMIT) против списка правильных мест."""
    res = {"q": lq, "hits": [], "found": [[] for _ in lq.places], "correct": 0, "extras": [], "note": "",
           "prev": None}
    r = search(con, st, SearchRequest(text=lq.text, sections=_sections(lq.section), answer=LIST,
                                      all_words=all_words, synonyms=synonyms, smart=smart), reg=reg)
    if r.empty:
        res["note"] = "пустой запрос"
    elif r.missing:
        res["note"] = f"раздела нет в индексе: {', '.join(r.missing)}"
    elif r.errors:
        res["note"] = "; ".join(r.errors)
    if r.limited:
        res["note"] = "; ".join(x for x in (res["note"], f"найдено не меньше {LIST_LIMIT} — взяты первые {LIST_LIMIT}")
                                if x)
    res["hits"] = r.hits
    for h in r.hits:
        ok = False
        for i, p in enumerate(lq.places):
            if place_matches(h, p):
                res["found"][i].append(h)
                ok = True
        if ok:
            res["correct"] += 1
        else:
            res["extras"].append(h)
    res["m"] = list_metrics(res)
    return res


def list_metrics(r: dict) -> dict:
    """
    Полнота (всего, по видам, по документам) и точность вопроса-перечня; top — места вида «прямое», найденные
    на уровнях 1–2 «упоминается» и «в заголовке» (11.5): (сколько, из скольких мест «прямое» в списке).
    """
    places, found = r["q"].places, r["found"]
    n, got = len(places), sum(1 for f in found if f)
    direct = [f for p, f in zip(places, found) if p.kind == KINDS[0]]
    top = (sum(1 for f in direct if any((h.get("grade") or 1) <= 2 for h in f)), len(direct))
    by_kind = {}
    for p, f in zip(places, found):
        a, b = by_kind.get(p.kind, (0, 0))
        by_kind[p.kind] = (a + bool(f), b + 1)
    docs: dict = {}
    for p, f in zip(places, found):
        docs[_fold(p.file)] = docs.get(_fold(p.file), False) or bool(f)
    hits = len(r["hits"])
    return {"n": n, "found": got, "recall": got / n if n else 0.0,
            "by_kind": {k: by_kind[k] for k in KINDS if k in by_kind},
            "docs": (sum(docs.values()), len(docs)), "doc_recall": sum(docs.values()) / len(docs) if docs else 0.0,
            "hits": hits, "correct": r["correct"], "precision": r["correct"] / hits if hits else None, "top": top}


def group_name(section: str) -> str:
    secs = _sections(section)
    return ", ".join(secs) if secs else ALL_LIBRARY


def metrics(results: list) -> dict:
    """{группа: {"n", "found", "recall", "mrr"}}; группа «Всего» — все вопросы."""
    groups = {"Всего": []}
    for r in results:
        groups["Всего"].append(r)
        groups.setdefault(group_name(r["q"].section), []).append(r)
    out = {}
    for g, rs in groups.items():
        n = len(rs)
        found = sum(1 for r in rs if r["rank"])
        out[g] = {"n": n, "found": found, "recall": found / n if n else 0.0,
                  "mrr": sum(1 / r["rank"] for r in rs if r["rank"]) / n if n else 0.0}
    return out


def _qkey(group: str, text: str) -> tuple:
    return _fold(group), _fold(text)


# ---------------------------------------------------------------------------
# История прогонов
# ---------------------------------------------------------------------------
def _num(s: str) -> float | None:
    try:
        return float(str(s).replace(",", "."))
    except ValueError:
        return None


def _fmt(x: float) -> str:
    return f"{x:.3f}".replace(".", ",")


def read_previous(history: Path, etalon_name: str, mode_label: str, top: int):
    """
    Последний прошлый прогон с тем же эталоном, режимом и топом:
    (прогон, {группа: m}, {вопрос: место}, {перечень: {"recall", "precision"}}).
    """
    if not history.exists():
        return None
    try:
        with open(history, encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f, delimiter=";"))
    except (OSError, UnicodeDecodeError, csv.Error):
        return None
    rows = [r for r in rows if r.get("Эталон") == etalon_name and r.get("Режим") == mode_label
            and r.get("Топ") == str(top)]
    if not rows:
        return None
    last = rows[-1]["Прогон"]
    tot, ranks, lists = {}, {}, {}
    for r in rows:
        if r["Прогон"] != last:
            continue
        if r["Строка"] == "итог":
            tot[r["Группа"]] = {"recall": _num(r["recall"]), "mrr": _num(r["MRR"])}
        elif r["Строка"] == "вопрос":
            ranks[_qkey(r["Группа"], r["Вопрос"])] = int(r["Место"]) if (r["Место"] or "").isdigit() else None
        elif r["Строка"] == "перечень":
            lists[_qkey(r["Группа"], r["Вопрос"])] = {"recall": _num(r["recall"]),
                                                      "precision": _num(r.get("Точность") or "")}
    return last, tot, ranks, lists


def _old_history_aside(history: Path, run_id: str) -> str:
    """История со старым набором столбцов откладывается в отдельный файл, новая начинается заново."""
    if not history.exists():
        return ""
    with open(history, encoding="utf-8-sig", newline="") as f:
        head = next(csv.reader(f, delimiter=";"), [])
    if head == HISTORY_COLS:
        return ""
    aside = history.with_name(f"{history.stem}_до_{run_id}.csv")
    history.replace(aside)
    return (f"Столбцы истории прогонов изменились: прежняя история сохранена в {aside.name}, "
            f"новая начата в {history.name}.")


def append_history(history: Path, run_id: str, etalon_name: str, mode_label: str, top: int,
                   m: dict, results: list, lists=()) -> str:
    """Дописать прогон в историю. Возвращает "" или предупреждение (файл занят, столбцы изменились)."""
    note = ""
    try:
        history.parent.mkdir(parents=True, exist_ok=True)
        note = _old_history_aside(history, run_id)
        new = not history.exists()
        with open(history, "a", encoding="utf-8-sig" if new else "utf-8", newline="") as f:
            w = csv.writer(f, delimiter=";")
            if new:
                w.writerow(HISTORY_COLS)
            if results:
                for g, v in m.items():
                    w.writerow([run_id, etalon_name, mode_label, top, "итог", g, "", v["n"], _fmt(v["recall"]),
                                _fmt(v["mrr"]), "", "", ""])
            for r in results:
                w.writerow([run_id, etalon_name, mode_label, top, "вопрос", group_name(r["q"].section),
                            r["q"].text, 1, "", "", r["rank"] or "", "", ""])
            for r in lists:
                lm = r["m"]
                w.writerow([run_id, etalon_name, mode_label, top, "перечень", group_name(r["q"].section),
                            r["q"].text, lm["n"], _fmt(lm["recall"]), "", lm["found"],
                            "" if lm["precision"] is None else _fmt(lm["precision"]), _fmt(lm["doc_recall"])])
    except PermissionError:
        return "; ".join(x for x in (note, f"История прогонов не дописана: файл {history.name} открыт в другой "
                                           "программе. Закройте его — следующий прогон запишется как обычно.") if x)
    return note


# ---------------------------------------------------------------------------
# Отчёт Excel
# ---------------------------------------------------------------------------
def _hit_label(h: dict) -> str:
    return f"{h['relpath']} — {location(h)}"


def _delta(now: float, before) -> str:
    if before is None:
        return ""
    d = now - before
    if abs(d) < 0.0005:
        return "без изменений"
    return ("▲ " if d > 0 else "▼ ") + _fmt(abs(d))


def _kinds_text(by_kind: dict) -> str:
    return ", ".join(f"{k} {a} из {b}" for k, (a, b) in by_kind.items())


def _list_place(h: dict) -> str:
    return f"{h['relpath']} — {location(h)} — {grade_name(h)}"


def _top_text(top: tuple) -> str:
    """«прямое на уровнях 1–2: 56 из 57» (11.5)."""
    return f"{KINDS[0]} на уровнях 1–2: {top[0]} из {top[1]}" if top and top[1] else ""


def write_report(path: Path, info: dict, et: Etalon, results: list, m: dict, prev, top: int,
                 became=(), lost=(), lists=(), by_kind=None) -> None:
    openpyxl = _openpyxl()
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    bold, warn = Font(bold=True), PatternFill("solid", fgColor="FFF2CC")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Итог"
    ws.append(["Проверка качества поиска"])
    ws["A1"].font = Font(bold=True, size=13)
    for k, v in info.items():
        ws.append([k, v])
    if results:
        ws.append([])
        ws.append(["Раздел", "Вопросов", "Найдено в первых " + str(top), f"recall@{top}", f"MRR@{top}",
                   "Изменение recall", "Изменение MRR"])
        for c in ws[ws.max_row]:
            c.font = bold
        ptot = prev[1] if prev else {}
        for g, v in m.items():
            p = ptot.get(g) or {}
            ws.append([g, v["n"], v["found"], round(v["recall"], 3), round(v["mrr"], 3),
                       _delta(v["recall"], p.get("recall")), _delta(v["mrr"], p.get("mrr"))])
            if g == "Всего":
                for c in ws[ws.max_row]:
                    c.font = bold
    if results and by_kind:                     # по видам документов (авто, спецификация 12)
        ws.append([])
        ws.append(["Вид документа (авто)", "Вопросов", "Найдено в первых " + str(top), f"recall@{top}", f"MRR@{top}"])
        for c in ws[ws.max_row]:
            c.font = bold
        for k, v in by_kind.items():
            ws.append([k, v["n"], v["found"], round(v["recall"], 3), round(v["mrr"], 3)] if v["n"] else
                      [k, 0, NOT_MEASURED])
    if lists:
        ws.append([])
        ws.append([f"Вопросы-перечни: все найденные места (до {LIST_LIMIT}); полнота — главная цифра"])
        ws[f"A{ws.max_row}"].font = bold
        ws.append(["№", "Вопрос", "Мест в списке", "Нашлось", "Полнота", "Изменение полноты", "По видам",
                   "Документы (нашлись из)", "Найдено фрагментов", "Из них правильных", "Точность",
                   "Изменение точности", "«Прямое» на уровнях 1–2", "Замечание"])
        for c in ws[ws.max_row]:
            c.font = bold
        for r in lists:
            lm, pv = r["m"], r["prev"] or {}
            prec = lm["precision"]
            ws.append([r["q"].no, r["q"].text, lm["n"], lm["found"], round(lm["recall"], 3),
                       _delta(lm["recall"], pv.get("recall")), _kinds_text(lm["by_kind"]),
                       f"{lm['docs'][0]} из {lm['docs'][1]}", lm["hits"], lm["correct"],
                       "—" if prec is None else round(prec, 3),
                       "" if prec is None else _delta(prec, pv.get("precision")),
                       f"{lm['top'][0]} из {lm['top'][1]}" if lm["top"][1] else "—", r["note"]])

    def block(title: str, lines: list) -> None:
        if not lines:
            return
        ws.append([])
        ws.append([title])
        ws[f"A{ws.max_row}"].font = bold
        for line in lines:
            ws.append(line)

    if prev:
        block(f"Стали находиться (против прогона {prev[0]}): {len(became)}",
              [[f"№ {r['q'].no}", r["q"].text, f"место {r['rank']}"] for r in became])
        block(f"Перестали находиться: {len(lost)}",
              [[f"№ {r['q'].no}", r["q"].text, f"было место {prev[2][_qkey(group_name(r['q'].section), r['q'].text)]}"]
               for r in lost])
    nf = [r for r in results if not r["rank"]]
    block(f"Не найдено в первых {top}: {len(nf)}",
          [[f"№ {r['q'].no}", r["q"].text, r["note"]] for r in nf])
    block(f"Строки эталона пропущены: {len(et.skipped)}",
          [[f"строка {n}", label, why] for n, label, why in et.skipped])
    ws.append([])
    ws.append(["Номера пунктов и страниц у фрагментов определены автоматически (авто, проверить). Если "
               "правильный ответ «не находится», проверьте и эталон, и как пункт распознан в индексе."])
    ws[f"A{ws.max_row}"].font = Font(italic=True)
    for i, w in enumerate((26, 60, 18, 12, 12, 18, 18), 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws2 = wb.create_sheet("По вопросам")
    ws2.append(["№", "Раздел", "Вопрос", "Режим", "Правильные места", f"Место правильного (из {top})",
                "Изменение", "1-й результат", "2-й результат", "3-й результат", "Замечание", "Вид документа (авто)"])
    for c in ws2[1]:
        c.font = bold
    ranks = prev[2] if prev else {}
    for r in results:
        q = r["q"]
        k = _qkey(group_name(q.section), q.text)
        was = ranks.get(k, "—") if prev else "—"
        if was == "—":
            change = ""
        elif was == r["rank"]:
            change = "без изменений"
        else:
            change = f"было: {was or 'не найдено'}"
        top3 = [_hit_label(h) for h in r["hits"][:3]] + [""] * 3
        note = "; ".join(x for x in (r["note"], q.comment) if x)
        ws2.append([q.no, q.section or ALL_LIBRARY, q.text, r["mode"],
                    "\n".join(f"{f}" + (f" — {c}" if c else "") for f, c in q.answers),
                    r["rank"] or "не найдено", change, *top3[:3], note, r.get("doc_kind", "")])
        if not r["rank"]:
            ws2.cell(row=ws2.max_row, column=6).fill = warn
    for i, w in enumerate((7, 16, 44, 9, 34, 14, 16, 40, 40, 40, 36, 16), 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    for row in ws2.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = ws2.dimensions
    if lists:
        _list_sheets(wb, lists, bold, warn)
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path)
    except PermissionError:
        raise NtdError(f"Не удалось записать отчёт {path.name}: нет доступа к папке {path.parent}.")


def _list_sheets(wb, lists: list, bold, warn) -> None:
    """Листы отчёта для перечней: каждое правильное место (нашлось или нет) и найденное сверх списка."""
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter

    ws = wb.create_sheet("Перечни — места")
    ws.append(["№", "Файл", "Место", "Начало текста", "Вид", "Нашлось", "Где нашлось и уровень (авто, проверить)",
               "Строка эталона", "Комментарий"])
    for c in ws[1]:
        c.font = bold
    for r in lists:
        for p, f in zip(r["q"].places, r["found"]):
            ws.append([r["q"].no, p.file, p.clause, p.start, p.kind, "да" if f else "нет",
                       "\n".join(_list_place(h) for h in f[:3]) + (f"\n… и ещё {len(f) - 3}" if len(f) > 3 else ""),
                       p.row, p.comment])
            if not f:
                ws.cell(row=ws.max_row, column=6).fill = warn
    ex = wb.create_sheet("Перечни — проверить")
    ex.append(["№", "Документ", "Место (авто, проверить)", "Уровень", "Начало текста фрагмента", "Вопрос"])
    for c in ex[1]:
        c.font = bold
    for r in lists:
        for h in r["extras"]:
            ex.append([r["q"].no, h["relpath"], location(h), grade_name(h), re.sub(r"\s+", " ", h["text"])[:160],
                       r["q"].text])
    ex.append([])
    ex.append(["Найдено, но нет в списке правильных мест — проверить: может быть, тоже правильное. Подходит — "
               "допишите место на лист «Перечни» эталона. Номера пунктов и страниц определены автоматически — "
               "сверить с оригиналом."])
    for sheet, widths in ((ws, (7, 30, 16, 40, 16, 9, 50, 9, 50)), (ex, (7, 50, 24, 18, 90, 40))):
        for i, w in enumerate(widths, 1):
            sheet.column_dimensions[get_column_letter(i)].width = w
        for row in sheet.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        sheet.freeze_panes = "A2"


# ---------------------------------------------------------------------------
# Всё вместе
# ---------------------------------------------------------------------------
ALL_WORDS_LABEL = "все слова обязательно"
NO_SYNONYMS_LABEL = "без синонимов"
NO_SMART_LABEL = "без разбора фразы"


def evaluate(st, etalon: Path | None = None, top: int = 10, mode: str | None = None,
             con=None, write: bool = True, all_words: bool = False, synonyms: bool = True, smart: bool = True) -> dict:
    """
    Прогнать эталон. Возвращает словарь: created (создан шаблон, прогона не было), etalon, questions,
    metrics, prev, became, lost, not_found, skipped, report, warnings. all_words — прежний строгий поиск
    без яруса «не все слова» (спецификация 11, 11.4); synonyms=False — без словаря поиска (11.3); smart=False —
    без разбора фразы (11.1): для замера «до и после».
    """
    etalon = Path(etalon) if etalon else st.etalon
    if mode is not None and mode not in MODES:
        raise NtdError(f"Неизвестный режим «{mode}»: нужен «слова» или «шаблон».")
    top = max(1, min(int(top), 100))
    if not etalon.exists():
        create_template(etalon)
        return {"created": True, "etalon": etalon}
    et = read_etalon(etalon)
    warnings = []
    if et.open_in_excel:
        warnings.append("Эталон открыт в Excel: проверены сохранённые изменения. Несохранённые — не учтены.")
    if not et.questions and not et.lists:
        raise NtdError(f"В эталоне {etalon.name} нет ни одного заполненного вопроса (строки «пример» не "
                       "считаются). Впишите вопросы и правильные места, сохраните файл и запустите снова.")
    own = con is None
    con = con or connect_db(st)
    try:
        reg = read_registry(st)              # статусы — один раз на весь прогон
        opts = {"all_words": all_words, "synonyms": synonyms, "smart": smart}
        results = [run_question(con, st, q, top, mode, reg=reg, **opts) for q in et.questions]
        sources = kind_sources(con)
        for r in results:                                         # вид документа (авто, спецификация 12)
            r["doc_kind"] = answer_kind(con, r["q"].answers, sources=sources)
        if any(r["doc_kind"] == NO_KIND for r in results):       # файла нет в индексе — смотрим папки библиотеки
            names = library_file_names(st)
            for r in results:
                if r["doc_kind"] == NO_KIND:
                    r["doc_kind"] = answer_kind(con, r["q"].answers, names, sources)
        lists = [run_list(con, st, lq, reg=reg, **opts) for lq in et.lists]
    finally:
        if own:
            con.close()
    m = metrics(results)
    by_kind = metrics_by_kind(results)
    mode_label = ((mode or "по эталону") + (f", {ALL_WORDS_LABEL}" if all_words else "")
                  + ("" if synonyms else f", {NO_SYNONYMS_LABEL}") + ("" if smart else f", {NO_SMART_LABEL}"))
    history = st.results_dir / HISTORY_NAME
    prev = read_previous(history, etalon.name, mode_label, top)
    became, lost = [], []
    if prev:
        for r in lists:
            r["prev"] = prev[3].get(_qkey(group_name(r["q"].section), r["q"].text))
        for r in results:
            k = _qkey(group_name(r["q"].section), r["q"].text)
            if k in prev[2]:
                if r["rank"] and not prev[2][k]:
                    became.append(r)
                elif prev[2][k] and not r["rank"]:
                    lost.append(r)
    out = {"created": False, "etalon": etalon, "questions": len(results), "metrics": m, "prev": prev,
           "became": became, "lost": lost, "not_found": [r for r in results if not r["rank"]],
           "skipped": et.skipped, "results": results, "lists": lists, "report": None, "warnings": warnings,
           "top": top, "mode": mode_label, "by_kind": by_kind}
    if write:
        base = stamp = now_stamp()
        report = st.results_dir / f"качество_поиска_{stamp}.xlsx"
        n = 2
        while report.exists():               # два прогона в одну секунду — разные отчёты и записи истории
            stamp = f"{base}_{n}"
            report = st.results_dir / f"качество_поиска_{stamp}.xlsx"
            n += 1
        info = {"Дата": now_human(), "Эталон": str(etalon), "Вопросов": len(results),
                "Режим": mode_label, "Первых результатов": top}
        if lists:
            info["Вопросов-перечней"] = len(lists)
        write_report(report, info, et, results, m, prev, top, became, lost, lists, by_kind)
        out["report"] = report
        w = append_history(history, stamp, etalon.name, mode_label, top, m, results, lists)
        if w:
            warnings.append(w)
    return out


def _count(n: int, one: str, few: str, many: str) -> str:
    """«1 вопрос», «2 вопроса», «5 вопросов»."""
    k = n % 100
    word = many if 11 <= k <= 14 else one if k % 10 == 1 else few if 2 <= k % 10 <= 4 else many
    return f"{n} {word}"


def summary_lines(res: dict) -> list:
    """Итог для терминала и окна."""
    top = res["top"]
    m, prev, lists = res["metrics"], res["prev"], res.get("lists") or []
    groups = ", ".join(f"{g} {v['n']}" for g, v in m.items() if g != "Всего")
    lines = [f"Эталон: {res['etalon'].name} — {_count(res['questions'], 'вопрос', 'вопроса', 'вопросов')}"
             + (f" ({groups})" if res["questions"] else "")
             + (f" и {_count(len(lists), 'вопрос-перечень', 'вопроса-перечня', 'вопросов-перечней')}"
                if lists else "")]
    if prev:
        lines.append(f"Сравнение с прогоном {prev[0]}.")
    for r in lists:
        lm, pv = r["m"], r["prev"] or {}
        prec = lm["precision"]
        was = pv.get("recall")
        lines.append(f"Перечень №{r['q'].no}: полнота {_fmt(lm['recall'])} ({lm['found']} из {lm['n']}: "
                     f"{_kinds_text(lm['by_kind'])})"
                     + (f" — было {_fmt(was)}" if was is not None and abs(was - lm["recall"]) >= 0.0005 else "")
                     + (f"; {_top_text(lm['top'])}" if _top_text(lm["top"]) else "")
                     + f"; документы {lm['docs'][0]} из {lm['docs'][1]}; точность "
                     + ("— (ничего не найдено)" if prec is None else
                        f"{_fmt(prec)} ({lm['correct']} из {lm['hits']} найденных)")
                     + (f". {r['note']}" if r["note"] else ""))
    if lists and any(r["extras"] for r in lists):
        lines.append("Найдено сверх списка — на листе «Перечни — проверить» отчёта: может быть, тоже правильное.")
    if not res["questions"]:
        if res["skipped"]:
            lines.append(f"Строки эталона пропущены: {len(res['skipped'])} (причины — в отчёте, лист «Итог»).")
        return lines
    lines.append(f"{'':<24} {'recall@' + str(top):>12} {'MRR@' + str(top):>12}")
    for g, v in m.items():
        p = (prev[1].get(g) if prev else None) or {}
        dr, dm = _delta(v["recall"], p.get("recall")), _delta(v["mrr"], p.get("mrr"))
        lines.append(f"{g[:24]:<24} {_fmt(v['recall']):>12} {_fmt(v['mrr']):>12}"
                     + (f"   ({dr}; {dm})" if dr else ""))
    if res.get("by_kind"):
        lines.append("По видам документов (авто):")
        lines += kinds_lines(res["by_kind"], top)
    if prev:
        lines.append(f"Стали находиться: {len(res['became'])}. Перестали находиться: {len(res['lost'])}.")
        for r in res["lost"]:
            lines.append(f"  − №{r['q'].no} «{r['q'].text}»")
    nf = res["not_found"]
    lines.append(f"Не найдено в первых {top} — {len(nf)}"
                 + (": " + ", ".join(f"№{r['q'].no}" for r in nf[:20]) + (" …" if len(nf) > 20 else "")
                    if nf else ""))
    if res["skipped"]:
        lines.append(f"Строки эталона пропущены: {len(res['skipped'])} (причины — в отчёте, лист «Итог»).")
    return lines


def main(argv=None) -> int:
    setup_console()
    ap = argparse.ArgumentParser(description="Проверка качества поиска по эталонному набору вопросов.")
    ap.add_argument("--etalon", help="файл эталона (по умолчанию — из config.ini, [eval] etalon)")
    ap.add_argument("--top", type=int, default=10, help="сколько первых результатов смотреть (по умолчанию 10)")
    ap.add_argument("--mode", choices=sorted(MODES), help="режим для всех вопросов (по умолчанию — как в эталоне)")
    ap.add_argument("--all-words", action="store_true",
                    help="прежний строгий поиск: только пункты со всеми словами (для сравнения «до и после»)")
    ap.add_argument("--no-synonyms", action="store_true",
                    help="без словаря поиска (сокращений и связанных слов) — для сравнения «до и после»")
    ap.add_argument("--no-smart", action="store_true",
                    help="без разбора фразы: искать все слова как написано — для сравнения «до и после»")
    ap.add_argument("--template", action="store_true", help="только создать шаблон эталона")
    ap.add_argument("--no-open", action="store_true", help="не открывать отчёт автоматически")
    ap.add_argument("--config", help="другой файл настроек вместо config.ini")
    args = ap.parse_args(argv)

    st = load_settings(args.config)
    etalon = Path(args.etalon) if args.etalon else st.etalon
    if args.template:
        if create_template(etalon):
            print(f"Шаблон эталона создан: {etalon}")
        else:
            print(f"Эталон уже есть, не трогаю: {etalon}")
        return 0
    res = evaluate(st, etalon, args.top, args.mode, all_words=args.all_words, synonyms=not args.no_synonyms,
                   smart=not args.no_smart)
    if res["created"]:
        print(f"Эталона ещё не было — создан шаблон: {etalon}\n"
              "Впишите свои вопросы и правильные места (подсказки — на листе «Как заполнять»), "
              "сохраните файл и запустите проверку снова.")
        return 0
    print("\n".join(summary_lines(res)))
    for w in res["warnings"]:
        print("! " + w)
    print(f"\nОтчёт: {res['report']}")
    if st.open_report and not args.no_open:
        open_file(res["report"])
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except NtdError as e:
        print(f"\n{e}")
        sys.exit(1)
