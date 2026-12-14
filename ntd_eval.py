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

Запуск:
    python ntd_eval.py                      — прогнать эталон (если файла нет — создать шаблон)
    python ntd_eval.py --template           — только создать шаблон (заполненный файл не затирается)
    python ntd_eval.py --etalon файл.xlsx   — другой файл эталона
    python ntd_eval.py --top 10 --mode слова

Результат — results/качество_поиска_<дата>.xlsx (листы «Итог» и «По вопросам»)
и строка в results/качество_поиска_история.csv.

Номера пунктов во фрагментах определены автоматически: если вопрос «не находится», проверьте и сам
эталон, и то, как пункт распознан в индексе (поиск «п:4.2.3 док:имя файла»). Спецификация 00, ADR 0006.
"""
from __future__ import annotations

import argparse
import csv
import re
import sqlite3
import sys
from dataclasses import dataclass, field
from pathlib import Path

from ntd_common import (NtdError, connect_db, load_settings, now_human, now_stamp, open_file, parse_query,
                        section_doc_ids, setup_console)
from ntd_search import location, run_search

HEADERS = ["№", "Раздел", "Вопрос — как вы бы искали", "Режим", "Файл 1", "Пункт 1", "Файл 2", "Пункт 2",
           "Файл 3", "Пункт 3", "Комментарий"]
MODES = {"слова": "слова", "шаблон": "шаблон"}       # позже: смысл, вместе (спецификация 04)
LATER_MODES = {"смысл", "вместе"}
EXAMPLE_MARK = "пример"
ALL_LIBRARY = "вся библиотека"
HISTORY_NAME = "качество_поиска_история.csv"
HISTORY_COLS = ["Прогон", "Эталон", "Режим", "Топ", "Строка", "Группа", "Вопрос", "Вопросов", "recall",
                "MRR", "Место"]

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
class Etalon:
    path: Path
    questions: list = field(default_factory=list)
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
        ws = wb["Эталон"] if "Эталон" in wb.sheetnames else wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    if not rows:
        raise NtdError(f"Эталон {path.name} пуст: нет строки заголовков. Удалите файл — программа создаст шаблон.")
    head = [_fold(_cell(x)) for x in rows[0]]

    def col(name: str):
        f = _fold(name)
        return next((i for i, h in enumerate(head) if h == f or (h and h.startswith(f))), None)

    c_no, c_sec, c_q, c_mode, c_com = col("№"), col("Раздел"), col("Вопрос"), col("Режим"), col("Комментарий")
    pairs = [(col(f"Файл {k}"), col(f"Пункт {k}")) for k in (1, 2, 3)]
    if c_q is None or pairs[0][0] is None:
        raise NtdError(f"В эталоне {path.name} нет столбцов «Вопрос» и «Файл 1» в первой строке. "
                       "Сверьте заголовки с шаблоном (удалите или переименуйте файл — программа создаст новый).")

    def get(r, i):
        return _cell(r[i]) if i is not None and i < len(r) else ""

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
    return et


# ---------------------------------------------------------------------------
# Совпадение найденного фрагмента с правильным местом
# ---------------------------------------------------------------------------
_PAGE_RE = re.compile(r"^(?:стр|страница|с|page|p)\.?\s*(\d+)$")
_CLAUSE_PREFIX_RE = re.compile(r"^(?:п\.|пп\.|пункт|подпункт)\s*")


def norm_clause(s: str) -> str:
    """«п. 4.2.3.» → «4.2.3»; латинские буквы-двойники → русские (A.1 = А.1); регистр не важен."""
    s = _fold(s).translate(_LAT2CYR)
    s = _CLAUSE_PREFIX_RE.sub("", s)
    s = re.sub(r"\s*/\s*", " / ", s)
    return re.sub(r"\s+", " ", s).strip().rstrip(".")


def answer_matches(hit: dict, file_part: str, clause: str) -> bool:
    """Фрагмент hit — правильный, если его файл содержит file_part и пункт совпадает или вложен в clause."""
    path = _fold(hit.get("relpath") or "").replace("\\", "/")
    name = _fold(hit.get("name") or "")
    fp = _fold(file_part).replace("\\", "/")
    if not fp or (fp not in path and fp not in name):
        return False
    want = norm_clause(clause)
    if not want:
        return True
    m = _PAGE_RE.match(want)
    if m:
        p = int(m.group(1))
        a = hit.get("page") or 0
        b = hit.get("page_end") or a
        return bool(a) and a <= p <= max(a, b)
    have = norm_clause(hit.get("clause") or "")
    return bool(have) and (have == want or have.startswith(want + ".") or have.startswith(want + " /"))


def first_correct(hits: list, answers: list):
    """Место (с 1) первого правильного результата или None."""
    for i, h in enumerate(hits, 1):
        if any(answer_matches(h, f, c) for f, c in answers):
            return i
    return None


# ---------------------------------------------------------------------------
# Прогон
# ---------------------------------------------------------------------------
def _sections(section: str) -> list:
    return [x.strip() for x in (section or "").split(",") if x.strip()]


def run_question(con, q: Question, top: int, mode: str | None = None) -> dict:
    """Найти вопрос так же, как окно: тот же разбор запроса, тот же поиск, фильтр раздела."""
    mode = mode or q.mode
    res = {"q": q, "mode": mode, "rank": None, "hits": [], "note": ""}
    query = parse_query("", regex=q.text) if mode == "шаблон" else parse_query(q.text)
    if query.errors:
        res["note"] = "; ".join(query.errors)
        return res
    if query.is_empty():
        res["note"] = "пустой запрос"
        return res
    ids, unknown = section_doc_ids(con, _sections(q.section))
    if unknown:
        res["note"] = f"раздела нет в индексе: {', '.join(unknown)}"
        if not ids:
            return res
    try:
        hits = run_search(con, query, top, ids=ids)
    except sqlite3.OperationalError as e:
        res["note"] = f"запрос не разобран ({e})"
        return res
    res["hits"] = hits
    res["rank"] = first_correct(hits, q.answers)
    return res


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
    """Последний прошлый прогон с тем же эталоном, режимом и топом: (прогон, {группа: m}, {вопрос: место})."""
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
    tot, ranks = {}, {}
    for r in rows:
        if r["Прогон"] != last:
            continue
        if r["Строка"] == "итог":
            tot[r["Группа"]] = {"recall": _num(r["recall"]), "mrr": _num(r["MRR"])}
        elif r["Строка"] == "вопрос":
            ranks[_qkey(r["Группа"], r["Вопрос"])] = int(r["Место"]) if (r["Место"] or "").isdigit() else None
    return last, tot, ranks


def append_history(history: Path, run_id: str, etalon_name: str, mode_label: str, top: int,
                   m: dict, results: list) -> str:
    """Дописать прогон в историю. Возвращает "" или предупреждение (файл занят)."""
    new = not history.exists()
    try:
        history.parent.mkdir(parents=True, exist_ok=True)
        with open(history, "a", encoding="utf-8-sig" if new else "utf-8", newline="") as f:
            w = csv.writer(f, delimiter=";")
            if new:
                w.writerow(HISTORY_COLS)
            for g, v in m.items():
                w.writerow([run_id, etalon_name, mode_label, top, "итог", g, "", v["n"], _fmt(v["recall"]),
                            _fmt(v["mrr"]), ""])
            for r in results:
                w.writerow([run_id, etalon_name, mode_label, top, "вопрос", group_name(r["q"].section),
                            r["q"].text, 1, "", "", r["rank"] or ""])
    except PermissionError:
        return (f"История прогонов не дописана: файл {history.name} открыт в другой программе. "
                "Закройте его — следующий прогон запишется как обычно.")
    return ""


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


def write_report(path: Path, info: dict, et: Etalon, results: list, m: dict, prev, top: int,
                 became=(), lost=()) -> None:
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
                "Изменение", "1-й результат", "2-й результат", "3-й результат", "Замечание"])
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
                    r["rank"] or "не найдено", change, *top3[:3], note])
        if not r["rank"]:
            ws2.cell(row=ws2.max_row, column=6).fill = warn
    for i, w in enumerate((7, 16, 44, 9, 34, 14, 16, 40, 40, 40, 36), 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    for row in ws2.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = ws2.dimensions
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path)
    except PermissionError:
        raise NtdError(f"Не удалось записать отчёт {path.name}: нет доступа к папке {path.parent}.")


# ---------------------------------------------------------------------------
# Всё вместе
# ---------------------------------------------------------------------------
def evaluate(st, etalon: Path | None = None, top: int = 10, mode: str | None = None,
             con=None, write: bool = True) -> dict:
    """
    Прогнать эталон. Возвращает словарь: created (создан шаблон, прогона не было), etalon, questions,
    metrics, prev, became, lost, not_found, skipped, report, warnings.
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
    if not et.questions:
        raise NtdError(f"В эталоне {etalon.name} нет ни одного заполненного вопроса (строки «пример» не "
                       "считаются). Впишите вопросы и правильные места, сохраните файл и запустите снова.")
    own = con is None
    con = con or connect_db(st)
    try:
        results = [run_question(con, q, top, mode) for q in et.questions]
    finally:
        if own:
            con.close()
    m = metrics(results)
    mode_label = mode or "по эталону"
    history = st.results_dir / HISTORY_NAME
    prev = read_previous(history, etalon.name, mode_label, top)
    became, lost = [], []
    if prev:
        for r in results:
            k = _qkey(group_name(r["q"].section), r["q"].text)
            if k in prev[2]:
                if r["rank"] and not prev[2][k]:
                    became.append(r)
                elif prev[2][k] and not r["rank"]:
                    lost.append(r)
    out = {"created": False, "etalon": etalon, "questions": len(results), "metrics": m, "prev": prev,
           "became": became, "lost": lost, "not_found": [r for r in results if not r["rank"]],
           "skipped": et.skipped, "results": results, "report": None, "warnings": warnings, "top": top,
           "mode": mode_label}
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
        write_report(report, info, et, results, m, prev, top, became, lost)
        out["report"] = report
        w = append_history(history, stamp, etalon.name, mode_label, top, m, results)
        if w:
            warnings.append(w)
    return out


def summary_lines(res: dict) -> list:
    """Итог для терминала и окна."""
    top = res["top"]
    m, prev = res["metrics"], res["prev"]
    groups = ", ".join(f"{g} {v['n']}" for g, v in m.items() if g != "Всего")
    lines = [f"Эталон: {res['etalon'].name} — {res['questions']} вопросов ({groups})"]
    if prev:
        lines.append(f"Сравнение с прогоном {prev[0]}.")
    lines.append(f"{'':<24} {'recall@' + str(top):>12} {'MRR@' + str(top):>12}")
    for g, v in m.items():
        p = (prev[1].get(g) if prev else None) or {}
        dr, dm = _delta(v["recall"], p.get("recall")), _delta(v["mrr"], p.get("mrr"))
        lines.append(f"{g[:24]:<24} {_fmt(v['recall']):>12} {_fmt(v['mrr']):>12}"
                     + (f"   ({dr}; {dm})" if dr else ""))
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
    res = evaluate(st, etalon, args.top, args.mode)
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
