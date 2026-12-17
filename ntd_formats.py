# -*- coding: utf-8 -*-
"""
ntd_formats.py — чтение новых форматов (спецификация 12)
========================================================

Excel (.xlsx, .xlsm — openpyxl; .xls — xlrd): фрагмент — строка листа, значения непустых ячеек слева направо
через « | ». Место — «лист «Таблица 1», строка 12»; заголовки над строкой — имя листа, строки над таблицей
и шапка столбцов (шапку программа определяет сама — авто). Макросы не выполняются: читаются только значения
ячеек; у формулы — значение, которое Excel записал в файл при последнем сохранении.

Старый Word (.doc — установленный Microsoft Word): Word без окон, только для чтения и с выключенными макросами
сохраняет копию .docx (номера автонумерации — текстом), дальше — обычный разбор DOCX. Копия — там же, где у DjVu.

DjVu (.djvu, .djv — программа DjVuLibre): PDF-копия для чтения (страница — картинка, текстовый слой DjVu, если
он есть, — невидимым текстом с координатами), дальше — обычный разбор PDF: пункты, OCR страниц без текста,
подсветка и картинка участка страницы. Копия — в папке «копии_для_чтения» рядом с индексом, имя — по отпечатку
файла (SHA-256): при «Пересоздать индекс» DjVuLibre второй раз не запускается.

Здесь же — какие похожие форматы программа не читает и что с ними сделать (список «Не прочитаны»).

ntd_index.extract_document только выбирает, кому отдать файл; разбор PDF, DOCX и TXT — в ntd_index.py.
"""
from __future__ import annotations

import datetime as _dt
import io
import itertools
import json
import os
import re
import shutil
import subprocess
import tempfile
import warnings
import zipfile
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

from ntd_common import NtdError

EXCEL_EXTS = (".xlsx", ".xlsm", ".xls")
DJVU_EXTS = (".djvu", ".djv")
# Похожие форматы, которые программа не читает (спецификация 12, требование 2): файл виден в «Не прочитаны»
# с советом. Ключ — расширение, значение — что сделать.
SIMILAR = {
    ".rtf": "откройте в Word и сохраните как .docx",
    ".odt": "откройте в Word и сохраните как .docx",
    ".ods": "откройте в Excel и сохраните как .xlsx",
    ".xlsb": "откройте в Excel и сохраните как .xlsx",
}
UNREAD_FORMAT = "format"       # вид записи в таблице unread: похожий формат, который программа не читает
UNREAD_PROGRAM = "program"     # вид записи в таблице unread: на компьютере нет нужной программы или библиотеки
UNREAD_PAGES = "pages"         # вид записи в таблице unread: документ в поиске, но страницы-сканы не распознаны (03.5)


class NeedProgram(NtdError):
    """Файл не прочитан, потому что на этом компьютере нет нужной программы или библиотеки (спецификация 12,
    требование 3). Такой файл не считается ошибкой: он в «Не прочитаны» и читается при следующей индексации,
    когда программа появится."""


def format_lines(st) -> list:
    """
    «Проверить установку» (спецификация 12, требование 5): какие форматы программа читает на этом компьютере.
    [(уровень, текст)]: уровень "ok" — читается, "warn" — не читается (что сделать — в тексте).
    """
    import importlib.util
    has = {m: importlib.util.find_spec(m) is not None for m in ("pymupdf", "docx", "openpyxl", "xlrd")}
    exts = set(st.extensions)
    out = []

    def line(name, exts_of, lib, hint):
        on = [e for e in exts_of if e in exts]
        if not on:
            out.append(("warn", f"{name}: не включён в настройках ([index] extensions) — такие файлы не ищутся"))
        elif lib and not has[lib]:
            out.append(("warn", f"{name}: не читается — {hint}"))
        else:
            out.append(("ok", f"{name}: читается"))
    line("PDF", (".pdf",), "pymupdf", "нет библиотеки PyMuPDF (README, шаг 4)")
    line("Word .docx", (".docx",), "docx", "нет библиотеки python-docx (README, шаг 4)")
    line("TXT", (".txt", ".md"), None, "")
    line("Excel .xlsx, .xlsm", (".xlsx", ".xlsm"), "openpyxl", "нет библиотеки openpyxl (README, шаг 4)")
    line("Excel .xls (старый)", (".xls",), "xlrd", NO_XLRD)
    if not [e for e in DJVU_EXTS if e in exts]:
        out.append(("warn", "DjVu: не включён в настройках ([index] extensions) — такие файлы не ищутся"))
    else:
        tools, problem = find_djvulibre(getattr(st, "djvulibre", "") or "")
        out.append(("ok", f"DjVu: читается — программа DjVuLibre: {tools}") if tools else
                   ("warn", f"DjVu: не читается — {problem}. Пока её нет, файлы DjVu — в списке «Не прочитаны»"))
    if ".doc" not in exts:
        out.append(("warn", "Word .doc (старый): не включён в настройках ([index] extensions) — такие файлы не ищутся"))
    else:
        problem = find_word()
        out.append(("ok", "Word .doc (старый): читается — через установленный Microsoft Word") if not problem else
                   ("warn", f"Word .doc (старый): не читается — {problem}. Пока Word нет, файлы .doc — в списке "
                            "«Не прочитаны»"))
    out.append(("ok", "не читаются: " + ", ".join(SIMILAR) + " — такие файлы видны во вкладке «Документы» "
                      "в списке «Не прочитаны» с советом"))
    return out


def similar_reason(ext: str) -> str:
    """Причина и совет для файла похожего формата: «формат .xlsb не читается — откройте в Excel и …»."""
    return f"формат {ext} не читается — {SIMILAR[ext]}"


def _rel(path: str, library) -> tuple:
    """(папка библиотеки, путь файла внутри неё); внешняя папка — первой, как в ntd_index.collect_files.
    Файл вне папок библиотеки — ("", полный путь)."""
    p = Path(path)
    for root in sorted(library or [], key=lambda r: len(Path(r).parts)):
        try:
            return str(root), str(p.relative_to(root))
        except ValueError:
            continue
    return "", str(p)


def unread_files(con, library=None) -> list:
    """
    Список «Не прочитаны» (спецификация 12): файлы, которые не открылись (таблица failed), файлы, которые
    программа не читает, и документы с нераспознанными страницами-сканами (таблица unread, спецификация 03, 03.5).
    [{name, relpath, root, path, reason, kind}] по пути в библиотеке.
    """
    out = [{"path": r["path"], "reason": r["error"] or "", "kind": "error"}
           for r in con.execute("SELECT path, error FROM failed")]
    out += [{"path": r["path"], "reason": r["reason"] or "", "kind": r["kind"] or ""}
            for r in con.execute("SELECT path, reason, kind FROM unread")]
    for x in out:
        x["name"] = Path(x["path"]).name
        x["root"], x["relpath"] = _rel(x["path"], library)
    return sorted(out, key=lambda x: (x["relpath"].casefold(), x["kind"]))


# ---------------------------------------------------------------------------
# Excel: пометки и сообщения
# ---------------------------------------------------------------------------
EXCEL_SOURCE = "ячейки Excel — сверить с оригиналом"
EXCEL_NUMBERS = "ячейки Excel: числа — по формату ячейки (авто), сверить с оригиналом"
EXCEL_PICTURES = ("картинки, диаграммы, надписи и примечания к ячейкам в Excel не читаются — смотреть оригинал")
EXCEL_PICTURES_XLS = ("картинки, диаграммы, надписи и примечания к ячейкам в файлах .xls не читаются "
                      "и не проверяются — смотреть оригинал")
NO_VALUE = "[формула без сохранённого значения — откройте файл в Excel и сохраните]"
HIDDEN_SHEET, HIDDEN_ROW, HIDDEN_COL = "скрытый лист", "скрытая строка", "скрытый столбец"
PASSWORD = "файл Excel защищён паролем — снимите пароль в Excel или сохраните копию без пароля"
NOT_EXCEL = ("не удалось открыть файл Excel: он повреждён или это не книга Excel — откройте его в Excel "
             "и сохраните как .xlsx")
NOT_WORKBOOK = ("это не книга Excel, а веб-страница или XML с расширением {ext} (так бывает у выгрузок из других "
                "программ) — откройте файл в Excel и сохраните как .xlsx")
NO_ACCESS = ("файл не прочитан: нет доступа к нему или его удалили — проверьте файл; повторить: "
             "«Пересоздать индекс»")
NO_XLRD = ("для старых файлов .xls нужна библиотека xlrd — установите библиотеки заново "
           "(README, шаг 4) или откройте файл в Excel и сохраните как .xlsx")

_ZIP = b"PK\x03\x04"
_OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"            # контейнер Office 97–2003 (.xls) и зашифрованный .xlsx
_ENCRYPTED = "EncryptedPackage".encode("utf-16-le")    # так зашифрованный паролем .xlsx хранит содержимое
HEAD_ROWS = 2              # сколько строк над шапкой таблицы взять в заголовки (название таблицы)
HEAD_LEN = 600             # длина шапки и строк над ней в заголовках (символов)


# ---------------------------------------------------------------------------
# Значение ячейки → текст (как его показывает Excel, по формату ячейки — авто)
# ---------------------------------------------------------------------------
_QUOTED_RE = re.compile(r'"[^"]*"|\\.|\[[^\]]*\]|_.|\*.')
_SECTION_SPLIT_RE = re.compile(r';(?=(?:[^"]*"[^"]*")*[^"]*$)')     # «;» вне текста в кавычках


def _sections(fmt: str) -> list:
    """Части формата числа: для положительных; отрицательных; нуля; текста — '0.00;-0.00;"-"'."""
    return _SECTION_SPLIT_RE.split(fmt or "General")


def _fmt_section(fmt: str) -> str:
    """Первая часть формата числа без текста в кавычках, цвета и условий: '0.00" м";[Red]-0.00' → '0.00'."""
    return _QUOTED_RE.sub("", _sections(fmt)[0])


def _literal(sec: str) -> str:
    """Текст части формата без знаков-цифр: '"нет"' → 'нет', '\\-' → '-'."""
    out = []
    for m in re.finditer(r'"([^"]*)"|\\(.)|\[[^\]]*\]|_.|\*.|([^"\\\[_*]+)', sec):
        out.append(m.group(1) or m.group(2) or m.group(3) or "")
    return "".join(out).strip()


def _decimals(sec: str):
    """(меньше всего, больше всего) знаков после запятой: '0.00' → (2, 2), '0.0#' → (1, 2), '0' → (0, 0);
    общий формат (General) → None. «#» — цифра, которую Excel показывает, только если она не ноль."""
    m = re.search(r"[0#?]\.([0#?]+)", sec)
    if m:
        frac = m.group(1)
        return len(frac.rstrip("#")), len(frac)
    return (0, 0) if re.search(r"[0#?]", sec) else None


def _rounded(v: float, dec: int, percent: bool) -> str:
    """Округление, как его показывает Excel: по десятичной записи числа (15 значащих цифр), половина — от нуля
    (Python по умолчанию округляет половину к чётному и по двоичной записи: 2,675 → 2,67)."""
    x = Decimal(f"{v:.15g}")
    if percent:
        x *= 100
    return f"{x.quantize(Decimal(1).scaleb(-dec), rounding=ROUND_HALF_UP):f}"


def _general(v: float) -> str:
    """Число в «общем» формате Excel: целое — без дробной части, иначе до 10 значащих цифр."""
    if v == int(v) and abs(v) < 1e15:
        return str(int(v))
    s = f"{v:.10g}"
    if "e" in s:
        mant, exp = s.split("e")
        s = f"{mant}E{int(exp):+03d}"
    return s


def number_text(v: float, fmt: str = "General") -> str:
    """Число по формату ячейки (авто): дробная часть через запятую, проценты и знаки после запятой — по формату;
    часть формата для отрицательных и для нуля — тоже. Текст в кавычках формата (единицы) не добавляется."""
    secs = _sections(fmt)
    sign = "-" if v < 0 else ""
    sec = secs[0]
    if v == 0 and len(secs) >= 3:
        sec = secs[2]
        if not re.search(r"[0#?]", _QUOTED_RE.sub("", sec)) and "general" not in sec.lower():
            return _literal(sec)                            # '0.00;-0.00;"-"' — ноль показан как «-»
    elif v < 0 and len(secs) >= 2:
        sec = secs[1]
        bare = _QUOTED_RE.sub("", sec)
        sign = "(" if "(" in bare else ("-" if "-" in bare else "")     # '0;0' — минус Excel не показывает
    clean = _QUOTED_RE.sub("", sec)
    percent = "%" in clean
    digits = None if re.search(r"E[+-]", clean.upper()) else _decimals(clean)
    try:
        if digits is None:
            s = _general(abs(v) * 100 if percent else abs(v))
        else:
            lo, hi = digits
            s = _rounded(abs(v), hi, percent)
            if hi > lo:
                s = s[:len(s) - (hi - lo)] + s[len(s) - (hi - lo):].rstrip("0")
                s = s.rstrip(".") if lo == 0 else s
    except (InvalidOperation, ValueError, OverflowError):
        return str(v)
    if sign and float(s) == 0:
        sign = ""                                           # «-0» → «0»
    s = s.replace(".", ",") + ("%" if percent else "")
    return f"({s})" if sign == "(" else sign + s


def _has_time(fmt: str) -> bool:
    sec = _fmt_section(fmt).lower()
    return "h" in sec or "s" in sec or "ч" in sec


def cell_text(v, fmt: str = "General") -> str:
    """Значение ячейки → текст, как в Excel (авто): даты — дд.мм.гггг, логические — ИСТИНА/ЛОЖЬ."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "ИСТИНА" if v else "ЛОЖЬ"
    if isinstance(v, _dt.datetime):
        general = _fmt_section(fmt).strip().lower() in ("", "general")
        timed = _has_time(fmt) or (general and v.time() != _dt.time(0))
        if not timed:
            return v.strftime("%d.%m.%Y")                    # формат без времени — Excel время не показывает
        if v.date() == _dt.date(1899, 12, 30) or v.date() == _dt.date(1899, 12, 31):
            return v.strftime("%H:%M")                       # только время
        return v.strftime("%d.%m.%Y %H:%M")
    if isinstance(v, _dt.date):
        return v.strftime("%d.%m.%Y")
    if isinstance(v, _dt.time):
        return v.strftime("%H:%M:%S" if v.second else "%H:%M")
    if isinstance(v, _dt.timedelta):
        mins = int(v.total_seconds() // 60)
        return f"{mins // 60}:{mins % 60:02d}"
    if isinstance(v, (int, float)):
        return number_text(float(v), fmt)
    return re.sub(r"\s*[\r\n]+\s*", " ", str(v)).strip()


# ---------------------------------------------------------------------------
# Номер пункта в первой ячейке строки (авто)
# ---------------------------------------------------------------------------
_CELL_CLAUSE_RE = re.compile(r"(\d{1,2}(?:\.\d{1,3}){1,5}|[А-ЯЁA-Z]\.\d{1,3}(?:\.\d{1,3}){0,4})\.?")


def cell_clause(first: str, detect=None) -> str:
    """Номер пункта, если первая ячейка строки на него похожа (4.2.3, А.1, «Статья 5»); иначе "".
    detect — распознавание номера пункта в начале текста, как в PDF (ntd_index.detect_clause)."""
    s = (first or "").strip()
    m = _CELL_CLAUSE_RE.fullmatch(s)
    if m:
        return m.group(1)
    return (detect(s) if detect else "") or ""


# ---------------------------------------------------------------------------
# Excel: лист → фрагменты
# ---------------------------------------------------------------------------
_NAMED_CLAUSE = ("Статья", "Глава", "Параграф", "Раздел", "Приложение", "Таблица")


def _clause_place(clause: str) -> str:
    """«п. 4.2.3», но «Статья 5» — как ntd_search.place_of."""
    return clause if clause.startswith(_NAMED_CLAUSE) or "бап" in clause else f"п. {clause}"


class Sheet:
    """Лист, прочитанный любой библиотекой: строки [(номер строки, [(номер столбца, текст)], [вид ячейки:
    "s" — текст, "n" — число, дата, формула])], скрытое."""

    def __init__(self, name: str, hidden: bool):
        self.name, self.hidden = name, hidden
        self.rows: list = []
        self.hidden_rows: set = set()
        self.hidden_cols: set = set()


def _header_index(rows: list):
    """Шапка таблицы (авто): первая строка, где текстом заполнены хотя бы две ячейки; нет — None."""
    for i, (_r, cells, kinds) in enumerate(rows):
        if sum(1 for (_c, t), k in zip(cells, kinds) if k == "s" and t) >= 2:
            return i
    return None


def _cut(s: str, n: int = HEAD_LEN) -> str:
    return s if len(s) <= n else s[:n].rstrip(" |") + "…"


def sheet_chunks(sh: Sheet, start_seq: int, detect=None) -> list:
    """Фрагменты листа: строка — фрагмент; место, заголовки и пометки — сразу (ntd_places не нужен)."""
    rows = [(r, cells, kinds) for r, cells, kinds in sh.rows if cells]
    hi = _header_index(rows)
    header = " | ".join(t for _c, t in rows[hi][1]) if hi is not None else ""
    titles = []
    if hi is not None:
        titles = [" | ".join(t for _c, t in cells) for _r, cells, _k in rows[max(0, hi - HEAD_ROWS):hi]]
    name_in_titles = any(sh.name.casefold() in t.casefold() for t in titles)
    sheet_head = [] if name_in_titles else [sh.name]
    out = []
    for i, (r, cells, _k) in enumerate(rows):
        if hi is None or i < hi:
            heads = list(sheet_head)
        elif i == hi:
            heads = sheet_head + [_cut(t) for t in titles]
        else:
            heads = sheet_head + [_cut(t) for t in titles] + [_cut(header)]
        text = " | ".join(t for _c, t in cells)
        clause = cell_clause(cells[0][1], detect)
        notes = []
        if sh.hidden:
            notes.append(HIDDEN_SHEET)
        if r in sh.hidden_rows:
            notes.append(HIDDEN_ROW)
        if any(c in sh.hidden_cols for c, _t in cells):
            notes.append(HIDDEN_COL)
        place = f"лист «{sh.name}», строка {r}" + (f", {_clause_place(clause)}" if clause else "")
        out.append({"seq": start_seq + len(out), "clause": clause, "kind": "text", "page": 0, "page_end": 0,
                    "text": text, "spans": "", "place": place, "heads": [h for h in heads if h],
                    "note": ", ".join(notes)})
    return out


def _detail(e: Exception) -> str:
    return f" (подробности: {str(e)[:200]})" if str(e) else ""


def _formula_cells(formulas, title: str) -> set:
    """Ячейки с формулой на листе — по второй, «быстрой» копии книги (только чтение)."""
    out = set()
    try:
        fws = formulas[title]
        fws.reset_dimensions()       # размер листа, записанный в файле, бывает неверным — читаем строки как есть
        for row in fws.iter_rows():
            for c in row:
                if getattr(c, "data_type", None) == "f":
                    out.add((c.row, c.column))
    except Exception:
        pass
    return out


def _read_openpyxl(path: Path) -> tuple:
    """(.xlsx, .xlsm) → (листы, формул без значения, есть ли картинки, надписи и примечания)."""
    import openpyxl
    try:
        data = path.read_bytes()           # из памяти: openpyxl судит о формате по расширению, а мы — по содержимому
    except OSError as e:
        raise NtdError(NO_ACCESS + _detail(e))
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")              # предупреждения openpyxl о непонятных ему частях файла
        try:
            wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
            formulas = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=False)
        except Exception as e:
            raise NtdError(NOT_EXCEL + _detail(e))
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            drawings = any(n.startswith(("xl/drawings/", "xl/charts/", "xl/comments")) or
                           re.match(r"xl/comments\d*\.xml$", n) for n in z.namelist())
    except (OSError, zipfile.BadZipFile):
        drawings = True
    no_value, sheets = 0, []
    try:
        for ws in wb.worksheets:
            fcells = _formula_cells(formulas, ws.title)
            sh = Sheet(ws.title, ws.sheet_state != "visible")
            for k, d in ws.row_dimensions.items():
                if d.hidden:
                    sh.hidden_rows.add(k)
            for d in ws.column_dimensions.values():
                if d.hidden and d.min:
                    sh.hidden_cols.update(range(d.min, (d.max or d.min) + 1))
            # Только ячейки, записанные в файле (ws._cells): ws.iter_rows() создаёт клетку на каждое место
            # прямоугольника листа, и одна оформленная пустая ячейка внизу (AD200000) стоила бы минут и гигабайт.
            stored = getattr(ws, "_cells", None)
            if stored is None:
                stored = {(c.row, c.column): c for row in ws.iter_rows() for c in row}
            by_row: dict = {}
            for (r, col) in sorted(set(stored) | fcells):
                by_row.setdefault(r, []).append((col, stored.get((r, col))))
            for r, row in by_row.items():
                cells, kinds = [], []
                for col, c in row:
                    v = c.value if c is not None else None
                    if v is None and (r, col) in fcells:
                        if c is not None and getattr(c, "data_type", None) in ("s", "str"):
                            continue                    # формула дала пустую строку («ЕСЛИ(…; …; "")»)
                        t = NO_VALUE
                        no_value += 1
                    else:
                        t = cell_text(v, c.number_format if c is not None else "General")
                    if t:
                        cells.append((col, t))
                        kinds.append("s" if isinstance(v, str) else "n")
                if cells:
                    sh.rows.append((r, cells, kinds))
            sheets.append(sh)
    finally:
        formulas.close()
    return sheets, no_value, drawings


def _read_xlrd(path: Path) -> tuple:
    """(.xls) → (листы, 0, есть ли картинки — неизвестно: True). Формулы в .xls хранят значение всегда."""
    try:
        import xlrd
    except ImportError:
        raise NeedProgram(NO_XLRD)
    try:
        try:
            book = xlrd.open_workbook(str(path), formatting_info=True, on_demand=True, ragged_rows=True)
        except NotImplementedError:                  # редкие старые версии .xls — без форматов
            book = xlrd.open_workbook(str(path), on_demand=True, ragged_rows=True)
    except xlrd.XLRDError as e:
        if "encrypt" in str(e).lower():
            raise NtdError(PASSWORD)
        raise NtdError(NOT_EXCEL + _detail(e))
    except OSError as e:
        raise NtdError(NO_ACCESS + _detail(e))
    except Exception as e:
        raise NtdError(NOT_EXCEL + _detail(e))
    sheets = []
    try:
        for i in range(book.nsheets):
            s = book.sheet_by_index(i)
            sh = Sheet(s.name, bool(getattr(s, "visibility", 0)))
            sh.hidden_rows = {r + 1 for r, info in getattr(s, "rowinfo_map", {}).items() if info.hidden}
            sh.hidden_cols = {c + 1 for c, info in getattr(s, "colinfo_map", {}).items() if info.hidden}
            for r in range(s.nrows):
                cells, kinds = [], []
                # ragged_rows: у строки столько ячеек, сколько в ней записано; пустые пропускаем сразу —
                # одна оформленная пустая ячейка далеко внизу не заставляет перебирать весь прямоугольник
                for c, ctype in enumerate(s.row_types(r)):
                    if ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        continue
                    cell = s.cell(r, c)
                    v, t = cell.value, ""
                    fmt = "General"
                    if book.formatting_info:
                        try:
                            fmt = book.format_map[book.xf_list[cell.xf_index].format_key].format_str
                        except (IndexError, KeyError, AttributeError, TypeError):
                            fmt = "General"
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        try:
                            v = xlrd.xldate_as_datetime(v, book.datemode)
                        except (ValueError, OverflowError, xlrd.xldate.XLDateError):
                            pass
                    elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                        v = bool(v)
                    elif cell.ctype == xlrd.XL_CELL_ERROR:
                        v = xlrd.error_text_from_code.get(v, "#ОШИБКА")
                    elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        v = None
                    t = cell_text(v, fmt)
                    if t:
                        cells.append((c + 1, t))
                        kinds.append("s" if cell.ctype == xlrd.XL_CELL_TEXT else "n")
                if cells:
                    sh.rows.append((r + 1, cells, kinds))
            sheets.append(sh)
            book.unload_sheet(i)
    finally:
        book.release_resources()
    return sheets, 0, True


def extract_excel(path: Path, opts=None, progress=None, detect=None) -> dict:
    """Файл Excel → фрагменты (строки листов). Формат определяется по содержимому файла, а не по расширению.
    detect — распознавание номера пункта (ntd_index.detect_clause)."""
    try:
        with open(path, "rb") as f:
            head = f.read(512)
    except OSError as e:
        raise NtdError(NO_ACCESS + _detail(e))
    if head.startswith(_ZIP):
        sheets, no_value, drawings = _read_openpyxl(path)
        xls = False
    elif head.startswith(_OLE):
        if path.suffix.lower() != ".xls" and _ENCRYPTED in path.read_bytes():
            raise NtdError(PASSWORD)
        sheets, no_value, drawings = _read_xlrd(path)
        xls = True
    elif head.lstrip(b"\xef\xbb\xbf\xff\xfe\x00 \t\r\n").startswith(b"<"):
        raise NtdError(NOT_WORKBOOK.format(ext=path.suffix.lower()))
    else:
        raise NtdError(NOT_EXCEL)
    chunks = []
    for sh in sheets:
        chunks += sheet_chunks(sh, len(chunks) + 1, detect)
    warnings_out = [EXCEL_NUMBERS]
    if xls:
        warnings_out.append(EXCEL_PICTURES_XLS)
    elif drawings:
        warnings_out.append(EXCEL_PICTURES)
    if no_value:
        warnings_out.append(f"формул без сохранённого значения: {no_value} — откройте файл в Excel и сохраните")
    hidden = [sh.name for sh in sheets if sh.hidden]
    if hidden:
        warnings_out.append("скрытые листы прочитаны (у фрагментов пометка): " + ", ".join(hidden))
    first = [c["text"] for c in chunks[:8]]
    return {"pages": 0, "chunks": chunks, "page_stats": [], "images": [], "tables": [],
            "warnings": warnings_out, "first_text": "\n".join(first), "placed": True}


# ---------------------------------------------------------------------------
# DjVu (спецификация 12, раздел Г): DjVuLibre → PDF-копия → обычный разбор PDF
# ---------------------------------------------------------------------------
DJVU_SOURCE = "текстовый слой DjVu: распознан не программой, качество неизвестно — сверить с оригиналом"
DJVULIBRE_URL = "https://sourceforge.net/projects/djvu/files/DjVuLibre_Windows/"
DJVULIBRE_DIRS = (r"C:\Program Files (x86)\DjVuLibre", r"C:\Program Files\DjVuLibre")
NO_DJVULIBRE = ("нужна программа DjVuLibre — её ставит администратор: установщик DjVuLibre-3.5.29_DjView-4.12_Setup.exe "
                f"({DJVULIBRE_URL}); стоит в другой папке — впишите эту папку в config.ini: [formats] djvulibre")
BAD_DJVULIBRE = ("в папке из настройки [formats] djvulibre ({dir}) нет программ DjVuLibre (djvutxt, ddjvu) — "
                 "исправьте путь в config.ini или оставьте его пустым")
DJVU_INDIRECT = ("многофайловый DjVu: каждая страница — отдельный файл рядом с этим, они читаются отдельными "
                 "документами. Чтобы был один документ, соберите его командой DjVuLibre: "
                 "djvmcvt -b «{name}» один.djvu")
NOT_DJVU = "не удалось открыть файл DjVu: он повреждён или это не DjVu"
DJVU_COPY_NOTE = ("DjVu читается через PDF-копию (папка «копии_для_чтения» рядом с индексом); страницы — как в "
                  "оригинале; текстовый слой DjVu — распознан не программой, сверить с оригиналом")
DJVU_PAGES_SKIPPED = ("часть страниц DjVu повреждена и пропущена: номера страниц копии могут не совпадать "
                      "с оригиналом, текстовый слой DjVu не использован — смотреть оригинал")
COPIES_DIR = "копии_для_чтения"
_NOTES_KEY = "ntd-notes:"        # предупреждения в свойствах PDF-копии (поле «ключевые слова»)
DJVU_TIMEOUT = 3600          # с: книга на сотни страниц — минуты, дольше — программа зависла
_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def copies_dir(st) -> Path:
    """Папка копий для чтения (DjVu → PDF, DOC → DOCX) — рядом с индексом (спецификация 12, требование 6)."""
    return Path(st.index_db).parent / COPIES_DIR


def _exe(name: str) -> str:
    return name + ".exe" if os.name == "nt" else name


def find_djvulibre(setting: str = "") -> tuple:
    """(папка программ DjVuLibre | None, что сделать, если её нет). Настройка [formats] djvulibre — первой;
    пусто — обычные папки установки в Windows и PATH."""
    def ok(d: Path) -> bool:
        return (d / _exe("djvutxt")).is_file() and (d / _exe("ddjvu")).is_file()
    if setting.strip():
        d = Path(os.path.expandvars(setting.strip().strip('"').strip("'")))
        return (d, "") if ok(d) else (None, BAD_DJVULIBRE.format(dir=d))
    if os.name == "nt":
        for d in map(Path, DJVULIBRE_DIRS):
            if ok(d):
                return d, ""
    w = shutil.which("djvutxt")
    if w and ok(Path(w).parent):
        return Path(w).parent, ""
    return None, NO_DJVULIBRE


def djvu_kind(path: Path) -> str:
    """Вид файла DjVu по заголовку: "page" — одна страница, "bundled" — книга в одном файле, "indirect" —
    многофайловый (главный файл, страницы — рядом), "" — не DjVu."""
    with open(path, "rb") as f:
        head = f.read(32)
    if not head.startswith(b"AT&TFORM") or len(head) < 16:
        return ""
    if head[12:16] in (b"DJVU", b"DJVI"):
        return "page"
    if head[12:16] != b"DJVM":
        return ""
    if head[16:20] == b"DIRM" and len(head) > 24:
        return "bundled" if head[24] & 0x80 else "indirect"
    return "bundled"


class _Text(str):
    """Строка в кавычках из вывода djvutxt (в отличие от слова-атома: page, line, числа)."""


def _sexprs(data: bytes) -> list:
    """Разбор S-выражений вывода `djvutxt --detail=line`: [["page", "0", "0", "2480", "3508", [...]], [], …].
    Строки в кавычках — _Text (UTF-8; экранирование \\" \\\\ \\n и восьмеричное \\ooo — как пишет DjVuLibre)."""
    out, stack, i, n = [], [], 0, len(data)
    esc = {ord("n"): 10, ord("t"): 9, ord("r"): 13, ord("f"): 12, ord("b"): 8, ord("a"): 7, ord("v"): 11}
    while i < n:
        c = data[i]
        if c in b" \t\r\n\f\v":
            i += 1
        elif c == 0x28:                                    # (
            stack.append([])
            i += 1
        elif c == 0x29:                                    # )
            lst = stack.pop() if stack else []
            (stack[-1] if stack else out).append(lst)
            i += 1
        elif c == 0x22:                                    # "
            j, buf = i + 1, bytearray()
            while j < n and data[j] != 0x22:
                if data[j] == 0x5C and j + 1 < n:          # \
                    e = data[j + 1]
                    if 0x30 <= e <= 0x37:
                        k, v = j + 1, 0
                        while k < n and k < j + 4 and 0x30 <= data[k] <= 0x37:
                            v, k = v * 8 + data[k] - 0x30, k + 1
                        buf.append(v & 0xFF)
                        j = k
                        continue
                    buf.append(esc.get(e, e))
                    j += 2
                    continue
                buf.append(data[j])
                j += 1
            (stack[-1] if stack else out).append(_Text(buf.decode("utf-8", "replace")))
            i = j + 1
        else:
            j = i
            while j < n and data[j] not in b" \t\r\n\f\v()\"":
                j += 1
            (stack[-1] if stack else out).append(data[i:j].decode("ascii", "replace"))
            i = j
    while stack:                                           # оборванный вывод — закрываем, что открыто
        lst = stack.pop()
        (stack[-1] if stack else out).append(lst)
    return out


def _leaf_lines(node, out: list) -> None:
    """Строки текста узла: самые глубокие элементы с текстом (line, а если строк нет — para, region …)."""
    if not isinstance(node, list) or len(node) < 5:
        return
    children = [x for x in node[5:] if isinstance(x, list)]
    texts = [x for x in node[5:] if isinstance(x, _Text)]
    if children:
        for ch in children:
            _leaf_lines(ch, out)
        return
    text = "".join(texts).strip()
    if not text:
        return
    try:
        x0, y0, x1, y1 = (int(float(v)) for v in node[1:5])
    except ValueError:
        return
    parts = [t.strip() for t in text.split("\n") if t.strip()]
    h = (y1 - y0) / max(1, len(parts))
    for k, t in enumerate(parts):          # несколько строк в одном элементе — делим высоту поровну, сверху вниз
        out.append((x0, y1 - (k + 1) * h, x1, y1 - k * h, t))


def parse_djvutxt(data: bytes) -> list:
    """Вывод `djvutxt --detail=line` → по странице: None (текста нет) или (ширина, высота, [(x0, y0, x1, y1,
    текст)]) — в точках картинки страницы, начало координат — левый нижний угол (так хранит DjVu)."""
    pages = []
    for expr in _sexprs(data):
        if not isinstance(expr, list) or len(expr) < 5 or expr[0] != "page":
            pages.append(None)
            continue
        try:
            w, h = int(float(expr[3])), int(float(expr[4]))
        except ValueError:
            pages.append(None)
            continue
        lines: list = []
        _leaf_lines(expr, lines)
        pages.append((w, h, lines) if lines and w > 0 and h > 0 else None)
    return pages


def _run(cmd: list, cwd: Path, timeout: int = DJVU_TIMEOUT) -> bytes:
    """Программа DjVuLibre без окна консоли. Имена файлов — латиницей и относительно cwd: DjVuLibre в Windows
    не понимает букв вне кодировки системы (казахские буквы в имени файла)."""
    try:
        p = subprocess.run([str(x) for x in cmd], cwd=cwd, capture_output=True, timeout=timeout,
                           creationflags=_NO_WINDOW)
    except subprocess.TimeoutExpired:
        raise NtdError(f"программа DjVuLibre не ответила за {timeout // 60} мин — файл пропущен; откройте его "
                       "в программе просмотра DjVu и проверьте, что он не повреждён")
    except OSError as e:
        raise NtdError(f"программа DjVuLibre не запустилась ({e}) — проверьте её установку")
    if p.returncode != 0:
        msg = p.stderr.decode("utf-8", "replace").strip().splitlines()
        raise NtdError(NOT_DJVU + (f" (подробности: {msg[-1][:200]})" if msg else ""))
    return p.stdout


def _djvu_text(tools: Path, tmp: Path) -> bytes:
    """Текстовый слой всех страниц src.djvu в папке tmp (djvutxt, по строкам с рамками)."""
    return _run([tools / _exe("djvutxt"), "--detail=line", "src.djvu"], tmp)


def _djvu_images(tools: Path, tmp: Path):
    """Картинки страниц src.djvu (ddjvu → многостраничный TIFF) → PDF-документ PyMuPDF, страница — картинка
    с разрешением страницы DjVu. Повреждённые страницы пропускаются (-skip)."""
    import pymupdf
    _run([tools / _exe("ddjvu"), "-format=tiff", "-quality=85", "-skip", "src.djvu", "pages.tif"], tmp)
    try:
        with pymupdf.open(tmp / "pages.tif") as tif:
            return pymupdf.open("pdf", tif.convert_to_pdf())
    except Exception as e:
        raise NtdError(NOT_DJVU + _detail(e))


def _add_text_layer(page, text_page, font) -> int:
    """Текстовый слой DjVu → невидимый текст PDF-копии в тех же местах (как у сканов с распознанным текстом).
    Ширина строки подгоняется растяжением, высота — по рамке строки. Возвращает число строк."""
    import pymupdf
    w, h, lines = text_page
    sx, sy = page.rect.width / w, page.rect.height / h
    n = 0
    for x0, y0, x1, y1, text in lines:
        r = pymupdf.Rect(x0 * sx, (h - y1) * sy, x1 * sx, (h - y0) * sy)
        if r.is_empty or r.width < 1 or r.height < 1:
            continue
        fs = r.height * 0.9
        length = font.text_length(text, fs)
        if length <= 0:
            continue
        tw = pymupdf.TextWriter(page.rect)
        tw.append((r.x0, r.y1 - r.height * 0.2), text, font=font, fontsize=fs)
        tw.write_text(page, render_mode=3, morph=(pymupdf.Point(r.x0, r.y1), pymupdf.Matrix(r.width / length, 1)))
        n += 1
    return n


def djvu_to_pdf(path: Path, out: Path, tools: Path) -> list:
    """PDF-копия DjVu: страницы — картинки (ddjvu → TIFF; чёрно-белая остаётся чёрно-белой), текстовый слой
    (djvutxt) — невидимым текстом. Пишется во временный файл и ставится на место целиком. → предупреждения."""
    import pymupdf
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = Path(tempfile.mkdtemp(prefix="djvu_", dir=out.parent))
    notes = []
    try:
        shutil.copyfile(path, tmp / "src.djvu")
        pages_text = parse_djvutxt(_djvu_text(tools, tmp))
        pdf = _djvu_images(tools, tmp)
        with pdf:
            if pages_text and len(pages_text) != pdf.page_count:
                notes.append(DJVU_PAGES_SKIPPED)
                pages_text = []
            font = pymupdf.Font("helv")         # встроенный шрифт MuPDF: кириллица, в том числе казахские буквы
            for page, tp in zip(pdf, pages_text):
                if tp:
                    _add_text_layer(page, tp, font)
            # предупреждения — в самой копии: готовая копия (при «Пересоздать индекс») показывает их снова
            pdf.set_metadata({"producer": "ntd-tool", "keywords": _NOTES_KEY + json.dumps(notes, ensure_ascii=True)})
            pdf.save(tmp / "copy.pdf", garbage=3, deflate=True)
        os.replace(tmp / "copy.pdf", out)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return notes


def _copy_notes(copy: Path) -> list:
    """Предупреждения, записанные в PDF-копию при её создании (djvu_to_pdf)."""
    import pymupdf
    try:
        with pymupdf.open(copy) as d:
            kw = (d.metadata or {}).get("keywords") or ""
        return [str(x) for x in json.loads(kw[len(_NOTES_KEY):])] if kw.startswith(_NOTES_KEY) else []
    except Exception:
        return []


def extract_djvu(path: Path, opts, progress=None, extract_pdf=None) -> dict:
    """DjVu → PDF-копия (по отпечатку файла; готовая берётся как есть) → extract_pdf. В результате "copy" —
    путь к копии: окно открывает её («Открыть копию на стр. N») и рисует по ней участки страниц."""
    from ntd_registry import file_sha256
    tools, problem = find_djvulibre(getattr(opts, "djvulibre", "") or "")
    try:
        kind = djvu_kind(path)
    except OSError as e:
        raise NtdError(NO_ACCESS + _detail(e))
    if not kind:
        raise NtdError(NOT_DJVU)
    if kind == "indirect":
        raise NtdError(DJVU_INDIRECT.format(name=path.name))
    if tools is None:
        raise NeedProgram(problem)
    # папка копий — рядом с индексом; без неё — во временной папке, но никогда не в папке библиотеки
    folder = Path(getattr(opts, "copies", "") or (Path(tempfile.gettempdir()) / f"ntd_{COPIES_DIR}"))
    copy = folder / f"{file_sha256(path)}.pdf"
    notes = djvu_to_pdf(path, copy, tools) if not copy.is_file() else _copy_notes(copy)
    try:
        import dataclasses
        pdf_opts = dataclasses.replace(opts, page_is_scan=True) if dataclasses.is_dataclass(opts) else opts
        res = extract_pdf(copy, pdf_opts, progress)
    except NtdError:
        copy.unlink(missing_ok=True)                 # испорченную копию — заново в следующий раз
        raise
    res["copy"] = str(copy)
    res["warnings"] = [DJVU_COPY_NOTE] + notes + res["warnings"]
    return res


# ---------------------------------------------------------------------------
# Старый Word (.doc): установленный Microsoft Word сохраняет копию .docx (спецификация 12, раздел В)
# ---------------------------------------------------------------------------
DOC_EXTS = (".doc",)
DOC_SOURCE = "документ .doc, прочитан через Word: номера автонумерации — авто, сверить с оригиналом"
WORD_TIMEOUT = 120           # с на один файл — значение [formats] word_timeout по умолчанию
_AS_DOCX = "откройте файл в Word, сохраните как .docx, а .doc уберите из папки библиотеки"
NO_WORD = f"нужен Microsoft Word — на этом компьютере его нет. Или {_AS_DOCX}"
WORD_POLICY = ("Word не запустить из программы: PowerShell на этом компьютере ограничен политикой ({mode}) — "
               f"{_AS_DOCX}")
WORD_START = f"Microsoft Word не запустился ({{detail}}) — проверьте, что Word открывается сам; или {_AS_DOCX}"
DOC_PASSWORD = ("документ Word защищён паролем — снимите пароль в Word (Файл → Сведения → Защита документа) "
                "или сохраните копию без пароля")
DOC_TIMEOUT = ("Word не ответил за {sec} с — файл пропущен (документы, которые вы открыли в Word сами, не тронуты). "
               "Откройте файл в Word: не задаёт ли он вопросов? Время ожидания — [formats] word_timeout")
DOC_FAILED = f"Word не смог открыть или сохранить файл ({{detail}}) — {_AS_DOCX}"
COPY_BUSY = ("копию .docx не удалось поставить на место: файл занят другой программой ({detail}) — повторите "
             f"ещё раз; не поможет — {_AS_DOCX}")
COPY_BUSY_WAIT = 10.0         # с: сколько ждать, пока только что сохранённую копию отпустит Word или антивирус
DOC_COPY_NOTE = ("документ .doc прочитан через Word: копия .docx — в папке «копии_для_чтения» рядом с индексом, "
                 "номера автонумерации превращены в текст (авто) — сверить с оригиналом")
_WRONG_PASSWORD = "ntd-tool: no password"     # заведомо неверный пароль: файл с паролем не откроется без окна
WORD_FACTORY = "New-Object -ComObject Word.Application"

# Сценарий PowerShell: свой экземпляр Word на всю индексацию. Строки запроса и ответа — латиницей (Base64 UTF-8):
# русские и казахские пути не зависят от кодировки консоли. Запрос: «откуда<TAB>куда»; пустая строка — конец.
# Ответ: BEFORE <номера процессов Word для программ до запуска своего>, затем READY <номера своего Word> |
# NOWORD <Base64 причины> | POLICY <режим>; на файл — OK | ERR <код> <Base64>.
WORD_SCRIPT = r"""
if ($ExecutionContext.SessionState.LanguageMode -ne 'FullLanguage') {
  'POLICY ' + $ExecutionContext.SessionState.LanguageMode; exit
}
$ErrorActionPreference = 'Stop'
function Say([string]$s) { [Console]::Out.WriteLine($s); [Console]::Out.Flush() }
function B64([string]$s) { [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($s)) }
function UnB64([string]$s) { [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($s)) }
# Close и Quit без сохранения. У настоящего Word в Windows PowerShell 5.1 их аргумент — только по ссылке ([ref]),
# иначе ошибка «should be a System.Management.Automation.PSReference» (рабочий ПК, 15.12.2026)
function NoSave($obj, [string]$what) { try { [void]$obj.$what(0) } catch { [void]$obj.$what([ref]0) } }
# Word, запущенный программой (COM), — с ключом /Automation; Word, который открыл человек, — без него
function Words { @(Get-CimInstance Win32_Process -Filter "Name='WINWORD.EXE'" -ErrorAction SilentlyContinue |
  Where-Object { $_.CommandLine -match '/Automation' } | ForEach-Object { [int]$_.ProcessId }) }
$before = Words
Say ('BEFORE ' + ($before -join ','))
try {
  $word = __FACTORY__
  $word.Visible = $false
  $word.DisplayAlerts = 0              # wdAlertsNone: никаких окон с вопросами
  $word.AutomationSecurity = 3         # msoAutomationSecurityForceDisable: макросы выключены
} catch {
  Say ('NOWORD ' + (B64 $_.Exception.Message))
  if ($word -ne $null) { try { NoSave $word 'Quit' } catch { } }
  exit
}
$mine = @(Words | Where-Object { $before -notcontains $_ })
Say ('READY ' + ($mine -join ','))
$m = [Type]::Missing
$pw = '__PASSWORD__'
while ($true) {
  $line = [Console]::In.ReadLine()
  if ([string]::IsNullOrEmpty($line)) { break }
  $parts = $line.Split("`t")
  $doc = $null
  $answer = 'OK'
  try {
    # Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, PasswordDocument, PasswordTemplate, Revert,
    #      WritePasswordDocument, WritePasswordTemplate, Format, Encoding, Visible)
    $doc = $word.Documents.Open((UnB64 $parts[0]), $false, $true, $false, $pw, $pw, $false, $m, $m, $m, $m, $false)
    [void]$doc.ConvertNumbersToText()  # номера автонумерации — текстом (меняется только копия)
    $doc.SaveAs2((UnB64 $parts[1]), 12)  # wdFormatXMLDocument (.docx)
  } catch {
    $e = $_.Exception
    while ($e.InnerException -ne $null) { $e = $e.InnerException }
    $answer = 'ERR ' + $e.HResult + ' ' + (B64 $e.Message)
  } finally {
    # Сначала закрыть документ: пока он открыт, Word держит сохранённую копию, и программа не может её забрать
    if ($doc -ne $null) { try { NoSave $doc 'Close' } catch { } }
  }
  Say $answer
}
# Документ, который человек открыл двойным щелчком, мог попасть в этот Word: тогда Word не закрываем, а показываем
try { if ($word.Documents.Count -eq 0) { NoSave $word 'Quit' } else { $word.Visible = $true } } catch { }
"""


_PASSWORD_HRESULT = -2146822880       # 0x800A1520 — ошибка Word 5408 «пароль неверный» (сверить на рабочем ПК)
KILL_NEW_WORD = r"""
$before = @(__BEFORE__)
Get-CimInstance Win32_Process -Filter "Name='WINWORD.EXE'" -ErrorAction SilentlyContinue |
  Where-Object { $_.CommandLine -match '/Automation' -and $before -notcontains [int]$_.ProcessId } |
  ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
"""


def _kill_new_automation_word(before: list) -> None:
    """Word не ответил при запуске (окно активации, первый запуск): закрыть Word, который запущен для программ
    (/Automation) после снимка before, — то есть свой. Word, который открыл человек, не трогается."""
    if os.name != "nt":
        return
    from ntd_window.windows import powershell
    try:
        powershell(KILL_NEW_WORD.replace("__BEFORE__", ",".join(str(int(x)) for x in before) or ""), timeout=60)
    except Exception:
        pass


def find_word() -> str:
    """"" — Microsoft Word есть (зарегистрирован в Windows для запуска из программ); иначе — что сделать."""
    if os.name != "nt":
        return NO_WORD
    import winreg
    try:
        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID").Close()
        return ""
    except OSError:
        return NO_WORD


def word_script(factory: str = WORD_FACTORY) -> str:
    """Сценарий PowerShell для Word; factory — как получить Word (в автотестах Windows — подмена без Word)."""
    return WORD_SCRIPT.replace("__FACTORY__", factory).replace("__PASSWORD__", _WRONG_PASSWORD)


def _b64(s: str) -> bytes:
    import base64
    return base64.b64encode(s.encode("utf-8"))


def _unb64(s: str) -> str:
    import base64
    try:
        return base64.b64decode(s).decode("utf-8", "replace")
    except ValueError:
        return s


class WordSession:
    """Свой экземпляр Word на всю индексацию (один сценарий PowerShell на пачку .doc). Не ответил за timeout
    секунд — сценарий и свой Word закрываются принудительно, следующий файл запускает Word заново."""

    def __init__(self, timeout: int = WORD_TIMEOUT, cmd: list | None = None, factory: str = WORD_FACTORY):
        self.timeout, self.cmd, self.factory = max(1, int(timeout)), cmd, factory
        self.proc, self.pids, self.err = None, [], []

    def _command(self) -> list:
        if self.cmd:
            return self.cmd
        import base64
        enc = base64.b64encode(word_script(self.factory).encode("utf-16-le")).decode("ascii")
        return ["powershell.exe", "-NoProfile", "-NonInteractive", "-STA", "-EncodedCommand", enc]

    def start(self) -> None:
        import queue
        import threading
        try:
            self.proc = subprocess.Popen(self._command(), stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                                         stderr=subprocess.PIPE, creationflags=_NO_WINDOW)
        except OSError as e:
            raise NeedProgram(WORD_START.format(detail=f"PowerShell не запустился: {e}"))
        self.lines = queue.Queue()

        def pump(stream, put, text):
            for raw in iter(stream.readline, b""):
                put(raw.decode("ascii", "replace").strip() if text else raw)
            put(None)
        threading.Thread(target=pump, args=(self.proc.stdout, self.lines.put, True), daemon=True).start()
        threading.Thread(target=pump, args=(self.proc.stderr, self.err.append, False), daemon=True).start()
        before = None
        try:
            word, _, rest = self._answer().partition(" ")
            if word == "BEFORE":
                before = [int(x) for x in rest.split(",") if x.strip().isdigit()]
                word, _, rest = self._answer().partition(" ")
        except NtdError as e:               # PowerShell не ответил или завершился до ответа — Word «не запустился»
            hung = str(e).startswith("Word не ответил")
            if hung and before is not None:
                _kill_new_automation_word(before)
            raise NeedProgram(WORD_START.format(detail=f"не ответил за {self.timeout} с" if hung else self._why()))
        if word == "READY":
            self.pids = [int(x) for x in rest.split(",") if x.strip().isdigit()]
            return
        self.close()
        if word == "POLICY":
            raise NeedProgram(WORD_POLICY.format(mode=rest or "?"))
        raise NeedProgram(WORD_START.format(detail=_unb64(rest)[:200] if word == "NOWORD" else self._why()))

    def _why(self) -> str:
        import time
        from ntd_window.windows import _decode_any, ps_error
        if self.proc is not None:
            try:
                self.proc.wait(timeout=5)
            except subprocess.TimeoutExpired:
                pass
        for _ in range(50):                        # поток чтения ошибок дочитывает их после завершения процесса
            if None in self.err:
                break
            time.sleep(0.02)
        raw = b"".join(x for x in self.err if x)
        return ps_error(_decode_any(raw)) or "PowerShell завершился без ответа"

    def _answer(self) -> str:
        import queue
        try:
            line = self.lines.get(timeout=self.timeout)
        except queue.Empty:
            self.kill()
            raise NtdError(DOC_TIMEOUT.format(sec=self.timeout))
        if line is None:                                       # PowerShell завершился
            self.kill()
            raise NtdError(DOC_FAILED.format(detail=self._why()))
        return line

    def alive(self) -> bool:
        return self.proc is not None and self.proc.poll() is None

    def convert(self, src: Path, dst: Path) -> None:
        """src (.doc) → dst (.docx). Ошибка Word — NtdError с причиной и советом."""
        try:
            self.proc.stdin.write(_b64(str(src)) + b"\t" + _b64(str(dst)) + b"\n")
            self.proc.stdin.flush()
        except OSError:
            self.kill()
            raise NtdError(DOC_FAILED.format(detail=self._why()))
        word, _, rest = self._answer().partition(" ")
        if word == "OK":
            return
        code, _, msg = rest.partition(" ")
        msg = _unb64(msg).strip()
        low = msg.lower()
        if code.strip() == str(_PASSWORD_HRESULT) or "парол" in low or "password" in low:
            raise NtdError(DOC_PASSWORD)
        raise NtdError(DOC_FAILED.format(detail=(msg or rest)[:200]))

    def close(self) -> None:
        """Обычное завершение: Word закрывается сам (без сохранения — файлы библиотеки не меняются)."""
        if self.proc is None:
            return
        try:
            self.proc.stdin.write(b"\n")
            self.proc.stdin.close()
            self.proc.wait(timeout=60)
        except (OSError, ValueError, subprocess.TimeoutExpired):
            self.kill()
        self.proc = None

    def kill(self) -> None:
        """Принудительно: сценарий и только свой Word (по номерам процессов, которые появились при его запуске)."""
        import signal
        if self.proc is not None:
            try:
                self.proc.kill()
                self.proc.wait(timeout=10)
            except (OSError, subprocess.TimeoutExpired):
                pass
        for pid in self.pids:
            try:
                os.kill(pid, signal.SIGTERM)                   # в Windows — TerminateProcess
            except OSError:
                pass
        self.proc, self.pids = None, []


_WORD: WordSession | None = None
_WORD_BROKEN: list = []       # Word не запустился в этой индексации: остальные .doc — сразу в «Не прочитаны»
_AT_EXIT: list = []


def _word_session(timeout: int) -> WordSession:
    global _WORD
    if _WORD_BROKEN:
        raise NeedProgram(_WORD_BROKEN[0])
    if _WORD is None or not _WORD.alive():
        if not _AT_EXIT:
            import atexit
            _AT_EXIT.append(atexit.register(close_word))
        _WORD = None
        session = WordSession(timeout)
        try:
            session.start()
        except NeedProgram as e:
            _WORD_BROKEN.append(str(e))
            raise
        _WORD = session
    return _WORD


def close_word() -> None:
    """Закрыть свой Word после индексации (ntd_index вызывает в конце; при выходе — ещё раз, на всякий случай)."""
    global _WORD
    _WORD_BROKEN.clear()
    if _WORD is not None:
        _WORD.close()
        _WORD = None


_TMP_SEQ = itertools.count(1)


def _replace_when_free(tmp: Path, out: Path) -> None:
    """tmp → out. В Windows только что сохранённый файл ещё несколько мгновений может держать другая программа
    (Word, антивирус) — ждать до COPY_BUSY_WAIT секунд; дольше — понятная причина вместо ошибки Windows."""
    import time
    end = time.monotonic() + COPY_BUSY_WAIT
    while True:
        try:
            os.replace(tmp, out)
            return
        except PermissionError as e:
            if time.monotonic() >= end:
                raise NtdError(COPY_BUSY.format(detail=e.strerror or e))
            time.sleep(0.2)


def doc_to_docx(path: Path, out: Path, timeout: int = WORD_TIMEOUT) -> None:
    """Копия .docx через Word: во временный файл рядом, затем на место целиком."""
    out.parent.mkdir(parents=True, exist_ok=True)
    # своё имя на каждый перевод: индексация и сравнение не мешают друг другу, а файл, который прошлая неудача
    # оставила занятым, не мешает следующему
    tmp = out.with_name(f"{out.stem}.{os.getpid()}.{next(_TMP_SEQ)}.tmp.docx")
    try:
        _word_session(timeout).convert(path.resolve(), tmp.resolve())
        _replace_when_free(tmp, out)
    finally:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass                                  # ещё занят — уберёт полное обновление индекса (prune_copies)


def extract_doc(path: Path, opts, progress=None, extract_docx=None) -> dict:
    """.doc → копия .docx (по отпечатку файла; готовая берётся как есть, Word не нужен) → extract_docx."""
    from ntd_registry import file_sha256
    try:
        sha = file_sha256(path)
    except OSError as e:
        raise NtdError(NO_ACCESS + _detail(e))
    folder = Path(getattr(opts, "copies", "") or (Path(tempfile.gettempdir()) / f"ntd_{COPIES_DIR}"))
    copy = folder / f"{sha}.docx"
    if not copy.is_file():
        problem = find_word()
        if problem:
            raise NeedProgram(problem)
        doc_to_docx(path, copy, getattr(opts, "word_timeout", WORD_TIMEOUT) or WORD_TIMEOUT)
    try:
        res = extract_docx(copy, opts, progress)
    except Exception as e:
        copy.unlink(missing_ok=True)                 # испорченную копию — заново в следующий раз
        raise NtdError(DOC_FAILED.format(detail=f"копия .docx не читается: {str(e)[:200]}"))
    res["copy"] = str(copy)
    # номера автонумерации Word превратил в текст; где осталась автонумерация (например, в надписях), — предупреждение
    # DOCX «автонумерация не извлекается» остаётся
    keep = _has_auto_numbers(copy)
    res["warnings"] = [DOC_COPY_NOTE] + [w for w in res["warnings"] if keep or not w.startswith("DOCX: автонумерация")]
    return res


_NUM_ID_RE = re.compile(rb'<w:numId w:val="(\d+)"')
_STYLE_RE = re.compile(rb'<w:style\b[^>]*w:styleId="([^"]+)"[^>]*>(.*?)</w:style>', re.S)
_PARA_RE = re.compile(rb"<w:p\b.*?</w:p>", re.S)
_PSTYLE_RE = re.compile(rb'<w:pStyle w:val="([^"]+)"')


def _has_auto_numbers(docx_path: Path) -> bool:
    """Есть ли в .docx абзацы с автонумерацией: свой номер списка (numId ≠ 0) или стиль с нумерацией без отмены.
    Не прочитался — считаем, что есть (предупреждение лишним не бывает)."""
    try:
        with zipfile.ZipFile(docx_path) as z:
            body = z.read("word/document.xml")
            styles = z.read("word/styles.xml") if "word/styles.xml" in z.namelist() else b""
    except (OSError, KeyError, zipfile.BadZipFile):
        return True
    numbered = {m.group(1) for m in _STYLE_RE.finditer(styles)
                if any(n != b"0" for n in _NUM_ID_RE.findall(m.group(2)))}
    for p in _PARA_RE.finditer(body):
        ids = _NUM_ID_RE.findall(p.group(0))
        if ids:
            if any(n != b"0" for n in ids):
                return True
            continue
        st = _PSTYLE_RE.search(p.group(0))
        if st and st.group(1) in numbered:
            return True
    return False
