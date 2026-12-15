# -*- coding: utf-8 -*-
"""
ntd_formats.py — чтение новых форматов (спецификация 12)
========================================================

Excel (.xlsx, .xlsm — openpyxl; .xls — xlrd): фрагмент — строка листа, значения непустых ячеек слева направо
через « | ». Место — «лист «Таблица 1», строка 12»; заголовки над строкой — имя листа, строки над таблицей
и шапка столбцов (шапку программа определяет сама — авто). Макросы не выполняются: читаются только значения
ячеек; у формулы — значение, которое Excel записал в файл при последнем сохранении.

Здесь же — какие похожие форматы программа не читает и что с ними сделать (список «Не прочитаны»).

ntd_index.extract_document только выбирает, кому отдать файл; разбор PDF, DOCX и TXT — в ntd_index.py.
"""
from __future__ import annotations

import datetime as _dt
import io
import re
import warnings
import zipfile
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

from ntd_common import NtdError

EXCEL_EXTS = (".xlsx", ".xlsm", ".xls")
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
    Список «Не прочитаны» (спецификация 12): файлы, которые не открылись (таблица failed), и файлы, которые
    программа не читает (таблица unread). [{name, relpath, root, path, reason, kind}] по пути в библиотеке.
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
