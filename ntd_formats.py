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


def _rel(path: str, library) -> str:
    """Путь файла внутри папки библиотеки (внешняя папка — первой, как в ntd_index.collect_files)."""
    p = Path(path)
    for root in sorted(library or [], key=lambda r: len(Path(r).parts)):
        try:
            return str(p.relative_to(root))
        except ValueError:
            continue
    return str(p)


def unread_files(con, library=None) -> list:
    """
    Список «Не прочитаны» (спецификация 12): файлы, которые не открылись (таблица failed), и файлы, которые
    программа не читает (таблица unread). [{name, relpath, path, reason, kind}] по имени файла.
    """
    out = [{"path": r["path"], "reason": r["error"] or "", "kind": "error"}
           for r in con.execute("SELECT path, error FROM failed")]
    out += [{"path": r["path"], "reason": r["reason"] or "", "kind": r["kind"] or ""}
            for r in con.execute("SELECT path, reason, kind FROM unread")]
    for x in out:
        x["name"], x["relpath"] = Path(x["path"]).name, _rel(x["path"], library)
    return sorted(out, key=lambda x: (x["relpath"].casefold(), x["kind"]))


# ---------------------------------------------------------------------------
# Excel: пометки и сообщения
# ---------------------------------------------------------------------------
EXCEL_SOURCE = "ячейки Excel — сверить с оригиналом"
EXCEL_NUMBERS = "ячейки Excel: числа — по формату ячейки (авто), сверить с оригиналом"
EXCEL_PICTURES = "картинки, диаграммы и надписи в Excel не читаются — смотреть оригинал"
EXCEL_PICTURES_XLS = "картинки, диаграммы и надписи в файлах .xls не читаются и не проверяются — смотреть оригинал"
NO_VALUE = "[формула без сохранённого значения — откройте файл в Excel и сохраните]"
HIDDEN_SHEET, HIDDEN_ROW, HIDDEN_COL = "скрытый лист", "скрытая строка", "скрытый столбец"
PASSWORD = "файл Excel защищён паролем — снимите пароль в Excel или сохраните копию без пароля"
NOT_EXCEL = "не удалось открыть файл Excel — файл повреждён или это не Excel"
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


def _fmt_section(fmt: str) -> str:
    """Первая часть формата числа без текста в кавычках, цвета и условий: '0.00" м";[Red]-0.00' → '0.00'."""
    return _QUOTED_RE.sub("", (fmt or "General").split(";", 1)[0])


def _decimals(sec: str):
    """Знаков после запятой по формату: '0.00' → 2, '0' → 0, общий формат (General) → None."""
    m = re.search(r"[0#?]\.([0#?]+)", sec)
    if m:
        return len(m.group(1))
    return 0 if re.search(r"[0#?]", sec) else None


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
    """Число по формату ячейки (авто): дробная часть через запятую, проценты и знаки после запятой — по формату."""
    sec = _fmt_section(fmt)
    dec = _decimals(sec)
    if "%" in sec:
        v *= 100
        s = f"{v:.{dec}f}" if dec is not None else _general(v)
        return s.replace(".", ",") + "%"
    s = f"{v:.{dec}f}" if dec is not None and "E" not in sec.upper() else _general(v)
    if s.startswith("-") and float(s.replace(",", ".")) == 0:
        s = s[1:]                                           # «-0» → «0»
    return s.replace(".", ",")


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
        if v.time() == _dt.time(0) and not _has_time(fmt):
            return v.strftime("%d.%m.%Y")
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
class Sheet:
    """Лист, прочитанный любой библиотекой: строки [(номер строки, [(номер столбца, текст)])], скрытое."""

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
        place = f"лист «{sh.name}», строка {r}" + (f", п. {clause}" if clause else "")
        out.append({"seq": start_seq + len(out), "clause": clause, "kind": "text", "page": 0, "page_end": 0,
                    "text": text, "spans": "", "place": place, "heads": [h for h in heads if h],
                    "note": ", ".join(notes)})
    return out


def _read_openpyxl(path: Path) -> tuple:
    """(.xlsx, .xlsm) → (листы, формул без значения, есть ли картинки и надписи)."""
    import openpyxl
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")              # предупреждения openpyxl о непонятных ему частях файла
        try:
            data = path.read_bytes()       # из памяти: openpyxl судит о формате по расширению, а мы — по содержимому
            wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
            formulas = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=False)
        except Exception as e:
            raise NtdError(f"{NOT_EXCEL} ({e})")
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            drawings = any(n.startswith(("xl/drawings/", "xl/charts/", "xl/comments")) or
                           re.match(r"xl/comments\d*\.xml$", n) for n in z.namelist())
    except (OSError, zipfile.BadZipFile):
        drawings = True
    no_value, sheets = 0, []
    for ws in wb.worksheets:
        fcells = set()
        try:
            for row in formulas[ws.title].iter_rows():
                for c in row:
                    if getattr(c, "data_type", None) == "f":
                        fcells.add((c.row, c.column))
        except Exception:
            pass
        sh = Sheet(ws.title, ws.sheet_state != "visible")
        for k, d in ws.row_dimensions.items():
            if d.hidden:
                sh.hidden_rows.add(k)
        for d in ws.column_dimensions.values():
            if d.hidden and d.min:
                sh.hidden_cols.update(range(d.min, (d.max or d.min) + 1))
        for row in ws.iter_rows():
            cells, kinds = [], []
            for c in row:
                v = c.value
                if v is None and (c.row, c.column) in fcells:
                    t = NO_VALUE
                    no_value += 1
                else:
                    t = cell_text(v, c.number_format)
                if t:
                    cells.append((c.column, t))
                    kinds.append("s" if isinstance(v, str) else "n")
            if cells:
                sh.rows.append((row[0].row, cells, kinds))
        sheets.append(sh)
    formulas.close()
    return sheets, no_value, drawings


def _read_xlrd(path: Path) -> tuple:
    """(.xls) → (листы, 0, есть ли картинки — неизвестно: True). Формулы в .xls хранят значение всегда."""
    try:
        import xlrd
    except ImportError:
        raise NtdError(NO_XLRD)
    try:
        try:
            book = xlrd.open_workbook(str(path), formatting_info=True, on_demand=True)
        except NotImplementedError:                  # редкие старые версии .xls — без форматов
            book = xlrd.open_workbook(str(path), on_demand=True)
    except xlrd.XLRDError as e:
        if "encrypt" in str(e).lower():
            raise NtdError(PASSWORD)
        raise NtdError(f"{NOT_EXCEL} ({e})")
    except Exception as e:
        raise NtdError(f"{NOT_EXCEL} ({e})")
    sheets = []
    try:
        for i in range(book.nsheets):
            s = book.sheet_by_index(i)
            sh = Sheet(s.name, bool(getattr(s, "visibility", 0)))
            sh.hidden_rows = {r + 1 for r, info in getattr(s, "rowinfo_map", {}).items() if info.hidden}
            sh.hidden_cols = {c + 1 for c, info in getattr(s, "colinfo_map", {}).items() if info.hidden}
            for r in range(s.nrows):
                cells, kinds = [], []
                for c in range(s.ncols):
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
            head = f.read(8)
    except OSError as e:
        raise NtdError(f"файл не читается ({e})")
    if head.startswith(_ZIP):
        sheets, no_value, drawings = _read_openpyxl(path)
        xls = False
    elif head == _OLE:
        if path.suffix.lower() != ".xls" and _ENCRYPTED in path.read_bytes():
            raise NtdError(PASSWORD)
        sheets, no_value, drawings = _read_xlrd(path)
        xls = True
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
