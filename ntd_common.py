# -*- coding: utf-8 -*-
"""
ntd_common.py — общие функции набора «Поиск по НТД»
===================================================

Этот файл отдельно не запускают: его используют остальные скрипты.

Что здесь:
  • чтение настроек из config.ini;
  • база индекса SQLite с полнотекстовым поиском FTS5;
  • русская морфология: слова приводятся к основе (стемминг Snowball),
    поэтому «склада», «складов», «складом» находятся по слову «склад»;
  • разбор поисковых запросов и подсветка совпадений;
  • разделы библиотеки (папки первого уровня) и выбор, где искать;
  • поиск обозначений документов (СП РК, СН РК, ГОСТ, приказы и т. п.);
  • реестр статусов документов (реестр_НТД.xlsx).
"""
from __future__ import annotations

import configparser
import datetime as _dt
import functools
import json
import os
import re
import shutil
import sqlite3
import sys
import webbrowser
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

TOOL_DIR = Path(__file__).resolve().parent
SCHEMA_VERSION = "1"


# ---------------------------------------------------------------------------
# Консоль Windows
# ---------------------------------------------------------------------------
def setup_console() -> None:
    """Русский/казахский текст и цвета в терминале Windows без ошибок."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")
        except Exception:
            pass
    if os.name == "nt":
        os.system("")  # включает цветной вывод (ANSI) в консоли Windows


# ---------------------------------------------------------------------------
# Настройки (config.ini)
# ---------------------------------------------------------------------------
@dataclass
class Settings:
    config_path: Path
    library: list
    index_db: Path
    results_dir: Path
    tables_dir: Path
    registry: Path
    extensions: tuple
    ocr_enabled: bool
    ocr_languages: str
    tessdata_cfg: str
    ocr_dpi: int
    ocr_bad_text_layer: bool
    tables_enabled: bool
    max_results: int
    report_images: int
    open_report: bool
    web_port: int = 8765
    web_app_window: bool = True
    library_raw: list = field(default_factory=list)   # папки библиотеки, как записаны в config.ini
    etalon: Path = TOOL_DIR / "эталон_поиска.xlsx"      # эталонный набор вопросов (спецификация 00)


def resolve_path(p: str) -> Path:
    """Путь из config.ini: абсолютный — как есть, относительный — от папки скриптов."""
    p = os.path.expandvars(os.path.expanduser(p.strip().strip('"').strip("'")))
    path = Path(p)
    return path if path.is_absolute() else (TOOL_DIR / path)


CONFIG_EXAMPLE = "config.example.ini"


def ensure_config(path: Path) -> Path:
    """
    Первый запуск: config.ini создаётся копией шаблона config.example.ini.
    В репозитории лежит только шаблон, поэтому новая версия программы, распакованная
    поверх старой, ваши настройки не затирает. Возвращает файл, из которого читать настройки.
    """
    if path.exists():
        return path
    example = path.with_name(CONFIG_EXAMPLE)
    if not example.exists():
        return path
    try:
        shutil.copyfile(example, path)
        return path
    except OSError:          # папка только для чтения — читаем шаблон, config.ini создастся при сохранении
        return example


def load_settings(config_path=None) -> Settings:
    path = Path(config_path) if config_path else TOOL_DIR / "config.ini"
    src = path if config_path else ensure_config(path)
    cp = configparser.ConfigParser(interpolation=None)
    if src.exists():
        cp.read(src, encoding="utf-8-sig")

    def g(sec, key, default=""):
        v = cp.get(sec, key, fallback=default)
        return (v if v is not None else default).strip()

    def gb(sec, key, default):
        v = g(sec, key, "yes" if default else "no").lower()
        return v in ("yes", "да", "true", "1", "on", "вкл")

    def gi(sec, key, default):
        try:
            return int(g(sec, key, str(default)))
        except ValueError:
            return default

    library_raw = [x.strip().strip('"').strip("'") for x in g("paths", "library").split("|")]
    library_raw = [x for x in library_raw if x]
    library = [resolve_path(x) for x in library_raw]
    exts = tuple(
        "." + e.strip().lower().lstrip(".")
        for e in g("index", "extensions", "pdf, docx, txt").split(",")
        if e.strip()
    )
    return Settings(
        config_path=path,
        library=library,
        index_db=resolve_path(g("paths", "index_db", "ntd_index.sqlite")),
        results_dir=resolve_path(g("paths", "results", "results")),
        tables_dir=resolve_path(g("paths", "tables", "tables")),
        registry=resolve_path(g("paths", "registry", "реестр_НТД.xlsx")),
        extensions=exts or (".pdf",),
        ocr_enabled=gb("ocr", "enabled", True),
        ocr_languages=g("ocr", "languages", "rus+kaz+eng") or "rus+eng",
        tessdata_cfg=g("ocr", "tessdata", ""),
        ocr_dpi=max(150, min(600, gi("ocr", "dpi", 300))),
        ocr_bad_text_layer=gb("ocr", "bad_text_layer", True),
        tables_enabled=gb("index", "tables", True),
        max_results=max(5, gi("search", "max_results", 50)),
        report_images=max(0, gi("search", "report_images", 20)),
        open_report=gb("search", "open_report", True),
        web_port=max(1024, min(65000, gi("web", "port", 8765))),
        web_app_window=gb("web", "app_window", True),
        library_raw=library_raw,
        etalon=resolve_path(g("eval", "etalon", "эталон_поиска.xlsx") or "эталон_поиска.xlsx"),
    )


# ---------------------------------------------------------------------------
# OCR: где лежат файлы языков Tesseract
# ---------------------------------------------------------------------------
def find_tessdata(st: Settings):
    """Ищет папку с *.traineddata. Возвращает (папка | None, [языки])."""
    candidates = []
    if st.tessdata_cfg:
        candidates.append(resolve_path(st.tessdata_cfg))
    candidates.append(TOOL_DIR / "tessdata")
    if os.environ.get("TESSDATA_PREFIX"):
        candidates.append(Path(os.environ["TESSDATA_PREFIX"]))
    candidates += [
        Path(r"C:\Program Files\Tesseract-OCR\tessdata"),
        Path(r"C:\Program Files (x86)\Tesseract-OCR\tessdata"),
        Path(os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tessdata")),
        Path("/usr/share/tesseract-ocr/5/tessdata"),
        Path("/usr/share/tesseract-ocr/4.00/tessdata"),
        Path("/usr/share/tessdata"),
        Path("/usr/local/share/tessdata"),
    ]
    for c in candidates:
        try:
            if c.is_dir():
                langs = sorted(p.stem for p in c.glob("*.traineddata"))
                if langs:
                    return c, langs
        except OSError:
            continue
    return None, []


def ocr_plan(st: Settings):
    """Решает, можно ли делать OCR. Возвращает (вкл, языки, папка_tessdata, пояснение)."""
    if not st.ocr_enabled:
        return False, "", None, "OCR выключен в config.ini"
    td, langs = find_tessdata(st)
    if not td:
        return False, "", None, ("не найдены файлы языков Tesseract (*.traineddata) — "
                                 "OCR сканов не выполняется (см. README, раздел «OCR»)")
    want = [x.strip() for x in st.ocr_languages.split("+") if x.strip()]
    have = [x for x in want if x in langs]
    missing = [x for x in want if x not in langs]
    if not have:
        return False, "", str(td), (f"в папке {td} нет файлов для языков {'+'.join(want)}; "
                                    f"найдены: {', '.join(langs)}")
    note = f"OCR: языки {'+'.join(have)}, папка {td}"
    if missing:
        note += f" (нет файлов для: {', '.join(missing)})"
    return True, "+".join(have), str(td), note


# ---------------------------------------------------------------------------
# Морфология: приведение слов к основе
# ---------------------------------------------------------------------------
try:
    import snowballstemmer

    _RU = snowballstemmer.stemmer("russian")
    _EN = snowballstemmer.stemmer("english")
except ImportError:  # без библиотеки поиск работает по точным формам слов
    _RU = _EN = None

WORD_RE = re.compile(r"\w+")
_CYR_RE = re.compile(r"[а-яёәғқңөұүһі]")


@functools.lru_cache(maxsize=300_000)
def norm_token(tok: str) -> str:
    """Слово → нормализованная основа: «Складов» → «склад», «ёмкость» → «емкост»."""
    t = tok.lower().replace("ё", "е")
    if _RU is None or t.isdigit():
        return t
    if _CYR_RE.search(t):
        return _RU.stemWord(t)
    if t.isascii() and t.isalpha():
        return _EN.stemWord(t)
    return t


def stem_text(text: str) -> str:
    return " ".join(norm_token(m.group()) for m in WORD_RE.finditer(text))


# ---------------------------------------------------------------------------
# База индекса
# ---------------------------------------------------------------------------
SCHEMA_SQL = """
CREATE TABLE IF NOT EXISTS meta(key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS docs(
    id INTEGER PRIMARY KEY,
    path TEXT UNIQUE NOT NULL,
    root TEXT, relpath TEXT, name TEXT, title TEXT, ext TEXT,
    size INTEGER, mtime INTEGER,
    pages INTEGER, chunks INTEGER, tables INTEGER,
    ocr_pages INTEGER, images_no_text INTEGER,
    indexed_at TEXT, warnings TEXT);
CREATE TABLE IF NOT EXISTS chunks(
    id INTEGER PRIMARY KEY,
    doc_id INTEGER NOT NULL,
    seq INTEGER,
    page INTEGER, page_end INTEGER,
    clause TEXT,
    kind TEXT,
    text TEXT,
    spans TEXT);
CREATE INDEX IF NOT EXISTS ix_chunks_doc ON chunks(doc_id, seq);
CREATE TABLE IF NOT EXISTS pages(
    doc_id INTEGER, page INTEGER, chars INTEGER, ocr TEXT,
    images INTEGER, images_no_text INTEGER, tables INTEGER,
    PRIMARY KEY(doc_id, page));
CREATE TABLE IF NOT EXISTS images(
    doc_id INTEGER, page INTEGER, x0 REAL, y0 REAL, x1 REAL, y1 REAL, status TEXT);
CREATE INDEX IF NOT EXISTS ix_images_doc ON images(doc_id);
CREATE TABLE IF NOT EXISTS failed(
    path TEXT PRIMARY KEY, size INTEGER, mtime INTEGER, error TEXT, at TEXT);
"""
FTS_SQL = ("CREATE VIRTUAL TABLE IF NOT EXISTS chunks_fts USING fts5("
           "stems, tokenize = 'unicode61 remove_diacritics 0')")


class NtdError(Exception):
    """Понятная пользователю ошибка (печатается без технических подробностей)."""


def fts5_available() -> bool:
    try:
        con = sqlite3.connect(":memory:")
        con.execute("CREATE VIRTUAL TABLE t USING fts5(x)")
        con.close()
        return True
    except sqlite3.OperationalError:
        return False


def connect_db(st: Settings, create: bool = False, rebuild: bool = False) -> sqlite3.Connection:
    if not create and not st.index_db.exists():
        raise NtdError("Индекс ещё не создан. Сначала запустите индексацию: python ntd_index.py")
    if not fts5_available():
        raise NtdError("В этой сборке Python нет SQLite FTS5 (полнотекстовый поиск). "
                       "Установите Python с python.org или из Microsoft Store.")
    st.index_db.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(st.index_db, timeout=30)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA journal_mode=WAL")
    if rebuild:
        for t in ("chunks_fts", "chunks", "pages", "images", "docs", "failed", "meta"):
            con.execute(f"DROP TABLE IF EXISTS {t}")
        con.commit()
    if create:
        con.executescript(SCHEMA_SQL)
        con.execute(FTS_SQL)
        row = con.execute("SELECT value FROM meta WHERE key='schema'").fetchone()
        if row is None:
            con.execute("INSERT INTO meta(key, value) VALUES('schema', ?)", (SCHEMA_VERSION,))
        elif row[0] != SCHEMA_VERSION:
            con.close()
            raise NtdError("Индекс создан другой версией скриптов. "
                           "Запустите полную переиндексацию: python ntd_index.py --force")
        con.commit()
    return con


def delete_doc(con: sqlite3.Connection, doc_id: int) -> None:
    con.execute("DELETE FROM chunks_fts WHERE rowid IN (SELECT id FROM chunks WHERE doc_id=?)", (doc_id,))
    for t in ("chunks", "pages", "images"):
        con.execute(f"DELETE FROM {t} WHERE doc_id=?", (doc_id,))
    con.execute("DELETE FROM docs WHERE id=?", (doc_id,))


def latest_indexed(con) -> str:
    """Самая поздняя дата индексации (в базе хранится как «дд.мм.гггг чч:мм»)."""
    best, best_s = None, ""
    for (v,) in con.execute("SELECT DISTINCT indexed_at FROM docs WHERE indexed_at IS NOT NULL"):
        try:
            d = _dt.datetime.strptime(v, "%d.%m.%Y %H:%M")
        except (TypeError, ValueError):
            continue
        if best is None or d > best:
            best, best_s = d, v
    return best_s


def spans_list(spans_json: str):
    """JSON {страница: [x0,y0,x1,y1]} → [(страница, (x0,y0,x1,y1)), ...] по порядку."""
    if not spans_json:
        return []
    try:
        d = json.loads(spans_json)
    except ValueError:
        return []
    return sorted(((int(k), tuple(v)) for k, v in d.items()), key=lambda x: x[0])


# ---------------------------------------------------------------------------
# Разделы библиотеки
# ---------------------------------------------------------------------------
# Раздел — папка первого уровня внутри папки библиотеки (general, oil…). Документы, лежащие прямо
# в папке библиотеки, — раздел с именем самой этой папки. Раздел определяется по пути документа
# в индексе (docs.root + первая папка docs.relpath), поэтому схема индекса не меняется.
# Ключ раздела — «<папка библиотеки>::<папка раздела>»: одинаковые имена в разных папках не путаются.
_PATH_SEP_RE = re.compile(r"[\\/]")


def section_folder(relpath: str) -> str:
    """Первая папка пути внутри библиотеки; "" — документ лежит прямо в папке библиотеки."""
    parts = _PATH_SEP_RE.split(relpath or "", maxsplit=1)
    return parts[0] if len(parts) > 1 else ""


def _folder_name(path: str) -> str:
    """Имя последней папки пути: «C:\\ai\\norm» → «norm»; у корня диска — сам путь."""
    return _PATH_SEP_RE.split(path.rstrip("\\/"))[-1] or path


def _fold(s: str) -> str:
    return (s or "").strip().casefold().replace("ё", "е")


def list_sections(con, library=None) -> list:
    """
    Разделы по документам индекса — по порядку папок библиотеки (library), внутри — по алфавиту.
    Элемент: key, name (название для показа), path (папка раздела), root, folder, docs, chunks, ids.
    Если у разделов из разных папок одинаковое имя, название — «папка/раздел»; если и так
    совпадает — полный путь к папке раздела.
    """
    groups = {}
    for r in con.execute("SELECT id, root, relpath, chunks FROM docs ORDER BY id"):
        root, folder = r["root"] or "", section_folder(r["relpath"])
        key = f"{root}::{folder}"
        g = groups.get(key)
        if g is None:
            g = groups[key] = {"key": key, "root": root, "folder": folder, "docs": 0, "chunks": 0, "ids": [],
                               "name": folder or _folder_name(root),
                               "path": os.path.join(root, folder) if folder else root}
        g["docs"] += 1
        g["chunks"] += r["chunks"] or 0
        g["ids"].append(r["id"])
    secs = list(groups.values())
    for level in (1, 2):
        seen = {}
        for s in secs:
            seen.setdefault(_fold(s["name"]), []).append(s)
        for same in seen.values():
            if len(same) < 2:
                continue
            for s in same:
                if level == 2:
                    s["name"] = s["path"]
                elif s["folder"]:
                    s["name"] = f"{_folder_name(s['root'])}/{s['folder']}"
    order = {str(p): i for i, p in enumerate(library or [])}
    secs.sort(key=lambda s: (order.get(s["root"], len(order)), _fold(s["root"]), _fold(s["name"])))
    return secs


def match_sections(sections: list, wanted) -> tuple:
    """
    Выбрать разделы по ключам или названиям (без учёта регистра, ё = е). Имя папки подходит ко всем
    разделам с таким именем: «general» — это и «norm/general», и «other/general».
    Возвращает (выбранные разделы по порядку списка, названия, которых нет).
    """
    chosen, unknown = set(), []
    for w in wanted or []:
        w = str(w).strip()
        if not w:
            continue
        f = _fold(w)
        hit = ([s["key"] for s in sections if s["key"] == w]
               or [s["key"] for s in sections if _fold(s["name"]) == f]
               or [s["key"] for s in sections if _fold(s["folder"] or _folder_name(s["root"])) == f])
        if hit:
            chosen.update(hit)
        else:
            unknown.append(w)
    return [s for s in sections if s["key"] in chosen], unknown


def section_doc_ids(con, wanted, sections=None) -> tuple:
    """
    Разделы (ключи или названия) → (id документов, названия, которых нет).
    Ничего не выбрано — (None, []): искать во всей библиотеке.
    """
    if not [w for w in (wanted or []) if str(w).strip()]:
        return None, []
    found, unknown = match_sections(sections if sections is not None else list_sections(con), wanted)
    return sorted(i for s in found for i in s["ids"]), unknown


def section_label(key: str) -> str:
    """Название раздела по его ключу «папка библиотеки::подпапка» — для сообщений (ключ людям не показываем)."""
    key = str(key or "")
    if "::" not in key:
        return key
    root, folder = key.rsplit("::", 1)
    return folder or _folder_name(root)


def section_names(sections: list) -> str:
    """«general (214), oil (37)» — для подсказок в терминале."""
    return ", ".join(f"{s['name']} ({s['docs']})" for s in sections) or "нет (индекс пуст)"


# ---------------------------------------------------------------------------
# Поисковые запросы
# ---------------------------------------------------------------------------
@dataclass
class Query:
    fts: str = ""                                  # выражение для FTS5 MATCH
    stems: set = field(default_factory=set)        # основы слов — для подсветки
    prefixes: list = field(default_factory=list)   # префиксы (слово*) — для подсветки
    regex: object = None                           # re.Pattern или None
    doc_filter: str = ""
    clause: str = ""
    errors: list = field(default_factory=list)

    def is_empty(self) -> bool:
        return not (self.fts or self.regex or self.clause)


_TOKEN_RE = re.compile(r'[^\s"]+:"[^"]*"|"[^"]*"|\S+')
_OR_WORDS = {"или", "or", "|"}


def _term_to_fts(tok: str, q: Query):
    phrase = len(tok) >= 2 and tok.startswith('"') and tok.endswith('"')
    raw = tok.strip('"')
    prefix = (not phrase) and raw.endswith("*")
    raw = raw.rstrip("*")
    words = WORD_RE.findall(raw)
    if not words:
        return None
    stems = [norm_token(w) for w in words]
    if len(stems) == 1:
        if prefix:
            q.prefixes.append(stems[0])
            return f'"{stems[0]}"*'
        q.stems.add(stems[0])
        return f'"{stems[0]}"'
    q.stems.update(stems)            # несколько слов — ищем как фразу подряд
    return '"' + " ".join(stems) + '"'


def parse_query(text: str = "", regex: str | None = None, doc: str | None = None,
                clause: str | None = None) -> Query:
    """
    Синтаксис:
      слова через пробел     — все слова в одном фрагменте (с учётом окончаний);
      "несколько слов"       — точная фраза подряд;
      слово ИЛИ слово        — любое из слов;
      -слово                 — исключить фрагменты с этим словом;
      начало*                — слова, начинающиеся так;
      док:"СП РК 2.02"       — искать только в документах с таким текстом в имени;
      п:4.2.3                — пункт с таким номером (и его подпункты);
      re: выражение          — поиск по регулярному выражению (числа, шаблоны).
    """
    q = Query(doc_filter=(doc or "").strip(), clause=(clause or "").strip().rstrip("."))
    s = (text or "").strip()
    m = re.match(r"^(?:re|рег|regex)\s*:\s*(.+)$", s, re.I | re.S)
    if m:
        regex = m.group(1).strip()
        s = ""
    groups, negs, pending_or = [], [], False
    for tok in _TOKEN_RE.findall(s):
        low = tok.lower()
        if low in _OR_WORDS:
            pending_or = True
            continue
        if low.startswith(("док:", "doc:")):
            q.doc_filter = tok.split(":", 1)[1].strip().strip('"')
            continue
        if low.startswith(("п:", "пункт:", "cl:")):
            q.clause = tok.split(":", 1)[1].strip().strip('"').rstrip(".")
            continue
        neg = tok.startswith("-") and len(tok) > 1
        if neg:
            tok = tok[1:]
        expr = _term_to_fts(tok, q)
        if not expr:
            continue
        if neg:
            negs.append(expr)
        elif pending_or and groups:
            groups[-1].append(expr)
        else:
            groups.append([expr])
        pending_or = False
    if groups:
        q.fts = " AND ".join(g[0] if len(g) == 1 else "(" + " OR ".join(g) + ")" for g in groups)
        if negs:
            q.fts += " NOT " + (negs[0] if len(negs) == 1 else "(" + " OR ".join(negs) + ")")
    elif negs:
        q.errors.append("Запрос не может состоять только из исключений (-слово). Добавьте искомые слова.")
    if regex:
        try:
            q.regex = re.compile(regex, re.I)
        except re.error as e:
            q.errors.append(f"Ошибка в регулярном выражении: {e}")
    return q


def highlight_ranges(text: str, q: Query):
    """Позиции (начало, конец) совпадений в исходном тексте — для подсветки."""
    out = []
    if q.stems or q.prefixes:
        for m in WORD_RE.finditer(text):
            t = norm_token(m.group())
            if t in q.stems or any(t.startswith(p) for p in q.prefixes):
                out.append((m.start(), m.end()))
    if q.regex is not None:
        out.extend((m.start(), m.end()) for m in q.regex.finditer(text) if m.end() > m.start())
    out.sort()
    merged = []
    for a, b in out:
        if merged and a <= merged[-1][1]:
            merged[-1] = (merged[-1][0], max(merged[-1][1], b))
        else:
            merged.append((a, b))
    return merged


def token_matcher(q: Query, text_for_regex: str = ""):
    """Функция «подходит ли слово» — для подсветки слов на картинке страницы."""
    stems, prefixes = set(q.stems), list(q.prefixes)
    if q.regex is not None and text_for_regex:
        for m in q.regex.finditer(text_for_regex):
            stems.update(norm_token(w) for w in WORD_RE.findall(m.group()))

    def ok(word: str) -> bool:
        for w in WORD_RE.findall(word):
            t = norm_token(w)
            if t in stems or any(t.startswith(p) for p in prefixes):
                return True
        return False
    return ok


def make_snippet(text: str, ranges, width: int = 600):
    """Окно текста вокруг самого «плотного» места совпадений. Возвращает (начало, конец)."""
    if len(text) <= width:
        return 0, len(text)
    if not ranges:
        return 0, width
    best, best_start = -1, 0
    for a, _ in ranges:
        start = max(0, a - width // 4)
        cnt = sum(1 for x, y in ranges if x >= start and y <= start + width)
        if cnt > best:
            best, best_start = cnt, start
    start = best_start
    end = min(len(text), start + width)
    # не резать слова
    while start > 0 and text[start - 1].isalnum():
        start -= 1
    while end < len(text) and text[end].isalnum():
        end += 1
    return start, end


# ---------------------------------------------------------------------------
# Обозначения документов: СП РК, СН РК, ГОСТ, законы, приказы
# ---------------------------------------------------------------------------
_D = r"[-‐‑‒–—]"
_NUMSEQ = rf"\d+(?:\.\d+)*\*?(?:{_D}\d+(?:\.\d+)*\*?){{0,3}}"
_NB = r"(?<![А-ЯЁA-Zа-яё])"   # слева не буква
_ORG = r"(?:ISO|IEC|EN|ИСО|МЭК|IEEE|ASTM|DIN|BS|NFPA)"
_ORGS = rf"{_ORG}(?:\s?/\s?{_ORG})*"
_YEARS = r"(?:\s?:\s?\d{4})?(?:\s?\+\s?A\d+\s?:\s?\d{4})*(?:\s?/\s?\d{4})?"

# (тип, выражение, пометка для проверки)
REF_PATTERNS = [
    ("НТД РК", rf"{_NB}(?:СНиП|СН|СП|РДС|РД|МСН|МСП|НТП|СТ|ПР)\s?РК\s(?:ГОСТ\s?(?:Р\s)?)?(?:{_ORGS}\s?)?{_NUMSEQ}{_YEARS}", ""),
    ("ГОСТ Р", rf"{_NB}ГОСТ\s?Р\s(?:{_ORGS}\s)?{_NUMSEQ}{_YEARS}",
     "национальный стандарт РФ — проверить, применяется ли в РК"),
    ("ГОСТ", rf"{_NB}ГОСТ\s(?!Р\s)(?:{_ORGS}\s)?{_NUMSEQ}{_YEARS}",
     "межгосударственный стандарт — подтвердить статус в РК"),
    ("МСН/МСП", rf"{_NB}(?:МСН|МСП)\s(?!РК){_NUMSEQ}", "межгосударственный документ — подтвердить статус в РК"),
    ("СНиП", rf"{_NB}СНиП\s(?!РК)(?:[IVX]+{_D})?{_NUMSEQ}",
     "советский/российский СНиП — проверить применимость в РК"),
    ("СП (РФ?)", rf"{_NB}СП\s(?!РК)\d+\.\d+(?:\.\d+)*",
     "по виду — свод правил РФ; проверить применимость в РК"),
    ("ТР ТС/ЕАЭС", r"ТР\s(?:ТС|ЕАЭС)\s\d{3}/\d{4}", ""),
    ("ПУЭ", r"(?<![А-ЯЁA-Zа-яё])ПУЭ(?![А-ЯЁA-Zа-яё])", "уточнить редакцию, действующую в РК"),
    ("Закон РК", r"Закон(?:а|ом|е|у)?\sРеспублики\sКазахстан(?:\sот\s\d{1,2}\s[а-я]+\s\d{4}\sгода)?"
                 r"(?:\s№\s?[\w\-–/]+)?(?:\s«[^»]{3,200}»)?", ""),
    ("Кодекс РК", r"(?:[А-ЯЁ][а-яё]+\s)?[Кк]одекс(?:а|ом|е|у)?\sРеспублики\sКазахстан(?:\s«[^»]{3,200}»)?", ""),
    ("Приказ", r"[Пп]риказ(?:ом|а|у|е)?\s[^.;]{0,200}?\sот\s\d{1,2}(?:\s[а-я]+\s|\.\d{2}\.)\d{4}"
               r"(?:\sгода|\s?г\.)?\s?№\s?[\w\-–/]+", ""),
    ("Постановление", r"[Пп]остановлени(?:ем|е|я|ю)\sПравительства\sРеспублики\sКазахстан\sот\s\d{1,2}"
                      r"\s[а-я]+\s\d{4}\sгода\s№\s?\d+", ""),
]
_REF_RES = [(kind, re.compile(rx), flag) for kind, rx, flag in REF_PATTERNS]


def normalize_designation(s: str) -> str:
    s = re.sub(r"\s+", " ", s.strip())
    s = re.sub(_D, "-", s)
    s = re.sub(r"\s*([-:/+])\s*", r"\1", s)
    s = re.sub(r"№\s*", "№ ", s)
    s = re.sub(r"(СНиП|СН|СП|РДС|РД|МСН|МСП|НТП|СТ|ПР)\s?РК(?=\s)", r"\1 РК", s)   # «СПРК» после OCR
    s = re.sub(r"ГОСТ\s?Р(?=\s)", "ГОСТ Р", s)                                      # «ГОСТР» после OCR
    # падежи в начале: «Законом …» → «Закон …», «приказом …» → «Приказ …»
    s = re.sub(r"^[Зз]акон(?:а|ом|е|у)?\b", "Закон", s)
    s = re.sub(r"^[Пп]риказ(?:ом|а|у|е)?\b", "Приказ", s)
    s = re.sub(r"^[Пп]остановлени(?:ем|е|я|ю)\b", "Постановление", s)
    s = re.sub(r"\b[Кк]одекс(?:а|ом|е|у)?\b", "Кодекс", s)
    return s.rstrip(" .,;:")


def find_designations(text: str):
    """Обозначения документов в тексте: [(нормализованное, тип, пометка, начало, конец)]."""
    flat = re.sub(r"\s+", " ", text)   # переносы строк внутри обозначения не мешают
    found = []
    for kind, rx, flag in _REF_RES:
        for m in rx.finditer(flat):
            found.append((m.start(), m.end(), kind, flag, m.group()))
    found.sort(key=lambda x: (x[0], -(x[1] - x[0])))
    out, last_end = [], -1
    for a, b, kind, flag, raw in found:
        if a < last_end:      # перекрывается с более длинным найденным
            continue
        out.append((normalize_designation(raw), kind, flag, a, b))
        last_end = b
    return out


def designation_base(desig: str) -> str:
    """«СП РК 2.02-101-2014» → «СП РК 2.02-101» (без года — для поиска других редакций)."""
    return re.sub(r"-\d{4}\*?(?:[:/+].*)?$", "", desig)


def norm_name_for_match(s: str) -> str:
    s = s.replace("_", " ")
    return normalize_designation(s).upper()


# ---------------------------------------------------------------------------
# Реестр статусов документов
# ---------------------------------------------------------------------------
REG_HEADERS = ["Файл (путь в библиотеке)", "Обозначение (определено автоматически — проверить)",
               "Статус в РК", "Дата проверки статуса", "Чем подтверждён статус (источник)",
               "Примечание", "Наличие файла"]
REG_STATUSES = "действует,отменён,заменён,изменён,не проверен"


def read_registry(st: Settings) -> dict:
    """{путь в библиотеке (нижний регистр): {status, date, source, note}}."""
    if not st.registry.exists():
        return {}
    try:
        import openpyxl
        wb = openpyxl.load_workbook(st.registry, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        out = {}
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i == 0 or not row or not row[0]:
                continue
            vals = [("" if v is None else str(v).strip()) for v in (list(row) + [""] * 7)[:7]]
            d = vals[3]
            if d[:10].count("-") == 2 and " " in d:   # дата из Excel → только дата
                d = d[:10]
            out[vals[0].lower()] = {"designation": vals[1], "status": vals[2], "date": d,
                                    "source": vals[4], "note": vals[5]}
        wb.close()
        return out
    except Exception as e:  # реестр открыт/повреждён — поиск всё равно работает
        print(f"(Не удалось прочитать реестр {st.registry.name}: {e})")
        return {}


def doc_labels(name: str, title: str, entry):
    """Подпись документа: (главная — имя файла, дополнительная — обозначение).

    Обозначение, найденное программой в тексте, может оказаться обозначением документа,
    на который ссылаются, поэтому главной подписью всегда служит имя файла. Обозначение,
    исправленное вами в реестре (без пометки «(авто)»), показывается как подтверждённое.
    """
    stem = Path(name).stem
    d = (entry or {}).get("designation", "")
    if d and not d.endswith("(авто)"):
        return stem, ("" if d == stem else f"обозначение: {d}")
    if title and title != stem:
        return stem, f"обозначение по тексту (авто, проверить): {title}"
    return stem, ""


def status_info(entry):
    """→ (уровень: ok | bad | warn | unknown, подпись)."""
    if not entry or not entry.get("status"):
        return "unknown", "статус не проверен"
    s = entry["status"].lower()
    extra = ", ".join(x for x in (entry.get("date"), entry.get("source")) if x)
    label = entry["status"] + (f" ({extra})" if extra else "")
    if any(w in s for w in ("отмен", "утрат", "не действ", "заменён", "заменен")):
        return "bad", label
    if s.startswith("действ"):
        return "ok", label
    if "не провер" in s:
        return "unknown", label
    return "warn", label


def _registry_human_data(row) -> bool:
    """В строке реестра есть то, что вписал человек: статус, дата, источник, примечание, проверенное обозначение."""
    vals = [("" if c.value is None else str(c.value).strip()) for c in row[1:6]] + [""] * 5
    return any(vals[1:5]) or (vals[0] != "" and not vals[0].endswith("(авто)"))


def rename_registry_rows(st: Settings, renames: dict) -> dict:
    """
    Путь документа в библиотеке стал другим (изменился список папок библиотеки): перенести его строки реестра
    на новый путь, чтобы не потерять статус, который вписал человек. renames — {старый путь: новый}.

    Все переносы делаются разом (цепочки и обмены путями не зависят от порядка). Строка не переносится («конфликт»,
    документ остаётся на старом пути), если:
      «строка» — на новом пути уже есть строка с данными человека: решает человек, оставив в реестре одну строку;
      «два»    — на этот путь переезжают сразу два документа;
      «очередь» — на новом пути строка документа, который сам пока остаётся на месте: переедет следом за ним.
    Пустые строки, оставшиеся на новом пути от прошлых запусков, очищаются (не удаляются: иначе ссылки и
    объединённые ячейки Excel съехали бы на соседние строки). → {"moved": сколько документов,
    "conflicts": [(старый, новый, причина)], "error": "" или почему реестр не сохранить — тогда не перенесено ничего}.
    """
    out = {"moved": 0, "conflicts": [], "error": ""}
    ren = {str(o): str(n) for o, n in (renames or {}).items() if str(o).lower() != str(n).lower()}
    if not ren or not st.registry.exists():
        return out
    try:
        import openpyxl
        from openpyxl.cell.cell import MergedCell
    except ImportError:          # без openpyxl реестр не читается вовсе — статусы и так не показываются
        return out
    try:
        wb = openpyxl.load_workbook(st.registry)
    except Exception as e:  # noqa: BLE001 — реестр занят или повреждён: перенос откладываем, а не теряем
        out["error"] = f"реестр {st.registry.name} не открылся ({e.__class__.__name__})"
        return out
    ws = wb.worksheets[0]
    rows = {}
    for row in ws.iter_rows(min_row=2):
        key = str(row[0].value or "").strip().lower()
        if key:
            rows.setdefault(key, []).append(row)
    olds = {o.lower(): (o, n) for o, n in ren.items() if o.lower() in rows}
    go = set(olds)

    def blocked(o, targets) -> str:
        t = olds[o][1].lower()
        if targets[t] > 1:
            return "два"         # на один путь переезжают два документа
        if t in go:
            return ""            # строки на новом пути сами уезжают
        if t in olds:
            return "очередь"     # там строка документа, который сам остаётся на месте
        return "строка" if any(_registry_human_data(r) for r in rows.get(t, [])) else ""

    why = {}
    while True:                  # убираем конфликты, пока набор переносов не перестанет меняться
        targets = Counter(olds[o][1].lower() for o in go)
        bad = {o: b for o in go if (b := blocked(o, targets))}
        if not bad:
            break
        why.update(bad)
        go -= set(bad)
    out["conflicts"] = [(*olds[o], why[o]) for o in sorted(set(olds) - go)]
    if not go:
        return out
    stale = [r for o in go if olds[o][1].lower() not in go for r in rows.get(olds[o][1].lower(), [])]
    for o in go:
        for r in rows[o]:
            r[0].value = olds[o][1]
    for r in stale:              # пустые строки на новом пути (данных человека в них нет — проверено выше)
        for c in r:
            if not isinstance(c, MergedCell):
                c.value = None
                c.hyperlink = None
    try:
        wb.save(st.registry)
    except PermissionError:
        out["error"] = f"реестр {st.registry.name} нельзя сохранить (открыт в Excel или только для чтения)"
        out["conflicts"] = []
        return out
    out["moved"] = len(go)
    return out


def update_registry(st: Settings, docs) -> str:
    """Добавляет в реестр новые документы, отмечает исчезнувшие файлы. Данные пользователя не трогает."""
    try:
        import openpyxl
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.worksheet.datavalidation import DataValidation
    except ImportError:
        return "реестр не обновлён: нет библиотеки openpyxl"
    present = {d["relpath"].lower(): d for d in docs}
    if st.registry.exists():
        wb = openpyxl.load_workbook(st.registry)
        ws = wb.worksheets[0]
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Реестр"
        ws.append(REG_HEADERS)
        for c in ws[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DDEBF7")
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for col, w in zip("ABCDEFG", (55, 34, 14, 14, 40, 30, 16)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
        dv = DataValidation(type="list", formula1=f'"{REG_STATUSES}"', allow_blank=True)
        dv.add("C2:C5000")
        ws.add_data_validation(dv)
    seen, added, missing = set(), 0, 0
    for row in ws.iter_rows(min_row=2):
        key = str(row[0].value or "").strip().lower()
        if not key:
            continue
        seen.add(key)
        cell = row[6] if len(row) > 6 else ws.cell(row=row[0].row, column=7)
        if key in present:
            if cell.value != "есть":
                cell.value = "есть"
        else:
            cell.value = "файл не найден"
            missing += 1
    for key, d in sorted(present.items()):
        if key not in seen:
            title, stem = d.get("title") or "", Path(d["relpath"]).stem
            ws.append([d["relpath"], f"{title} (авто)" if title and title != stem else "",
                       "", "", "", "", "есть"])
            added += 1
    try:
        st.registry.parent.mkdir(parents=True, exist_ok=True)
        wb.save(st.registry)
    except PermissionError:
        return (f"реестр НЕ обновлён: файл {st.registry.name} открыт в Excel или доступен только для чтения — "
                f"закройте его (или снимите «только чтение») и запустите индексацию ещё раз")
    msg = f"реестр {st.registry.name}: добавлено {added}"
    if missing:
        msg += f", файлов не найдено {missing}"
    return msg


# ---------------------------------------------------------------------------
# Мелочи
# ---------------------------------------------------------------------------
def safe_filename(s: str, maxlen: int = 60) -> str:
    s = re.sub(r"[^\w\s.\-]", "_", s, flags=re.U)
    s = re.sub(r"\s+", " ", s).strip(" ._")
    return (s[:maxlen].rstrip(" ._") or "запрос")


def now_stamp() -> str:
    return _dt.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")


def now_human() -> str:
    return _dt.datetime.now().strftime("%d.%m.%Y %H:%M")


def open_file(path: Path) -> None:
    try:
        if os.name == "nt":
            os.startfile(str(path))  # type: ignore[attr-defined]
        else:
            webbrowser.open(Path(path).resolve().as_uri())
    except Exception:
        pass


def pdf_link(path: str, page: int | None = None) -> str:
    try:
        uri = Path(path).absolute().as_uri()
    except ValueError:
        return ""
    return uri + (f"#page={page}" if page else "")


ANSI_HL, ANSI_DIM, ANSI_BOLD, ANSI_RED, ANSI_GREEN, ANSI_RESET = (
    "\x1b[1;30;43m", "\x1b[2m", "\x1b[1m", "\x1b[31m", "\x1b[32m", "\x1b[0m")
