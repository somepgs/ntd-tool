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
import threading
import time
import webbrowser
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import NamedTuple

TOOL_DIR = Path(__file__).resolve().parent
SCHEMA_VERSION = "12"  # 2 — отпечатки файлов (спецификация 07); 3 — заголовки и полное место (11.2);
#                        4 — сокращения «(далее – …)» из текста (11.3);
#                        5 — основы по исправленным буквам-двойникам (02.1); 6 — ссылки фрагмента, таблица refs (02.5);
#                        7 — слова текста для подсказок при опечатках, таблица vocab (02.6);
#                        8 — язык фрагмента, chunks.lang (02.7); 9 — величины фрагмента, таблица measures (02.8);
#                        10 — Excel: пометка фрагмента chunks.note, список «Не прочитаны» — таблица unread (спец. 12);
#                        11 — DjVu: путь к PDF-копии для чтения, docs.copy (спец. 12);
#                        12 — скан с текстовым слоем: фрагменты вида «layer», pages.layer (спец. 03, 03.2)
# Номер версии программы (спецификация 09) — единственное место. Выпуск: «X.Y.Z», как раздел CHANGELOG.md.
# Между выпусками (ветка main): номер следующего выпуска с «.devN» — «непроверенная сборка».
APP_VERSION = "0.6.0.dev0"


def version_label(v: str = APP_VERSION) -> str:
    """Номер версии для окна, журнала и «Проверить установку»."""
    return f"{v} (непроверенная сборка)" if ".dev" in v else v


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
# Модели Tesseract по умолчанию (спецификация 03, 03.4; выбор по цифрам и решение владельца 17.12.2026 — ADR 0016):
# best — точнее, примерно в 3 раза медленнее, скачиваются один раз (ntd_check.py --download-tessdata best);
# fast — файлы в папке tessdata (идут с программой), запасной вариант, пока моделей best нет
OCR_MODELS_DEFAULT = "best"
# Папка моделей вне программы (vision.md, ADR 0005): новая версия, поставленная в новую папку, найдёт их сама
MODELS_DIR = Path(r"C:\ai\models") if os.name == "nt" else Path.home() / "ai" / "models"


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
    ocr_scan_text_layer: str = "keep"   # скан с текстовым слоем: keep — брать слой, reocr — свой OCR (03.2)
    ocr_models: str = OCR_MODELS_DEFAULT  # модели Tesseract: fast — в комплекте, best — точнее (03.4, ADR 0016)
    tessdata_best_cfg: str = ""          # папка моделей best; пусто — C:\ai\models\tessdata_best, tessdata_best рядом
    ocr_cache_cfg: str = ""              # папка кэша распознанного; пусто — %LOCALAPPDATA%\ntd-tool\ocr_cache, no — без (03.6)
    web_port: int = 8765
    web_app_window: bool = True
    library_raw: list = field(default_factory=list)   # папки библиотеки, как записаны в config.ini
    etalon: Path = TOOL_DIR / "эталон_поиска.xlsx"      # эталонный набор вопросов (спецификация 00)
    registry_backups: int = 20                          # сколько копий реестра хранить (спецификация 07)
    soft_share: float = 0.3     # мягкое совпадение: доля «веса» слов запроса в пункте (спецификация 11, 11.4)
    near: int = 3               # «упоминается»: не больше стольких слов между словами понятия (11.5)
    djvulibre: str = ""         # папка программы DjVuLibre; пусто — искать в обычных местах (спецификация 12)
    word_timeout: int = 120     # с: сколько ждать Word на один файл .doc (спецификация 12, требование 21)


def resolve_path(p: str) -> Path:
    """Путь из config.ini: абсолютный — как есть, относительный — от папки скриптов."""
    p = os.path.expandvars(os.path.expanduser(p.strip().strip('"').strip("'")))
    path = Path(p)
    return path if path.is_absolute() else (TOOL_DIR / path)


CONFIG_EXAMPLE = "config.example.ini"
DEFAULT_EXTENSIONS = "pdf, docx, doc, txt, xlsx, xlsm, xls, djvu, djv"   # [index] extensions по умолчанию (спец. 12)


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


def _ocr_models(v: str) -> str:
    v = v.strip().lower()
    return v if v in ("fast", "best") else OCR_MODELS_DEFAULT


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

    def gf(sec, key, default):
        try:
            return float(g(sec, key, str(default)).replace(",", "."))
        except ValueError:
            return default

    library_raw = [x.strip().strip('"').strip("'") for x in g("paths", "library").split("|")]
    library_raw = [x for x in library_raw if x]
    library = [resolve_path(x) for x in library_raw]
    exts = tuple(
        "." + e.strip().lower().lstrip(".")
        for e in g("index", "extensions", DEFAULT_EXTENSIONS).split(",")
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
        ocr_scan_text_layer="reocr" if g("ocr", "scan_text_layer", "keep").strip().lower() == "reocr" else "keep",
        ocr_models=_ocr_models(g("ocr", "models", OCR_MODELS_DEFAULT)),
        tessdata_best_cfg=g("ocr", "tessdata_best", ""),
        ocr_cache_cfg=g("ocr", "cache", ""),
        tables_enabled=gb("index", "tables", True),
        max_results=max(5, gi("search", "max_results", 50)),
        report_images=max(0, gi("search", "report_images", 20)),
        open_report=gb("search", "open_report", True),
        web_port=max(1024, min(65000, gi("web", "port", 8765))),
        web_app_window=gb("web", "app_window", True),
        library_raw=library_raw,
        etalon=resolve_path(g("eval", "etalon", "эталон_поиска.xlsx") or "эталон_поиска.xlsx"),
        registry_backups=max(1, gi("registry", "backups", 20)),
        soft_share=max(0.0, min(1.0, gf("search", "soft_share", 0.3))),
        near=max(0, min(50, gi("search", "near", 3))),
        djvulibre=g("formats", "djvulibre", ""),
        word_timeout=max(10, min(3600, gi("formats", "word_timeout", 120))),
    )


# ---------------------------------------------------------------------------
# OCR: где лежат файлы языков Tesseract
# ---------------------------------------------------------------------------
def _langs_in(c: Path) -> list:
    try:
        return sorted(p.stem for p in c.glob("*.traineddata")) if c.is_dir() else []
    except OSError:
        return []


def find_tessdata(st: Settings):
    """Ищет папку с *.traineddata (модели fast, идут с программой). Возвращает (папка | None, [языки])."""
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
        langs = _langs_in(c)
        if langs:
            return c, langs
    return None, []


def tessdata_best_dir(st: Settings) -> Path:
    """Куда класть и где искать модели best: [ocr] tessdata_best или C:\\ai\\models\\tessdata_best."""
    return resolve_path(st.tessdata_best_cfg) if st.tessdata_best_cfg else MODELS_DIR / "tessdata_best"


def find_tessdata_best(st: Settings):
    """Ищет модели best (спецификация 03, 03.4): папка из настройки или C:\\ai\\models\\tessdata_best, затем
    tessdata_best рядом со скриптами; сначала — папка, где есть все языки из настройки. Возвращает
    (папка | None, [языки])."""
    want = [x.strip() for x in st.ocr_languages.split("+") if x.strip()]
    found = [(c, _langs_in(c)) for c in dict.fromkeys((tessdata_best_dir(st), TOOL_DIR / "tessdata_best"))]
    found = [(c, langs) for c, langs in found if langs]
    for c, langs in found:
        if all(x in langs for x in want):
            return c, langs
    return found[0] if found else (None, [])


class OcrPlan(NamedTuple):
    """Можно ли делать OCR и чем: on, языки, папка файлов языков, пояснение для журнала и окна, модели (fast или
    best), warn — модели не те, что в настройке (best не найдены — распознаём fast)."""
    on: bool
    langs: str
    tessdata: str | None
    note: str
    models: str = ""
    warn: bool = False


def ocr_plan(st: Settings) -> OcrPlan:
    """Решает, можно ли делать OCR и какими моделями. Модели best не найдены — запасной вариант fast с пометкой."""
    if not st.ocr_enabled:
        return OcrPlan(False, "", None, "OCR выключен в config.ini")
    want = [x.strip() for x in st.ocr_languages.split("+") if x.strip()]
    fallback = ""
    if st.ocr_models == "best":
        td, langs = find_tessdata_best(st)
        missing = [x for x in want if x not in langs]
        if td and not missing:
            return OcrPlan(True, "+".join(want), str(td),
                           f"OCR: модели best (точнее, медленнее), языки {'+'.join(want)}, папка {td}", "best")
        why = f"нет файлов для {', '.join(missing)} в {td}" if td else f"нет папки {tessdata_best_dir(st)}"
        fallback = (f"модели best не найдены ({why}) — распознавание моделями fast; "
                    f"скачать: .venv\\Scripts\\python ntd_check.py --download-tessdata best")
    td, langs = find_tessdata(st)
    if not td:
        return OcrPlan(False, "", None, ("не найдены файлы языков Tesseract (*.traineddata) — "
                                         "OCR сканов не выполняется; скачать: python ntd_check.py --download-tessdata fast"))
    have = [x for x in want if x in langs]
    missing = [x for x in want if x not in langs]
    if not have:
        return OcrPlan(False, "", str(td), (f"в папке {td} нет файлов для языков {'+'.join(want)}; "
                                            f"найдены: {', '.join(langs)}"))
    note = f"OCR: модели fast, языки {'+'.join(have)}, папка {td}"
    if missing:
        note += f" (нет файлов для: {', '.join(missing)})"
    if fallback:
        note += f"; {fallback}"
    return OcrPlan(True, "+".join(have), str(td), note, "fast", bool(fallback))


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

# Буквы-двойники (спецификация 02, часть 02.1). OCR и неудачные PDF ставят в русские слова латинские буквы того же
# вида («склaд» с латинской «a», «CT PK» вместо «СТ РК»), а в номера законов — кириллицу вместо римских цифр
# («№ 188-У» вместо «№ 188-V»). Для индекса, подсветки и поиска обозначений текст исправляется буква в букву:
# длина та же, поэтому найденное по исправленному тексту точно ложится на исходный. Показывается — исходный.
_LAT2CYR = str.maketrans("ABCEHKMOPTXaceopxy", "АВСЕНКМОРТХасеорху")
_HOMO_RE = re.compile(r"\w*[ABCEHKMOPTXaceopxy]\w*")           # слово с латинской буквой-двойником
_CYR_ANY_RE = re.compile(r"[а-яёәғқңөұүһі]", re.I)
_DESIG_RK = {"СТ", "СН", "СП", "СНиП", "РДС", "РД", "МСН", "МСП", "НТП", "ПР"}   # «… РК» — нормативы РК
_DESIG_RK_RE = re.compile(r"(?<!\w)([A-ZА-ЯЁ][A-ZА-ЯЁи]{1,3})(\s?)([PР][KК])(?!\w)")   # «CT PK», «CH PK»
_TR_TS_RE = re.compile(r"(?<!\w)([TТ][PР])(\s)([TТ][CС])(?!\w)")                   # «TP TC 004/2011»
# номер закона: «№ 188-У» → «№ 188-V», «№ 242-ІV» → «№ 242-IV»; только если после замены — римское число
_LAW_NUM_RE = re.compile(r"(№\s?\d{1,5}\s?[-–]\s?)([УVІIХX]{1,6})(?!\w)")
_CYR2ROMAN = str.maketrans("УІХ", "VIX")
_ROMAN_RE = re.compile(r"(?=[IVX])X{0,3}(?:IX|IV|V?I{0,3})")


def _fix_word(w: str) -> str:
    """Латинские двойники в слове с кириллицей → кириллица: «склaд» → «склад», «ГOCT» → «ГОСТ»."""
    return w.translate(_LAT2CYR) if _CYR_ANY_RE.search(w) else w


def _fix_rk(m) -> str:
    first = m.group(1).translate(_LAT2CYR)
    return first + m.group(2) + m.group(3).translate(_LAT2CYR) if first in _DESIG_RK else m.group()


def _fix_law(m) -> str:
    num = m.group(2).translate(_CYR2ROMAN)
    return m.group(1) + num if num != m.group(2) and _ROMAN_RE.fullmatch(num) else m.group()


def normalize_text(text: str) -> str:
    """
    Текст для индекса, подсветки и поиска обозначений: латинские буквы-двойники в словах с кириллицей — кириллицей,
    «CT PK», «CH PK», «TP TC» — кириллицей, кириллица в римском номере закона («№ 188-У») — латиницей. Буква
    в букву: длина и позиции те же. Слова только из латиницы (IP54, CO2, ISO) не меняются.
    """
    if not text:
        return text
    out = _HOMO_RE.sub(lambda m: _fix_word(m.group()), text)
    out = _DESIG_RK_RE.sub(_fix_rk, out)
    out = _TR_TS_RE.sub(lambda m: m.group(1).translate(_LAT2CYR) + m.group(2) + m.group(3).translate(_LAT2CYR), out)
    return _LAW_NUM_RE.sub(_fix_law, out)


@functools.lru_cache(maxsize=300_000)
def norm_token(tok: str) -> str:
    """Слово → нормализованная основа: «Складов» → «склад», «ёмкость» → «емкост», «склaд» (латинская a) → «склад»."""
    t = _fix_word(tok).lower().replace("ё", "е")
    if _RU is None or t.isdigit():
        return t
    if _CYR_RE.search(t):
        return _RU.stemWord(t)
    if t.isascii() and t.isalpha():
        return _EN.stemWord(t)
    return t


def stem_text(text: str) -> str:
    """Текст → основы слов через пробел (для FTS5): по исправленным буквам-двойникам (02.1)."""
    return " ".join(norm_token(m.group()) for m in WORD_RE.finditer(normalize_text(text)))


def vocab_words(text: str) -> Counter:
    """
    Слова текста для подсказок при опечатках (спецификация 02, 02.6; таблица vocab): настоящие слова, а не основы —
    строчными, с исправленными буквами-двойниками, только из букв, от 3 до 40 букв.
    """
    return Counter(w for w in WORD_RE.findall(normalize_text(text or "").lower()) if 3 <= len(w) <= 40 and w.isalpha())


# Язык фрагмента (спецификация 02, часть 02.7). Казахский — если слов с казахскими буквами не меньше четверти
# слов кириллицей (от 3 букв). Отдельное казахское слово в русском тексте язык не меняет: «приказ № 68-НҚ»,
# «ИПС «Әділет»», «В-ІІа» (римская цифра с кириллической «І»), «гололҰдных» (так шрифт передал «ё»).
KK, RU = "kk", "ru"
LANG_NAMES = {KK: "каз", RU: "рус"}

# Пометки таблиц со страниц-сканов (chunks.note; спецификация 03, 03.3) — к «таблица, извлечена автоматически —
# сверить». По ним поиск говорит окну, откуда текст таблицы (поле scan у найденного места).
OCR_TABLE_NOTE = "распознана с картинки (OCR) — сверить с оригиналом"
LAYER_TABLE_NOTE = "из текстового слоя скана: распознан не программой, качество неизвестно — сверить с оригиналом"
KK_SHARE = 0.25
_KK_LETTER_RE = re.compile(r"[әғқңөұүһіҥҧӛ]", re.I)     # ҥ ҧ ӛ — так шрифты некоторых PDF передают ү, ұ, ө
_LANG_WORD_RE = re.compile(r"[^\W\d_]{3,}")
_LANG_CYR_RE = re.compile(r"[а-яёәғқңөұүһіҥҧӛ]", re.I)
_ROMAN_LIKE_RE = re.compile(r"[IІVXХ]+[a-zа-я]?")        # «ІІІа», «IІа» — римские цифры, а не казахские слова


def text_lang(text: str) -> str:
    """Язык фрагмента по казахским буквам (авто): KK — казахский, RU — русский и всё остальное."""
    words = [w for w in _LANG_WORD_RE.findall(text or "") if _LANG_CYR_RE.search(w) and not _ROMAN_LIKE_RE.fullmatch(w)]
    kk = sum(1 for w in words if _KK_LETTER_RE.search(w))
    return KK if kk and kk >= KK_SHARE * len(words) else RU


# Формы слова (спецификация 02, часть 02.2): словарь pymorphy3. У некоторых форм одного слова основы Snowball
# разные — «люди» и «человек», «молниезащита» и «молниезащите», «материалов» и «материала». Слово запроса ищется
# и по основам других своих форм. Нет библиотеки — поиск только по основе, как раньше.
_MORPH = None
_morph_failed = False
_MORPH_LOCK = threading.Lock()
_KAZ_RE = re.compile(r"[әғқңөұүһі]")
_RU_WORD_RE = re.compile(r"[а-яё]+")
FORM_POS = ("NOUN", "ADJF")             # существительные и прилагательные: у глаголов формы — уже другие слова
_OTHER_WORD = {"Supr", "Cmp2", "voct"}  # превосходная степень («высший»), звательная форма («человече»)


def _morph():
    """Анализатор pymorphy3 (загружается один раз, при первом поиске) или None, если библиотеки нет."""
    global _MORPH, _morph_failed
    if _MORPH is None and not _morph_failed:
        with _MORPH_LOCK:
            if _MORPH is None and not _morph_failed:
                try:
                    import pymorphy3
                    _MORPH = pymorphy3.MorphAnalyzer(lang="ru")
                except Exception:          # нет библиотеки или её словаря — поиск только по основе
                    _morph_failed = True
    return _MORPH


@functools.lru_cache(maxsize=20_000)
def word_forms(word: str) -> tuple:
    """
    Другие основы того же слова: ((основа, форма), …) — основы форм, которые отличаются от основы самого слова.
    Только известные словарю русские существительные и прилагательные; превосходная степень («высший»)
    и звательная форма — не формы, а другие слова. Казахские слова (ә ғ қ ң ө ұ ү һ і) форм не получают.
    """
    w = word.lower().replace("ё", "е")
    if not _RU_WORD_RE.fullmatch(w) or _KAZ_RE.search(w) or len(w) < 2:
        return ()
    m = _morph()
    if m is None or not m.word_is_known(w):
        return ()
    own, out, seen = norm_token(w), {}, set()
    for p in m.parse(w):
        pos = p.tag.POS
        if pos not in FORM_POS or (p.normal_form, pos) in seen or p.tag.grammemes & _OTHER_WORD:
            continue
        seen.add((p.normal_form, pos))
        for f in p.lexeme:
            if f.tag.POS != pos or f.tag.grammemes & _OTHER_WORD:
                continue
            s = norm_token(f.word)
            if s != own and len(s) > 1:
                out.setdefault(s, f.word)
    return tuple(out.items())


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
    indexed_at TEXT, warnings TEXT,
    copy TEXT);
CREATE TABLE IF NOT EXISTS chunks(
    id INTEGER PRIMARY KEY,
    doc_id INTEGER NOT NULL,
    seq INTEGER,
    page INTEGER, page_end INTEGER,
    clause TEXT,
    kind TEXT,
    text TEXT,
    spans TEXT,
    place TEXT,                 -- полное место: «Приложение 1, п. 47» (авто, спецификация 11, 11.2)
    heads TEXT,                 -- заголовки над фрагментом, JSON-список (снаружи внутрь)
    lang TEXT,                  -- язык фрагмента: kk — казахский, ru — остальные (авто, спецификация 02, 02.7)
    note TEXT);                 -- пометка фрагмента: «скрытая строка» и т. п. (Excel, спецификация 12)
CREATE INDEX IF NOT EXISTS ix_chunks_doc ON chunks(doc_id, seq);
CREATE TABLE IF NOT EXISTS pages(
    doc_id INTEGER, page INTEGER, chars INTEGER, ocr TEXT,
    images INTEGER, images_no_text INTEGER, tables INTEGER,
    layer INTEGER,              -- 1 — скан с текстовым слоем программы сканирования (спецификация 03, 03.2)
    PRIMARY KEY(doc_id, page));
CREATE TABLE IF NOT EXISTS images(
    doc_id INTEGER, page INTEGER, x0 REAL, y0 REAL, x1 REAL, y1 REAL, status TEXT);
CREATE INDEX IF NOT EXISTS ix_images_doc ON images(doc_id);
CREATE TABLE IF NOT EXISTS failed(
    path TEXT PRIMARY KEY, size INTEGER, mtime INTEGER, error TEXT, at TEXT);
CREATE TABLE IF NOT EXISTS unread(           -- «Не прочитаны», кроме failed: формат, который программа не читает
    path TEXT PRIMARY KEY, size INTEGER, mtime INTEGER, reason TEXT, kind TEXT, at TEXT);   -- (спецификация 12)
CREATE TABLE IF NOT EXISTS fingerprints(
    path TEXT PRIMARY KEY, size INTEGER, mtime INTEGER, sha256 TEXT);
CREATE TABLE IF NOT EXISTS definitions(      -- «Взрывчатые материалы (далее – ВМ)» (авто, спецификация 11, 11.3)
    doc_id INTEGER NOT NULL, chunk_id INTEGER, abbr TEXT, full TEXT);
CREATE INDEX IF NOT EXISTS ix_definitions_doc ON definitions(doc_id);
CREATE TABLE IF NOT EXISTS refs(             -- обозначения документов во фрагменте (авто, спецификация 02, 02.5)
    doc_id INTEGER NOT NULL, chunk_id INTEGER NOT NULL, desig TEXT, kind TEXT, flag TEXT);
CREATE INDEX IF NOT EXISTS ix_refs_chunk ON refs(chunk_id);
CREATE INDEX IF NOT EXISTS ix_refs_doc ON refs(doc_id);
CREATE TABLE IF NOT EXISTS measures(         -- величины во фрагменте: «не менее 50 м» (авто, спецификация 02, 02.8)
    doc_id INTEGER NOT NULL, chunk_id INTEGER NOT NULL, value REAL, unit TEXT, qty TEXT, base REAL, cond TEXT,
    start INTEGER, stop INTEGER);              -- base — в основной единице величины; [start, stop) — место в тексте
CREATE INDEX IF NOT EXISTS ix_measures_q ON measures(qty, base);
CREATE INDEX IF NOT EXISTS ix_measures_doc ON measures(doc_id);
CREATE TABLE IF NOT EXISTS vocab(            -- слова текста и сколько раз встречаются: подсказки при опечатках (02.6)
    word TEXT PRIMARY KEY, n INTEGER NOT NULL) WITHOUT ROWID;
"""
FTS_SQL = ("CREATE VIRTUAL TABLE IF NOT EXISTS chunks_fts USING fts5("
           "stems, tokenize = 'unicode61 remove_diacritics 0')")
# Основы слов заголовков над фрагментом (спецификация 11, 11.2) — отдельной таблицей, а не второй колонкой
# chunks_fts: bm25 в FTS5 считает длину документа по всем колонкам, и заголовки меняли бы порядок строгого поиска.
CTX_SQL = ("CREATE VIRTUAL TABLE IF NOT EXISTS chunks_ctx USING fts5("
           "context, tokenize = 'unicode61 remove_diacritics 0')")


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


OTHER_VERSION = ("Индекс создан другой версией программы. Нажмите «Индекс» → «Пересоздать индекс» "
                 "(в терминале: python ntd_index.py --force).")
OTHER_VERSION_REBUILDING = ("Идёт пересоздание индекса под новую версию программы. Поиск станет доступен после него "
                            "(если пересоздание остановили — нажмите «Индекс» → «Пересоздать индекс» ещё раз).")


def _schema_of(con: sqlite3.Connection):
    """Номер схемы индекса (None — таблицы meta или записи о схеме нет)."""
    try:
        row = con.execute("SELECT value FROM meta WHERE key='schema'").fetchone()
    except sqlite3.DatabaseError:
        return None
    return row[0] if row else None


def new_index_path(st: Settings) -> Path:
    """Файл, в котором строится новый индекс при «Пересоздать индекс» (спецификация 08)."""
    return st.index_db.with_name(st.index_db.name + "-new")


SWAP_WAIT = 5.0           # с: столько новое подключение к индексу ждёт, пока «Пересоздать индекс» меняет файл;
                          # дольше отметка и не стоит (ntd_index.replace_index), удачная замена — доли секунды
SWAP_STALE = 60.0         # с: отметка старше — осталась от прерванной замены, её не ждём


def swap_mark_path(st: Settings) -> Path:
    """Отметка «индекс сейчас заменяется новым» (спецификация 08). Пока она есть, программа не открывает индекс
    заново: в Windows файл, открытый хотя бы одним поиском, заменить нельзя, а окно открывает индекс на каждый
    запрос — при частых поисках замена иначе могла не успеть."""
    return st.index_db.with_name(st.index_db.name + "-swap")


def wait_for_index_swap(st: Settings) -> None:
    mark, end = swap_mark_path(st), time.monotonic() + SWAP_WAIT
    while time.monotonic() < end:
        try:
            if time.time() - mark.stat().st_mtime > SWAP_STALE:
                return
        except OSError:
            return                                        # отметки нет — индекс не заменяется
        time.sleep(0.1)


def connect_db(st: Settings, create: bool = False, db: Path | None = None) -> sqlite3.Connection:
    """
    Открыть индекс (db — другой файл индекса, например новый при пересоздании). create — создать, если нет.
    Номер схемы проверяется при любом открытии: индекс другой версии — понятное сообщение (NtdError).
    Пока индекс заменяется новым (swap_mark_path), открытие ждёт до SWAP_WAIT секунд.
    """
    db = db or st.index_db
    if db == st.index_db:
        wait_for_index_swap(st)
    if not create and not db.exists():
        raise NtdError("Индекс ещё не создан. Сначала запустите индексацию: python ntd_index.py")
    if not fts5_available():
        raise NtdError("В этой сборке Python нет SQLite FTS5 (полнотекстовый поиск). "
                       "Установите Python с python.org или из Microsoft Store.")
    db.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(db, timeout=30)
    con.row_factory = sqlite3.Row
    try:
        con.execute("PRAGMA journal_mode=WAL")
        ver = _schema_of(con)
        if create and ver is None and not con.execute("SELECT 1 FROM sqlite_master WHERE name='docs'").fetchone():
            con.executescript(SCHEMA_SQL)                 # новый (пустой) индекс
            con.execute(FTS_SQL)
            con.execute(CTX_SQL)
            con.execute("INSERT INTO meta(key, value) VALUES('schema', ?)", (SCHEMA_VERSION,))
            con.commit()
            ver = SCHEMA_VERSION
        if ver != SCHEMA_VERSION:                         # индекс другой версии не трогаем
            raise NtdError(OTHER_VERSION_REBUILDING if db == st.index_db and new_index_path(st).exists()
                           else OTHER_VERSION)
    except BaseException:
        con.close()
        raise
    return con


def delete_doc(con: sqlite3.Connection, doc_id: int) -> None:
    gone = Counter()                    # слова документа уходят и из словаря подсказок (02.6)
    for r in con.execute("SELECT text FROM chunks WHERE doc_id=?", (doc_id,)):
        gone.update(vocab_words(r[0]))
    con.executemany("UPDATE vocab SET n = n - ? WHERE word=?", [(n, w) for w, n in gone.items()])
    con.executemany("DELETE FROM vocab WHERE word=? AND n <= 0", [(w,) for w in gone])
    for t in ("chunks_fts", "chunks_ctx"):
        con.execute(f"DELETE FROM {t} WHERE rowid IN (SELECT id FROM chunks WHERE doc_id=?)", (doc_id,))
    for t in ("chunks", "pages", "images", "definitions", "refs", "measures"):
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


def pdf_file(row) -> str:
    """PDF, который окно открывает и по которому рисует участки страниц: сам файл (.pdf) или копия для чтения
    (DjVu → PDF, спецификация 12); нет такого — "". row — строка docs (или результат поиска) с path, ext, copy."""
    keys = row.keys() if hasattr(row, "keys") else ()
    copy = row["copy"] if "copy" in keys else ""
    if copy and str(copy).lower().endswith(".pdf"):     # копия .doc — это .docx, не PDF
        return copy
    return row["path"] if row["ext"] == ".pdf" else ""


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
    terms: list = field(default_factory=list)      # [(слово, (основы…))] понятия — для мягкого совпадения
    plain: bool = True                             # только простые слова: без кавычек, ИЛИ, -слова, слова*
    parts: list = field(default_factory=list)      # [(вид, [слова])] — для строки «Искал:» (02.0)
    number: object = None                          # фильтр «Число» (ntd_measures.NumberFilter, 02.8)

    def is_empty(self) -> bool:
        return not (self.fts or self.regex or self.clause or self.number)


_TOKEN_RE = re.compile(r'[^\s"]+:"[^"]*"|"[^"]*"|\S+')
_OR_WORDS = {"или", "or", "|"}
QUOTE_ERROR = ("В запросе непарная кавычка. Точную фразу заключите в кавычки с двух сторон: \"категория помещения\" "
               "— или впишите её без кавычек в поле «Точная фраза» (кнопка «Ещё условия»).")

# Строка «Искал:» (спецификация 02, 02.0): запрос со знаками или полями «Ещё условия» — обычными словами
WORDS, PHRASE, ANY, PREFIX, NOT, DOC, CLAUSE = "words", "phrase", "any", "prefix", "not", "doc", "clause"
NUMBER = "number"
PART_NAMES = {WORDS: "все слова", PHRASE: "точная фраза", ANY: "любое из слов",
              PREFIX: "слова, которые начинаются на", NOT: "без слов", NUMBER: "число", DOC: "документ",
              CLAUSE: "пункт"}
_PART_ORDER = (WORDS, PHRASE, ANY, PREFIX, NOT, NUMBER, DOC, CLAUSE)
_FIELD_WORD_RE = re.compile(r"\w+(?:-\w+)*")


def _shown(tok: str) -> tuple:
    """Слово запроса → (вид, как показать): «"категория помещения"» → (phrase, «категория помещения»)."""
    t = tok[1:] if tok.startswith("-") and len(tok) > 1 else tok
    if len(t) >= 2 and t.startswith('"') and t.endswith('"'):
        return PHRASE, "«" + " ".join(WORD_RE.findall(t)) + "»"
    if t.endswith("*"):
        return PREFIX, t.rstrip("*").strip(".,;:!?()«»") + "…"
    return WORDS, t.strip(".,;:!?()«»")


def searched_text(q) -> str:
    """
    «Искал: все слова: склад; точная фраза: «категория помещения»; без слов: жилой.» — для запроса со знаками
    (кавычки, ИЛИ, -слово, слово*, док:, п:) или полями «Ещё условия». У запроса из одних слов строка не нужна
    (пусто): его разбор показывает «Понял так».
    """
    if all(kind == WORDS for kind, _w in q.parts):
        return ""
    by = {}
    for kind, words in q.parts:
        if kind == ANY:
            by.setdefault(ANY, []).append(", ".join(words))
        else:
            by.setdefault(kind, []).extend(words)
    out = []
    for kind in _PART_ORDER:
        if kind == ANY:
            out += [f"{PART_NAMES[ANY]}: {x}" for x in by.get(ANY, [])]
        elif by.get(kind):
            out.append(f"{PART_NAMES[kind]}: " + ", ".join(by[kind]))
    return "Искал: " + "; ".join(out) + "." if out else ""


def compose_query(text: str = "", phrase: str = "", any_words: str = "", exclude: str = "",
                  prefix: bool = False) -> str:
    """
    Поля «Ещё условия» (спецификация 02, 02.0) → тот же запрос, что знаками: точная фраза — в кавычках, любое
    из слов — через ИЛИ, без слов — с минусом, «Слова по началу» — звёздочка у каждого слова строки и поля
    «Любое из слов». Из полей берутся только слова: знаки в них ничего не значат.
    """
    out = []
    for tok in _TOKEN_RE.findall(text or ""):
        low = tok.lower()
        plain_word = (prefix and not tok.startswith(("-", '"')) and ":" not in tok and low not in _OR_WORDS
                      and not tok.endswith("*") and WORD_RE.search(tok))
        out.append(tok + "*" if plain_word else tok)
    ph = _FIELD_WORD_RE.findall(phrase or "")
    if ph:
        out.append('"' + " ".join(ph) + '"')
    anyw = [w + ("*" if prefix else "") for w in _FIELD_WORD_RE.findall(any_words or "")]
    if anyw:
        out.append(" ИЛИ ".join(anyw))
    out += ["-" + w for w in _FIELD_WORD_RE.findall(exclude or "")]
    return " ".join(out)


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
    if s.count('"') % 2:
        q.errors.append(QUOTE_ERROR)
        return q
    groups, negs, pending_or = [], [], False
    gshow, nshow = [], []                # что показать в строке «Искал:» — по группам и исключениям
    for tok in _TOKEN_RE.findall(s):
        low = tok.lower()
        if low in _OR_WORDS:
            pending_or = True
            continue
        if low.startswith(("док:", "doc:")):
            q.doc_filter = tok.split(":", 1)[1].strip().strip('"')
            q.parts.append((DOC, [f"«{q.doc_filter}»"]))
            continue
        if low.startswith(("п:", "пункт:", "cl:")):
            q.clause = tok.split(":", 1)[1].strip().strip('"').rstrip(".")
            q.parts.append((CLAUSE, [q.clause]))
            continue
        neg = tok.startswith("-") and len(tok) > 1
        if neg:
            tok = tok[1:]
        expr = _term_to_fts(tok, q)
        if not expr:
            continue
        simple = not neg and not tok.startswith('"') and not tok.endswith("*")
        show = _shown(tok)
        if neg:
            negs.append(expr)
            nshow.append(show)
        elif pending_or and groups:
            groups[-1].append(expr)
            gshow[-1].append(show)
            q.plain = False
        else:
            groups.append([expr])
            gshow.append([show])
        if simple:              # слово или слова через дефис («горюче-смазочных») — одно понятие
            stems = tuple(norm_token(w) for w in WORD_RE.findall(tok))
            if all(stems != st for _, st in q.terms):
                q.terms.append((tok.strip(".,;:!?()«»"), stems))
        else:
            q.plain = False
        pending_or = False
    for g in gshow:
        kind = ANY if len(g) > 1 else g[0][0]
        q.parts.append((kind, [x[1] for x in g]))
    if nshow:
        q.parts.append((NOT, [x[1] for x in nshow]))
    if groups:
        q.fts = " AND ".join(g[0] if len(g) == 1 else "(" + " OR ".join(g) + ")" for g in groups)
        if negs:
            q.fts += " NOT " + (negs[0] if len(negs) == 1 else "(" + " OR ".join(negs) + ")")
    elif negs:
        q.errors.append("Запрос не может состоять только из исключений («-слово» или поле «Без слов»). Добавьте, что "
                        "найти: слова в строку поиска или фразу в поле «Точная фраза».")
    if regex:
        try:
            q.regex = re.compile(regex, re.I)
        except re.error as e:
            q.errors.append(f"Ошибка в регулярном выражении: {e}. Проверьте скобки и знаки; чтобы искать слова, "
                            "а не шаблон, переключите режим на «Слова» и задайте условия полями «Ещё условия».")
    return q


def highlight_ranges(text: str, q: Query):
    """Позиции (начало, конец) совпадений в исходном тексте — для подсветки (слова — по исправленным буквам-двойникам,
    02.1: длина та же, позиции совпадают)."""
    out = []
    if q.stems or q.prefixes:
        for m in WORD_RE.finditer(normalize_text(text)):
            t = norm_token(m.group())
            if t in q.stems or any(t.startswith(p) for p in q.prefixes):
                out.append((m.start(), m.end()))
    if q.regex is not None:
        out.extend((m.start(), m.end()) for m in q.regex.finditer(text) if m.end() > m.start())
    if q.number is not None:                      # величина в пределах фильтра «Число» (02.8)
        out.extend(q.number.spans(text))
    return merge_ranges(out)


def merge_ranges(ranges) -> list:
    """Отрезки подсветки по порядку; пересекающиеся и соседние — одним."""
    merged = []
    for a, b in sorted(ranges):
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
            # слово на картинке — отдельно от соседних: «CT» из «CT PK» проверяется и как «СТ» (02.1)
            for t in {norm_token(w), norm_token(w.translate(_LAT2CYR))}:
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


_SENT_END = re.compile(r"(?<!\d)[.!?;](?=\s+[А-ЯЁA-Z0-9«(])|\n")   # «1223. Текст» и «4.2.3 Текст» — не конец
_NUM_ONLY = re.compile(r"\s*[\d.]*\d[.)]?\s*")                        # строка из одного номера: «6», «1223.»


def sentence_bounds(text: str, ranges, width: int = 500):
    """
    Предложение с найденными словами — для цитаты в «Все места по документам» (спецификация 11, 11.5):
    из предложений фрагмента — то, где больше всего совпадений; длинное — окном вокруг них. (начало, конец).
    """
    cuts = [0]
    for m in _SENT_END.finditer(text):
        if not _NUM_ONLY.fullmatch(text[cuts[-1]:m.end()]):     # номер пункта на своей строке — с текстом за ним
            cuts.append(m.end())
    cuts.append(len(text))
    best = None
    for a, b in zip(cuts, cuts[1:]):
        n = sum(1 for x, y in ranges if x >= a and y <= b)
        if n and (best is None or n > best[0]):
            best = (n, a, b)
    if best is None:
        return make_snippet(text, ranges, width)
    _n, a, b = best
    while a < b and text[a].isspace():
        a += 1
    while b > a and text[b - 1].isspace():
        b -= 1
    if b - a > width:
        sa, sb = make_snippet(text[a:b], [(x - a, y - a) for x, y in ranges if x >= a and y <= b], width)
        return a + sa, a + sb
    return a, b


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
    """Обозначения документов в тексте: [(нормализованное, тип, пометка, начало, конец)]. Буквы-двойники после OCR
    («CT PK», «№ 188-У») исправляются (02.1); позиции — те же, что в исходном тексте со сжатыми пробелами."""
    flat = re.sub(r"\s+", " ", normalize_text(text))   # переносы строк внутри обозначения не мешают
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
    s = normalize_text(s.replace("_", " "))
    return normalize_designation(s).upper()


# ---------------------------------------------------------------------------
# Реестр статусов документов — в ntd_registry.py; здесь — подписи для показа
# ---------------------------------------------------------------------------
# Прежние имена остаются доступными из ntd_common.
from ntd_registry import REG_HEADERS, REG_STATUSES, path_key, read_registry, update_registry  # noqa: E402,F401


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
    if str(entry.get("presence") or "").startswith("файл изменился"):   # статус вписан для прежней редакции
        return "warn", label + " — файл изменился, проверьте статус"
    if s.startswith("действ"):
        return "ok", label
    if "не провер" in s:
        return "unknown", label
    return "warn", label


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
