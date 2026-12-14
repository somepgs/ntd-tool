"""
Словарь поиска и план запроса (спецификация 11, часть 11.3; заменяет «синонимы.csv» из 02.3).

Словарь — файл «словарь_поиска.xlsx» рядом с реестром. Его создаёт программа из шаблона
search_dictionary.example.csv; дальше файл — пользователя: при обновлении программы он не затирается
и в репозиторий не попадает. Листы:
  «Слова»           — «Слово или фраза» | «Связь» | «С чем» | «Основание» | «Включено (да/нет)»;
  «Служебные слова» — «Слово» | «Что это» (команда, указатель ответа, слабое слово — для разбора фразы, 11.1);
  «Как заполнять».
Виды связи: «то же» (сокращение и полное название, равнозначные и однокоренные слова — ищется всегда, как само
слово запроса), «частный случай» (одно понятие — вид другого; запрос об общем находит частный случай и наоборот),
«связано» (касается темы). Найденное только по «частному случаю» или «связано» стоит ниже и помечено
«проверить применимость».

Модуль без базы данных: словарь → план запроса (Plan) → выражение FTS5 для яруса 1 и проверка, чем понятие
нашлось во фрагменте. Сопоставление — по основам слов (norm_token), окончания не важны.
"""
from __future__ import annotations

import csv
import itertools
import os
import re
from dataclasses import dataclass, field
from pathlib import Path

from ntd_common import TOOL_DIR, WORD_RE, find_designations, norm_token, word_forms

DICT_NAME = "словарь_поиска.xlsx"
TEMPLATE = "search_dictionary.example.csv"

SAME, PART, LINK = "то же", "частный случай", "связано"
FORM = "форма слова"                  # другая форма слова запроса (02.2): ищется как само слово
RELATIONS = (SAME, PART, LINK)
SERVICE = ("команда", "указатель ответа", "слабое слово")
YES, NO = "да", "нет"

SHEET_WORDS, SHEET_SERVICE, SHEET_PROPOSALS, SHEET_HELP = ("Слова", "Служебные слова", "Предложения программы",
                                                           "Как заполнять")
WORD_HEADERS = ["Слово или фраза", "Связь", "С чем", "Основание", "Включено (да/нет)"]
SERVICE_HEADERS = ["Слово", "Что это: команда / указатель ответа / слабое слово"]
PROPOSAL_HEADERS = ["Сокращение", "Полная форма (определена автоматически — проверить)", "Документ",
                    "Место (авто, проверить)", "Текст в норме", "Добавить (да/нет)"]
HELP_LINES = [
    "Словарь поиска: какие слова программа ищет вместе со словами запроса.",
    "",
    "Лист «Слова» — одна строка, одна связь. «Слово или фраза» и «С чем» пишите как в нормах; окончания не важны "
    "(«склад» найдёт и «складов»).",
    "«Связь»:",
    "  то же — сокращение и полное название, равнозначные и однокоренные слова (ГСМ — горюче-смазочные материалы). "
    "Ищется всегда, как само слово запроса;",
    "  частный случай — одно понятие является видом другого (нефтебаза — склад нефти и нефтепродуктов). "
    "Запрос об общем понятии находит и частные случаи, запрос о частном — и общее;",
    "  связано — понятие касается темы, но не равно ей (хранение нефтепродуктов — склад нефтепродуктов).",
    "Найденное только по «частному случаю» или «связано» стоит ниже пунктов со всеми словами, с пометкой "
    "«проверить применимость».",
    "«Основание» — пункт нормы или пояснение. «Предложено Claude — проверить»: связь предложена при создании "
    "словаря, проверьте её по норме.",
    "«Включено»: «нет» — строка не используется (удалять не обязательно).",
    "",
    "Лист «Служебные слова» — для поиска фразой (галочка «Понимать фразу»): команда («найди») и указатель ответа "
    "(«перечень», «точные ссылки») не ищутся; слабое слово («требования») ищется, но не обязательно. "
    "Несколько слов в одной строке («где упоминается») — одно служебное выражение.",
    "",
    "Лист «Предложения программы» — сокращения, которые нормы объявляют сами: «Взрывчатые материалы (далее – ВМ)». "
    "Программа заполняет его при каждом обновлении индекса. Полную форму она определяет сама — проверьте её "
    "по столбцу «Текст в норме» и при необходимости исправьте. Пара ищется как «то же», только если в столбце "
    "«Добавить» написано «да»; ваши «да» и исправления при обновлении сохраняются.",
    "",
    "Правка действует со следующего поиска, перезапуск не нужен. При обновлении программы файл не "
    "перезаписывается. Чтобы искать без словаря, отметьте «Без синонимов» под строкой поиска.",
]


def dictionary_path(st) -> Path:
    """Словарь поиска лежит рядом с реестром."""
    return st.registry.parent / DICT_NAME


def template_path() -> Path:
    return TOOL_DIR / TEMPLATE


def phrase_key(text: str) -> tuple:
    """«Горюче-смазочные материалы» → (("горюч", "смазочн"), ("материал",)): слово (через дефис — одно) → основы."""
    out = []
    for tok in str(text or "").split():
        stems = tuple(norm_token(w) for w in WORD_RE.findall(tok))
        if stems:
            out.append(stems)
    return tuple(out)


@dataclass(frozen=True)
class Link:
    """Строка листа «Слова»: word — «Связь» — other."""
    word: str
    kind: str
    other: str
    basis: str = ""


@dataclass(frozen=True)
class Variant:
    """Что ищется вместе со словом запроса: text — как в словаре; of — с каким словом словаря связано."""
    text: str
    key: tuple
    kind: str
    basis: str = ""
    of: str = ""


class Dictionary:
    """
    Словарь в памяти. «То же» объединяет слова в группы (если A — то же, что B, а B — то же, что C, то все три
    равнозначны). «Частный случай» и «связано» связывают группы: запрос слова из одной группы находит слова
    связанной группы (без цепочек дальше одного шага).
    """

    def __init__(self, links=(), service=None, source: str = "", errors=None):
        self.links = list(links)
        self.service = dict(service or {})
        self.source = source
        self.errors = list(errors or [])
        self._text: dict = {}
        parent: dict = {}

        def find(k):
            while parent[k] != k:
                parent[k] = parent[parent[k]]
                k = parent[k]
            return k

        pairs = []
        for ln in self.links:
            a, b = phrase_key(ln.word), phrase_key(ln.other)
            if not a or not b or a == b:
                continue
            for k, t in ((a, ln.word), (b, ln.other)):
                self._text.setdefault(k, t)
                parent.setdefault(k, k)
            pairs.append((a, b, ln))
            if ln.kind == SAME:
                ra, rb = find(a), find(b)
                if ra != rb:
                    parent[rb] = ra
        self._group = {k: find(k) for k in parent}
        self._members: dict = {}
        for k in parent:                                  # порядок — как в файле
            self._members.setdefault(self._group[k], []).append(k)
        self._same_basis, self._edges = {}, {}
        for a, b, ln in pairs:
            if ln.kind == SAME:
                self._same_basis.setdefault(frozenset((a, b)), ln.basis)
                continue
            ga, gb = self._group[a], self._group[b]
            if ga != gb:                                  # (другая группа, строка словаря, слово связи у нас)
                self._edges.setdefault(ga, []).append((gb, ln, a))
                self._edges.setdefault(gb, []).append((ga, ln, b))
        self.max_len = max((len(k) for k in parent), default=0)

    def has(self, key: tuple) -> bool:
        return key in self._group

    def variants(self, key: tuple) -> list:
        """Варианты для слова или фразы запроса: сначала «то же», затем частные случаи и связанные."""
        g = self._group.get(key)
        if g is None:
            return []
        out = {}
        for k in self._members[g]:
            if k != key:
                out[k] = Variant(self._text[k], k, SAME, self._same_basis.get(frozenset((key, k)), ""))
        for g2, ln, near in self._edges.get(g, []):
            # near — слово связи в группе запроса: «нефтебаза» — частный случай «склада нефти и нефтепродуктов»
            for k in self._members[g2]:
                if k != key and k not in out:
                    out[k] = Variant(self._text[k], k, ln.kind, ln.basis, self._text[near])
        return sorted(out.values(), key=lambda v: RELATIONS.index(v.kind))


# ---------------------------------------------------------------------------
# Чтение и создание файла
# ---------------------------------------------------------------------------
def _cell(v) -> str:
    return "" if v is None else " ".join(str(v).split())


def _rows_to_dict(word_rows, service_rows, source: str) -> Dictionary:
    """Строки листов (без заголовка) → словарь; негодные строки пропускаются с пояснением."""
    links, service, errors = [], {}, []
    for n, row in word_rows:
        vals = [_cell(v) for v in (list(row) + [""] * 5)[:5]]
        word, kind, other, basis, on = vals
        if not (word or kind or other):
            continue
        if on.lower() == NO:
            continue
        k = kind.lower()
        if k not in RELATIONS:
            errors.append(f"«{SHEET_WORDS}», строка {n}: связь «{kind}» не понята — нужно «то же», "
                          "«частный случай» или «связано»")
            continue
        if not word or not other:
            errors.append(f"«{SHEET_WORDS}», строка {n}: заполните «Слово или фраза» и «С чем»")
            continue
        links.append(Link(word, k, other, basis))
    for n, row in service_rows:
        word, kind = [_cell(v) for v in (list(row) + [""] * 2)[:2]]
        if word and kind.lower() in SERVICE:
            service[word.lower()] = kind.lower()
        elif word:
            errors.append(f"«{SHEET_SERVICE}», строка {n}: «{kind}» не понято — нужно «команда», "
                          "«указатель ответа» или «слабое слово»")
    return Dictionary(links, service, source, errors)


def read_template(path: Path | None = None) -> Dictionary:
    """Шаблон в репозитории: одна таблица; служебные слова — со «Связью» «команда» и т. п."""
    path = path or template_path()
    words, service = [], []
    try:
        with open(path, encoding="utf-8-sig", newline="") as f:
            for n, row in enumerate(csv.reader(f, delimiter=";"), 1):
                if n == 1 or not any(x.strip() for x in row):
                    continue
                kind = _cell(row[1] if len(row) > 1 else "").lower()
                if kind in SERVICE:
                    service.append((n, [row[0], kind]))
                else:
                    words.append((n, row))
    except OSError as e:
        return Dictionary(source=str(path), errors=[f"Шаблон словаря не прочитан ({e})"])
    return _rows_to_dict(words, service, str(path))


def read_xlsx(path: Path) -> Dictionary:
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        def rows(name):
            if name not in wb.sheetnames:
                return []
            return [(n, r) for n, r in enumerate(wb[name].iter_rows(values_only=True), 1) if n > 1]
        words = rows(SHEET_WORDS) if SHEET_WORDS in wb.sheetnames else \
            [(n, r) for n, r in enumerate(wb.worksheets[0].iter_rows(values_only=True), 1) if n > 1]
        service = rows(SHEET_SERVICE)
        words += [(n, [r[0] if r else "", SAME, r[1] if len(r) > 1 else "", _proposal_basis(r),
                       YES if _cell(r[5] if len(r) > 5 else "").lower() == YES else NO])
                  for n, r in rows(SHEET_PROPOSALS)]
    finally:
        wb.close()
    return _rows_to_dict(words, service, str(path))


def _proposal_basis(r) -> str:
    vals = [_cell(v) for v in (list(r) + [""] * 6)[:6]]
    return f"{vals[2]}, {vals[3]}: «{vals[4]}» — предложение программы" if vals[2] else "предложение программы"


_CACHE: dict = {}


def load_dictionary(st) -> Dictionary:
    """
    Словарь для поиска: файл пользователя, если он есть, иначе шаблон. Файл перечитывается, только когда он
    изменился, — правка действует со следующего поиска. Файл не читается (открыт, повреждён) — прежний
    прочитанный словарь или шаблон, с пояснением в errors.
    """
    path = dictionary_path(st)
    try:
        s = path.stat()
        stamp = (str(path), s.st_mtime_ns, s.st_size)
    except OSError:
        t = template_path()
        try:
            stamp = (str(t), t.stat().st_mtime_ns, 0)
        except OSError:
            stamp = (str(t), 0, 0)
        if _CACHE.get("tpl", (None,))[0] != stamp:
            _CACHE["tpl"] = (stamp, read_template(t))
        return _CACHE["tpl"][1]
    got = _CACHE.get(str(path))
    if got and got[0] == stamp:
        return got[1]
    try:
        d = read_xlsx(path)
    except Exception as e:  # noqa: BLE001 — словарь не прочитан: поиск всё равно работает
        old = got[1] if got else read_template()
        msg = f"Словарь поиска {path.name} не прочитан ({e}) — использую " + \
              ("прежний прочитанный" if got else "шаблон")
        return Dictionary(old.links, old.service, old.source, [msg])
    _CACHE[str(path)] = (stamp, d)
    return d


def ensure_dictionary(st) -> str:
    """
    Создать «словарь_поиска.xlsx» из шаблона, если его ещё нет. Возвращает строку для журнала ("" — файл уже
    был). Существующий файл не трогается.
    """
    path = dictionary_path(st)
    if path.exists():
        return ""
    tpl = template_path()
    words, service = [], []
    try:
        with open(tpl, encoding="utf-8-sig", newline="") as f:
            for n, row in enumerate(csv.reader(f, delimiter=";"), 1):
                row = [x.strip() for x in row] + [""] * 5
                if n == 1 or not any(row):
                    continue
                if row[1].lower() in SERVICE:
                    service.append(row[:2])
                else:
                    words.append(row[:5])
    except OSError as e:
        return f"словарь поиска не создан: нет шаблона {tpl.name} ({e})"
    try:
        import openpyxl
        from openpyxl.styles import Alignment, Font
        from openpyxl.worksheet.datavalidation import DataValidation
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = SHEET_WORDS
        ws.append(WORD_HEADERS)
        for r in words:
            ws.append(r)
        for col, w in zip("ABCDE", (34, 18, 40, 70, 16)):
            ws.column_dimensions[col].width = w
        dv = DataValidation(type="list", formula1=f'"{",".join(RELATIONS)}"', allow_blank=True)
        dv_on = DataValidation(type="list", formula1=f'"{YES},{NO}"', allow_blank=True)
        ws.add_data_validation(dv)
        ws.add_data_validation(dv_on)
        dv.add("B2:B2000")
        dv_on.add("E2:E2000")
        ws2 = wb.create_sheet(SHEET_SERVICE)
        ws2.append(SERVICE_HEADERS)
        for r in service:
            ws2.append(r)
        ws2.column_dimensions["A"].width = 28
        ws2.column_dimensions["B"].width = 50
        dv2 = DataValidation(type="list", formula1=f'"{",".join(SERVICE)}"', allow_blank=True)
        ws2.add_data_validation(dv2)
        dv2.add("B2:B2000")
        for sh in (ws, ws2):
            sh.freeze_panes = "A2"
            for cell in sh[1]:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        _proposals_sheet(wb)
        ws3 = wb.create_sheet(SHEET_HELP)
        ws3.column_dimensions["A"].width = 130
        for line in HELP_LINES:
            ws3.append([line])
            ws3.cell(row=ws3.max_row, column=1).alignment = Alignment(wrap_text=True)
        path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(path)
    except OSError as e:
        return f"словарь поиска не создан ({e}) — поиск использует шаблон"
    return f"создан словарь поиска: {path}"


def _proposals_sheet(wb, index: int | None = None):
    """Лист «Предложения программы» с заголовком и списком «да/нет» в «Добавить»."""
    from openpyxl.styles import Alignment, Font
    from openpyxl.worksheet.datavalidation import DataValidation
    ws = wb.create_sheet(SHEET_PROPOSALS, index)
    ws.append(PROPOSAL_HEADERS)
    for col, w in zip("ABCDEF", (16, 50, 40, 30, 70, 14)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    dv = DataValidation(type="list", formula1=f'"{YES},{NO}"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("F2:F5000")
    return ws


def _locked(path: Path) -> bool:
    """Файл открыт в Excel или «только для чтения»: открыть его на запись нельзя."""
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True


def collect_proposals(con) -> list:
    """
    Строки листа «Предложения программы» из индекса: [сокращение, полная форма, документ, место, текст в норме] —
    каждая пара один раз (первое место по документам и порядку), по алфавиту сокращения.
    """
    seen, out = set(), []
    for r in con.execute("SELECT x.abbr, x.full, d.name, c.place, c.clause, c.text FROM definitions x "
                         "JOIN docs d ON d.id = x.doc_id LEFT JOIN chunks c ON c.id = x.chunk_id "
                         "ORDER BY d.relpath, c.seq"):
        abbr, full = r[0], r[1]
        key = (abbr.lower(), full.lower())
        if key in seen:
            continue
        seen.add(key)
        text = r[5] or ""
        i = text.find(abbr)
        quote = _cell(text[max(0, i - len(full) - 40):i + len(abbr) + 1]) if i >= 0 else ""
        place = r[3] or (f"п. {r[4]}" if r[4] else "")
        out.append([_cell(abbr), _cell(full), _cell(Path(r[2]).stem), _cell(place), quote])
    out.sort(key=lambda x: (x[0].lower(), x[1].lower()))
    return out


def update_proposals(st, con) -> str:
    """
    Обновить лист «Предложения программы» по индексу. Пометки человека (столбец «Добавить») сохраняются, а в строке
    с «да» — и исправленная им полная форма; в строке без «да» полная форма — новая догадка программы. Строка с «да»,
    которой больше нет в индексе, остаётся. Ничего не изменилось — файл не перезаписывается. Возвращает строку для
    журнала ("" — нечего сказать).
    """
    path = dictionary_path(st)
    if not path.exists():
        return ""
    found = collect_proposals(con)
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path)
    except Exception as e:  # noqa: BLE001 — словарь не открылся: индекс от этого не страдает
        return f"словарь поиска: лист «{SHEET_PROPOSALS}» не обновлён ({e})"
    try:
        old_rows = []
        if SHEET_PROPOSALS in wb.sheetnames:
            ws = wb[SHEET_PROPOSALS]
            old_rows = [[_cell(v) for v in (list(r) + [""] * 6)[:6]]
                        for n, r in enumerate(ws.iter_rows(values_only=True), 1) if n > 1 and any(r)]
        mark = {(r[0].lower(), r[2].lower(), r[3].lower()): r for r in old_rows}
        rows, used = [], set()
        for abbr, full, doc, place, quote in found:
            k = (abbr.lower(), doc.lower(), place.lower())
            old = mark.get(k)
            if old is not None and k not in used:
                used.add(k)
                yes = old[5].lower() == YES
                rows.append([abbr, old[1] if yes and old[1] else full, doc, place, quote, old[5]])
            else:
                rows.append([abbr, full, doc, place, quote, ""])
        rows += [r for r in old_rows if r[5].lower() == YES and (r[0].lower(), r[2].lower(), r[3].lower()) not in used]
        if [r[:6] for r in old_rows] == rows and SHEET_PROPOSALS in wb.sheetnames:
            return ""
        if _locked(path):
            return (f"словарь поиска: лист «{SHEET_PROPOSALS}» не обновлён — файл {path.name} открыт в Excel; "
                    "закройте его и обновите индекс ещё раз")
        idx = wb.sheetnames.index(SHEET_PROPOSALS) if SHEET_PROPOSALS in wb.sheetnames else \
            (wb.sheetnames.index(SHEET_HELP) if SHEET_HELP in wb.sheetnames else None)
        if SHEET_PROPOSALS in wb.sheetnames:
            del wb[SHEET_PROPOSALS]
        ws = _proposals_sheet(wb, idx)
        for r in rows:
            ws.append(r)
        tmp = path.with_name(path.stem + ".tmp.xlsx")
        wb.save(tmp)
        os.replace(tmp, path)
    except OSError as e:
        return f"словарь поиска: лист «{SHEET_PROPOSALS}» не обновлён ({e})"
    finally:
        wb.close()
    marked = sum(1 for r in rows if r[5].lower() == YES)
    return (f"словарь поиска: на листе «{SHEET_PROPOSALS}» — {len(rows)} сокращений из норм"
            + (f", из них добавлено вами — {marked}" if marked else " (чтобы искать пару, впишите «да» в «Добавить»)"))


# ---------------------------------------------------------------------------
# Предложения программы: сокращения, которые нормы объявляют сами — «Взрывчатые материалы (далее – ВМ)»
# ---------------------------------------------------------------------------
DEF_RE = re.compile(r"\(\s*(?:далее(?:\s+по\s+тексту)?|бұдан\s+әрі)\s*[-–—:]?\s*[«\"“]?([^()«»\"“”\n]{1,40}?)"
                    r"[»\"”]?\s*\)", re.I)
_BOUNDARY_RE = re.compile(r"[.;:!?()\n]")
_SMALL = {"и", "в", "во", "на", "по", "для", "с", "со", "от", "к", "о", "об", "из", "при", "или", "до", "of", "and"}
_EDGE = ",;-–—«»\"“”'"
_DASHES = " ,;-–—"
_QUOTES = (("«", "»"), ("“", "”"), ('"', '"'))
MAX_FULL_WORDS = 12


def _initials(words) -> str:
    """
    Первые буквы слов и частей слов через дефис, без служебных («и», «для»…): «горюче-смазочных материалов» → «гсм».
    Сокращение внутри полной формы даёт все свои буквы: «однофазное АПВ» → «оапв».
    """
    out = ""
    for w in words:
        for part in w.split("-"):
            p = part.strip(_EDGE)
            if not p or p.lower() in _SMALL or not p[0].isalpha():
                continue
            out += p.lower() if _is_acronym(p) else p[0].lower()
    return out


def _is_acronym(abbr: str) -> bool:
    letters = [c for c in abbr if c.isalpha()]
    return 2 <= len(letters) <= 10 and all(c.isupper() for c in letters) and " " not in abbr.strip()


def _has_in_order(ini: str, want: str) -> bool:
    """Буквы сокращения идут в первых буквах слов по порядку, первая — с первого слова: «арвнрм» для «АРВ»."""
    it = iter(ini)
    return bool(ini) and ini[0] == want[0] and all(c in it for c in want)


def _clean(text: str) -> str:
    """Без тире и запятых по краям и без кавычки, пара которой осталась за пределами фразы: «Правил …»» → «Правил …»."""
    text = text.strip(_DASHES)
    for o, c in _QUOTES:
        if o == c:
            if text.count(o) % 2:
                text = text[1:] if text.startswith(o) else text[:-1] if text.endswith(o) else text
        elif text.endswith(c) and text.count(c) > text.count(o):
            text = text[:-1]
        elif text.startswith(o) and text.count(o) > text.count(c):
            text = text[1:]
    return text.strip(_DASHES)


def _trim(words) -> str:
    """Слова через пробел, без служебного слова в начале и лишних знаков по краям."""
    while len(words) > 1 and (words[0].strip(_EDGE).lower() in _SMALL or not words[0].strip(_EDGE)):
        words = words[1:]
    return _clean(" ".join(words))


def full_form(before: str, abbr: str) -> str:
    """
    Полная форма для сокращения по тексту перед «(далее – …)». Для заглавных букв (ВМ, ЛВЖ) — самые короткие
    слова перед скобкой, первые буквы которых дают сокращение; иначе — слова, в первых буквах которых буквы
    сокращения идут по порядку («автоматического регулирования возбуждения, напряжения и реактивной мощности» — АРВ;
    слов не больше чем вдвое против букв); иначе — одно длинное слово на ту же букву («мегавольтампер» — МВА);
    иначе — столько слов, сколько букв. Для остального («Правила») — слова от начала предложения или части
    (не больше MAX_FULL_WORDS). Это догадка: в словарь пара попадает, только если человек напишет «да».
    """
    tail = _BOUNDARY_RE.split(before)[-1]
    words = tail.split()[-MAX_FULL_WORDS:]
    if not words:
        return ""
    if not _is_acronym(abbr):
        return _clean(" ".join(words))
    want = "".join(c for c in abbr if c.isalpha()).lower()
    cands = [words[-k:] for k in range(1, len(words) + 1)]
    for ok in (lambda ini: ini == want,
               lambda ini: _has_in_order(ini, want) and ini[-1] == want[-1],
               lambda ini: _has_in_order(ini, want),
               lambda ini: len(ini) >= 2 and ini[0] == want[0] and ini[-1] == want[-1]):
        for c in cands:
            ini = _initials(c)
            if len(ini) <= 2 * len(want) and ok(ini):
                return _trim(c)
    last = words[-1].strip(_EDGE)
    if last[:1].lower() == want[0] and len(last) >= 3 * len(want):
        return last
    return _trim(words[-min(len(words), len(want)):])


def find_definitions(text: str) -> list:
    """[(сокращение, полная форма)] из текста: «Взрывчатые материалы (далее – ВМ)» → («ВМ», «Взрывчатые материалы»)."""
    out = []
    for m in DEF_RE.finditer(text or ""):
        abbr = " ".join(m.group(1).split()).strip(" .,;")
        if len(abbr) < 2:
            continue
        full = full_form(text[:m.start()], abbr)
        if full and full.lower() != abbr.lower():
            out.append((abbr, full))
    return out


# ---------------------------------------------------------------------------
# Разбор фразы (11.1): команда, указатель ответа, слабые слова, уточнения, предмет
# ---------------------------------------------------------------------------
CMD, POINTER, WEAK = SERVICE
LIST = "list"                                       # вид ответа: нужен перечень мест (указатель ответа)
# Знаки запроса «для опытных»: такая строка не разбирается (п. 5)
OLD_SYNTAX_RE = re.compile(r'["*]|(?:^|\s)-\w|(?:^|\s)(?:или|or|\|)(?=\s|$)'
                           r"|(?:^|\s)(?:док|doc|п|пункт|cl|re|рег|regex)\s*:", re.I)
CLAUSE_RE = re.compile(r"(?:^|(?<=\s))(?:(?:в|по|из|согласно)\s+)?(?:пп?\.|пункт[а-яё]*)\s*(\d+(?:\.\d+)*)\.?"
                       r"(?=\s|$|[,;])", re.I)
SECTION_RE = re.compile(r"(?:^|(?<=\s))(?:(?:в|из)\s+)?раздел[а-яё]*\s+«?([\w-]+)»?", re.I)
DOC_ABBR_RE = re.compile(r"(?:^|(?<=\s))(в|во|по|из|согласно)\s+([A-ZА-ЯЁ]{2,}(?:\s+(?:РК\s+)?№?\s*\d+)?)"
                         r"(?=\s|$|[,;.])")
DOC_PREP = {"в", "во", "по", "из", "согласно"}
MAX_DOCS_FOR_ABBR = 5                               # «в ПУЭ» — фильтр, только если подходит немного документов
# Указатели, которые не бывают предметом: фраза, которая с них начинается, — просьба («все склады ГСМ»)
ENUM_POINTERS = {norm_token(w) for w in ("все", "перечень", "список")}
# Связки, которые остаются между убранными словами: «нормы и точные ссылки на пункты в этих нормах»
FRAME_WORDS = _SMALL | {"а", "также", "этих", "этой", "этом", "этого", "эти", "этим", "данных", "данной", "данном",
                        "которых", "которые", "котором", "мне", "нам", "пожалуйста", "можно", "про"}
_PUNCT = ".,;:!?()«»\"“”'—–"


@dataclass
class Phrase:
    """
    Разбор фразы. subject — что ищется (слова фразы без служебных и уточнений); weak — слабые слова предмета
    (ищутся, но не обязательны); removed — [(слово, вид)] — команды и указатели ответа, не искались; answer —
    LIST, если в фразе указатель ответа («перечень», «все»); doc, section, clause — уточнения из фразы (фильтры);
    parsed — фраза разобрана (False — старый синтаксис или в ней только служебные слова: why).
    """
    text: str
    parsed: bool = False
    subject: str = ""
    weak: list = field(default_factory=list)
    removed: list = field(default_factory=list)
    answer: str = ""
    doc: str = ""
    section: str = ""
    section_name: str = ""
    clause: str = ""
    why: str = ""
    old: bool = False                                # строка со знаками старого синтаксиса — не разбиралась
    notes: list = field(default_factory=list)

    @property
    def required(self) -> str:
        """Предмет без слабых слов и связок рядом с ними — то, что обязательно; только слабые — весь предмет."""
        weak = {w.lower() for w in self.weak}
        runs, cur = [], []
        for w in self.subject.split():
            if w.lower() in weak:
                runs.append(cur)
                cur = []
            else:
                cur.append(w)
        words = [w for run in runs + [cur] for w in _strip_frame(run)]
        return " ".join(words) if words else self.subject

    def to_dict(self) -> dict:
        return {"parsed": self.parsed, "subject": self.subject, "required": self.required, "weak": list(self.weak),
                "removed": [{"word": w, "kind": k} for w, k in self.removed], "answer": self.answer,
                "doc": self.doc, "section": self.section, "section_name": self.section_name,
                "clause": self.clause, "why": self.why, "old": self.old, "notes": list(self.notes)}


def _core(tok: str) -> str:
    return tok.strip(_PUNCT)


def _strip_frame(words: list) -> list:
    """Без связок («и», «на», «в этих») в начале и в конце куска фразы."""
    a, b = 0, len(words)
    while a < b and words[a].lower() in FRAME_WORDS:
        a += 1
    while b > a and words[b - 1].lower() in FRAME_WORDS:
        b -= 1
    return words[a:b]


def _service_keys(service: dict) -> list:
    """[(основы слов, слово словаря, вид)] — длинные сначала: «где упоминается» раньше «где»."""
    out = []
    for word, kind in service.items():
        key = tuple(norm_token(w) for w in WORD_RE.findall(word))
        if key:
            out.append((key, word, kind))
    return sorted(out, key=lambda x: -len(x[0]))


def _blank(text: str, a: int, b: int) -> str:
    return text[:a] + " | " + text[b:]


def parse_phrase(text: str, service: dict, docs=None, sections=(), keep=()) -> Phrase:
    """
    Фраза → Phrase (правила и словарь, без моделей: одна фраза всегда разбирается одинаково, ADR 0014).
    service — служебные слова словаря {слово: вид}; docs(строка) → сколько документов библиотеки подходит
    (для «в СН РК 2.02-03-2023», «в ПУЭ»); sections — [(ключ, название)] разделов библиотеки; keep — слова,
    которые человек вернул («вернуть»): они не убираются.
    Команды и указатели убираются, только если фраза — просьба: в ней есть команда («найди») или указатель из
    нескольких слов («где упоминается», «точные ссылки»), или она начинается с «все», «перечень», «список» или
    с двух служебных слов подряд («нормы и требования …»). Иначе это обычный запрос из слов, и «нормы», «ссылки»
    в нём — предмет («ссылки на отмененные нормативы»).
    """
    ph = Phrase(text=text)
    flat = " ".join((text or "").split())
    if not flat:
        ph.why = "пустая фраза"
        return ph
    if OLD_SYNTAX_RE.search(flat):
        ph.why = "в строке есть знаки запроса для опытных (кавычки, ИЛИ, -слово, слово*, п:, док:, re:)"
        ph.old = True
        return ph
    docs = docs or (lambda _s: 0)
    keep = {k.lower() for k in keep}
    # уточнения → фильтры
    m = CLAUSE_RE.search(flat)
    if m:
        ph.clause = m.group(1)
        flat = _blank(flat, m.start(), m.end())
    for m in SECTION_RE.finditer(flat):
        name = m.group(1).casefold()
        hit = [(k, n) for k, n in sections if str(n).casefold() == name or str(k).casefold() == name]
        if hit:
            ph.section, ph.section_name = hit[0]
            flat = _blank(flat, m.start(), m.end())
            break
    for desig, _kind, _flag, a, b in reversed(find_designations(flat)):
        before = flat[:a].split()
        prep = before[-1].lower() if before else ""
        if prep in ("на", "о", "об", "про") or ph.doc:
            continue
        if docs(desig):
            ph.doc = desig
            flat = _blank(flat, a - len(prep) - 1 if prep in DOC_PREP else a, b)
        else:
            ph.notes.append(f"документа «{desig}» нет в библиотеке — искал его как слова")
    if not ph.doc:
        for m in DOC_ABBR_RE.finditer(flat):
            n = docs(m.group(2))
            if 1 <= n <= MAX_DOCS_FOR_ABBR:
                ph.doc = " ".join(m.group(2).split())
                flat = _blank(flat, m.start(), m.end())
                break
    # служебные слова
    toks = flat.split()
    cores = [_core(t) for t in toks]
    stems = [tuple(norm_token(w) for w in WORD_RE.findall(c)) for c in cores]
    kind = [None] * len(toks)
    span_word = [""] * len(toks)
    keys = _service_keys(service or {})
    i = 0
    while i < len(toks):
        for key, word, k in keys:
            j = i + len(key)
            if j <= len(toks) and all(len(stems[x]) == 1 and stems[x][0] == key[x - i] for x in range(i, j)):
                for x in range(i, j):
                    kind[x], span_word[x] = k, word
                i = j
                break
        else:
            i += 1
    meaning = [x for x in range(len(toks)) if toks[x] != "|" and cores[x].lower() not in FRAME_WORDS]
    first = meaning[0] if meaning else None
    second = next((x for x in meaning if x > first and span_word[x] != span_word[first]), None) if meaning else None
    strong = any(kind[x] == POINTER and len(span_word[x].split()) > 1 for x in range(len(toks)))  # «где упоминается»
    request = CMD in kind or strong or (first is not None and kind[first] == POINTER and (
        stems[first] and stems[first][0] in ENUM_POINTERS or second is not None and kind[second] in (POINTER, WEAK)))
    drop = [False] * len(toks)
    for x in range(len(toks)):
        phrase_text = " ".join(cores[y] for y in range(len(toks)) if span_word[y] == span_word[x] and kind[y]) \
            if kind[x] else ""
        if request and kind[x] in (CMD, POINTER) and span_word[x] not in keep and cores[x].lower() not in keep \
                and phrase_text.lower() not in keep:
            drop[x] = True
    for x in range(len(toks)):
        if drop[x] and (x == 0 or not drop[x - 1] or span_word[x - 1] != span_word[x]):
            j = x
            while j + 1 < len(toks) and drop[j + 1] and span_word[j + 1] == span_word[x] and kind[j + 1] == kind[x]:
                j += 1
            ph.removed.append((" ".join(cores[x:j + 1]), kind[x]))
            if kind[x] == POINTER:
                ph.answer = LIST
    # предмет: оставшиеся слова кусками между убранными, без связок по краям кусков
    runs, cur = [], []
    for x, t in enumerate(toks):
        if drop[x] or t == "|":
            runs.append(cur)
            cur = []
        elif cores[x]:
            cur.append(x)
    runs.append(cur)
    subject = []
    for run in runs:
        while run and cores[run[0]].lower() in FRAME_WORDS:
            run = run[1:]
        while run and cores[run[-1]].lower() in FRAME_WORDS:
            run = run[:-1]
        subject += run
    ph.subject = " ".join(cores[x] for x in subject)
    ph.weak = list(dict.fromkeys(cores[x] for x in subject if kind[x] == WEAK))
    if not ph.subject and not ph.clause:            # «п. 7.4 в ПУЭ» — пункт; «найди нормы», «СН РК …» — как написано
        ph.why = "кроме служебных слов и уточнений искать нечего — искал фразу как написано"
        ph.removed, ph.answer, ph.weak, ph.doc, ph.section, ph.section_name = [], "", [], "", "", ""
        return ph
    ph.parsed = True
    return ph


def understood_text(ph: dict | None) -> str:
    """
    Строка «Понял так: …» — одна для терминала и HTML-отчёта (окно пишет её так же, results.js). Пусто, если разбор
    ничего не поменял (обычный запрос из слов) или строка со знаками для опытных: она ищется как раньше.
    """
    if not ph or ph.get("old"):
        return ""
    if not ph.get("parsed"):
        return f"Фразу не разбирал: {ph['why']}." if ph.get("why") else ""
    if not (ph.get("removed") or ph.get("doc") or ph.get("section") or ph.get("clause") or ph.get("notes")
            or ph["required"] != ph["subject"]):
        return ""
    parts = [f"ищу «{ph['required']}»"] if ph.get("required") else []
    if ph.get("weak") and ph["required"] != ph["subject"]:
        parts.append("желательно: " + ", ".join(ph["weak"]))
    if ph.get("doc"):
        parts.append(f"только в документе «{ph['doc']}»")
    if ph.get("section_name"):
        parts.append(f"в разделе «{ph['section_name']}»")
    if ph.get("clause"):
        parts.append(f"пункт {ph['clause']}")
    out = "Понял так: " + "; ".join(parts) + "." if parts else "Понял так."
    if ph.get("removed"):
        out += " Не искал служебные слова: " + ", ".join(x["word"] for x in ph["removed"]) + "."
    if ph.get("notes"):
        out += " " + "; ".join(ph["notes"]).capitalize() + "."
    return out


# ---------------------------------------------------------------------------
# План запроса: слова запроса + варианты из словаря
# ---------------------------------------------------------------------------
@dataclass
class Span:
    """Несколько слов запроса подряд, которые есть в словаре как фраза («склад нефтепродуктов»)."""
    start: int
    end: int
    text: str
    same: list = field(default_factory=list)
    related: list = field(default_factory=list)


@dataclass
class Plan:
    """
    terms — понятия запроса [(слово, основы)] (как Query.terms); same[i] и related[i] — варианты слова i;
    spans — фразы из словаря (не пересекаются), у каждой свои варианты.
    """
    terms: list
    same: list
    related: list
    spans: list = field(default_factory=list)

    @property
    def empty(self) -> bool:
        return not (any(self.same) or any(self.related) or any(s.same or s.related for s in self.spans))

    def variants(self, forms: bool = False):
        """
        [(слова запроса, Variant)] — всё, что добавлено словарём, в порядке запроса. Формы слова (02.2) — только
        с forms=True: это то же слово, в «Также искал по словарю» их нет.
        """
        out = []
        starts = {s.start: s for s in self.spans}
        for i, (w, _st) in enumerate(self.terms):
            out += [(w, v) for v in self.same[i] + self.related[i] if forms or v.kind != FORM]
            if i in starts:
                s = starts[i]
                out += [(s.text, v) for v in s.same + s.related]
        return out

    def stems(self, kinds=(SAME, FORM)) -> set:
        """Основы вариантов этих видов — для подсветки (без однобуквенных: «и» из «нефти и нефтепродуктов»)."""
        return {x for _w, v in self.variants(forms=True) if v.kind in kinds for tok in v.key for x in tok
                if len(x) > 1}

    def keys(self, idxs=None) -> list:
        """Все ключи (основы) понятий idxs и их вариантов — для отбора кандидатов."""
        idxs = range(len(self.terms)) if idxs is None else idxs
        out = []
        for i in idxs:
            out.append((self.terms[i][1],))
            out += [v.key for v in self.same[i] + self.related[i]]
        for s in self.spans:
            if any(s.start <= i < s.end for i in idxs):
                out += [v.key for v in s.same + s.related]
        return list(dict.fromkeys(out))

    def term_fts(self, i: int) -> str:
        """Понятие i и его «то же» — для яруса 1 и веса понятия."""
        alts = [key_fts((self.terms[i][1],))] + [key_fts(v.key) for v in self.same[i]]
        return alts[0] if len(alts) == 1 else "(" + " OR ".join(alts) + ")"

    def near_fts(self, s: Span, n: int, cap: int = 64) -> str:
        """
        Понятие из нескольких слов «упоминается» (11.5): его слова (или их «то же») стоят рядом — между ними
        не больше n других слов (NEAR в FTS5; свои слова понятия в это число не входят), или в тексте есть «то же»
        всей фразы — одним словом или словами рядом. Однобуквенные («и» в «нефти и нефтепродуктов») не нужны.
        """
        def group(keys) -> str:
            toks = [t for k in keys for t in k if any(len(x) > 1 for x in t)]
            if not toks:
                return ""
            if len(toks) == 1:
                return '"' + " ".join(toks[0]) + '"'
            return "NEAR(" + " ".join('"' + " ".join(t) + '"' for t in toks) + f", {n + len(toks) - 2})"

        alts = [list(dict.fromkeys([(self.terms[i][1],)] + [v.key for v in self.same[i]]))
                for i in range(s.start, s.end)]
        out = [group(combo) for combo in itertools.islice(itertools.product(*alts), cap)]
        out += [group([v.key]) for v in s.same]
        return "(" + " OR ".join(x for x in dict.fromkeys(out) if x) + ")"

    def fts(self) -> str:
        """Выражение FTS5 яруса 1: все понятия, каждое — словом запроса или его «то же»."""
        starts = {s.start: s for s in self.spans}
        units, i = [], 0
        while i < len(self.terms):
            s = starts.get(i)
            if s is None:
                units.append(self.term_fts(i))
                i += 1
                continue
            inner = " AND ".join(self.term_fts(k) for k in range(s.start, s.end))
            alts = ["(" + inner + ")"] + [key_fts(v.key) for v in s.same]
            units.append("(" + " OR ".join(alts) + ")" if s.same else inner)
            i = s.end
        return " AND ".join(units)


def key_fts(key: tuple) -> str:
    """Ключ → FTS5: слово — фраза его основ, несколько слов — все обязательно (в любом месте фрагмента)."""
    parts = ['"' + " ".join(tok) + '"' for tok in key]
    return parts[0] if len(parts) == 1 else "(" + " AND ".join(parts) + ")"


def plan_query(terms: list, d: Dictionary | None, forms: bool = True) -> Plan:
    """
    Слова запроса → план: другие формы каждого слова (02.2; не зависят от словаря поиска — это то же слово),
    варианты каждого слова и фразы из словаря (самая длинная фраза — слева направо).
    """
    n = len(terms)
    plan = Plan(list(terms), [[] for _ in range(n)], [[] for _ in range(n)])
    if forms:
        for i, (w, stems) in enumerate(terms):
            if len(stems) == 1:
                plan.same[i] = [Variant(f, ((s,),), FORM) for s, f in word_forms(w)]
    if d is None or not d.max_len:
        return plan
    for i, (_w, stems) in enumerate(terms):
        vs = d.variants((stems,))
        plan.same[i] += [v for v in vs if v.kind == SAME]
        plan.related[i] = [v for v in vs if v.kind != SAME]
    i = 0
    while i < n:
        for j in range(min(n, i + d.max_len), i + 1, -1):
            key = tuple(st for _w, st in terms[i:j])
            if d.has(key):
                vs = d.variants(key)
                plan.spans.append(Span(i, j, " ".join(w for w, _st in terms[i:j]),
                                       [v for v in vs if v.kind == SAME], [v for v in vs if v.kind != SAME]))
                i = j
                break
        else:
            i += 1
    return plan


# ---------------------------------------------------------------------------
# Чем понятия нашлись во фрагменте
# ---------------------------------------------------------------------------
TEXT, HEAD, REL = "text", "head", "rel"


def _where(key: tuple, text: str, ctx: str) -> str | None:
    """Ключ в тексте пункта (text), в тексте и заголовках над ним вместе (head) или нигде (None)."""
    toks = [f" {' '.join(t)} " for t in key]
    if all(t in text for t in toks):
        return TEXT
    if all(t in text or t in ctx for t in toks):
        return HEAD
    return None


def match(plan: Plan, stems: str, context: str) -> tuple:
    """
    Для фрагмента (основы текста, основы заголовков над ним): status[i] — понятие i нашлось в тексте (text),
    только с заголовком (head), только через частный случай или связанное слово (rel) или нет (None);
    heads[i] — словом или вариантом, найденным в заголовке (для подписи); rel — [(слова запроса, Variant)].
    """
    text, ctx = f" {stems} ", f" {context} "
    n = len(plan.terms)
    status, head_form, rel = [None] * n, [""] * n, []
    for i, (w, st_) in enumerate(plan.terms):
        for form, key in [(w, (st_,))] + [(v.text, v.key) for v in plan.same[i]]:
            got = _where(key, text, ctx)
            if got == TEXT:
                status[i], head_form[i] = TEXT, ""
                break
            if got == HEAD and status[i] is None:
                status[i], head_form[i] = HEAD, form
    for s in plan.spans:
        for v in s.same:
            got = _where(v.key, text, ctx)
            if got:
                for k in range(s.start, s.end):
                    if status[k] != TEXT:
                        if got == TEXT:
                            status[k], head_form[k] = TEXT, ""
                        elif status[k] is None:
                            status[k], head_form[k] = HEAD, v.text
    for i, (w, _st) in enumerate(plan.terms):
        if status[i] is None:
            found = [v for v in plan.related[i] if _where(v.key, text, ctx)]
            if found:
                status[i] = REL
                rel += [(w, v) for v in found]
    for s in plan.spans:
        if any(status[k] is None for k in range(s.start, s.end)):
            found = [v for v in s.related if _where(v.key, text, ctx)]
            if found:
                for k in range(s.start, s.end):
                    if status[k] is None:
                        status[k] = REL
                rel += [(s.text, v) for v in found]
    return status, head_form, rel
