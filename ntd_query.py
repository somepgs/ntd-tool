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
from dataclasses import dataclass, field
from pathlib import Path

from ntd_common import TOOL_DIR, WORD_RE, norm_token

DICT_NAME = "словарь_поиска.xlsx"
TEMPLATE = "search_dictionary.example.csv"

SAME, PART, LINK = "то же", "частный случай", "связано"
RELATIONS = (SAME, PART, LINK)
SERVICE = ("команда", "указатель ответа", "слабое слово")
YES, NO = "да", "нет"

SHEET_WORDS, SHEET_SERVICE, SHEET_HELP = "Слова", "Служебные слова", "Как заполнять"
WORD_HEADERS = ["Слово или фраза", "Связь", "С чем", "Основание", "Включено (да/нет)"]
SERVICE_HEADERS = ["Слово", "Что это: команда / указатель ответа / слабое слово"]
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
    "Лист «Служебные слова» — для разбора фразы (появится позже): команда («найди»), указатель ответа "
    "(«перечень»), слабое слово («требования»).",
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
    finally:
        wb.close()
    return _rows_to_dict(words, service, str(path))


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

    def variants(self):
        """[(слова запроса, Variant)] — всё, что добавлено словарём, в порядке запроса."""
        out = []
        starts = {s.start: s for s in self.spans}
        for i, (w, _st) in enumerate(self.terms):
            out += [(w, v) for v in self.same[i] + self.related[i]]
            if i in starts:
                s = starts[i]
                out += [(s.text, v) for v in s.same + s.related]
        return out

    def stems(self, kinds=(SAME,)) -> set:
        """Основы вариантов этих видов — для подсветки (без однобуквенных: «и» из «нефти и нефтепродуктов»)."""
        return {x for _w, v in self.variants() if v.kind in kinds for tok in v.key for x in tok if len(x) > 1}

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


def plan_query(terms: list, d: Dictionary | None) -> Plan:
    """Слова запроса → план: варианты каждого слова и фразы из словаря (самая длинная фраза — слева направо)."""
    n = len(terms)
    plan = Plan(list(terms), [[] for _ in range(n)], [[] for _ in range(n)])
    if d is None or not d.max_len:
        return plan
    for i, (_w, stems) in enumerate(terms):
        vs = d.variants((stems,))
        plan.same[i] = [v for v in vs if v.kind == SAME]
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
