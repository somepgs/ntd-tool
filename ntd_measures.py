# -*- coding: utf-8 -*-
"""
ntd_measures.py — величины в тексте норм: «не менее 50 м», «до 0,6 МПа», «15 %» (спецификация 02, часть 02.8)
=========================================================================================================

При индексации из текста фрагмента выбираются числа с единицей измерения: условие («не менее», «до», «от … до …»),
значение и единица — и сохраняются в таблицу measures вместе с местом в тексте. Фильтр поиска «Число: от … до …
[единица]» находит фрагменты, где такая величина есть, и подсвечивает её.

Разные написания одной единицы (м3, м³, куб. м; МПа, Мпа) — одна единица. Значение пересчитывается в основную
единицу своей величины (длина — в метры, давление — в паскали…): фильтр «от 0,2 до 0,5 м» находит и «300 мм».
Температура и проценты не пересчитываются.

Величины находятся по шаблонам — автоматически: возможны пропуски и ошибки (особенно после OCR и там, где PDF
потерял верхние индексы: «м 2» вместо «м²»). Это подсказка для поиска, а не замена текста: сверять — по оригиналу.
"""
from __future__ import annotations

import re
from dataclasses import dataclass

from ntd_common import normalize_text

# ---------------------------------------------------------------------------
# Единицы: (написания — регулярное выражение, как показать, величина, множитель к основной единице величины)
# Порядок важен: длинные написания раньше коротких («мм» раньше «м», «кВт» раньше «кВ»).
# ---------------------------------------------------------------------------
LENGTH, AREA, VOLUME, MASS, PRESSURE, TEMP, PERCENT = "длина", "площадь", "объём", "масса", "давление", "температура", "%"
VOLTAGE, CURRENT, POWER, APPARENT, RESIST, TIME = "напряжение", "ток", "мощность", "полная мощность", "сопротивление", "время"
FREQ, FORCE, FLOW, SPEED = "частота", "сила", "расход", "скорость"

UNITS = [
    # расход и скорость — раньше «м», «л», «км»
    (r"л/с", "л/с", FLOW, 0.001),
    (r"м[3³]/ч", "м³/ч", FLOW, 1 / 3600),
    (r"м/с", "м/с", SPEED, 1.0),
    (r"км/ч", "км/ч", SPEED, 1 / 3.6),
    # давление
    (r"кгс/см[2²]", "кгс/см²", PRESSURE, 98066.5),
    (r"М[Пп]а", "МПа", PRESSURE, 1e6),
    (r"кПа", "кПа", PRESSURE, 1e3),
    (r"Па", "Па", PRESSURE, 1.0),
    # площадь и объём — раньше длины
    (r"мм[2²]", "мм²", AREA, 1e-6),
    (r"см[2²]", "см²", AREA, 1e-4),
    (r"км[2²]", "км²", AREA, 1e6),
    (r"м[2²]|м\s2(?![\d)])|кв\.\s?м(?!\w)", "м²", AREA, 1.0),
    (r"м[3³]|м\s3(?![\d)])|куб\.\s?м(?!\w)", "м³", VOLUME, 1.0),
    (r"га", "га", AREA, 1e4),
    (r"литр(?:а|ов)?|л", "л", VOLUME, 0.001),
    # длина
    (r"миллиметр(?:а|ов)?|мм", "мм", LENGTH, 0.001),
    (r"сантиметр(?:а|ов)?|см", "см", LENGTH, 0.01),
    (r"километр(?:а|ов)?|км", "км", LENGTH, 1000.0),
    (r"метр(?:а|ов)?|м", "м", LENGTH, 1.0),
    # масса
    (r"кг", "кг", MASS, 1.0),
    (r"тонн(?:а|ы)?|т", "т", MASS, 1000.0),
    # электричество
    (r"МВ[·*]?А", "МВ·А", APPARENT, 1e6),
    (r"кВ[·*]?А", "кВ·А", APPARENT, 1e3),
    (r"МВт", "МВт", POWER, 1e6),
    (r"кВт", "кВт", POWER, 1e3),
    (r"Вт", "Вт", POWER, 1.0),
    (r"киловольт(?:а|ов)?|кВ", "кВ", VOLTAGE, 1e3),
    (r"вольт(?:а|ов)?|В", "В", VOLTAGE, 1.0),
    (r"кА", "кА", CURRENT, 1e3),
    (r"мА", "мА", CURRENT, 1e-3),
    (r"А", "А", CURRENT, 1.0),
    (r"мкОм", "мкОм", RESIST, 1e-6),
    (r"мОм", "мОм", RESIST, 1e-3),
    (r"кОм", "кОм", RESIST, 1e3),
    (r"М[Оо]м", "МОм", RESIST, 1e6),
    (r"Ом", "Ом", RESIST, 1.0),
    (r"кГц", "кГц", FREQ, 1e3),
    (r"Гц", "Гц", FREQ, 1.0),
    (r"кН", "кН", FORCE, 1e3),
    # время
    (r"мс", "мс", TIME, 0.001),
    (r"сут(?:ок|ки)?", "сут", TIME, 86400.0),
    (r"час(?:а|ов)?|ч", "ч", TIME, 3600.0),
    (r"минут[аы]?|мин", "мин", TIME, 60.0),
    (r"секунд[аы]?|сек|с", "с", TIME, 1.0),
    # без пересчёта
    (r"°\s?[СC]|º\s?[СC]|о[СC]", "°С", TEMP, 1.0),
    (r"%", "%", PERCENT, 1.0),
]
UNIT_INFO = {shown: (qty, factor) for _rx, shown, qty, factor in UNITS}
# Единицы для выбора в окне — по величинам, в привычном порядке
UNIT_CHOICES = ["м", "мм", "см", "км", "м²", "га", "м³", "л", "кг", "т", "МПа", "кПа", "Па", "кгс/см²", "°С", "%",
                "кВ", "В", "кВт", "МВт", "кВ·А", "МВ·А", "А", "кА", "мА", "Ом", "МОм", "Гц", "кН", "ч", "мин", "с",
                "сут", "л/с", "м³/ч", "м/с", "км/ч"]
# Одна буква — легко спутать с предлогом, номером или обозначением: только через пробел после числа
_SPACED_ONLY = {"В", "А", "т", "с", "ч"}
# Не единица, если дальше так: «Статья 1 с изменениями», «п. 3 ч. 2», «т. е.»
_NOT_UNIT_AFTER = {"с": re.compile(r"\s+[а-яё]|\.\s*\d"), "ч": re.compile(r"\.\s*\d"),
                   "т": re.compile(r"\.\s?[а-яё]\.")}

NUM = r"\d{1,3}(?:[ \u00a0]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?"
_NUM_A = rf"(?:{NUM})(?![.,]\d)"
_NUM_B = rf"(?:{NUM})(?![.,]\d)"
# Знак числа: «-40 °С», «−40», «+50», «минус 30» — дефис только вплотную к числу
_SIGN_RE = r"[-−+](?=\d)|(?i:минус|плюс)\s+"
_UNIT_RE = "|".join(f"(?P<u{i}>{rx})" for i, (rx, *_r) in enumerate(UNITS))
_MEASURE_RE = re.compile(
    # перед числом (и его знаком) — не буква, цифра, точка, дробь, дефис: не часть «12.1.004-91», «№ 58-VII», «380/220»
    rf"(?<![\w.,/-])(?P<sa>{_SIGN_RE})?(?P<a>{_NUM_A})"
    rf"(?:(?:\s+(?P<to>до)\s+|\s*(?P<dash>[-–—÷]|\.\.\.|…)\s*|\s*(?P<x>[×хx])\s*)(?P<sb>{_SIGN_RE})?"
    rf"(?P<b>{_NUM_B}))?"
    rf"(?P<sp>[ \u00a0]?)(?:{_UNIT_RE})(?![\w²³·/])")
# Условие перед числом: «не менее», «до», «≥»… (как в тексте — для показа; знак — для отчёта)
_COND_RE = re.compile(r"(?:^|[\s(«])(не\s+менее|не\s+более|не\s+ниже|не\s+выше|не\s+меньше|не\s+больше|не\s+ближе|"
                      r"не\s+далее|не\s+превыша\w*|не\s+свыше|свыше|более|менее|выше|ниже|больше|меньше|от|до|"
                      r"[≥≤<>=])(?:\s+чем)?\s*$", re.I)
_SIGN = {"не менее": "≥", "не ниже": "≥", "не меньше": "≥", "не ближе": "≥", "от": "≥", "≥": "≥",
         "не более": "≤", "не выше": "≤", "не больше": "≤", "не далее": "≤", "не свыше": "≤", "до": "≤", "≤": "≤",
         "свыше": ">", "более": ">", "выше": ">", "больше": ">", ">": ">",
         "менее": "<", "ниже": "<", "меньше": "<", "<": "<", "=": "="}


@dataclass
class Measure:
    """Величина в тексте: значение и единица (как показать), величина, значение в основной единице, условие
    (≥ ≤ > < = или «от–до»), место в тексте [start, end) — всё выражение, вместе с условием."""
    value: float
    unit: str
    qty: str
    base: float
    cond: str
    start: int
    end: int


def to_float(s: str) -> float:
    return float(re.sub(r"[  ]", "", s).replace(",", "."))


def _signed(sign, num: str) -> float:
    """Число со знаком: «-», «−», «минус» — отрицательное."""
    v = to_float(num)
    return -v if sign and (sign[0] in "-−" or sign.lower().startswith("минус")) else v


def _unit_of(m) -> tuple:
    for i, (_rx, shown, qty, factor) in enumerate(UNITS):
        if m.group(f"u{i}") is not None:
            return shown, qty, factor, m.group(f"u{i}")
    raise ValueError("нет единицы")


def find_measures(text: str) -> list:
    """Величины во фрагменте (авто): [Measure]. У «от 10 до 20 м» и «10–20 м» — два значения с одним местом."""
    t = normalize_text(text or "")
    out = []
    for m in _MEASURE_RE.finditer(t):
        shown, qty, factor, raw = _unit_of(m)
        if raw in _SPACED_ONLY and not m.group("sp"):
            continue                                    # «1.1В» — класс, а не вольты
        if raw in _NOT_UNIT_AFTER and _NOT_UNIT_AFTER[raw].match(t, m.end()):
            continue                                    # «Статья 1 с изменениями», «т. е.», «п. 3 ч. 2»
        start = m.start()
        before = max(0, start - 30)
        cm = _COND_RE.search(t[before:start])
        word = re.sub(r"\s+", " ", cm.group(1).lower()) if cm else ""
        if cm:
            start = before + cm.start(1)            # подсветка — вместе с условием: «не менее 50 м»
        values = [_signed(m.group("sa"), m.group("a"))] + \
            ([_signed(m.group("sb"), m.group("b"))] if m.group("b") else [])
        if m.group("to") or m.group("dash"):
            cond = "от–до"
        elif word.startswith("не превыша"):
            cond = "≤"
        else:
            cond = _SIGN.get(word, "=")
        for v in values:
            out.append(Measure(v, shown, qty, v * factor, cond, start, m.end()))
    return out


def parse_number(s) -> float | None:
    """«40», «0,5», «2 400» → число; пусто → None; не число — ValueError с понятным текстом."""
    if s is None or isinstance(s, (int, float)):
        return None if s is None else float(s)
    s = str(s).strip()
    if not s:
        return None
    if not re.fullmatch(r"[+-]?(?:\d{1,3}(?:[ \u00a0]\d{3})+|\d+)(?:[.,]\d+)?", s):
        raise ValueError(f"«Число»: «{s}» — не число. Впишите число цифрами, например 40 или 0,5.")
    return to_float(s)


def _fmt(x: float) -> str:
    return f"{x:g}".replace(".", ",")


@dataclass
class NumberFilter:
    """
    Фильтр «Число: от lo до hi [unit]» (02.8): во фрагменте есть величина той же величины (длина, давление…),
    значение которой в этих пределах после пересчёта в основную единицу. Одна граница может быть не задана.
    """
    lo: float | None
    hi: float | None
    unit: str

    @property
    def qty(self) -> str:
        return UNIT_INFO[self.unit][0]

    def _bounds(self) -> tuple:
        f = UNIT_INFO[self.unit][1]
        eps = 1e-9                                    # «0,3 м» и «300 мм» после пересчёта не всегда равны до бита
        lo = None if self.lo is None else self.lo * f - eps * abs(self.lo * f)
        hi = None if self.hi is None else self.hi * f + eps * abs(self.hi * f)
        return lo, hi

    def sql(self) -> tuple:
        """Условие для WHERE по фрагменту c: (текст, параметры)."""
        lo, hi = self._bounds()
        where, params = ["qty = ?"], [self.qty]
        if lo is not None:
            where.append("base >= ?")
            params.append(lo)
        if hi is not None:
            where.append("base <= ?")
            params.append(hi)
        return "c.id IN (SELECT chunk_id FROM measures WHERE " + " AND ".join(where) + ")", params

    def matches(self, m: Measure) -> bool:
        lo, hi = self._bounds()
        return m.qty == self.qty and (lo is None or m.base >= lo) and (hi is None or m.base <= hi)

    def spans(self, text: str) -> list:
        """Места величин в пределах фильтра — для подсветки."""
        return [(m.start, m.end) for m in find_measures(text) if self.matches(m)]

    def shown(self) -> str:
        """«от 40 до 60 м» — для строки «Искал:»."""
        rng = (f"от {_fmt(self.lo)} до {_fmt(self.hi)}" if self.lo is not None and self.hi is not None else
               f"от {_fmt(self.lo)}" if self.lo is not None else f"до {_fmt(self.hi)}")
        return f"{rng} {self.unit}"


# Пояснение к результатам поиска с «Числом»: величины найдены автоматически
NUMBER_NOTE = ("Числа с единицами программа находит в тексте сама (авто): величину, записанную необычно "
               "(в таблице, формуле, на скане, со степенью), может пропустить или прочитать неверно. "
               "Сверяйте с оригиналом.")


def number_filter(lo, hi, unit: str) -> NumberFilter | None:
    """Поля «Число» → фильтр; ни одной границы — None (фильтра нет). Ошибка — ValueError с понятным текстом."""
    lo, hi = parse_number(lo), parse_number(hi)
    if lo is None and hi is None:
        return None
    unit = (unit or "").strip()
    if unit not in UNIT_INFO:
        raise ValueError(f"«Число»: единица «{unit}» программе не знакома. Выберите единицу из списка: "
                         + ", ".join(UNIT_CHOICES) + ".")
    if lo is not None and hi is not None and lo > hi:
        raise ValueError(f"«Число»: «от» ({_fmt(lo)}) больше, чем «до» ({_fmt(hi)}) — поменяйте их местами.")
    return NumberFilter(lo, hi, unit)


def number_text(lo, hi, unit: str) -> str:
    """«число: от 40 до 60 м» — то же, что в строке «Искал:»."""
    return "число: " + NumberFilter(lo, hi, unit).shown()
