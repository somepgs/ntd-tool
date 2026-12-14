# -*- coding: utf-8 -*-
"""
ntd_places.py — заголовки над пунктом и полное место пункта (спецификация 11, часть 11.2)
=========================================================================================

Чистые функции без базы данных. Индексация (ntd_index.write_doc) вызывает assign_places для фрагментов
документа; эталон (ntd_eval) сверяет полное место через split_place.

Для каждого фрагмента определяется:
  heads — заголовки над ним, снаружи внутрь. Приложение, раздел, глава, параграф, статья — «по положению»:
          последний такой заголовок выше фрагмента (в приказах и правилах пункты нумеруются подряд: 590,
          591…). Для номеров с точками (СН, СП) — ещё «по номеру»: над 4.2.3 стоят 4.2 и 4. Текст заголовков
          идёт в таблицу chunks_ctx индекса: слово из заголовка главы находит пункт главы.
  place — полное место: «Приложение 1, п. 47», «Глава 9, статья 70, п. 2», «Раздел 2, глава 1, п. 300».

Всё это определено автоматически по тексту — подсказка, которую нужно сверить с оригиналом.
"""
from __future__ import annotations

import re

_RU_LABEL_RE = re.compile(r"^(Приложение|Раздел|Глава|Параграф|Статья)\s+(\S{1,8})$", re.I)
_KZ_LABEL_RE = re.compile(r"^\d{1,3}-(бөлім|тарау|параграф|бап)$", re.I)
_KZ_KIND = {"бөлім": "раздел", "тарау": "глава", "параграф": "параграф", "бап": "статья"}
_DOTTED_RE = re.compile(r"^(?:\d{1,2}|[А-ЯЁA-Z])(?:\.\d{1,3}){1,6}$")
# Строка оглавления: отточие, а за ним номер страницы («Приложение А … Метод катящейся сферы ....... 44»)
_TOC_LEADER_RE = re.compile(r"(?:\.{4,}|…{2,})\s*\d{1,3}\b")
_LEADER_RE = re.compile(r"\s*(?:\.{4,}|…{2,}).*$")

HEAD_MAX = 150      # длина текста заголовка (символов): дальше — обычно уже текст пункта
TOC_SHORT = 200     # строки оглавления короткие: длиннее — это заголовок с текстом
TOC_RUN = 3         # оглавление — не меньше трёх заголовков одного вида подряд без текста между ними


def _fold(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").casefold().replace("ё", "е")).strip()


def label_kind(s: str) -> str | None:
    """Вид заголовка-метки: «Глава 24» → «глава», «5-бап» → «статья»; не метка (номер пункта) — None."""
    s = (s or "").strip()
    m = _RU_LABEL_RE.match(s)
    if m:
        return m.group(1).casefold()
    m = _KZ_LABEL_RE.match(s)
    return _KZ_KIND[m.group(1).casefold()] if m else None


def heading_text(text: str) -> str:
    """Текст заголовка для поиска и показа: без сноски и отточия, в одну строку, не длиннее HEAD_MAX."""
    s = re.split(r"\s*Сноска\.", text or "", maxsplit=1)[0]
    s = _LEADER_RE.sub("", re.sub(r"\s+", " ", s)).strip(" .")
    if len(s) > HEAD_MAX:
        cut = s.rfind(" ", 0, HEAD_MAX)
        s = s[:cut if cut > HEAD_MAX // 3 else HEAD_MAX].rstrip(" ,;:—–-") + "…"
    return s


def number_parents(num: str) -> list:
    """Номера над пунктом с точками, снаружи внутрь: 4.2.3 → [4, 4.2]; без точек — []."""
    num = (num or "").strip()
    if not _DOTTED_RE.match(num):
        return []
    parts = num.split(".")
    return [".".join(parts[:i]) for i in range(1, len(parts))]


def _lower_first(s: str) -> str:
    return s[:1].lower() + s[1:] if s[:1].isupper() and not s[1:2].isupper() else s


def place_text(labels: list, clause: str) -> str:
    """Полное место: метки над пунктом и сам пункт — «Глава 24, параграф 1, п. 590»."""
    parts = list(labels)
    first, _, rest = (clause or "").partition(" / ")
    first, rest = first.strip(), rest.strip()
    if first:
        if label_kind(first):
            if not parts or _fold(parts[-1]) != _fold(first):
                parts.append(first)
        elif first.startswith("Таблица"):
            parts.append(first)
        else:
            parts.append("п. " + first)
    if rest:
        parts.append(rest)
    return ", ".join(p if i == 0 else _lower_first(p) for i, p in enumerate(parts))


def split_place(s: str) -> tuple:
    """
    Место из эталона → (метки, пункт): «Приложение 1, п. 47» → (["Приложение 1"], "п. 47");
    «Статья 70» → (["Статья 70"], ""); «4.2.3» → ([], "4.2.3").
    """
    labels, rest = [], []
    for part in (s or "").split(","):
        p = part.strip()
        if p:
            (labels if label_kind(p) else rest).append(p)
    return labels, ", ".join(rest)


def _heading_starts(chunks: list) -> dict:
    """
    Фрагменты, с которых начинается заголовок-метка: {номер фрагмента: вид}. Строки оглавления сюда
    не входят, иначе последняя из них «накрыла» бы весь документ (например, «Приложение Е» над п. 5.17):
      - строка с отточием и номером страницы;
      - TOC_RUN и больше заголовков одного вида подряд, где из всех, кроме последнего, не меньше двух третей
        короткие. Статьи закона тоже идут подряд, если текст статьи попал во фрагмент заголовка, но такие
        фрагменты длинные.
    """
    seq = [i for i, ch in enumerate(chunks) if ch.get("kind") != "table"]
    cand = {}
    for i in seq:
        ch = chunks[i]
        clause = (ch.get("clause") or "").strip()
        kind = label_kind(clause)
        if kind and _fold(ch.get("text") or "").startswith(_fold(clause)) \
                and not _TOC_LEADER_RE.search((ch.get("text") or "")[:300]):
            cand[i] = kind
    run: list = []
    toc = set()

    def close():
        short = sum(len(chunks[j].get("text") or "") <= TOC_SHORT for j in run[:-1])
        if len(run) >= TOC_RUN and 3 * short >= 2 * (len(run) - 1):
            toc.update(run)

    for i in seq:
        if i in cand and run and cand[run[-1]] == cand[i]:
            run.append(i)
            continue
        close()
        run = [i] if i in cand else []
    close()
    return {i: k for i, k in cand.items() if i not in toc}


def assign_places(chunks: list) -> None:
    """
    Дописывает каждому фрагменту heads (список текстов заголовков над ним) и place (полное место).
    chunks — фрагменты одного документа по порядку: словари с clause, kind, text.
    """
    starts = _heading_starts(chunks)
    seq = [i for i, ch in enumerate(chunks) if ch.get("kind") != "table"]
    following = {a: starts.get(b) for a, b in zip(seq, seq[1:])}   # вид заголовка сразу за фрагментом
    stack: list = []        # [вид, метка, текст заголовка] — снаружи внутрь
    last: dict = {}         # номер пункта → текст заголовка (последний фрагмент, который с этого номера начинается)
    for i, ch in enumerate(chunks):
        clause = (ch.get("clause") or "").strip()
        first = clause.split(" / ", 1)[0].strip()
        text = ch.get("text") or ""
        if i in starts:
            kind = starts[i]
            if kind == "приложение":
                stack = []                              # приложение — всегда новый верхний уровень
            else:
                kinds = [s[0] for s in stack]
                # Заголовок того же вида закрывает прежний вместе со всем, что внутри. Новый вид вкладывается
                # в текущий, если только сразу за ним не идёт заголовок вида, который уже открыт: «Раздел 2»
                # перед «Глава 10» — раздел выше глав (в одних правилах раздел внутри параграфа, в других — над
                # главами, поэтому порядок видов не задан заранее).
                nxt = following.get(i)
                pos = kinds.index(kind) if kind in kinds else (kinds.index(nxt) if nxt in kinds else None)
                if pos is not None:
                    del stack[pos:]
            heads = [s[2] for s in stack]
            stack.append([kind, first, heading_text(text)])
        else:
            heads = [s[2] for s in stack] + [last[p] for p in number_parents(first) if p in last]
        ch["heads"] = list(dict.fromkeys(h for h in heads if h))
        ch["place"] = place_text([s[1] for s in stack], clause)
        if ch.get("kind") != "table" and first and not label_kind(first) and text.lstrip().startswith(first):
            last[first] = heading_text(text)
