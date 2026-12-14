# -*- coding: utf-8 -*-
"""
ntd_registry.py — реестр статусов документов (реестр_НТД.xlsx)
==============================================================

Статус документа в РК вписывает только человек. Программа реестр читает, добавляет в него новые документы,
отмечает исчезнувшие файлы и переносит строки, когда у документа меняется путь в библиотеке (изменился
список папок библиотеки). Данные человека не удаляет.

Строка реестра привязана к пути документа внутри папки библиотеки (docs.relpath), без самой папки.

Запись реестра — только через save_registry (спецификация 07, часть А): копия прежнего файла в папку
«копии_реестра», запись во временный файл с проверкой, затем замена одной операцией. Реестр, открытый в Excel,
и книга с фигурами или рисунками (openpyxl их потеряет) не перезаписываются.

Перенос при смене папок библиотеки (вызывает ntd_index.py):
    rename_registry_rows  — перенести строки реестра разом по таблице «старый путь → новый»;
    plan_moves            — решить по результату: кто переезжает, кто остаётся, какие новые файлы ждут,
                            текст для журнала (без Excel и SQLite);
    move_documents        — то и другое вместе.
"""
from __future__ import annotations

import os
import re
import shutil
import sqlite3
import tempfile
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from ntd_common import Settings

REG_HEADERS = ["Файл (путь в библиотеке)", "Обозначение (определено автоматически — проверить)",
               "Статус в РК", "Дата проверки статуса", "Чем подтверждён статус (источник)",
               "Примечание", "Наличие файла"]
REG_STATUSES = "действует,отменён,заменён,изменён,не проверен"


# ---------------------------------------------------------------------------
# Безопасная запись реестра (спецификация 07, часть А)
# ---------------------------------------------------------------------------
BACKUP_DIR = "копии_реестра"
_STAMP = "%Y-%m-%d_%H-%M-%S"
# Части книги .xlsx, которые openpyxl при сохранении теряет или пересобирает не полностью: фигуры, рисунки,
# диаграммы, элементы управления, внедрённые объекты, макросы. Примечания к ячейкам (vmlDrawing) он сохраняет.
_LOST_PARTS = ("xl/drawings/drawing", "xl/charts/", "xl/media/", "xl/vbaProject.bin", "xl/ctrlProps/",
               "xl/activeX/", "xl/embeddings/")
SHAPES_NOTE = ("реестр НЕ обновлён: В реестре есть фигуры или рисунки, которые программа не умеет сохранять. "
               "Перенесите их в отдельный файл — тогда реестр снова будет обновляться")
LOCKED_NOTE = ("реестр НЕ обновлён: файл {name} открыт в Excel или доступен только для чтения — "
               "закройте его (или снимите «только чтение») и запустите индексацию ещё раз")


class RegistryNotSaved(Exception):
    """Реестр не сохранён и не изменён; текст — что сказать человеку. locked — файл занят или «только чтение»."""

    def __init__(self, text: str, locked: bool = False):
        super().__init__(text)
        self.locked = locked


def _now() -> datetime:
    return datetime.now()


def backup_dir(st: Settings) -> Path:
    """Папка копий реестра — рядом с ним."""
    return st.registry.parent / BACKUP_DIR


def _locked(path: Path) -> bool:
    """Файл открыт в Excel или «только для чтения»: открыть его на запись нельзя. Содержимое не меняется."""
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True


def _unsaved_parts(path: Path) -> str:
    """Часть книги, которую openpyxl не сохранит ('' — таких нет)."""
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
    except (OSError, zipfile.BadZipFile):
        return ""                # не книга .xlsx — об этом раньше скажет openpyxl
    return next((n for n in names if n.startswith(_LOST_PARTS)), "")


def _has_human_data(values) -> bool:
    """В строке реестра (значения ячеек) есть то, что вписал человек: статус, дата, источник, примечание,
    проверенное обозначение."""
    vals = [("" if v is None else str(v).strip()) for v in list(values)[1:6]] + [""] * 5
    return any(vals[1:5]) or (vals[0] != "" and not vals[0].endswith("(авто)"))


def _head_and_human_rows(path: Path) -> tuple:
    """(строка заголовков, число строк с данными человека) первого листа книги."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        rows = wb.worksheets[0].iter_rows(values_only=True)
        head = list(next(rows, ()))
        while head and head[-1] is None:
            head.pop()
        return tuple(head), sum(1 for r in rows if r and _has_human_data(r))
    finally:
        wb.close()


def _backups(folder: Path, reg: Path) -> list:
    """[((дата, номер), путь)] копий реестра в папке копий, от старой к новой. Другие файлы этой папки сюда
    не попадают."""
    pat = re.compile(rf"{re.escape(reg.stem)}_(\d{{4}}-\d\d-\d\d_\d\d-\d\d-\d\d)(?:_(\d+))?"
                     rf"{re.escape(reg.suffix)}", re.IGNORECASE)
    found = []
    for p in folder.iterdir():
        m = pat.fullmatch(p.name)
        if m and p.is_file():
            found.append(((m[1], int(m[2] or 1)), p))
    return sorted(found)


def _make_backup(st: Settings) -> Path:
    """Копия реестра в папку копий: <имя>_<гггг-мм-дд_чч-мм-сс>.xlsx (вторая за ту же секунду — с номером _2…);
    лишние старые копии удаляются. Только что сделанная копия не удаляется никогда (даже если часы ушли назад)."""
    reg, folder = st.registry, backup_dir(st)
    folder.mkdir(parents=True, exist_ok=True)
    stamp = _now().strftime(_STAMP)
    n = max((k[1] for k, _p in _backups(folder, reg) if k[0] == stamp), default=0) + 1
    while True:
        dest = folder / (f"{reg.stem}_{stamp}" + (f"_{n}" if n > 1 else "") + reg.suffix)
        if not dest.exists():
            break
        n += 1
    shutil.copy2(reg, dest)
    others = [p for _k, p in _backups(folder, reg) if p != dest]
    for old in others[:max(0, len(others) - (max(1, st.registry_backups) - 1))]:
        try:
            old.unlink()
        except OSError:
            pass                 # копию открыли в Excel — удалится в следующий раз
    return dest


def save_registry(st: Settings, wb) -> Path | None:
    """
    Сохранить книгу реестра wb вместо st.registry. → копия прежнего реестра (None — реестра ещё не было).
    Если сохранить нельзя — RegistryNotSaved, а реестр остаётся как был:
      1) реестр открыт в Excel или «только для чтения» — ничего не делаем, копию тоже;
      2) в книге фигуры, рисунки, диаграммы или макросы — не перезаписываем: openpyxl их потеряет;
      3) копия прежнего реестра — в папку «копии_реестра», хранятся последние st.registry_backups;
      4) книга пишется во временный файл рядом с реестром и открывается заново: заголовки те же,
         строк с данными человека не меньше, чем было;
      5) только после проверки временный файл одной операцией (os.replace) заменяет реестр.
    """
    reg = st.registry
    exists = reg.exists()
    if exists and _locked(reg):
        raise RegistryNotSaved(LOCKED_NOTE.format(name=reg.name), locked=True)
    if exists and _unsaved_parts(reg):
        raise RegistryNotSaved(SHAPES_NOTE)
    try:
        reg.parent.mkdir(parents=True, exist_ok=True)
        before = _head_and_human_rows(reg) if exists else (tuple(REG_HEADERS), 0)
        backup = _make_backup(st) if exists else None
    except Exception as e:  # noqa: BLE001 — копии нет: реестр не трогаем
        raise RegistryNotSaved(f"реестр НЕ обновлён: не удалось сохранить его копию в папку {BACKUP_DIR} ({e}) — "
                               "реестр не изменён") from e
    fd, name = tempfile.mkstemp(prefix=f"~{reg.stem}_", suffix=reg.suffix, dir=reg.parent)
    os.close(fd)
    tmp = Path(name)
    try:
        if exists:
            try:
                shutil.copymode(reg, tmp)    # права файла — как у прежнего реестра
            except OSError:
                pass
        try:
            wb.save(tmp)
        except Exception as e:  # noqa: BLE001
            raise RegistryNotSaved(f"реестр НЕ обновлён: не удалось записать файл ({e}) — реестр не изменён") from e
        try:
            after = _head_and_human_rows(tmp)
            why = ("другая строка заголовков" if after[0] != before[0] else
                   f"строк с вашими данными {after[1]} вместо {before[1]}" if after[1] < before[1] else "")
        except Exception as e:  # noqa: BLE001
            why = f"файл не открывается ({e.__class__.__name__})"
        if why:
            raise RegistryNotSaved(f"реестр НЕ обновлён: записанный файл не прошёл проверку ({why}) — "
                                   "реестр не изменён")
        try:
            os.replace(tmp, reg)
        except PermissionError as e:     # реестр успели открыть в Excel
            raise RegistryNotSaved(LOCKED_NOTE.format(name=reg.name), locked=True) from e
        except OSError as e:
            raise RegistryNotSaved(f"реестр НЕ обновлён: не удалось заменить файл ({e}) — реестр не изменён") from e
    finally:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
    if backup:
        print(f"Реестр: копия сохранена ({Path(BACKUP_DIR) / backup.name})")
    return backup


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


def _registry_human_data(row) -> bool:
    """В строке реестра (ячейки openpyxl) есть то, что вписал человек."""
    return _has_human_data(c.value for c in row)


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
        save_registry(st, wb)
    except RegistryNotSaved as e:
        out["error"] = (f"реестр {st.registry.name} нельзя сохранить (открыт в Excel или только для чтения)"
                        if e.locked else str(e))
        out["conflicts"] = []
        return out
    out["moved"] = len(go)
    return out


def update_registry(st: Settings, docs) -> str:
    """Добавляет в реестр новые документы, отмечает исчезнувшие файлы. Данные пользователя не трогает.
    Ничего не изменилось — реестр не перезаписывается (и копия не делается)."""
    try:
        import openpyxl
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.worksheet.datavalidation import DataValidation
    except ImportError:
        return "реестр не обновлён: нет библиотеки openpyxl"
    present = {d["relpath"].lower(): d for d in docs}
    changed = not st.registry.exists()
    if not changed:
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
        mark = "есть" if key in present else "файл не найден"
        missing += mark != "есть"
        if cell.value != mark:
            cell.value = mark
            changed = True
    for key, d in sorted(present.items()):
        if key not in seen:
            title, stem = d.get("title") or "", Path(d["relpath"]).stem
            ws.append([d["relpath"], f"{title} (авто)" if title and title != stem else "",
                       "", "", "", "", "есть"])
            added += 1
            changed = True
    if changed:
        try:
            save_registry(st, wb)
        except RegistryNotSaved as e:
            return str(e)
    msg = f"реестр {st.registry.name}: добавлено {added}"
    if missing:
        msg += f", файлов не найдено {missing}"
    return msg


# ---------------------------------------------------------------------------
# Перенос документов при смене папок библиотеки
# ---------------------------------------------------------------------------
def path_key(p) -> str:
    """Путь файла для сравнения: в Windows регистр букв в пути не важен."""
    return os.path.normcase(str(p))


def previous_docs(st) -> dict:
    """{path_key: (папка библиотеки, путь в библиотеке)} из существующего индекса (перед пересозданием)."""
    if not st.index_db.exists():
        return {}
    try:
        con = sqlite3.connect(st.index_db)
        try:
            return {path_key(p): (r, rel) for p, r, rel in con.execute("SELECT path, root, relpath FROM docs")}
        finally:
            con.close()
    except sqlite3.Error:
        return {}


def _pairs(pairs) -> str:
    text = "; ".join(f"«{old}» → «{new}»" for old, new in pairs[:5])
    return text + (f" и ещё {len(pairs) - 5}" if len(pairs) > 5 else "")


def _registry_outcome(moving: dict, res: dict) -> tuple:
    """
    Что получилось с переносом строк реестра (res — ответ rename_registry_rows).
    → (ключи документов, которые остаются на прежнем месте, текст для журнала).
    """
    if not moving:
        return set(), ""
    if res["error"]:
        stay = {key for key, (_, old, new) in moving.items() if old.lower() != new.lower()}
        return stay, (f"Папки библиотеки изменились, но документы пока остаются в прежних разделах ({len(stay)}): "
                      f"{res['error']}. Закройте реестр (или снимите с него «только чтение») и обновите индекс "
                      "ещё раз — статусы перенесутся вместе с документами.") if stay else ""
    held = {old.lower() for old, _new, _why in res["conflicts"]}
    stay = {key for key, (_, old, _new) in moving.items() if old.lower() in held}
    n = len(moving) - len(stay)
    lines = []
    if n:
        lines.append(f"Папки библиотеки изменились — документы перенесены в новые разделы: {n}"
                     + (f"; строки реестра перенесены вместе с ними: {res['moved']}" if res["moved"] else ""))
    why = {w: [(o, nw) for o, nw, x in res["conflicts"] if x == w] for w in ("строка", "два", "очередь")}
    if why["строка"]:
        lines.append(f"Реестр: на новом пути уже есть другая строка со статусом или примечанием — документы "
                     f"остаются в прежних разделах ({len(why['строка'])}), пока в реестре не останется одна строка "
                     f"из двух (лишнюю удалите): {_pairs(why['строка'])}.")
    if why["два"]:
        lines.append(f"Реестр: на один и тот же путь переходят два документа из разных папок библиотеки — они "
                     f"остаются в прежних разделах ({len(why['два'])}); переименуйте файл или папку у одного из них: "
                     f"{_pairs(why['два'])}.")
    if why["очередь"]:
        lines.append(f"Ждут своей очереди ({len(why['очередь'])}): новый путь пока занят документом, который сам "
                     f"остаётся на месте, — эти документы перенесутся сами вслед за ним, удалять ничего не нужно: "
                     f"{_pairs(why['очередь'])}.")
    return stay, "\n".join(lines)


def hold_back(stay: set, moving: dict, fresh: dict) -> tuple:
    """
    Документ, который остаётся в прежней папке библиотеки, сохраняет прежний путь в библиотеке. Этот путь не
    должен достаться другому документу (иначе у двух документов будет одна строка реестра и один статус):
    переезжающий туда документ тоже остаётся на месте, новый — пока не добавляется в индекс.
    moving — {ключ: (прежняя папка, прежний путь, новый путь)}, fresh — {ключ: путь} новых документов.
    → (все остающиеся, сколько из них добавилось здесь, ключи отложенных новых документов).
    """
    stay, extra = set(stay), 0
    while stay:
        taken = {moving[k][1].lower() for k in stay}
        more = {k for k, (_, old, new) in moving.items()
                if k not in stay and old.lower() != new.lower() and new.lower() in taken}
        if not more:
            break
        stay |= more
        extra += len(more)
    taken = {moving[k][1].lower() for k in stay}
    return stay, extra, {k for k, rel in fresh.items() if rel.lower() in taken}


def hold_back_note(extra: int, wait: list) -> str:
    lines = []
    if extra:
        lines.append(f"Ещё документы остаются в прежних разделах ({extra}): их новый путь в библиотеке пока занят "
                     "документом, который сам остаётся на месте, — перенесутся вслед за ним.")
    if wait:
        lines.append(f"Новые документы пока не добавлены в индекс ({len(wait)}): путь в библиотеке у них такой же, "
                     "как у документа, который ещё остаётся в прежнем разделе, — добавятся, когда он переедет: "
                     + "; ".join(f"«{rel}»" for rel in sorted(wait)[:5])
                     + (f" и ещё {len(wait) - 5}" if len(wait) > 5 else "") + ".")
    return "\n".join(lines)


@dataclass
class MovePlan:
    """Решение о документах, у которых изменился путь в библиотеке."""
    stay: set = field(default_factory=set)    # остаются в прежней папке библиотеки (под прежним путём)
    wait: set = field(default_factory=set)    # новые документы, которые пока не добавляются в индекс
    note: str = ""                             # текст для журнала индексации


def plan_moves(moving: dict, fresh: dict, res: dict) -> MovePlan:
    """
    moving — {ключ: (прежняя папка библиотеки, прежний путь в библиотеке, новый путь)} документов, у которых
    изменился путь; fresh — {ключ: путь в библиотеке} новых документов; res — ответ rename_registry_rows.
    """
    stay, note = _registry_outcome(moving, res)
    stay, extra, wait = hold_back(stay, moving, fresh)
    note = "\n".join(x for x in (note, hold_back_note(extra, [fresh[k] for k in wait])) if x)
    return MovePlan(stay, wait, note)


def move_documents(st, moving: dict, fresh: dict) -> MovePlan:
    """Перенести строки реестра вслед за документами и решить, кто переезжает (см. plan_moves)."""
    res = rename_registry_rows(st, {old: new for _, old, new in moving.values()}) if moving else {}
    return plan_moves(moving, fresh, res)
