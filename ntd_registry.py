# -*- coding: utf-8 -*-
"""
ntd_registry.py — реестр статусов документов (реестр_НТД.xlsx)
==============================================================

Статус документа в РК вписывает только человек. Программа реестр читает, добавляет в него новые документы,
отмечает исчезнувшие файлы и обновляет путь у документа, который переехал или переименован. Данные человека
не удаляет.

Строка реестра привязана к отпечатку файла — SHA-256 его содержимого (ADR 0011, спецификация 07, часть Б):
отпечатки считает update_fingerprints и хранит индекс (таблица fingerprints), служебный столбец реестра — их
копия. Строка без отпечатка находится по пути в библиотеке (docs.relpath). Порядок поиска строки — _match_rows,
один для чтения (read_registry) и записи (update_registry).

Запись реестра — только через save_registry (спецификация 07, часть А): копия прежнего файла в папку
«копии_реестра», запись во временный файл с проверкой, затем замена одной операцией. Реестр, открытый в Excel,
и книга с фигурами или рисунками (openpyxl их потеряет) не перезаписываются.
"""
from __future__ import annotations

import hashlib
import os
import re
import shutil
import sqlite3
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from ntd_common import Settings

REG_HEADERS = ["Файл (путь в библиотеке)", "Обозначение (определено автоматически — проверить)",
               "Статус в РК", "Дата проверки статуса", "Чем подтверждён статус (источник)",
               "Примечание", "Наличие файла", "Отпечаток файла (служебный — не менять)"]
FP_HEADER = REG_HEADERS[7]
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
      4) книга пишется во временный файл рядом с реестром и открывается заново: прежние заголовки на месте
         (новые столбцы — только справа), строк с данными человека не меньше, чем было;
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
            why = ("другая строка заголовков" if after[0][:len(before[0])] != before[0] else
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


# ---------------------------------------------------------------------------
# Строка документа — по отпечатку файла (ADR 0011, спецификация 07, часть Б)
# ---------------------------------------------------------------------------
def path_key(p) -> str:
    """Путь файла для сравнения: в Windows регистр букв в пути не важен."""
    return os.path.normcase(str(p))


def file_sha256(path) -> str:
    """Отпечаток файла: SHA-256 его содержимого."""
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def update_fingerprints(con: sqlite3.Connection, files, prune: bool = True) -> tuple:
    """
    Отпечатки файлов библиотеки — в таблице fingerprints индекса. Считаются только у новых и изменённых файлов
    (другой размер или время изменения). files — [(папка библиотеки, путь)]; prune — убрать отпечатки файлов,
    которых больше нет. → (сколько отпечатков посчитано, [«файл: почему не прочитался»]).
    """
    known = {path_key(r[0]): r for r in con.execute("SELECT path, size, mtime, sha256 FROM fingerprints")}
    done, errors, present = 0, [], set()
    for _root, p in files:
        key = path_key(p)
        present.add(key)
        try:
            s = p.stat()
        except OSError:
            continue
        k = known.get(key)
        if k and (k[1], k[2]) == (s.st_size, int(s.st_mtime)):
            if k[0] != str(p):           # тот же файл, путь записан в другом регистре
                con.execute("UPDATE fingerprints SET path = ? WHERE path = ?", (str(p), k[0]))
            continue
        try:
            sha = file_sha256(p)
        except OSError as e:
            errors.append(f"{p}: {e}")
            continue
        if k:
            con.execute("DELETE FROM fingerprints WHERE path = ?", (k[0],))
        con.execute("INSERT OR REPLACE INTO fingerprints(path, size, mtime, sha256) VALUES(?,?,?,?)",
                    (str(p), s.st_size, int(s.st_mtime), sha))
        done += 1
    if prune:
        for key, k in known.items():
            if key not in present:
                con.execute("DELETE FROM fingerprints WHERE path = ?", (k[0],))
    con.commit()
    return done, errors


def _match_rows(docs, rows) -> tuple:
    """
    Чья строка реестра (спецификация 07, п. 8). docs — [(путь в библиотеке, отпечаток или "")], rows —
    [(путь в строке, отпечаток в строке)]. → ({номер документа: номер строки}, {строки, у которых файл
    изменился}, {строки-повторы: тот же отпечаток, что у строки найденного документа}).
      1. строка с тем же отпечатком — это она (один и тот же файл в двух папках — одна строка на двоих);
      2. иначе строка с тем же путём, у которой отпечаток пустой или другой и на которую не претендует
         другой документ; отпечаток был и другой — файл изменился (новая редакция под тем же именем);
      3. иначе строки нет — документ получит новую.
    """
    first_fp, by_path = {}, {}
    for j, (rel, fp) in enumerate(rows):
        if fp:
            first_fp.setdefault(fp, j)
        if rel:
            by_path.setdefault(rel.lower(), []).append(j)
    shas = {sha for _rel, sha in docs if sha}
    out, of_sha = {}, {}
    for i, (_rel, sha) in enumerate(docs):
        if sha in first_fp:
            out[i] = of_sha[sha] = first_fp[sha]
    taken, changed = set(out.values()), set()
    for i, (rel, sha) in enumerate(docs):
        if i in out:
            continue
        if sha and sha in of_sha:        # копия того же файла в другой папке уже нашла свою строку
            out[i] = of_sha[sha]
            continue
        for j in by_path.get(rel.lower(), []):
            fp = rows[j][1]
            if j in taken or (fp and fp in shas):
                continue                 # строка занята или принадлежит другому найденному файлу
            out[i] = j
            taken.add(j)
            if sha:
                of_sha[sha] = j
                if fp and fp != sha:
                    changed.add(j)
            break
    repeats = {j for j, (_rel, fp) in enumerate(rows) if fp in shas and j not in taken}
    return out, changed, repeats


def _fp_column(head) -> int | None:
    """Номер столбца отпечатка (с 0) по строке заголовков; None — столбца ещё нет."""
    return next((i for i, v in enumerate(head) if str(v or "").strip() == FP_HEADER), None)


def _sorted_docs(docs) -> list:
    """Документы в постоянном порядке: от него зависит, чей путь видно в общей строке двух копий файла."""
    return sorted(docs, key=lambda d: (d["relpath"].lower(), path_key(d.get("path") or "")))


def _index_docs(st: Settings) -> list:
    """[{path, relpath, sha256}] документов индекса."""
    con = sqlite3.connect(st.index_db)
    try:
        try:
            q = ("SELECT d.path, d.relpath, IFNULL(f.sha256, '') FROM docs d "
                 "LEFT JOIN fingerprints f ON f.path = d.path")
            rows = con.execute(q).fetchall()
        except sqlite3.OperationalError:     # индекс прежней версии, без отпечатков
            rows = [(p, rel, "") for p, rel in con.execute("SELECT path, relpath FROM docs")]
    finally:
        con.close()
    return _sorted_docs({"path": p, "relpath": rel, "sha256": sha} for p, rel, sha in rows)


def read_registry(st: Settings) -> dict:
    """
    Статусы документов индекса: {path_key(путь файла): {designation, status, date, source, note, presence}}.
    Строка документа находится по отпечатку файла, а строка без отпечатка — по пути в библиотеке (ADR 0011).
    """
    if not st.registry.exists() or not st.index_db.exists():
        return {}
    try:
        docs = _index_docs(st)
        import openpyxl
        wb = openpyxl.load_workbook(st.registry, read_only=True, data_only=True)
        try:
            table = [tuple(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
        finally:
            wb.close()
    except Exception as e:  # noqa: BLE001 — реестр открыт или повреждён: поиск всё равно работает
        print(f"(Не удалось прочитать реестр {st.registry.name}: {e})")
        return {}
    fpc = _fp_column(table[0]) if table else None
    entries, rows = [], []
    for row in table[1:]:
        vals = [("" if v is None else str(v).strip()) for v in (list(row) + [""] * 7)[:7]]
        fp = str(row[fpc] or "").strip() if fpc is not None and fpc < len(row) else ""
        d = vals[3]
        if d[:10].count("-") == 2 and " " in d:   # дата из Excel → только дата
            d = d[:10]
        rows.append((vals[0], fp))
        entries.append({"designation": vals[1], "status": vals[2], "date": d, "source": vals[4], "note": vals[5],
                        "presence": vals[6]})
    match, changed, _repeats = _match_rows([(x["relpath"], x["sha256"]) for x in docs], rows)
    out = {}
    for i, j in match.items():          # файл сменился, а реестр ещё не обновлён — пометка та же, что в реестре
        out[path_key(docs[i]["path"])] = ({**entries[j], "presence": "файл изменился — проверьте статус"}
                                          if j in changed else entries[j])
    return out


def update_registry(st: Settings, docs) -> str:
    """
    Привести реестр в соответствие с индексом. docs — [{path, relpath, title, sha256}]. Строку документа находит
    по отпечатку файла (_match_rows), обновляет путь, отпечаток и «Наличие файла»; новым документам добавляет
    строки; строки исчезнувших файлов помечает «файл не найден» и не удаляет. Данные человека не трогает.
    Ничего не изменилось — реестр не перезаписывается (и копия не делается).
    """
    try:
        import openpyxl
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.worksheet.datavalidation import DataValidation
    except ImportError:
        return "реестр не обновлён: нет библиотеки openpyxl"
    docs = _sorted_docs(docs)
    dirty = not st.registry.exists()
    if not dirty:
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
        for col, w in zip("ABCDEFGH", (55, 34, 14, 14, 40, 30, 16, 20)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
        dv = DataValidation(type="list", formula1=f'"{REG_STATUSES}"', allow_blank=True)
        dv.add("C2:C5000")
        ws.add_data_validation(dv)
    head = [c.value for c in ws[1]]
    fpc = _fp_column(head)
    if fpc is None:                      # реестр без столбца отпечатка: столбец — после последнего заголовка
        fpc = max([i for i, v in enumerate(head) if str(v or "").strip()] + [len(REG_HEADERS) - 2]) + 1
        cell = ws.cell(row=1, column=fpc + 1, value=FP_HEADER)
        cell.font = Font(bold=True, color="808080")
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[cell.column_letter].width = 20
        dirty = True
    nums, rows = [], []
    for (a,) in ws.iter_rows(min_row=2, max_col=1):
        rel = str(a.value or "").strip()
        fp = str(ws.cell(row=a.row, column=fpc + 1).value or "").strip()
        if rel or fp:
            nums.append(a.row)
            rows.append((rel, fp))
    match, changed_rows, repeats = _match_rows([(d["relpath"], d.get("sha256") or "") for d in docs], rows)
    owner = {}
    for i, j in sorted(match.items()):
        owner.setdefault(j, i)

    def put(r, col, value):
        nonlocal dirty
        cell = ws.cell(row=r, column=col)
        if cell.value != value:
            cell.value = value
            dirty = True

    today = _now().strftime("%d.%m.%Y") if changed_rows else ""
    added = missing = changed = 0
    for j, r in enumerate(nums):
        presence = str(ws.cell(row=r, column=7).value or "")
        if j in owner:
            d = docs[owner[j]]
            put(r, 1, d["relpath"])
            if d.get("sha256"):
                put(r, fpc + 1, d["sha256"])
            if j in changed_rows:
                put(r, 7, f"файл изменился {today} — проверьте статус")
                changed += 1
            elif not presence.startswith("файл изменился"):   # пометку снимает человек, проверив статус
                put(r, 7, "есть")
        elif j in repeats:
            put(r, 7, "повтор строки — оставьте одну")
        else:
            put(r, 7, "файл не найден")
            missing += 1
    new_shas = set()
    for i, d in enumerate(docs):
        sha = d.get("sha256") or ""
        if i in match or (sha and sha in new_shas):
            continue                     # копия того же файла в другой папке — та же новая строка
        new_shas.add(sha)
        title, stem = d.get("title") or "", Path(d["relpath"]).stem
        values = [d["relpath"], f"{title} (авто)" if title and title != stem else "", "", "", "", "", "есть"]
        ws.append(values + [None] * (fpc - len(values)) + [sha or None])
        added += 1
        dirty = True
    if dirty:
        try:
            save_registry(st, wb)
        except RegistryNotSaved as e:
            return str(e)
    msg = f"реестр {st.registry.name}: добавлено {added}"
    if missing:
        msg += f", файлов не найдено {missing}"
    if changed:
        msg += f", файлов изменилось {changed} — проверьте статус"
    return msg
