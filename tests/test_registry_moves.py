# -*- coding: utf-8 -*-
"""
Перенос строк реестра при смене папок библиотеки — случайные сценарии.

Каждый сценарий: маленькая библиотека из TXT-файлов, несколько обновлений индекса подряд. Между ними меняется
список папок библиотеки, появляются и исчезают файлы, человек вписывает статусы в реестр, реестр иногда
«открыт в Excel» (не сохраняется), иногда индекс пересоздаётся. После каждого обновления проверяется:

1. ни один статус, вписанный человеком, не пропал и не раздвоился;
2. у каждого документа в индексе его статус находится по его пути в индексе (документ и строка реестра
   не разлучаются);
3. когда реестр можно сохранить и конфликтов быть не может — документ в разделе по новому списку папок,
   все файлы библиотеки в индексе.

Зерно случайных чисел фиксировано: сценарии одни и те же при каждом запуске. Больше сценариев:
    NTD_FUZZ=500 python -m pytest tests/test_registry_moves.py
"""
import contextlib
import io
import os
import random
from pathlib import Path

import pytest
from conftest import write_config

import ntd_index
from ntd_common import connect_db, load_settings

FOLDERS = ["norm", "norm/oil", "norm/oil/rus", "norm/general", "arch", "arch/oil"]
FILES = ["norm/a.txt", "norm/oil/a.txt", "norm/oil/rus/a.txt", "norm/oil/rus/b.txt", "norm/general/a.txt",
         "arch/a.txt", "arch/oil/a.txt", "arch/oil/b.txt"]
LIBRARIES = [["norm"], ["norm/oil"], ["norm/oil", "norm/general"], ["norm/general", "norm/oil"], ["norm", "arch"],
             ["norm/oil/rus"], ["arch"], ["norm/oil", "arch"], ["arch/oil", "norm/general"], ["norm/oil", "norm"]]
CASES = int(os.environ.get("NTD_FUZZ") or 40)


class World:
    def __init__(self, base: Path, rnd: random.Random):
        self.base, self.rnd = base, rnd
        for f in FOLDERS:
            (base / f).mkdir(parents=True, exist_ok=True)
        self.work = base / "work"
        self.work.mkdir()
        self.cfg = self.work / "config.ini"
        self.status = {}             # файл (полный путь) → статус, вписанный человеком
        self.ever = set()            # все когда-либо вписанные статусы
        self.lost_owner = False      # был удалён файл, у строки которого есть статус человека
        self.n = 0

    def set_library(self, folders):
        write_config(self.cfg, " | ".join(str(self.base / f) for f in folders), self.work, ocr=False)

    def add_file(self, rel):
        p = self.base / rel
        if not p.exists():
            p.write_text("Резервуары для нефтепродуктов. Тестовый текст " + rel, encoding="utf-8")

    def remove_file(self, rel):
        p = self.base / rel
        if p.exists():
            p.unlink()
            if str(p) in self.status:
                del self.status[str(p)]
                self.lost_owner = True

    def run(self, locked=False, force=False):
        st = load_settings(self.cfg)
        args = ["--config", str(self.cfg)] + (["--force"] if force else [])
        with contextlib.ExitStack() as stack:
            if locked:
                stack.enter_context(registry_locked(st.registry))
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                rc = ntd_index.main(args)
        assert rc in (0, 2), out.getvalue()
        # Файл ушёл из индекса (удалён или его папку убрали из библиотеки): строка реестра со статусом остаётся
        # под прежним путём с пометкой «файл не найден». Если файл вернётся под другим путём, для программы
        # это новый документ — прежний статус к нему не привязывается (известное ограничение).
        present = {d["path"] for d in self.index()}
        for path in [p for p in self.status if p not in present]:
            del self.status[path]
            self.lost_owner = True
        return out.getvalue()

    def index(self):
        con = connect_db(load_settings(self.cfg))
        try:
            return [dict(r) for r in con.execute("SELECT path, root, relpath FROM docs")]
        finally:
            con.close()

    def registry(self):
        import openpyxl
        ws = openpyxl.load_workbook(load_settings(self.cfg).registry).worksheets[0]
        return [(str(r[0].value or "").strip().lower(), r) for r in ws.iter_rows(min_row=2) if r[0].value], ws

    def human_writes(self):
        """Человек вписывает статусы нескольким документам (тем, у кого строка ещё пустая)."""
        rows, ws = self.registry()
        by_key = {}
        for key, r in rows:
            by_key.setdefault(key, []).append(r)
        docs = [d for d in self.index() if not shared(self.index(), d)]
        for d in self.rnd.sample(docs, k=min(len(docs), self.rnd.randint(0, 2))):
            if d["path"] in self.status or len(by_key.get(d["relpath"].lower(), [])) != 1:
                continue
            row = by_key[d["relpath"].lower()][0]
            if row[2].value:
                continue
            self.n += 1
            row[2].value = f"S{self.n}"
            self.status[d["path"]] = f"S{self.n}"
            self.ever.add(f"S{self.n}")
        ws.parent.save(load_settings(self.cfg).registry)

    def check(self, log):
        rows, _ = self.registry()
        statuses = [str(r[2].value) for _, r in rows if r[2].value]
        assert sorted(statuses) == sorted(self.ever), log                            # 1. не пропал, не раздвоился
        status_at = {key: str(r[2].value or "") for key, r in rows}
        idx = self.index()
        for d in idx:
            if d["path"] in self.status and not shared(idx, d):
                assert status_at.get(d["relpath"].lower()) == self.status[d["path"]], (d, log)   # 2.

    def check_settled(self, log):
        """3. Реестр сохраняется, конфликтов быть не может: всё на своих местах."""
        idx = {d["path"]: d for d in self.index()}
        want = expected_place(self.base, load_settings(self.cfg).library)
        if self.lost_owner or len({rel.lower() for _, rel in want.values()}) != len(want):
            return
        assert set(idx) == set(want), log
        for path, (root, rel) in want.items():
            assert (idx[path]["root"], idx[path]["relpath"]) == (root, rel), (path, log)


def shared(idx, d):
    """У документа общий путь в библиотеке с другим документом (одна строка реестра на двоих)."""
    return sum(1 for x in idx if x["relpath"].lower() == d["relpath"].lower()) > 1


def expected_place(base, library):
    """{файл: (папка библиотеки, путь в ней)} — от самой внешней папки, как в collect_files."""
    out = {}
    for root in sorted(library, key=lambda r: len(r.parts)):
        for p in sorted(root.rglob("*.txt")):
            out.setdefault(str(p), (str(root), str(p.relative_to(root))))
    return out


@contextlib.contextmanager
def registry_locked(path):
    """Реестр открыт в Excel: прочитать можно, сохранить нельзя."""
    from openpyxl.workbook.workbook import Workbook
    real = Workbook.save

    def save(self, filename):
        if Path(filename) == Path(path):
            raise PermissionError(13, "Permission denied", str(filename))
        return real(self, filename)
    Workbook.save = save
    try:
        yield
    finally:
        Workbook.save = real


@pytest.mark.parametrize("seed", range(CASES))
def test_registry_rows_follow_documents_in_random_scenarios(tmp_path, seed):
    rnd = random.Random(seed)
    w = World(tmp_path, rnd)
    for rel in rnd.sample(FILES, k=rnd.randint(2, 5)):
        w.add_file(rel)
    w.set_library(rnd.choice(LIBRARIES))
    log = [f"зерно {seed}", f"папки {load_settings(w.cfg).library_raw}"]
    w.run()
    w.human_writes()
    w.check(log)
    for _ in range(rnd.randint(2, 4)):
        if rnd.random() < 0.7:
            w.set_library(rnd.choice(LIBRARIES))
        if rnd.random() < 0.3:
            (w.add_file if rnd.random() < 0.6 else w.remove_file)(rnd.choice(FILES))
        locked, force = rnd.random() < 0.3, rnd.random() < 0.2
        log.append(f"папки {load_settings(w.cfg).library_raw}, реестр {'занят' if locked else 'свободен'}"
                   f"{', пересоздать' if force else ''}")
        log.append(w.run(locked=locked, force=force))
        w.check(log)
        if not locked:
            w.human_writes()
            w.check(log)
    log.append(w.run())
    w.check(log)
    w.check_settled(log)
