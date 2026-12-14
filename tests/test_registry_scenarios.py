# -*- coding: utf-8 -*-
"""
Статусы реестра при смене папок библиотеки — случайные сценарии.

Сценарии появились в спецификации 06 (перенос строк реестра) и переписаны по спецификации 07, часть Б: строка
реестра находится по отпечатку файла, переносить строки и держать документы в прежних разделах больше не нужно.

Каждый сценарий: маленькая библиотека из TXT-файлов (у каждого файла свой текст, он не меняется), несколько
обновлений индекса подряд. Между ними меняется список папок библиотеки, файлы появляются и исчезают (и
возвращаются), человек вписывает статусы, реестр иногда «открыт в Excel», индекс иногда пересоздаётся. После
каждого обновления проверяется:

1. ни один статус, вписанный человеком, не пропал и не раздвоился;
2. у каждого файла в индексе находится статус, который человек вписал этому файлу, — где бы файл ни лежал
   и даже пока реестр открыт в Excel. Исключение — по правилам спецификации (п. 8.2): файл исчез, а другой
   файл появился с тем же путём в библиотеке; для программы это новая редакция, строка переходит к нему
   с пометкой «файл изменился — проверьте статус» (модель сценария это учитывает: World.adopt);
3. каждый документ — в разделе по нынешнему списку папок, все файлы библиотеки — в индексе;
4. если реестр был свободен — путь в строке реестра равен пути документа в библиотеке.

Зерно случайных чисел фиксировано: сценарии одни и те же при каждом запуске. Больше сценариев:
    NTD_FUZZ=500 python -m pytest tests/test_registry_scenarios.py
"""
import contextlib
import io
import os
import random
from pathlib import Path

import openpyxl
import pytest
from conftest import write_config

import ntd_index
import ntd_registry
from ntd_common import connect_db, load_settings, path_key, read_registry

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
        self.status = {}             # файл (путь от base) → статус, вписанный человеком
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
            p.unlink()               # строка со статусом остаётся («файл не найден»); вернётся файл — вернётся статус

    def run(self, locked=False, force=False):
        args = ["--config", str(self.cfg)] + (["--force"] if force else [])
        with contextlib.ExitStack() as stack:
            if locked:
                stack.enter_context(registry_locked(load_settings(self.cfg).registry))
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                rc = ntd_index.main(args)
        assert rc in (0, 2), out.getvalue()
        return out.getvalue()

    def index(self):
        con = connect_db(load_settings(self.cfg))
        try:
            return [dict(r) for r in con.execute("SELECT d.path, d.root, d.relpath, f.sha256 FROM docs d "
                                                 "LEFT JOIN fingerprints f ON f.path = d.path")]
        finally:
            con.close()

    def registry(self):
        ws = openpyxl.load_workbook(load_settings(self.cfg).registry).worksheets[0]
        fpc = [c.value for c in ws[1]].index(ntd_registry.FP_HEADER)
        return [r for r in ws.iter_rows(min_row=2) if r[0].value or r[fpc].value], fpc, ws

    def rel(self, doc):
        return Path(doc["path"]).relative_to(self.base).as_posix()

    def human_writes(self):
        """Человек вписывает статусы нескольким документам — в их строки (по отпечатку), если там пусто."""
        rows, fpc, ws = self.registry()
        row_of = {r[fpc].value: r for r in rows if r[fpc].value}
        docs = self.index()
        for d in self.rnd.sample(docs, k=min(len(docs), self.rnd.randint(0, 2))):
            row = row_of.get(d["sha256"])
            if row is None or row[2].value or self.rel(d) in self.status:
                continue
            self.n += 1
            row[2].value = f"S{self.n}"
            self.status[self.rel(d)] = f"S{self.n}"
        ws.parent.save(load_settings(self.cfg).registry)

    def adopt(self, rows, fpc, idx, log):
        """Строку исчезнувшего файла занял другой файл с тем же путём (спецификация 07, п. 8.2): статус
        переходит к нему, строка помечена «файл изменился — проверьте статус»."""
        rel_of = {d["sha256"]: self.rel(d) for d in idx}
        owner = {s: rel for rel, s in self.status.items()}
        present = {self.rel(d) for d in idx}
        for r in rows:
            s, new = r[2].value, rel_of.get(r[fpc].value)
            if s and new and owner.get(s) != new:
                assert str(r[6].value).startswith("файл изменился"), log
                assert owner[s] not in present and new not in self.status, log   # занята строка исчезнувшего
                del self.status[owner[s]]
                self.status[new] = s

    def check(self, log, settled):
        rows, fpc, _ = self.registry()
        statuses = [str(r[2].value) for r in rows if r[2].value]
        assert sorted(statuses) == sorted(self.status.values()), log                 # 1. не пропал, не раздвоился
        reg = read_registry(load_settings(self.cfg))
        idx = self.index()
        self.adopt(rows, fpc, idx, log)
        for d in idx:
            if self.rel(d) in self.status:
                assert (reg.get(path_key(d["path"])) or {}).get("status") == self.status[self.rel(d)], (d, log)  # 2.
        want = expected_place(self.base, load_settings(self.cfg).library)
        assert {d["path"]: (d["root"], d["relpath"]) for d in idx} == want, log      # 3.
        if settled:                                                                  # 4.
            path_of = {r[fpc].value: r[0].value for r in rows}
            for d in idx:
                assert path_of.get(d["sha256"]) == d["relpath"], (d, log)


def expected_place(base, library):
    """{файл: (папка библиотеки, путь в ней)} — от самой внешней папки, как в collect_files."""
    out = {}
    for root in sorted(library, key=lambda r: len(r.parts)):
        for p in sorted(root.rglob("*.txt")):
            out.setdefault(str(p), (str(root), str(p.relative_to(root))))
    return out


@contextlib.contextmanager
def registry_locked(path):
    """Реестр открыт в Excel: прочитать можно, открыть на запись (и сохранить) нельзя."""
    real = ntd_registry._locked
    ntd_registry._locked = lambda p: Path(p) == Path(path) or real(p)
    try:
        yield
    finally:
        ntd_registry._locked = real


@pytest.mark.parametrize("seed", range(CASES))
def test_statuses_follow_documents_in_random_scenarios(tmp_path, seed):
    rnd = random.Random(seed)
    w = World(tmp_path, rnd)
    for rel in rnd.sample(FILES, k=rnd.randint(2, 5)):
        w.add_file(rel)
    w.set_library(rnd.choice(LIBRARIES))
    log = [f"зерно {seed}", f"папки {load_settings(w.cfg).library_raw}"]
    w.run()
    w.human_writes()
    w.check(log, settled=True)
    for _ in range(rnd.randint(2, 4)):
        if rnd.random() < 0.7:
            w.set_library(rnd.choice(LIBRARIES))
        if rnd.random() < 0.3:
            (w.add_file if rnd.random() < 0.6 else w.remove_file)(rnd.choice(FILES))
        locked, force = rnd.random() < 0.3, rnd.random() < 0.2
        log.append(f"папки {load_settings(w.cfg).library_raw}, реестр {'занят' if locked else 'свободен'}"
                   f"{', пересоздать' if force else ''}")
        log.append(w.run(locked=locked, force=force))
        w.check(log, settled=not locked)
        if not locked:
            w.human_writes()
            w.check(log, settled=True)
    log.append(w.run())
    w.check(log, settled=True)
