# -*- coding: utf-8 -*-
"""
Старый Word .doc (спецификация 12, раздел В): свой экземпляр Word сохраняет копию .docx → обычный разбор DOCX.
Word в автотестах нет: здесь его подменяет tests/fake_word.py (тот же обмен строками, что у сценария PowerShell),
сам сценарий PowerShell с подменой Word проверяет tests/test_windows.py, настоящий Word — рабочий ПК.
"""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path

import make_test_docs as mtd
import pytest
from conftest import write_config

import ntd_formats
import ntd_index
from ntd_common import NtdError, connect_db, load_settings, pdf_file
from ntd_formats import (DOC_COPY_NOTE, DOC_PASSWORD, DOC_SOURCE, NO_WORD, UNREAD_PROGRAM, NeedProgram, WordSession,
                         unread_files)
from ntd_search import SearchRequest, search

FAKE = Path(__file__).with_name("fake_word.py")


class _Word:
    """Состояние подмены: сколько раз «запускался» Word и что он открывал."""

    def __init__(self, log: Path):
        self.log = log

    def events(self) -> list:
        return [x.split(" ")[0] for x in self.log.read_text(encoding="utf-8").splitlines()] if self.log.exists() else []


@pytest.fixture
def fake_word(tmp_path, monkeypatch):
    log = tmp_path / "word.log"
    monkeypatch.setenv("FAKE_WORD_LOG", str(log))
    monkeypatch.delenv("FAKE_WORD", raising=False)
    monkeypatch.setattr(ntd_formats, "find_word", lambda: "")
    monkeypatch.setattr(ntd_formats, "_WORD", None)
    timeout = {"sec": None}

    class Fake(WordSession):
        def __init__(self, t=ntd_formats.WORD_TIMEOUT, cmd=None):
            super().__init__(timeout["sec"] or t, [sys.executable, str(FAKE)])
    monkeypatch.setattr(ntd_formats, "WordSession", Fake)
    w = _Word(log)
    w.timeout = timeout
    yield w
    ntd_formats.close_word()


def _doc_lib(tmp_path, names=("ТЕСТ старый Word.doc",)):
    lib, work = tmp_path / "lib", tmp_path / "work"
    lib.mkdir(exist_ok=True)
    work.mkdir(exist_ok=True)
    import docx
    for n in names:
        mtd.build_docx(lib / n)                 # «.doc» — на деле .docx: подмена Word его просто копирует
        d = docx.Document(str(lib / n))
        d.add_paragraph(f"Файл {n}")            # у каждого файла — свой отпечаток, а значит и своя копия
        d.save(str(lib / n))
    cfg = write_config(work / "config.ini", lib, work, ocr=False)
    return lib, work, cfg


def _docs(cfg) -> list:
    con = connect_db(load_settings(cfg))
    try:
        return [dict(r) for r in con.execute("SELECT * FROM docs ORDER BY name")]
    finally:
        con.close()


def test_doc_is_read_through_word_copy(tmp_path, fake_word, monkeypatch):
    lib, work, cfg = _doc_lib(tmp_path, ("ТЕСТ старый Word.doc", "ТЕСТ ещё один.doc"))
    assert ntd_index.main(["--config", str(cfg)]) == 0
    assert fake_word.events().count("START") == 1                # один Word на всю пачку
    assert fake_word.events().count("OPEN") == 2 and fake_word.events()[-1] == "QUIT"   # и закрыт в конце
    docs = _docs(cfg)
    assert [d["ext"] for d in docs] == [".doc", ".doc"]
    d = docs[1]
    copy = Path(d["copy"])
    assert copy.parent == work / "копии_для_чтения" and copy.suffix == ".docx" and copy.is_file()
    assert pdf_file(d) == "" and d["chunks"] > 3 and d["warnings"].startswith(DOC_COPY_NOTE)
    assert "автонумерация Word не извлекается" not in d["warnings"]       # номера в копии — уже текст
    st = load_settings(cfg)
    con = connect_db(st)
    try:
        res = search(con, st, SearchRequest(text="противопожарные расстояния"))
        h = next(x for x in res.hits if x["name"] == "ТЕСТ старый Word.doc")
        assert h["source"] == DOC_SOURCE and "сверить с оригиналом" in h["source"]
    finally:
        con.close()
    # «Пересоздать индекс»: копии готовы — Word не нужен вовсе (даже если его уже нет)
    monkeypatch.setattr(ntd_formats, "find_word", lambda: NO_WORD)
    assert ntd_index.main(["--config", str(cfg), "--force"]) == 0
    assert fake_word.events().count("START") == 1
    assert len(_docs(cfg)) == 2


def test_doc_waits_for_word_and_is_read_when_it_appears(tmp_path, fake_word, monkeypatch, capsys):
    lib, work, cfg = _doc_lib(tmp_path)
    monkeypatch.setattr(ntd_formats, "find_word", lambda: NO_WORD)
    assert ntd_index.main(["--config", str(cfg)]) == 0
    assert "нужна программа или библиотека: 1" in capsys.readouterr().out
    con = connect_db(load_settings(cfg))
    try:
        un = unread_files(con)
        assert [(x["name"], x["kind"], x["reason"]) for x in un] == [("ТЕСТ старый Word.doc", UNREAD_PROGRAM, NO_WORD)]
    finally:
        con.close()
    assert not _docs(cfg) and "START" not in fake_word.events()
    monkeypatch.setattr(ntd_formats, "find_word", lambda: "")      # Word поставили — обычное «Обновить индекс»
    assert ntd_index.main(["--config", str(cfg)]) == 0
    assert len(_docs(cfg)) == 1
    con = connect_db(load_settings(cfg))
    try:
        assert unread_files(con) == []
    finally:
        con.close()


def test_word_that_hangs_or_refuses_does_not_stop_indexing(tmp_path, fake_word):
    """Word не ответил — свой Word закрыт принудительно, файл — в «Не прочитаны», следующий файл читает новый
    Word. Файл с паролем — понятная причина вместо окна ввода пароля."""
    fake_word.timeout["sec"] = 2
    lib, work, cfg = _doc_lib(tmp_path, ("а завис.doc", "б пароль.doc", "в сбой.doc", "г норма.doc", "д құпия.doc"))
    assert ntd_index.main(["--config", str(cfg)]) == 2
    assert [d["name"] for d in _docs(cfg)] == ["г норма.doc"]
    con = connect_db(load_settings(cfg))
    try:
        why = {x["name"]: x["reason"] for x in unread_files(con)}
    finally:
        con.close()
    assert why["а завис.doc"].startswith("Word не ответил за 2 с")
    assert why["б пароль.doc"] == DOC_PASSWORD
    assert why["д құпия.doc"] == DOC_PASSWORD                     # казахский Word: по коду ошибки, не по словам
    assert why["в сбой.doc"].startswith("Word не смог открыть или сохранить файл (Документ повреждён")
    assert fake_word.events().count("START") == 2                 # после зависшего — новый Word
    assert not list((work / "копии_для_чтения").glob("*.tmp.docx"))


@pytest.mark.parametrize("mode, start", [("absent", "Microsoft Word не запустился (Класс не зарегистрирован"),
                                         ("policy", "Word не запустить из программы: PowerShell на этом "
                                                    "компьютере ограничен политикой (ConstrainedLanguage)")])
def test_word_that_cannot_start_needs_program(tmp_path, monkeypatch, mode, start):
    monkeypatch.setenv("FAKE_WORD", mode)
    s = WordSession(5, [sys.executable, str(FAKE)])
    with pytest.raises(NeedProgram) as e:
        s.start()
    assert str(e.value).startswith(start) and "сохраните как .docx" in str(e.value)
    assert s.proc is None


def test_word_that_hangs_at_start_is_given_up_once_per_run(tmp_path, fake_word, monkeypatch, capsys):
    """Word завис при запуске (окно активации, первый запуск): .doc — в «Не прочитаны» (прочитаются при следующем
    обновлении), Word не запускается заново для каждого файла."""
    monkeypatch.setenv("FAKE_WORD", "hangstart")
    fake_word.timeout["sec"] = 2
    lib, work, cfg = _doc_lib(tmp_path, ("а.doc", "б.doc", "в.doc"))
    assert ntd_index.main(["--config", str(cfg)]) == 0
    assert "нужна программа или библиотека: 3" in capsys.readouterr().out
    assert fake_word.events().count("LAUNCH") == 1 and "START" not in fake_word.events()
    con = connect_db(load_settings(cfg))
    try:
        reasons = {x["reason"] for x in unread_files(con) if x["kind"] == UNREAD_PROGRAM}
    finally:
        con.close()
    assert reasons == {"Microsoft Word не запустился (не ответил за 2 с) — проверьте, что Word открывается сам; или "
                       "откройте файл в Word, сохраните как .docx, а .doc уберите из папки библиотеки"}
    monkeypatch.delenv("FAKE_WORD")                                 # Word починили — обычное «Обновить индекс»
    assert ntd_index.main(["--config", str(cfg)]) == 0
    assert len(_docs(cfg)) == 3


def test_powershell_that_ends_before_answering_needs_program():
    s = WordSession(5, [sys.executable, "-c",                    # байты UTF-8 — как бы ни была настроена консоль
                        "import sys; sys.stderr.buffer.write('AppLocker: запуск запрещён'.encode('utf-8'))"])
    with pytest.raises(NeedProgram, match=r"^Microsoft Word не запустился \(AppLocker: запуск запрещён\)"):
        s.start()


def test_autonumbering_left_in_copy_keeps_the_warning(tmp_path, fake_word):
    """Word превращает автонумерацию в текст; где она осталась (подмена Word её не трогает), предупреждение DOCX
    «автонумерация не извлекается» остаётся."""
    import docx
    lib, work, cfg = _doc_lib(tmp_path)
    d = docx.Document()
    d.add_paragraph("Пункт со списком", style="List Number")
    d.save(str(lib / "со списком.doc"))
    assert ntd_index.main(["--config", str(cfg)]) == 0
    w = {x["name"]: x["warnings"] for x in _docs(cfg)}
    assert "автонумерация Word не извлекается" in w["со списком.doc"]
    assert "автонумерация Word не извлекается" not in w["ТЕСТ старый Word.doc"]


def test_missing_doc_copy_does_not_need_word(tmp_path, fake_word, monkeypatch):
    """Копия .docx нужна только для чтения: если её нет (папку индекса перенесли), документ не перечитывается."""
    lib, work, cfg = _doc_lib(tmp_path)
    assert ntd_index.main(["--config", str(cfg)]) == 0
    for f in (work / "копии_для_чтения").glob("*.docx"):
        f.unlink()
    monkeypatch.setattr(ntd_formats, "find_word", lambda: NO_WORD)
    assert ntd_index.main(["--config", str(cfg)]) == 0
    assert len(_docs(cfg)) == 1
    con = connect_db(load_settings(cfg))
    try:
        assert unread_files(con) == []
    finally:
        con.close()


def test_powershell_missing_needs_program(tmp_path):
    s = WordSession(5, [str(tmp_path / "нет такой программы")])
    with pytest.raises(NeedProgram, match="PowerShell не запустился"):
        s.start()


def test_word_script_settings():
    """Сценарий для настоящего Word: только чтение, без списка последних файлов, неверный пароль вместо окна,
    макросы и окна выключены, автонумерация — текстом, копия — в .docx (12)."""
    script = ntd_formats.word_script()
    assert "New-Object -ComObject Word.Application" in script and "__" not in script
    assert "$word.AutomationSecurity = 3" in script and "$word.DisplayAlerts = 0" in script
    assert ".Documents.Open((UnB64 $parts[0]), $false, $true, $false, $pw, $pw, $false," in script
    assert "ConvertNumbersToText()" in script and "SaveAs2((UnB64 $parts[1]), 12)" in script
    assert script.index("ConvertNumbersToText") < script.index("SaveAs2")
    # Рабочий ПК, 15.12.2026: в Windows PowerShell 5.1 Close и Quit настоящего Word принимают аргумент только
    # по ссылке ([ref]); Word держит сохранённую копию, пока документ открыт, — ответ «готово» только после Close
    assert "NoSave $doc 'Close'" in script and "NoSave $word 'Quit'" in script and "$what([ref]0)" in script
    loop = script[script.index("while ($true)"):]
    assert loop.index("NoSave $doc 'Close'") < loop.index("Say $answer")
    assert "Say 'OK'" not in script


def test_installation_check_says_whether_word_is_there(tmp_path, monkeypatch):
    from ntd_formats import format_lines
    lib, work, cfg = _doc_lib(tmp_path)
    st = load_settings(cfg)
    monkeypatch.setattr(ntd_formats, "find_word", lambda: NO_WORD)
    lines = dict((t.split(":")[0], (lvl, t)) for lvl, t in format_lines(st))
    assert lines["Word .doc (старый)"][0] == "warn" and NO_WORD in lines["Word .doc (старый)"][1]
    monkeypatch.setattr(ntd_formats, "find_word", lambda: "")
    lines = dict((t.split(":")[0], (lvl, t)) for lvl, t in format_lines(st))
    assert lines["Word .doc (старый)"] == ("ok", "Word .doc (старый): читается — через установленный Microsoft Word")


def test_window_opens_doc_original(tmp_path, fake_word):
    """У .doc нет страниц и PDF: «Открыть» отдаёт сам .doc (откроется в Word), а не копию."""
    import urllib.request

    from test_web import jcall, start_server, stop_server
    lib, work, cfg = _doc_lib(tmp_path)
    assert ntd_index.main(["--config", str(cfg)]) == 0
    app = start_server(cfg)
    try:
        _, d = jcall(app, "GET", "/api/docs")
        assert [(x["ext"], x["pdf"], x["copy"]) for x in d["docs"]] == [(".doc", False, False)]
        _, r = jcall(app, "POST", "/api/search", {"q": "противопожарные расстояния", "answer": "best"})
        h = r["hits"][0]
        assert h["pdf"] is False and h["copy"] is False and h["source"] == DOC_SOURCE
        with urllib.request.urlopen(f"http://127.0.0.1:{app.port}/file/{h['doc_id']}?t={app.token}") as resp:
            assert "attachment" in resp.headers["Content-Disposition"]
            assert resp.read() == (lib / "ТЕСТ старый Word.doc").read_bytes()
    finally:
        stop_server(app)


def test_copy_of_doc_that_python_docx_cannot_read_is_made_again(tmp_path, fake_word):
    lib, work, cfg = _doc_lib(tmp_path)
    (lib / "ТЕСТ старый Word.doc").write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 64)   # «Word» скопирует мусор
    assert ntd_index.main(["--config", str(cfg)]) == 2
    con = connect_db(load_settings(cfg))
    try:
        (x,) = unread_files(con)
    finally:
        con.close()
    assert x["reason"].startswith("Word не смог открыть или сохранить файл (копия .docx не читается")
    assert not list((work / "копии_для_чтения").glob("*.docx"))


def test_timeout_setting(tmp_path):
    lib, work, cfg = _doc_lib(tmp_path)
    assert load_settings(cfg).word_timeout == 120
    with open(cfg, "a", encoding="utf-8") as f:
        f.write("\n[formats]\nword_timeout = 300\n")
    assert load_settings(cfg).word_timeout == 300


def test_doc_session_error_without_word_process_is_explained(tmp_path, monkeypatch):
    """PowerShell завершился посреди работы — причина, а не зависание."""
    s = WordSession(5, [sys.executable, "-c", "print('READY ', flush=True)"])
    s.start()
    with pytest.raises(NtdError, match="Word не смог открыть или сохранить файл"):
        s.convert(tmp_path / "а.doc", tmp_path / "а.docx")
    assert s.proc is None


def _copy_busy(monkeypatch, times: int) -> dict:
    """os.replace временной копии .docx падает, как в Windows, пока файл держит Word: [WinError 32]."""
    real, seen = os.replace, {"n": 0}

    def replace(a, b, *args, **kw):
        if str(a).endswith(".tmp.docx") and seen["n"] < times:
            seen["n"] += 1
            raise PermissionError(13, "Процесс не может получить доступ к файлу, так как этот файл занят другим "
                                      "процессом", str(a))
        return real(a, b, *args, **kw)
    monkeypatch.setattr(ntd_formats.os, "replace", replace)
    return seen


def test_copy_still_held_by_word_for_a_moment_is_waited_for(tmp_path, fake_word, monkeypatch):
    """Рабочий ПК, 15.12.2026: копия .docx не вставала на место — Word отпускал её чуть позже ([WinError 32]),
    и .doc попадал в «Не прочитаны». Файл, занятый на мгновение, программа дожидается."""
    lib, work, cfg = _doc_lib(tmp_path)
    seen = _copy_busy(monkeypatch, 3)
    assert ntd_index.main(["--config", str(cfg)]) == 0
    assert [d["name"] for d in _docs(cfg)] == ["ТЕСТ старый Word.doc"] and seen["n"] == 3
    assert not list((work / "копии_для_чтения").glob("*.tmp.docx"))


def test_copy_busy_for_long_gives_advice_not_a_windows_error(tmp_path, fake_word, monkeypatch):
    lib, work, cfg = _doc_lib(tmp_path)
    _copy_busy(monkeypatch, 10 ** 6)
    monkeypatch.setattr(ntd_formats, "COPY_BUSY_WAIT", 0.5)
    assert ntd_index.main(["--config", str(cfg)]) == 2
    con = connect_db(load_settings(cfg))
    try:
        (x,) = unread_files(con)
    finally:
        con.close()
    assert x["reason"].startswith("копию .docx не удалось поставить на место: файл занят другой программой")
    assert "WinError" not in x["reason"] and "Errno" not in x["reason"]


def test_each_conversion_has_its_own_temporary_file(tmp_path, monkeypatch):
    """Рабочий ПК: после первой неудачи одинаковые .doc падали уже на удалении временного файла — имя было
    тем же, а файл ещё занят. Теперь у каждого перевода своё имя."""
    names = []

    class Session:
        def convert(self, src, dst):
            names.append(Path(dst).name)
            Path(dst).write_bytes(b"docx")
    monkeypatch.setattr(ntd_formats, "_word_session", lambda timeout: Session())
    src = tmp_path / "а.doc"
    src.write_bytes(b"doc")
    for _ in range(2):
        ntd_formats.doc_to_docx(src, tmp_path / "копии" / "abc.docx")
    assert len(set(names)) == 2 and all(n.endswith(".tmp.docx") for n in names)
