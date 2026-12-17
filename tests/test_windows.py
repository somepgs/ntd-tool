# -*- coding: utf-8 -*-
"""
Проверки только для Windows — то, что раньше проверял человек на рабочем ПК (список «Проверить на рабочем ПК»
в docs/roadmap.md). Идут на машинах Windows автотестов GitHub; в Linux пропускаются (кроме разбора ошибки PowerShell).

Что здесь:
- файл, открытый «как в Excel» другой программой: реестр и словарь поиска не тронуты, сообщение «закройте файл»
  (спецификации 07 и 11.3);
- «Пересоздать индекс» из окна при одновременном поиске: замена файла индекса между процессами (спецификация 08);
- PowerShell с русскими путями, окно выбора папки, папка в Проводнике, ярлыки (спецификация 06);
- запуск ярлыком: окно Edge в режиме приложения, программа завершается после закрытия окна (спецификация 06);
- окно рисуется в Edge, номер версии в «Настройках» (спецификации 06 и 09);
- русский текст в консоли Windows без «кракозябр» (спецификация 11.5);
- чтение старого Word .doc: сценарий PowerShell с подменой Word, Word не ответил, Word нет (спецификация 12).

Чего здесь нет (нужен рабочий ПК): Excel (открыть файл, фильтры, списки), настоящий Word (.doc), буфер обмена и вставка в Word,
программы по умолчанию (PDF на нужной странице), Python из Microsoft Store (pymanager).
Ни один тест не трогает рабочий стол, меню «Пуск» и папку программы: всё — во временных папках.
"""
from __future__ import annotations

import contextlib
import dataclasses
import json
import os
import shutil
import subprocess
import sys
import threading
import time
import urllib.request
from pathlib import Path

import pytest
from conftest import ROOT, run_tool, write_config
from test_dictionary import clauses, ddb, dst, dws, find  # noqa: F401 — фикстуры словаря
from test_registry_safety import clock, docs, leftovers, settings  # noqa: F401 — фикстура часов
from test_web import app, jcall, start_server, stop_server  # noqa: F401 — фикстура окна

import ntd_query as nq
import ntd_web
from ntd_common import version_label
from ntd_registry import backup_dir, update_registry

windows_only = pytest.mark.skipif(os.name != "nt", reason="только Windows")

if os.name == "nt":
    import ctypes
    from ctypes import wintypes

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    u32 = ctypes.WinDLL("user32", use_last_error=True)
    k32.CreateFileW.restype = wintypes.HANDLE
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
                                wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    k32.OpenProcess.restype = wintypes.HANDLE
    k32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    k32.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
    k32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR,
                                               ctypes.POINTER(wintypes.DWORD)]
    WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    u32.EnumWindows.argtypes = [WNDENUMPROC, wintypes.LPARAM]
    u32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
    u32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
    u32.IsWindowVisible.argtypes = [wintypes.HWND]
    u32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
    u32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]

APP_TITLE = "Поиск по НТД"
WM_CLOSE = 0x0010


# --- Windows: файлы, окна, процессы -------------------------------------------------------------------------
@contextlib.contextmanager
def excel_like_lock(path: Path):
    """Открыть файл так, как его держит Excel: другим можно читать, но не записывать."""
    generic_read, generic_write, share_read, open_existing = 0x80000000, 0x40000000, 0x1, 3
    h = k32.CreateFileW(str(path), generic_read | generic_write, share_read, None, open_existing, 0, None)
    assert h and h != wintypes.HANDLE(-1).value, f"не удалось открыть {path}: {ctypes.get_last_error()}"
    try:
        yield
    finally:
        k32.CloseHandle(h)


def process_name(pid: int) -> str:
    h = k32.OpenProcess(0x1000, False, pid)            # PROCESS_QUERY_LIMITED_INFORMATION
    if not h:
        return ""
    try:
        buf, n = ctypes.create_unicode_buffer(1024), wintypes.DWORD(1024)
        return Path(buf.value).name.lower() if k32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(n)) else ""
    finally:
        k32.CloseHandle(h)


def alive(pid: int) -> bool:
    h = k32.OpenProcess(0x00100000, False, pid)         # SYNCHRONIZE
    if not h:
        return False
    try:
        return k32.WaitForSingleObject(h, 0) == 0x102   # WAIT_TIMEOUT — процесс ещё работает
    finally:
        k32.CloseHandle(h)


def windows() -> list:
    """Видимые окна верхнего уровня: [(hwnd, заголовок, класс, программа)]."""
    found = []

    def each(hwnd, _):
        if u32.IsWindowVisible(hwnd):
            title, cls, pid = ctypes.create_unicode_buffer(512), ctypes.create_unicode_buffer(256), wintypes.DWORD()
            u32.GetWindowTextW(hwnd, title, 512)
            u32.GetClassNameW(hwnd, cls, 256)
            u32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            found.append((hwnd, title.value, cls.value, process_name(pid.value)))
        return True
    u32.EnumWindows(WNDENUMPROC(each), 0)
    return found


def log_tail(path: Path, size: int = 3000) -> str:
    """Конец журнала программы — в отчёт о сбое (что решила программа при запуске)."""
    if not path.exists():
        return f"{path.name}: файла нет"
    return f"{path.name} (конец):\n" + path.read_text(encoding="utf-8", errors="replace")[-size:]


def wait_for(cond, seconds: float, what: str, details=None):
    end = time.time() + seconds
    while time.time() < end:
        got = cond()
        if got:
            return got
        time.sleep(0.5)
    pytest.fail(f"{what} (ждали {seconds:.0f} с)" + (f"\n{details()}" if details else ""))


def new_windows(theirs: set) -> str:
    """Для сообщения об ошибке: какие окна появились за время теста."""
    return "Новые окна: " + repr([w[1:] for w in windows() if w[0] not in theirs])


def find_edge() -> Path | None:
    for base in (os.environ.get("ProgramFiles(x86)"), os.environ.get("ProgramFiles"), os.environ.get("LOCALAPPDATA")):
        if base and (Path(base) / r"Microsoft\Edge\Application\msedge.exe").exists():
            return Path(base) / r"Microsoft\Edge\Application\msedge.exe"
    return None


def read_lock(lock: Path) -> dict | None:
    """.ntd_web.json, когда он уже записан целиком (программа пишет его не одной операцией)."""
    try:
        return json.loads(lock.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def utf8_env() -> dict:
    return dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")


def installed_copy(dest: Path) -> Path:
    """Копия программы в отдельной папке — как распакованный выпуск (без тестов и документации)."""
    dest.mkdir(parents=True)
    for p in ROOT.iterdir():
        if p.name in ("ntd_window", "web"):
            shutil.copytree(p, dest / p.name, ignore=shutil.ignore_patterns("__pycache__"))
        elif p.suffix == ".py" or p.name in ("start_ntd.cmd", "requirements.txt", "config.example.ini"):
            shutil.copy2(p, dest / p.name)
    return dest


# --- файл открыт в Excel (спецификации 07 и 11.3) ----------------------------------------------------------
@windows_only
def test_registry_held_open_like_excel_is_not_touched_and_updates_after(tmp_path, clock):  # noqa: F811
    st = settings(tmp_path)
    update_registry(st, docs("a.pdf"))
    before = st.registry.read_bytes()
    with excel_like_lock(st.registry):
        msg = update_registry(st, docs("a.pdf", "b.pdf"))
    assert msg.startswith("реестр НЕ обновлён") and "открыт в Excel" in msg and "закройте его" in msg
    assert st.registry.read_bytes() == before
    assert not backup_dir(st).exists() and leftovers(st) == []
    assert "добавлено 1" in update_registry(st, docs("a.pdf", "b.pdf"))   # файл закрыли — реестр обновился
    assert len(list(backup_dir(st).iterdir())) == 1                       # и перед записью сделана копия


@windows_only
def test_dictionary_held_open_like_excel_keeps_search_working(dst, ddb, tmp_path):  # noqa: F811
    st2 = dataclasses.replace(dst, registry=tmp_path / "реестр_НТД.xlsx")
    nq.ensure_dictionary(st2)
    path = nq.dictionary_path(st2)
    before = path.read_bytes()
    with excel_like_lock(path):
        msg = nq.update_proposals(st2, ddb)
        found = clauses(find(st2, ddb, "ГСМ"))                            # поиск читает словарь, открытый в Excel
    assert "Предложения программы" in msg and "открыт в Excel" in msg and "закройте его" in msg
    assert path.read_bytes() == before and found
    assert "сокращений из норм" in nq.update_proposals(st2, ddb)         # файл закрыли — лист дописан


# --- «Пересоздать индекс» из окна, поиск в это время (спецификация 08) --------------------------------------
@windows_only
def test_rebuild_from_the_window_while_searching_replaces_the_index(tmp_path):
    lib, work = tmp_path / "lib", tmp_path / "work"
    lib.mkdir()
    work.mkdir()
    (lib / "a.txt").write_text("Резервуары склада нефтепродуктов. Документ a.", encoding="utf-8")
    cfg = write_config(work / "config.ini", lib, work, ocr=False)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    a = start_server(cfg)
    try:
        def files():
            code, r = jcall(a, "POST", "/api/search", {"q": "резервуар", "answer": "best"})
            assert code == 200, r
            return {Path(h["relpath"]).name for h in r["hits"]}
        assert files() == {"a.txt"}
        (lib / "b.txt").write_text("Резервуары. Новый документ b.", encoding="utf-8")
        assert jcall(a, "POST", "/api/index/start", {"force": True})[0] == 200
        during, errors = [], []

        def keep_searching():
            while a.job.running:
                try:
                    during.append(files())
                except Exception as e:          # noqa: BLE001 — любая ошибка поиска во время пересоздания
                    errors.append(repr(e))
        t = threading.Thread(target=keep_searching)
        t.start()
        def finished():
            s = jcall(a, "GET", "/api/index/status?since=0")[1]
            return None if s["running"] else s
        status = wait_for(finished, 300, "пересоздание индекса не закончилось")
        t.join(60)
        log = "\n".join(x["t"] for x in status["lines"])
        assert status["exit_code"] == 0, log
        assert not errors, errors
        assert during and all(r in ({"a.txt"}, {"a.txt", "b.txt"}) for r in during), during  # искали всё время
        assert files() == {"a.txt", "b.txt"}                               # после — новый индекс
        assert not [p.name for p in work.iterdir() if "-new" in p.name]   # временного файла не осталось
    finally:
        stop_server(a)


# --- PowerShell, окно выбора папки, ярлыки (спецификация 06) ------------------------------------------------
@windows_only
def test_powershell_passes_russian_paths_both_ways():
    from ntd_window.windows import PS_OUT, powershell, psq
    s = r"C:\Нормы\Пожарная безопасность\СН РК 2.02-03-2023 «Склады» (ред. 2026) — Қазақша.pdf"
    assert powershell(PS_OUT.format(psq(s))) == s


def test_powershell_error_is_shown_as_text_not_xml():
    """PowerShell, чей вывод перехвачен, пишет ошибку в виде CLIXML — человеку показывается сам текст ошибки."""
    from ntd_window.windows import ps_error
    clixml = ('#< CLIXML\r\n<Objs Version="1.1.0.1" xmlns="http://schemas.microsoft.com/powershell/2004/04">'
              '<Obj S="progress" RefId="0"><MS><PR N="Record"><AV>Preparing modules for first use.</AV></PR></MS>'
              '</Obj><S S="Error">Exception calling "Save": "Нет доступа к &lt;Рабочий стол&gt;"_x000D__x000A_</S>'
              '<S S="Error">At line:12 char:3_x000D__x000A_</S></Objs>')
    assert ps_error(clixml) == 'Exception calling "Save": "Нет доступа к <Рабочий стол>"'
    assert ps_error("Отказано в доступе.\r\nстрока 2") == "Отказано в доступе."
    assert ps_error("") == ""


# --- Старый Word .doc (спецификация 12, раздел В): сценарий PowerShell с подменой Word ------------------------
# Подмена Word: те же свойства и методы, что вызывает сценарий; пишет вызовы в файл FAKE_WORD_LOG, «копия .docx» —
# копия исходного файла. «пароль» в имени — ошибка пароля, «завис» — Word не отвечает.
FAKE_WORD_PS = r"""& {
  function global:Log([string]$s) { Add-Content -LiteralPath $env:FAKE_WORD_LOG -Value $s -Encoding UTF8 }
  $docs = New-Object PSObject -Property @{ Count = 0 }
  $docs | Add-Member ScriptMethod Open {
    param($f, $cc, $ro, $recent, $pw1, $pw2, $rev)
    Log ('OPEN|' + $f + '|' + $cc + '|' + $ro + '|' + $recent + '|' + $pw1)
    if ($f -like '*пароль*') { throw 'Неверный пароль. Word не может открыть документ.' }
    if ($f -like '*завис*') { Start-Sleep -Seconds 600 }
    $d = New-Object PSObject -Property @{ Src = $f }
    $d | Add-Member ScriptMethod ConvertNumbersToText { Log 'NUMBERS' }
    $d | Add-Member ScriptMethod SaveAs2 { param($p, $fmt) Log ('SAVE|' + $p + '|' + $fmt); Copy-Item -LiteralPath $this.Src -Destination $p }
    $d | Add-Member ScriptMethod Close { param($x) Log ('CLOSE|' + $x) }
    $d
  }
  $w = New-Object PSObject -Property @{ Visible = $true; DisplayAlerts = -1; AutomationSecurity = 1 }
  $w | Add-Member NoteProperty Documents $docs
  $w | Add-Member ScriptMethod Quit { param($x) Log ('QUIT|' + $x + '|' + $this.Visible + '|' + $this.DisplayAlerts + '|' + $this.AutomationSecurity) }
  $w
}"""

# Подмена, которая ведёт себя как настоящий Word в Windows PowerShell 5.1 (рабочий ПК, 15.12.2026): Close и Quit
# принимают аргумент только по ссылке ([ref]) — иначе та же ошибка, что у Word; сохранённую копию Word держит
# открытой без общего доступа, пока документ не закрыт, и отпускает её не сразу.
FAKE_WORD_PS_STRICT = FAKE_WORD_PS.replace(
    "Copy-Item -LiteralPath $this.Src -Destination $p }",
    "Copy-Item -LiteralPath $this.Src -Destination $p; "
    "$this | Add-Member NoteProperty Held ([IO.File]::Open($p, 'Open', 'Read', 'None')) -Force }").replace(
    "$d | Add-Member ScriptMethod Close { param($x) Log ('CLOSE|' + $x) }",
    "$d | Add-Member ScriptMethod Close { param($x) if ($x -isnot [ref]) { throw $global:NoRef }; "
    "Start-Sleep -Milliseconds 1500; if ($this.Held) { $this.Held.Dispose() }; Log ('CLOSE|' + $x.Value) }").replace(
    "$w | Add-Member ScriptMethod Quit { param($x) Log ('QUIT|' + $x + '|'",
    "$w | Add-Member ScriptMethod Quit { param($x) if ($x -isnot [ref]) { throw $global:NoRef }; "
    "Log ('QUIT|' + $x.Value + '|'").replace(
    "  $docs = New-Object",
    "  $global:NoRef = \"Argument: '1' should be a System.Management.Automation.PSReference. Use [ref].\"\n"
    "  $docs = New-Object", 1)


@windows_only
def test_word_script_converts_with_stand_in_for_word(tmp_path, monkeypatch):
    """Настоящий PowerShell, сценарий программы, Word — подмена: русские и казахские пути туда и обратно, только
    чтение без списка последних файлов, неверный пароль вместо окна, автонумерация — текстом до сохранения
    в .docx (12), макросы и окна выключены, свой Word закрывается без сохранения."""
    import make_test_docs as mtd

    from ntd_common import NtdError
    from ntd_formats import DOC_PASSWORD, WordSession
    log = tmp_path / "word.log"
    monkeypatch.setenv("FAKE_WORD_LOG", str(log))
    folder = tmp_path / "Нормы — Қазақ тілі"
    folder.mkdir()
    src, out = folder / "СН РК старый «Склады».doc", folder / "копия.docx"
    mtd.build_docx(src)
    s = WordSession(60, factory=FAKE_WORD_PS)
    s.start()
    try:
        s.convert(src, out)
        assert out.read_bytes() == src.read_bytes()
        with pytest.raises(NtdError) as e:
            s.convert(folder / "с паролем.doc", folder / "п.docx")
        assert str(e.value) == DOC_PASSWORD
    finally:
        s.close()
    lines = log.read_text(encoding="utf-8-sig").splitlines()
    assert lines[:4] == [f"OPEN|{src}|False|True|False|ntd-tool: no password", "NUMBERS", f"SAVE|{out}|12", "CLOSE|0"]
    assert lines[-1] == "QUIT|0|False|0|3"


@windows_only
def test_word_script_gives_the_copy_back_only_after_closing_and_quits_like_real_word(tmp_path, monkeypatch):
    """Рабочий ПК, 15.12.2026: копия .docx не вставала на место ([WinError 32]) — сценарий отвечал «готово» до
    закрытия документа, а Word ещё держал копию; свой Word оставался в памяти — Quit(0) в Windows PowerShell 5.1
    требует [ref]. Теперь: «готово» — когда документ закрыт и копия свободна; Word закрывается."""
    import make_test_docs as mtd

    from ntd_formats import WordSession
    log = tmp_path / "word.log"
    monkeypatch.setenv("FAKE_WORD_LOG", str(log))
    src, out = tmp_path / "Нормы — Қазақ тілі" / "СН РК старый.doc", tmp_path / "копия.docx"
    src.parent.mkdir()
    mtd.build_docx(src)
    s = WordSession(60, factory=FAKE_WORD_PS_STRICT)
    s.start()
    try:
        s.convert(src, out)
        assert "CLOSE|0" in log.read_text(encoding="utf-8-sig").splitlines()     # документ закрыт до ответа
        with open(out, "r+b"):                                                    # копия свободна сразу
            pass
        os.replace(out, tmp_path / "на месте.docx")
    finally:
        s.close()
    lines = log.read_text(encoding="utf-8-sig").splitlines()
    assert lines[-1] == "QUIT|0|False|0|3"                                        # свой Word закрыт


@windows_only
def test_word_script_gives_up_on_word_that_hangs(tmp_path, monkeypatch):
    from ntd_common import NtdError
    from ntd_formats import WordSession
    monkeypatch.setenv("FAKE_WORD_LOG", str(tmp_path / "word.log"))
    s = WordSession(5, factory=FAKE_WORD_PS)
    s.start()
    proc = s.proc
    t0 = time.time()
    with pytest.raises(NtdError, match="Word не ответил за 5 с"):
        s.convert(tmp_path / "завис.doc", tmp_path / "з.docx")
    assert time.time() - t0 < 60 and s.proc is None and proc.poll() is not None    # сценарий закрыт


@windows_only
def test_word_script_gives_up_on_word_that_hangs_at_start():
    """Word завис при запуске (окно активации, первый запуск): «Microsoft Word не запустился», без зависания."""
    from ntd_formats import NeedProgram, WordSession
    s = WordSession(5, factory="& { Start-Sleep -Seconds 600 }")
    t0 = time.time()
    with pytest.raises(NeedProgram, match=r"^Microsoft Word не запустился \(не ответил за 5 с\)"):
        s.start()
    assert time.time() - t0 < 90 and s.proc is None


@windows_only
def test_word_absent_on_this_machine_is_explained():
    """На машине автотестов GitHub Word нет: программа говорит об этом, а сценарий с настоящим Word.Application
    выполняется в PowerShell без ошибок синтаксиса и без зависания."""
    from ntd_formats import NO_WORD, NeedProgram, WordSession, find_word
    if find_word() == "":
        pytest.skip("на этой машине есть Word")
    assert find_word() == NO_WORD
    s = WordSession(120)
    with pytest.raises(NeedProgram, match=r"^Microsoft Word не запустился \("):
        s.start()
    assert s.proc is None


@windows_only
def test_folder_dialog_opens_and_cancel_changes_nothing(tmp_path):
    from ntd_window.windows import pick_path
    before = {w[0] for w in windows()}
    res: dict = {}
    t = threading.Thread(target=lambda: res.update(v=pick_path("folder", "Автотест: выбор папки", str(tmp_path))),
                         daemon=True)
    t.start()
    dlg = wait_for(lambda: next((w for w in windows() if w[0] not in before and w[2] == "#32770"
                                 and w[3] == "powershell.exe"), None), 60, "окно выбора папки не появилось",
                   lambda: new_windows(before))
    u32.PostMessageW(dlg[0], WM_CLOSE, 0, 0)                               # как кнопка «Отмена»
    t.join(60)
    assert not t.is_alive() and res.get("v") == ""


@windows_only
def test_window_opens_a_folder_in_explorer(tmp_path):
    lib, work = tmp_path / "Нормы", tmp_path / "Рабочая папка"
    lib.mkdir()
    work.mkdir()
    cfg = write_config(work / "config.ini", lib, work, ocr=False)
    theirs = {w[0] for w in windows()}
    a = start_server(cfg)
    try:
        assert jcall(a, "POST", "/api/open", {"what": "tables"})[0] == 200       # «Открыть папку с таблицами»
        # Windows 11 может открыть папку вкладкой в уже открытом окне Проводника: тогда окно не новое, а заголовок —
        # имя открытой папки. Чужое окно тест не закрывает. Заголовок — «tables», «tables - File Explorer»
        # (Windows Server), «tables — проводник» (русская Windows 11).
        win = wait_for(lambda: next((w for w in windows() if w[2] == "CabinetWClass"
                                     and (w[1] == "tables" or w[1].startswith("tables "))), None), 60,
                       "Проводник не открыл папку", lambda: new_windows(theirs))
        if win[0] not in theirs:
            u32.PostMessageW(win[0], WM_CLOSE, 0, 0)
    finally:
        stop_server(a)


def shortcut_props(lnk: Path) -> list:
    """Что записано в ярлыке: [программа, аргументы, рабочая папка, значок, описание]."""
    from ntd_window.windows import PS_OUT, powershell, psq
    script = (f"$l = (New-Object -ComObject Shell.Application).NameSpace({psq(lnk.parent)}).ParseName({psq(lnk.name)})"
              ".GetLink\n$icon = ''\n$null = $l.GetIconLocation([ref]$icon)\n"
              + PS_OUT.format("@($l.Path, $l.Arguments, $l.WorkingDirectory, $icon, $l.Description) -join [char]10"))
    return powershell(script).split("\n")


@windows_only
def test_shortcut_opens_the_edge_window_the_program_ends_after_it_is_closed_and_starts_again(tmp_path):
    assert find_edge(), "Microsoft Edge не найден"
    prog = installed_copy(tmp_path / "NTD_tool")
    lib, work = tmp_path / "Нормы", tmp_path / "work"
    lib.mkdir()
    work.mkdir()
    (lib / "a.txt").write_text("Резервуары склада нефтепродуктов.", encoding="utf-8")
    cfg = write_config(tmp_path / "config.ini", lib, work, ocr=False)
    desk = tmp_path / "Рабочий стол"
    desk.mkdir()
    lnk = desk / f"{APP_TITLE}.lnk"
    lnk.write_bytes(b"old")                                                # ярлык прежней версии — заменяется
    p = subprocess.run([sys.executable, "-c", "import sys; from ntd_window.windows import make_shortcuts; "
                        "print('\\n'.join(make_shortcuts(sys.argv[1], [sys.argv[2]])))", str(cfg), str(desk)],
                       cwd=prog, env=utf8_env(), capture_output=True, timeout=120)
    assert p.returncode == 0, p.stderr.decode("utf-8", "replace")
    assert p.stdout.decode("utf-8").split() and [f.name for f in desk.iterdir()] == [lnk.name]  # без временных
    target, args, wdir, icon, note = shortcut_props(lnk)
    assert Path(target).name.lower() == "pythonw.exe" and Path(target).exists()      # без окна консоли
    assert f'"{prog / "ntd_web.py"}"' in args and f'--config "{cfg.resolve()}"' in args
    assert Path(wdir) == prog and Path(icon).name == "ntd.ico" and Path(icon).exists()
    assert note == "Поиск по нормативно-технической документации"

    theirs = {w[0] for w in windows()}
    lock, logf = prog / ".ntd_web.json", prog / "ntd_web.log"
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    pids: list = []

    def launch(seen: set):
        """Двойной щелчок по ярлыку → (номер процесса, порт, окно Edge)."""
        os.startfile(str(lnk))
        info = wait_for(lambda: (lambda d: d if d and d["pid"] not in pids else None)(read_lock(lock)), 90,
                        "программа не запустилась (нет нового .ntd_web.json)", lambda: log_tail(logf))
        pids.append(info["pid"])
        assert process_name(info["pid"]) == "pythonw.exe"                 # без окна консоли
        with opener.open(f"http://127.0.0.1:{info['port']}/api/ping", timeout=10) as r:
            assert json.load(r)["app"] == "ntd"
        win = wait_for(lambda: next((w for w in windows() if w[0] not in seen and w[1] == APP_TITLE
                                     and w[3] == "msedge.exe"), None), 90, "окно Edge не открылось",
                       lambda: new_windows(seen))
        assert win[2].startswith("Chrome_WidgetWin")
        return info["pid"], info["port"], win

    try:
        pid, _, win = launch(theirs)
        time.sleep(3)                                                      # окно успело прислать «я открыто»
        u32.PostMessageW(win[0], WM_CLOSE, 0, 0)                           # пользователь закрыл окно
        # и сразу снова запустил ярлыком, пока прежняя копия ещё завершается (замечание владельца 15.12.2026:
        # «редко локальный сервер не запускался после запуска ярлыком»)
        time.sleep(1)
        pid2, port2, win2 = launch(theirs | {win[0]})
        assert pid2 != pid                                                 # новая копия со своим сервером,
        wait_for(lambda: not alive(pid), 30, "прежняя копия не завершилась")  # а прежняя завершилась
        # ярлык, когда программа уже открыта, — второе окно к той же копии; закрыли одно — второе работает
        seen = theirs | {win[0], win2[0]}
        os.startfile(str(lnk))
        win3 = wait_for(lambda: next((w for w in windows() if w[0] not in seen and w[1] == APP_TITLE
                                      and w[3] == "msedge.exe"), None), 90, "второе окно Edge не открылось",
                        lambda: new_windows(seen))
        time.sleep(3)                                                      # второе окно успело прислать сигнал
        u32.PostMessageW(win2[0], WM_CLOSE, 0, 0)
        time.sleep(ntd_web.BYE_DELAY + 4)                                  # дольше, чем ждёт закрытое окно
        assert alive(pid2) and (read_lock(lock) or {}).get("pid") == pid2
        with opener.open(f"http://127.0.0.1:{port2}/api/ping", timeout=10) as r:
            assert json.load(r)["app"] == "ntd"                            # оставшееся окно — с работающей программой
        u32.PostMessageW(win3[0], WM_CLOSE, 0, 0)                          # закрыли и последнее окно
        wait_for(lambda: not alive(pid2), 60, "программа не завершилась после закрытия окна")
        assert not lock.exists()
        assert logf.read_text(encoding="utf-8").count("Завершение: окно закрыто") == 2
    finally:
        for p in pids:
            if alive(p):
                subprocess.run(["taskkill", "/pid", str(p), "/f"], capture_output=True)
        for w in windows():
            if w[0] not in theirs and w[1] == APP_TITLE and w[3] == "msedge.exe":
                u32.PostMessageW(w[0], WM_CLOSE, 0, 0)


# --- окно рисуется в Edge (спецификации 06 и 09) ------------------------------------------------------------
def edge_dom(edge: Path, url: str, profile: Path) -> str:
    p = subprocess.run([str(edge), "--headless", "--disable-gpu", "--no-first-run", "--no-default-browser-check",
                        f"--user-data-dir={profile}", "--virtual-time-budget=15000", "--dump-dom", url],
                       capture_output=True, timeout=180)
    return p.stdout.decode("utf-8", "replace")


@windows_only
def test_edge_draws_the_search_and_settings_pages(app, tmp_path):  # noqa: F811
    edge = find_edge()
    assert edge, "Microsoft Edge не найден"
    base = f"http://127.0.0.1:{app.port}/"
    search = edge_dom(edge, base + "#/search", tmp_path / "edge")
    assert 'id="fsmart"' in search and "Понимать фразу" in search, search[:2000]
    sett = edge_dom(edge, base + "#/settings", tmp_path / "edge")
    assert f"Версия программы {version_label()}" in sett, sett[:2000]
    assert "Создать ярлыки" in sett and "Добавить папку" in sett


# --- русский текст в консоли Windows (спецификация 11.5) ----------------------------------------------------
CONSOLE_HELPER = r'''
import ctypes, subprocess, sys
from ctypes import wintypes

class COORD(ctypes.Structure):
    _fields_ = [("X", ctypes.c_short), ("Y", ctypes.c_short)]

class RECT(ctypes.Structure):
    _fields_ = [("L", ctypes.c_short), ("T", ctypes.c_short), ("R", ctypes.c_short), ("B", ctypes.c_short)]

class INFO(ctypes.Structure):
    _fields_ = [("size", COORD), ("cursor", COORD), ("attr", wintypes.WORD), ("win", RECT), ("max", COORD)]

rc = subprocess.call(sys.argv[2:])          # вывод — прямо в эту консоль, как у человека в терминале
k = ctypes.WinDLL("kernel32", use_last_error=True)
k.GetStdHandle.restype = wintypes.HANDLE
k.GetConsoleScreenBufferInfo.argtypes = [wintypes.HANDLE, ctypes.POINTER(INFO)]
k.ReadConsoleOutputCharacterW.argtypes = [wintypes.HANDLE, wintypes.LPWSTR, wintypes.DWORD, COORD,
                                          ctypes.POINTER(wintypes.DWORD)]
h = k.GetStdHandle(-11)
info = INFO()
k.GetConsoleScreenBufferInfo(h, ctypes.byref(info))
n = info.size.X * (info.cursor.Y + 1)
buf, got = ctypes.create_unicode_buffer(n + 1), wintypes.DWORD()
k.ReadConsoleOutputCharacterW(h, buf, n, COORD(0, 0), ctypes.byref(got))
with open(sys.argv[1], "w", encoding="utf-8") as f:
    f.write(f"{rc}\n" + buf.value[:got.value])
'''


@windows_only
def test_console_shows_russian_text_without_garbage(ws, tmp_path):
    helper, out = tmp_path / "console_helper.py", tmp_path / "console.txt"
    helper.write_text(CONSOLE_HELPER, encoding="utf-8")
    env = {k: v for k, v in os.environ.items() if k not in ("PYTHONIOENCODING", "PYTHONUTF8")}  # как у человека
    subprocess.run([sys.executable, str(helper), str(out), sys.executable, str(ROOT / "ntd_search.py"),
                    "--config", str(ws["cfg"]), "--answer", "best", "противопожарные", "расстояния"],
                   env=env, cwd=ROOT, creationflags=subprocess.CREATE_NEW_CONSOLE, timeout=300)
    rc, text = out.read_text(encoding="utf-8").split("\n", 1)
    assert rc == "0", text[-3000:]
    assert "противопожарн" in text.lower() and "ТЕСТ 9.99-999-2026" in text, text[-3000:]
    assert not [bad for bad in ("Ð", "Ñ", "�", "РїС", "в„–") if bad in text], text[-3000:]
