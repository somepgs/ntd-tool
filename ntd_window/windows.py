# -*- coding: utf-8 -*-
"""Действия, которые работают только в Windows (проверяет tests/test_windows.py на машине Windows автотестов)."""
from __future__ import annotations

import base64
import html
import os
import re
import subprocess
import webbrowser
from pathlib import Path

from ntd_common import TOOL_DIR, NtdError

from .base import APP_NAME, NO_WINDOW, WEB_DIR, log, windowed_python


def message_box(text: str) -> None:
    """Сообщение пользователю, даже если программа запущена без консоли."""
    log.error(text)
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, text, APP_NAME, 0x10)
            return
        except Exception:
            pass
    try:
        print(text)
    except Exception:
        pass


def _decode_any(b: bytes) -> str:
    for enc in ("utf-8", "cp866", "cp1251"):
        try:
            return b.decode(enc)
        except UnicodeDecodeError:
            continue
    return b.decode("utf-8", "replace")


def ps_error(err: str) -> str:
    """Первая строка ошибки PowerShell. Когда вывод перехвачен программой, PowerShell пишет ошибки не текстом,
    а в виде CLIXML («#< CLIXML» и XML, где перевод строки — «_x000D__x000A_»): достаём из него сам текст."""
    if err.lstrip().startswith("#< CLIXML"):
        text = "".join(re.findall(r'<S S="Error">(.*?)</S>', err, re.S))
        err = html.unescape(re.sub(r"_x([0-9A-Fa-f]{4})_", lambda m: chr(int(m.group(1), 16)), text))
    return next((ln.strip() for ln in err.splitlines() if ln.strip()), "")


PS_OUT = "[Console]::Out.Write([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes(({0}))))\n"


def powershell(script: str, timeout: int = 1800) -> str:
    """Выполнить сценарий PowerShell (только Windows).

    Сценарий выводит результат в Base64 (см. PS_OUT): так русские пути не зависят от кодировки
    консоли, которой у программы без окна консоли может и не быть.
    """
    enc = base64.b64encode(script.encode("utf-16-le")).decode("ascii")
    p = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-STA", "-EncodedCommand", enc],
                       capture_output=True, timeout=timeout, creationflags=NO_WINDOW)
    if p.returncode != 0:
        err = ps_error(_decode_any(p.stderr))
        raise NtdError("Не удалось выполнить действие Windows: " + (err or f"код {p.returncode}"))
    out = p.stdout.decode("ascii", "ignore").strip()
    try:
        return base64.b64decode(out).decode("utf-8") if out else ""
    except ValueError:
        return _decode_any(p.stdout).strip()


def psq(s: str) -> str:
    """Строка для PowerShell в одинарных кавычках."""
    return "'" + str(s).replace("'", "''") + "'"


def pick_path(kind: str, title: str, initial: str = "") -> str:
    """Окно выбора папки или файла Windows. Пустая строка — пользователь отменил выбор."""
    if os.name != "nt":
        raise NtdError("Окно выбора работает только в Windows — впишите путь вручную.")
    head = ("$ErrorActionPreference = 'Stop'\n"
            "Add-Type -AssemblyName System.Windows.Forms\n"
            "$owner = New-Object System.Windows.Forms.Form -Property @{ TopMost = $true; ShowInTaskbar = $false }\n")
    if kind == "folder":
        body = ("$d = New-Object System.Windows.Forms.FolderBrowserDialog\n"
                f"$d.Description = {psq(title)}\n$d.ShowNewFolderButton = $false\n")
        if initial and Path(initial).is_dir():
            body += f"$d.SelectedPath = {psq(initial)}\n"
        result = "$d.SelectedPath"
    else:
        body = ("$d = New-Object System.Windows.Forms.OpenFileDialog\n"
                f"$d.Title = {psq(title)}\n"
                "$d.Filter = 'Документы (*.pdf;*.docx;*.txt)|*.pdf;*.docx;*.txt|Все файлы (*.*)|*.*'\n")
        if initial and Path(initial).is_dir():
            body += f"$d.InitialDirectory = {psq(initial)}\n"
        result = "$d.FileName"
    tail = ("$r = ''\n"
            f"if ($d.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK) {{ $r = {result} }}\n"
            + PS_OUT.format("$r"))
    return powershell(head + body + tail)


def make_shortcuts(config_arg: str | None = None, folders: list | None = None) -> list:
    """Ярлыки «Поиск по НТД» на рабочем столе и в меню «Пуск» (folders — другие папки, для автотестов).
    Возвращает пути созданных ярлыков.

    Ярлык пишет Shell.Application (ShellLinkObject), а не WScript.Shell: тот сохраняет ярлык по пути в старой
    кодировке Windows и не может, если в имени или папке есть буквы вне её («Unable to save shortcut» —
    например, казахские буквы в папке рабочего стола OneDrive). ShellLinkObject не создаёт файл с нуля —
    сначала пустой временный файл, в нём ярлык, и только потом он заменяет прежний ярлык (не вышло — прежний цел)."""
    if os.name != "nt":
        raise NtdError("Ярлыки создаются только в Windows.")
    args = f'"{TOOL_DIR / "ntd_web.py"}"'
    if config_arg:
        args += f' --config "{Path(config_arg).resolve()}"'
    dirs = (", ".join(psq(Path(f)) for f in folders) if folders is not None else
            "[Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('Programs')")
    script = (
        "$ErrorActionPreference = 'Stop'\n"
        "$sh = New-Object -ComObject Shell.Application\n$res = @()\n"
        f"foreach ($dir in @({dirs})) {{\n"
        "  if (-not $dir) { continue }\n"
        f"  $name = {psq(APP_NAME + '.lnk')}\n"
        "  $p = Join-Path $dir $name\n"
        "  $tmpName = '~ntd_' + [guid]::NewGuid().ToString('N') + '.lnk'\n"
        "  $tmp = Join-Path $dir $tmpName\n"
        "  try {\n"
        "    [System.IO.File]::WriteAllBytes($tmp, [byte[]]@())\n"
        "    $l = $sh.NameSpace($dir).ParseName($tmpName).GetLink\n"
        f"    $l.Path = {psq(windowed_python())}\n"
        f"    $l.Arguments = {psq(args)}\n"
        f"    $l.WorkingDirectory = {psq(TOOL_DIR)}\n"
        f"    $l.SetIconLocation({psq(WEB_DIR / 'ntd.ico')}, 0)\n"
        "    $l.Description = 'Поиск по нормативно-технической документации'\n"
        "    $l.Save()\n"
        "    Move-Item -LiteralPath $tmp -Destination $p -Force\n"
        "  } catch {\n"
        "    Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue\n"
        "    throw\n"
        "  }\n"
        "  $res += $p\n"
        "}\n" + PS_OUT.format("$res -join [char]10"))
    return [x for x in powershell(script, timeout=60).splitlines() if x.strip()]


def open_with_system(path: Path) -> None:
    if not Path(path).exists():
        raise NtdError(f"Не найдено: {path}")
    if os.name == "nt":
        os.startfile(str(path))  # type: ignore[attr-defined]
    else:
        subprocess.Popen(["xdg-open", str(path)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def open_window(url: str, app_window: bool = True) -> None:
    """Окно Edge (или Chrome) в режиме приложения; если их нет — браузер по умолчанию."""
    if os.name == "nt" and app_window:
        for base in (os.environ.get("ProgramFiles(x86)"), os.environ.get("ProgramFiles"),
                     os.environ.get("LOCALAPPDATA")):
            if not base:
                continue
            for rel in (r"Microsoft\Edge\Application\msedge.exe", r"Google\Chrome\Application\chrome.exe"):
                exe = Path(base) / rel
                if exe.exists():
                    try:
                        subprocess.Popen([str(exe), f"--app={url}", "--window-size=1440,920"])
                        return
                    except OSError:
                        continue
    webbrowser.open(url)
