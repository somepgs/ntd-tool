# -*- coding: utf-8 -*-
"""
ntd_web.py — окно программы «Поиск по НТД» (веб-интерфейс)
==========================================================

Обычный запуск — ярлык «Поиск по НТД» на рабочем столе или в меню «Пуск».
Ярлыки создаются кнопкой в разделе «Настройки» или командой:
    .venv\\Scripts\\python ntd_web.py --make-shortcut

Как это устроено. Программа запускает небольшой веб-сервер только для этого компьютера
(адрес 127.0.0.1 — по сети он не виден) и открывает окно в Microsoft Edge в режиме
приложения: без адресной строки, как обычная программа. Интернет не нужен.
Когда окно закрыто, программа сама завершается через несколько секунд.
Повторный запуск открывает уже работающую копию.

Ключи:
    --no-browser     не открывать окно (адрес записывается в ntd_web.log)
    --port 8765      порт (по умолчанию — из config.ini, раздел [web])
    --make-shortcut  создать ярлыки на рабочем столе и в меню «Пуск» и выйти
    --config FILE    другой файл настроек
"""
from __future__ import annotations

import argparse
import base64
import codecs
import collections
import hmac
import json
import logging
import os
import re
import secrets
import sqlite3
import subprocess
import sys
import threading
import time
import urllib.parse
import urllib.request
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from ntd_common import (CONFIG_EXAMPLE, TOOL_DIR, NtdError, connect_db, doc_labels, highlight_ranges,
                        latest_indexed, list_sections, load_settings, make_snippet, ocr_plan, parse_query,
                        read_registry, resolve_path, section_doc_ids, section_label, spans_list, status_info,
                        token_matcher)
import ntd_eval
from ntd_search import KIND_LABEL, doc_report, esc_hl, location, render_region, run_search

try:
    import pymupdf
except ImportError:
    pymupdf = None

APP_NAME = "Поиск по НТД"
WEB_DIR = TOOL_DIR / "web"
LOCK_FILE = TOOL_DIR / ".ntd_web.json"
LOG_FILE = TOOL_DIR / "ntd_web.log"
IDLE_LIMIT = 15 * 60      # от окна 15 минут нет сигналов — завершаемся
FIRST_LIMIT = 10 * 60     # окно так и не открылось за 10 минут — завершаемся
BYE_DELAY = 6             # окно закрыто: ждём 6 с (вдруг страницу просто обновили)
NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
NOISE_RE = re.compile(r"Image too small to scale!![^\r\n]*|Line cannot be recognized!!")
ANSI_RE = re.compile(r"\x1b\[[0-9;]*m")
STATIC_TYPES = {".css": "text/css; charset=utf-8", ".js": "text/javascript; charset=utf-8",
                ".svg": "image/svg+xml", ".ico": "image/x-icon", ".png": "image/png"}
CSP = ("default-src 'self'; img-src 'self' data:; style-src 'self'; script-src 'self'; "
       "connect-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'")

log = logging.getLogger("ntd_web")


# ---------------------------------------------------------------------------
# Служебное
# ---------------------------------------------------------------------------
def setup_logging() -> None:
    try:
        if LOG_FILE.exists() and LOG_FILE.stat().st_size > 1_000_000:
            LOG_FILE.unlink()
    except OSError:
        pass
    h = logging.FileHandler(LOG_FILE, encoding="utf-8")
    h.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    log.addHandler(h)
    log.setLevel(logging.INFO)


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


def console_python() -> str:
    """python.exe рядом с pythonw.exe — для дочерних процессов (их вывод читаем через канал)."""
    exe = Path(sys.executable)
    if exe.name.lower() == "pythonw.exe" and exe.with_name("python.exe").exists():
        return str(exe.with_name("python.exe"))
    return str(exe)


def windowed_python() -> str:
    exe = Path(sys.executable)
    w = exe.with_name("pythonw.exe")
    return str(w if w.exists() else exe)


def clean_output(text: str) -> str:
    return ANSI_RE.sub("", NOISE_RE.sub("", text)).replace("\r\n", "\n")


def _decode_any(b: bytes) -> str:
    for enc in ("utf-8", "cp866", "cp1251"):
        try:
            return b.decode(enc)
        except UnicodeDecodeError:
            continue
    return b.decode("utf-8", "replace")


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
        err = _decode_any(p.stderr).strip()
        raise NtdError("Не удалось выполнить действие Windows: " + (err.splitlines()[0] if err else f"код {p.returncode}"))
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


def make_shortcuts(config_arg: str | None = None) -> list:
    """Ярлыки «Поиск по НТД» на рабочем столе и в меню «Пуск». Возвращает пути созданных ярлыков."""
    if os.name != "nt":
        raise NtdError("Ярлыки создаются только в Windows.")
    args = f'"{TOOL_DIR / "ntd_web.py"}"'
    if config_arg:
        args += f' --config "{Path(config_arg).resolve()}"'
    script = (
        "$ErrorActionPreference = 'Stop'\n"
        "$ws = New-Object -ComObject WScript.Shell\n$res = @()\n"
        "foreach ($dir in @([Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('Programs'))) {\n"
        "  if (-not $dir) { continue }\n"
        f"  $p = Join-Path $dir {psq(APP_NAME + '.lnk')}\n"
        "  $l = $ws.CreateShortcut($p)\n"
        f"  $l.TargetPath = {psq(windowed_python())}\n"
        f"  $l.Arguments = {psq(args)}\n"
        f"  $l.WorkingDirectory = {psq(TOOL_DIR)}\n"
        f"  $l.IconLocation = {psq(str(WEB_DIR / 'ntd.ico') + ',0')}\n"
        "  $l.Description = 'Поиск по нормативно-технической документации'\n"
        "  $l.Save()\n"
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


def save_library(st, value, check=None) -> list:
    """
    Записать папки с нормативами в config.ini (остальные строки файла не трогаются).
    value — список папок или строка «A | B». check — какие папки проверить на существование
    (по умолчанию все).
    """
    items = value if isinstance(value, (list, tuple)) else str(value).split("|")
    parts = [str(x).strip().strip('"') for x in items if str(x).strip().strip('"')]
    if not parts:
        raise NtdError("Укажите папку с нормативами.")
    missing = [x for x in (parts if check is None else check) if not resolve_path(x).is_dir()]
    if missing:
        raise NtdError("Папка не найдена: " + "; ".join(missing) +
                       ". Проверьте путь или выберите папку кнопкой «Добавить папку…».")
    line = "library = " + " | ".join(parts)
    path = st.config_path
    src = path if path.exists() else path.with_name(CONFIG_EXAMPLE)   # нет config.ini — берём шаблон с пояснениями
    text = src.read_text(encoding="utf-8-sig") if src.exists() else "[paths]\n"
    lines = text.split("\n")
    lay = _paths_layout(lines)
    if lay["library"]:
        first, last, indent = lay["library"]
        # Строки значения заменяются одной; пустые строки и комментарии между ними остаются как были.
        lines[first:last + 1] = [indent + line] + [x for x in lines[first + 1:last + 1] if _is_blank_or_comment(x)]
        text = "\n".join(lines)
    elif lay["header"] is not None:
        # Строки library нет — вставляем сразу после [paths] с отступом следующей значимой строки: тогда та
        # не станет продолжением значения library (продолжение — только строка с бо́льшим отступом).
        after = next((x for x in lines[lay["header"] + 1:] if not _is_blank_or_comment(x)), "")
        lines.insert(lay["header"] + 1, after[:len(after) - len(after.lstrip())] + line)
        text = "\n".join(lines)
    else:
        # Раздела [paths] нет — дописываем его в конец: строка без отступа не может оказаться продолжением значения.
        text = (text.rstrip("\n") + "\n\n" if text.strip() else "") + "[paths]\n" + line + "\n"
    path.write_text(text, encoding="utf-8")
    return parts


_SECTION_RE = re.compile(r"\[(?P<name>.+)\]")
_OPTION_RE = re.compile(r"(?P<name>.*?)\s*[=:]")


def _is_blank_or_comment(raw: str) -> bool:
    s = raw.strip()
    return not s or s[0] in "#;"


def _paths_layout(lines: list) -> dict:
    """
    Разбор config.ini так, как его читает configparser: имя параметра в любом регистре, «=» или «:», значение
    может продолжаться на следующих строках с бо́льшим отступом, пустые строки и комментарии его не прерывают.
    → {"library": (первая строка, последняя строка, отступ) или None, "header": строка [paths] или None}.
    """
    out = {"library": None, "header": None}
    section, opt_indent = None, None
    for i, raw in enumerate(lines):
        if _is_blank_or_comment(raw):
            continue
        indent = len(raw) - len(raw.lstrip())
        if opt_indent is not None and indent > opt_indent:
            continue                           # продолжение значения предыдущего параметра
        opt_indent = None
        m = _SECTION_RE.match(raw.strip())
        if m:
            section = m.group("name")
            if section == "paths" and out["header"] is None:
                out["header"] = i
            continue
        m = _OPTION_RE.match(raw.strip())
        if m:
            opt_indent = indent
            if section == "paths" and out["library"] is None and m.group("name").strip().lower() == "library":
                out["library"] = (i, _last_value_line(lines, i), raw[:indent])
    return out


def _last_value_line(lines: list, first: int) -> int:
    """Последняя непустая строка значения, начинающегося в строке first (без хвостовых пустых и комментариев)."""
    indent = len(lines[first]) - len(lines[first].lstrip())
    last = first
    for i in range(first + 1, len(lines)):
        if _is_blank_or_comment(lines[i]):
            continue
        if len(lines[i]) - len(lines[i].lstrip()) > indent:
            last = i
        else:
            break
    return last


def _same_folder_key(p) -> str:
    return os.path.normcase(os.path.normpath(str(p)))


def _is_inside(child, parent) -> bool:
    """child лежит внутри parent (на любой глубине) и не совпадает с ним."""
    c, p = _same_folder_key(child), _same_folder_key(parent)
    return c != p and c.startswith(p.rstrip("\\/") + os.sep)


def add_library_folder(st, folder: str) -> tuple:
    """
    Добавить папку в список папок библиотеки. Возвращает (папки, пояснение).
    Папка внутри уже добавленной не нужна: она и так просматривается, а её подпапки — разделы.
    Если добавить папку, в которой лежит уже добавленная, та убирается из списка (иначе документы
    попали бы в индекс дважды).
    """
    new = str(folder or "").strip().strip('"')
    if not new:
        raise NtdError("Укажите папку: выберите её кнопкой «Добавить папку…» или впишите путь.")
    path = resolve_path(new)
    if not path.is_dir():
        raise NtdError(f"Папка не найдена: {new}. Проверьте путь или выберите папку кнопкой «Добавить папку…».")
    keep, dropped = [], []
    for raw in st.library_raw:
        cur = resolve_path(raw)
        if _same_folder_key(cur) == _same_folder_key(path):
            raise NtdError(f"Эта папка уже есть в списке: {raw}")
        if _is_inside(path, cur):
            raise NtdError(f"Папка {new} уже входит в папку библиотеки {raw}: её документы и так просматриваются, "
                           "а подпапки первого уровня становятся разделами. Добавлять её не нужно.")
        (dropped if _is_inside(cur, path) else keep).append(raw)
    # Ни одной папки из списка нет на диске и из них ничего не прочитано в индекс — это папка-пример
    # из шаблона (первый запуск) или опечатка: новая папка её заменяет, иначе индекс не обновится.
    # Папку, из которой документы уже в индексе, не трогаем (сетевой диск мог быть временно отключён).
    absent = [raw for raw in keep if not resolve_path(raw).is_dir()]
    replaced = []
    if keep and len(absent) == len(keep) and not (_indexed_roots(st) & {_same_folder_key(resolve_path(x)) for x in absent}):
        replaced, keep, absent = keep, [], []
    parts = save_library(st, keep + [new], check=[new])
    notes = []
    if replaced:
        notes.append("Заменена папка, которой нет на диске: " + "; ".join(replaced))
    if dropped:
        notes.append("Убрано из списка, потому что входит в добавленную папку: " + "; ".join(dropped))
    if absent:
        notes.append("Сейчас нет на диске: " + "; ".join(absent) + ". Пока такая папка в списке, индекс не "
                     "обновится: подключите её (сетевой диск, флешка) или нажмите у неё «Убрать», если она "
                     "больше не нужна")
    return parts, ". ".join(notes)


def _indexed_roots(st) -> set:
    """Папки библиотеки, из которых в индексе есть документы (в виде _same_folder_key)."""
    if not st.index_db.exists():
        return set()
    try:
        con = connect_db(st)
        try:
            return {_same_folder_key(r[0]) for r in con.execute("SELECT DISTINCT root FROM docs")}
        finally:
            con.close()
    except (NtdError, sqlite3.Error):
        return set()


def remove_library_folder(st, folder: str) -> list:
    """Убрать папку из списка папок библиотеки (сами файлы не трогаются)."""
    target = _same_folder_key(resolve_path(str(folder or "").strip().strip('"')))
    keep = [raw for raw in st.library_raw if _same_folder_key(resolve_path(raw)) != target]
    if len(keep) == len(st.library_raw):
        raise NtdError("Такой папки нет в списке. Закройте и откройте раздел «Настройки» заново.")
    if not keep:
        raise NtdError("Нельзя убрать единственную папку: программе нужна хотя бы одна. "
                       "Сначала добавьте другую папку, потом уберите эту.")
    return save_library(st, keep, check=[])


# ---------------------------------------------------------------------------
# Фоновая индексация с живым журналом
# ---------------------------------------------------------------------------
class Job:
    def __init__(self, app: "App"):
        self.app = app
        self.lock = threading.Lock()
        self.running = False
        self.kind = ""
        self.lines = collections.deque(maxlen=4000)
        self.seq = 0
        self.progress = ""
        self.doc_i = self.doc_n = 0
        self.exit_code = None
        self.started = self.finished = None
        self._buf = ""

    def brief(self) -> dict:
        return {"running": self.running, "kind": self.kind, "doc_i": self.doc_i, "doc_n": self.doc_n,
                "progress": self.progress, "exit_code": self.exit_code}

    def start(self, force: bool) -> None:
        with self.lock:
            if self.running:
                raise NtdError("Индексация уже идёт.")
            self.running, self.kind = True, ("Пересоздание индекса" if force else "Обновление индекса")
            self.lines.clear()
            self.progress, self.doc_i, self.doc_n, self.exit_code = "", 0, 0, None
            self.started, self.finished, self._buf = time.time(), None, ""
        cmd = [console_python(), "-u", str(TOOL_DIR / "ntd_index.py"), *self.app.cli_args()]
        if force:
            cmd.append("--force")
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
        try:
            proc = subprocess.Popen(cmd, cwd=TOOL_DIR, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                    env=env, creationflags=NO_WINDOW)
        except OSError as e:
            with self.lock:
                self.running = False
            raise NtdError(f"Не удалось запустить индексацию: {e}")
        log.info("Индексация запущена (force=%s)", force)
        threading.Thread(target=self._read, args=(proc,), daemon=True).start()

    def _add(self, line: str) -> None:
        line = ANSI_RE.sub("", NOISE_RE.sub("", line)).rstrip()
        if not line.strip():
            return
        m = re.match(r"^\[(\d+)/(\d+)\]", line)
        if m:
            self.doc_i, self.doc_n = int(m.group(1)), int(m.group(2))
            self.progress = ""
        self.seq += 1
        self.lines.append((self.seq, line))

    def _feed(self, text: str) -> None:
        self._buf += text
        while True:
            m = re.search(r"\r\n|\n|\r", self._buf)
            if not m:
                break
            if m.group() == "\r" and m.end() == len(self._buf):   # может оказаться началом \r\n
                break
            seg, sep = self._buf[:m.start()], m.group()
            self._buf = self._buf[m.end():]
            if sep == "\r":
                seg = NOISE_RE.sub("", seg).strip()
                if seg:
                    self.progress = seg
            else:
                self._add(seg)

    def _read(self, proc) -> None:
        dec = codecs.getincrementaldecoder("utf-8")("replace")
        try:
            while True:
                chunk = proc.stdout.read1(4096) if hasattr(proc.stdout, "read1") else proc.stdout.read(4096)
                if not chunk:
                    break
                with self.lock:
                    self._feed(dec.decode(chunk))
            with self.lock:
                self._feed(dec.decode(b"", final=True) + "\n")
        finally:
            code = proc.wait()
            with self.lock:
                self.exit_code, self.running, self.finished, self.progress = code, False, time.time(), ""
            self.app.clear_caches()
            log.info("Индексация завершена, код %s", code)

    def status(self, since: int) -> dict:
        with self.lock:
            d = self.brief()
            d["lines"] = [{"n": n, "t": t} for n, t in self.lines if n > since]
            d["started"], d["finished"] = self.started, self.finished
            return d


# ---------------------------------------------------------------------------
# Приложение
# ---------------------------------------------------------------------------
class App:
    def __init__(self, st, config_arg):
        self.st, self.config_arg = st, config_arg
        self.token = secrets.token_urlsafe(24)
        self.port = 0
        self.server = None
        self.job = Job(self)
        self.started, self.last_ping, self.bye_at = time.time(), None, None
        self.stopping = False
        self.render_lock = threading.Lock()          # PyMuPDF нельзя вызывать из нескольких потоков сразу
        self.docs = collections.OrderedDict()        # открытые PDF (последние 4)
        self.pngs = collections.OrderedDict()        # готовые картинки участков (последние 120)
        self._reg = (None, {})

    def cli_args(self) -> list:
        return ["--config", str(Path(self.config_arg).resolve())] if self.config_arg else []

    def touch(self) -> None:
        self.last_ping, self.bye_at = time.time(), None

    def registry(self) -> dict:
        try:
            m = self.st.registry.stat().st_mtime
        except OSError:
            return {}
        if self._reg[0] != m:
            self._reg = (m, read_registry(self.st))
        return self._reg[1]

    def db(self):
        return connect_db(self.st)

    def reload_settings(self) -> None:
        self.st = load_settings(self.config_arg)
        self._reg = (None, {})

    def open_pdf(self, path: str):
        doc = self.docs.pop(path, None)
        if doc is None:
            doc = pymupdf.open(path)
        self.docs[path] = doc
        while len(self.docs) > 4:
            _, old = self.docs.popitem(last=False)
            old.close()
        return doc

    def clear_caches(self) -> None:
        with self.render_lock:
            for d in self.docs.values():
                try:
                    d.close()
                except Exception:
                    pass
            self.docs.clear()
            self.pngs.clear()

    def run_tool(self, script: str, *args, timeout: int = 3600):
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
        cmd = [console_python(), "-u", str(TOOL_DIR / script), *args, *self.cli_args()]
        p = subprocess.run(cmd, cwd=TOOL_DIR, capture_output=True, env=env, timeout=timeout,
                           creationflags=NO_WINDOW)
        return p.returncode, clean_output((p.stdout + p.stderr).decode("utf-8", "replace"))

    def shutdown(self, why: str) -> None:
        if self.stopping:
            return
        self.stopping = True
        log.info("Завершение: %s", why)
        threading.Thread(target=self.server.shutdown, daemon=True).start()


def watchdog(app: App) -> None:
    while not app.stopping:
        time.sleep(2)
        if app.job.running:
            continue
        now = time.time()
        if app.bye_at and now - app.bye_at > BYE_DELAY:
            app.shutdown("окно закрыто")
            return
        last = app.last_ping or app.started
        if now - last > (IDLE_LIMIT if app.last_ping else FIRST_LIMIT):
            app.shutdown("нет связи с окном программы")
            return


# ---------------------------------------------------------------------------
# HTTP
# ---------------------------------------------------------------------------
class Handler(BaseHTTPRequestHandler):
    server_version = "NTD/1.0"
    protocol_version = "HTTP/1.1"
    app: App = None  # задаётся при запуске

    def log_message(self, fmt, *args):
        log.debug("%s %s", self.address_string(), fmt % args)

    # --- проверки доступа -------------------------------------------------
    def _host_ok(self) -> bool:
        host = (self.headers.get("Host") or "").lower()
        return host in (f"127.0.0.1:{self.app.port}", f"localhost:{self.app.port}")

    def _origin_ok(self) -> bool:
        o = self.headers.get("Origin")
        return o is None or o in (f"http://127.0.0.1:{self.app.port}", f"http://localhost:{self.app.port}")

    def _token_ok(self, qs) -> bool:
        t = self.headers.get("X-NTD-Token") or (qs.get("t") or [""])[0]
        return bool(t) and hmac.compare_digest(t.encode(), self.app.token.encode())

    # --- ответы ---------------------------------------------------------
    def _send(self, code: int, body: bytes, ctype: str, headers: dict | None = None) -> None:
        h = {"Content-Type": ctype, "Content-Length": str(len(body)), "Cache-Control": "no-store",
             "X-Content-Type-Options": "nosniff", "Referrer-Policy": "no-referrer"}
        h.update(headers or {})
        self.send_response(code)
        for k, v in h.items():
            self.send_header(k, v)
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(body)

    def _json(self, obj, code: int = 200) -> None:
        self._send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8")

    def _error(self, code: int, msg: str) -> None:
        self._json({"error": msg}, code)

    def _body(self) -> dict:
        n = int(self.headers.get("Content-Length") or 0)
        if n > 1_000_000:
            raise NtdError("Слишком большой запрос.")
        raw = self.rfile.read(n) if n else b""
        if not raw:
            return {}
        try:
            data = json.loads(raw.decode("utf-8"))
        except ValueError:
            return {}
        return data if isinstance(data, dict) else {}

    def _file(self, path: Path, ctype: str, disposition: str) -> None:
        size = path.stat().st_size
        name = urllib.parse.quote(path.name)
        self.send_response(200)
        for k, v in {"Content-Type": ctype, "Content-Length": str(size), "Cache-Control": "no-store",
                     "X-Content-Type-Options": "nosniff",
                     "Content-Disposition": f"{disposition}; filename*=UTF-8''{name}"}.items():
            self.send_header(k, v)
        self.end_headers()
        with open(path, "rb") as f:
            while True:
                block = f.read(1 << 20)
                if not block:
                    break
                self.wfile.write(block)

    # --- маршруты -------------------------------------------------------
    def do_GET(self):
        try:
            if not self._host_ok():
                return self._error(403, "Доступ только с этого компьютера.")
            u = urllib.parse.urlsplit(self.path)
            qs = urllib.parse.parse_qs(u.query)
            path = urllib.parse.unquote(u.path)
            if path == "/api/ping":
                if self._token_ok(qs):
                    self.app.touch()
                return self._json({"app": "ntd", "ok": True})
            if path in ("/", "/index.html"):
                html_ = (WEB_DIR / "index.html").read_text(encoding="utf-8").replace("__NTD_TOKEN__", self.app.token)
                return self._send(200, html_.encode("utf-8"), "text/html; charset=utf-8",
                                  {"Content-Security-Policy": CSP})
            if path.startswith("/static/"):
                return self._static(path[len("/static/"):])
            if not self._token_ok(qs):
                return self._error(403, "Нет доступа. Закройте окно и запустите программу заново.")
            self.app.touch()
            routes = {"/api/state": self.api_state, "/api/docs": self.api_docs,
                      "/api/index/status": self.api_index_status, "/api/snapshot": self.api_snapshot}
            if path in routes:
                return routes[path](qs)
            m = re.fullmatch(r"/file/(\d+)", path)
            if m:
                return self.file_doc(int(m.group(1)))
            m = re.fullmatch(r"/results/([^/\\]+)", path)
            if m:
                return self.file_result(m.group(1))
            return self._error(404, "Не найдено.")
        except NtdError as e:
            self._error(409, str(e))
        except Exception as e:
            log.exception("GET %s", self.path)
            self._error(500, f"Внутренняя ошибка: {e}")

    do_HEAD = do_GET

    def do_POST(self):
        try:
            if not self._host_ok() or not self._origin_ok():
                return self._error(403, "Доступ только с этого компьютера.")
            u = urllib.parse.urlsplit(self.path)
            qs = urllib.parse.parse_qs(u.query)
            if not self._token_ok(qs):
                return self._error(403, "Нет доступа. Закройте окно и запустите программу заново.")
            path = u.path
            if path == "/api/bye":                 # окно закрывается (или страница обновляется)
                self.app.bye_at = time.time()
                return self._json({"ok": True})
            self.app.touch()
            routes = {"/api/search": self.api_search, "/api/index/start": self.api_index_start,
                      "/api/report": self.api_report, "/api/refs": self.api_refs, "/api/diff": self.api_diff,
                      "/api/check": self.api_check, "/api/eval": self.api_eval, "/api/settings": self.api_settings,
                      "/api/pick": self.api_pick, "/api/open": self.api_open,
                      "/api/shortcut": self.api_shortcut, "/api/quit": self.api_quit}
            if path in routes:
                return routes[path](self._body())
            return self._error(404, "Не найдено.")
        except NtdError as e:
            self._error(409, str(e))
        except subprocess.TimeoutExpired:
            self._error(504, "Действие заняло слишком много времени и было остановлено.")
        except Exception as e:
            log.exception("POST %s", self.path)
            self._error(500, f"Внутренняя ошибка: {e}")

    def _static(self, name: str):
        p = (WEB_DIR / name).resolve()
        if WEB_DIR.resolve() not in p.parents or not p.is_file() or p.suffix.lower() not in STATIC_TYPES:
            return self._error(404, "Не найдено.")
        return self._send(200, p.read_bytes(), STATIC_TYPES[p.suffix.lower()])

    # --- данные -----------------------------------------------------------
    def api_state(self, qs):
        st = self.app.st
        on, _langs, _td, note = ocr_plan(st)
        d = {"library": [str(p) for p in st.library], "library_ok": [p.is_dir() for p in st.library],
             "index_exists": st.index_db.exists(), "docs": 0, "chunks": 0, "last_indexed": "",
             "windows": os.name == "nt", "job": self.app.job.brief(), "ocr": {"on": on, "note": note},
             "config": str(st.config_path), "tool_dir": str(TOOL_DIR), "python": sys.version.split()[0],
             "port": self.app.port, "pdf_ok": pymupdf is not None, "registry": str(st.registry),
             "registry_exists": st.registry.exists(), "sections": []}
        if d["index_exists"]:
            try:
                con = self.app.db()
                d["docs"] = con.execute("SELECT COUNT(*) FROM docs").fetchone()[0]
                d["chunks"] = con.execute("SELECT COUNT(*) FROM chunks").fetchone()[0]
                d["last_indexed"] = latest_indexed(con)
                d["sections"] = [{k: s[k] for k in ("key", "name", "path", "root", "folder", "docs", "chunks")}
                                 for s in list_sections(con, st.library)]
                con.close()
            except (NtdError, sqlite3.Error) as e:
                d["index_error"] = str(e)
        return self._json(d)

    def api_docs(self, qs):
        con = self.app.db()
        reg = self.app.registry()
        sec_of = {i: s["key"] for s in list_sections(con, self.app.st.library) for i in s["ids"]}
        out = []
        for r in con.execute("SELECT id, relpath, name, title, ext, pages, chunks, tables, ocr_pages, "
                             "images_no_text, indexed_at, warnings FROM docs ORDER BY relpath"):
            entry = reg.get(r["relpath"].lower())
            lvl, label = status_info(entry)
            main, sub = doc_labels(r["name"], r["title"], entry)
            out.append({"id": r["id"], "label": main, "sub": sub, "relpath": r["relpath"], "ext": r["ext"],
                        "pages": r["pages"] or 0, "chunks": r["chunks"] or 0, "tables": r["tables"] or 0,
                        "ocr_pages": r["ocr_pages"] or 0, "images": r["images_no_text"] or 0,
                        "indexed_at": r["indexed_at"] or "", "warnings": r["warnings"] or "",
                        "status": {"level": lvl, "label": label}, "section": sec_of.get(r["id"], "")})
        con.close()
        return self._json({"docs": out})

    def api_search(self, b):
        text = str(b.get("q") or "").strip()
        mode = "re" if b.get("mode") == "re" else "words"
        clause = str(b.get("clause") or "").strip() or None
        q = parse_query("" if mode == "re" else text, regex=(text or None) if mode == "re" else None,
                        clause=clause)
        if q.errors:
            return self._json({"errors": q.errors, "hits": []})
        if q.is_empty():
            return self._json({"errors": ["Введите, что найти: слова, фразу в кавычках или номер пункта."],
                               "hits": []})
        ids = b.get("doc_ids")
        ids = [int(x) for x in ids] if isinstance(ids, list) and ids else None
        kind = b.get("kind") if b.get("kind") in ("text", "ocr", "table") else None
        limit = max(5, min(int(b.get("limit") or self.app.st.max_results), 500))
        wanted = b.get("sections")
        wanted = [str(x) for x in wanted if str(x).strip()] if isinstance(wanted, list) else []
        con = self.app.db()
        try:
            sections = list_sections(con, self.app.st.library)
            sec_ids, unknown = section_doc_ids(con, wanted, sections)
            if sec_ids is not None and not sec_ids:
                names = ", ".join(dict.fromkeys(section_label(x) for x in unknown))
                msg = (f"Выбранные разделы ещё не прочитаны: {names}. Идёт обновление индекса — дождитесь его "
                       "окончания или нажмите «Все» в строке «Где искать»." if self.app.job.running else
                       f"Выбранных разделов нет в индексе: {names}. Нажмите «Все» в строке «Где искать» "
                       "или отметьте разделы заново.")
                return self._json({"errors": [msg], "hits": []})
            note = ""
            if sec_ids is not None and unknown:
                # Часть выбранных разделов есть, часть — нет: ищем в тех, что есть, и говорим, где не искали.
                names = list(dict.fromkeys(section_label(x) for x in unknown))
                one, listed = len(names) == 1, ", ".join(names)
                if self.app.job.running:
                    note = (f"Раздел «{listed}» ещё не прочитан, в нём не искали" if one else
                            f"Разделы ещё не прочитаны, в них не искали: {listed}") + \
                        " — поиск повторится после обновления индекса."
                else:
                    note = (f"Раздела «{listed}» нет в индексе, в нём не искали." if one else
                            f"Разделов нет в индексе, в них не искали: {listed}.")
            if sec_ids is not None:
                ids = sec_ids if ids is None else [i for i in ids if i in set(sec_ids)]
            hits = run_search(con, q, limit, kind, ids=ids)
        except sqlite3.OperationalError as e:
            return self._json({"errors": [f"Запрос не разобран ({e}). Проверьте кавычки и знаки."], "hits": []})
        finally:
            con.close()
        reg = self.app.registry()
        sec_of = {i: {"key": s["key"], "name": s["name"]} for s in sections for i in s["ids"]}
        out = []
        for h in hits:
            t = h["text"]
            rng = highlight_ranges(t, q)
            a, z = make_snippet(t, rng, 420)
            snip = ("…" if a else "") + esc_hl(t[a:z], [(x - a, y - a) for x, y in rng if x >= a and y <= z]) + \
                   ("…" if z < len(t) else "")
            entry = reg.get(h["relpath"].lower()) or {}
            lvl, label = status_info(entry)
            main, sub = doc_labels(h["name"], h["title"], entry)
            loc = location(h)
            if h["kind"] in KIND_LABEL:
                source = {"ocr": "распознано с картинки (OCR) — сверить с оригиналом",
                          "table": "таблица, извлечена автоматически — сверить"}[h["kind"]]
            else:
                source = {".pdf": "текстовый слой PDF", ".docx": "текст DOCX"}.get(h["ext"], "текстовый файл")
            cite = (f"«{t}»\n— файл «{main}»" + (f" ({sub})" if sub else "") + f", {loc}.\n"
                    f"[Сверить с оригиналом. Статус документа: {label}.]")
            spans = spans_list(h["spans"]) if h["ext"] == ".pdf" else []
            out.append({"id": h["id"], "doc_id": h["doc_id"], "label": main, "sub": sub, "relpath": h["relpath"],
                        "ext": h["ext"], "page": h["page"] or 0, "page_end": h["page_end"] or 0,
                        "clause": h["clause"] or "", "loc": loc, "kind": h["kind"], "source": source,
                        "status": {"level": lvl, "label": label, "text": entry.get("status") or "не проверен",
                                   "date": entry.get("date", ""), "from": entry.get("source", "")},
                        "snippet": snip, "full": esc_hl(t, rng), "cut": (z - a) < len(t), "cite": cite,
                        "images": [s[0] for s in spans[:2]],
                        "section": sec_of.get(h["doc_id"], {"key": "", "name": ""})})
        return self._json({"hits": out, "limited": len(hits) >= limit,
                           "docs": len({h["doc_id"] for h in hits}), "note": note})

    def api_snapshot(self, qs):
        if pymupdf is None:
            return self._error(404, "PyMuPDF не установлен.")
        cid = int((qs.get("chunk") or ["0"])[0])
        i = int((qs.get("i") or ["0"])[0])
        text = (qs.get("q") or [""])[0]
        mode = (qs.get("mode") or ["words"])[0]
        key = (cid, i, text, mode)
        with self.app.render_lock:
            png = self.app.pngs.pop(key, None)
            if png is None:
                con = self.app.db()
                row = con.execute("SELECT c.text, c.spans, d.path, d.ext FROM chunks c JOIN docs d ON d.id = c.doc_id "
                                  "WHERE c.id = ?", (cid,)).fetchone()
                con.close()
                if not row or row["ext"] != ".pdf":
                    return self._error(404, "Нет картинки для этого фрагмента.")
                spans = spans_list(row["spans"])
                if i >= len(spans):
                    return self._error(404, "Нет такого участка.")
                q = parse_query("" if mode == "re" else text, regex=text if mode == "re" else None)
                try:
                    doc = self.app.open_pdf(row["path"])
                except Exception:
                    return self._error(404, "Файл документа не открывается — обновите индекс.")
                png = render_region(doc, spans[i][0], spans[i][1], token_matcher(q, row["text"]), dpi=110)
                if not png:
                    return self._error(404, "Не удалось показать страницу.")
            self.app.pngs[key] = png
            while len(self.app.pngs) > 120:
                self.app.pngs.popitem(last=False)
        return self._send(200, png, "image/png", {"Cache-Control": "private, max-age=600"})

    def file_doc(self, doc_id: int):
        con = self.app.db()
        row = con.execute("SELECT path, ext FROM docs WHERE id = ?", (doc_id,)).fetchone()
        con.close()
        if not row or not Path(row["path"]).is_file():
            return self._error(404, "Файл не найден. Возможно, его переместили — обновите индекс.")
        ctype = {".pdf": "application/pdf"}.get(row["ext"], "application/octet-stream")
        return self._file(Path(row["path"]), ctype, "inline" if row["ext"] == ".pdf" else "attachment")

    def file_result(self, name: str):
        base = self.app.st.results_dir.resolve()
        p = (base / name).resolve()
        if p.parent != base or not p.is_file():
            return self._error(404, "Файл не найден.")
        if p.suffix.lower() == ".html":
            return self._send(200, p.read_bytes(), "text/html; charset=utf-8")
        return self._file(p, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                          if p.suffix.lower() == ".xlsx" else "application/octet-stream", "attachment")

    # --- действия ---------------------------------------------------------
    def api_index_status(self, qs):
        return self._json(self.app.job.status(int((qs.get("from") or ["0"])[0])))

    def api_index_start(self, b):
        self.app.job.start(bool(b.get("force")))
        return self._json({"ok": True})

    def api_report(self, b):
        doc_id = int(b.get("doc_id") or 0)
        token = self.app.token

        def link(_path, page):
            return f"/file/{doc_id}?t={token}" + (f"#page={page}" if page else "")
        con = self.app.db()
        try:
            row = con.execute("SELECT name FROM docs WHERE id = ?", (doc_id,)).fetchone()
            if not row:
                raise NtdError("Документ не найден в индексе.")
            with self.app.render_lock:
                path = doc_report(con, self.app.st, self.app.registry(), Path(row["name"]).stem,
                                  ids=[doc_id], link=link)
        finally:
            con.close()
        if not path:
            raise NtdError("Документ не найден в индексе.")
        return self._json({"url": f"/results/{urllib.parse.quote(path.name)}"})

    def api_refs(self, b):
        args = ["--no-open"]
        if b.get("doc"):
            args += ["--doc", str(b["doc"])]
        code, out = self.app.run_tool("ntd_refs.py", *args, timeout=1800)
        m = re.search(r"^Excel: (.+)$", out, re.M)
        if code != 0 or not m:
            raise NtdError(out.strip().splitlines()[-1] if out.strip() else "Перечень не составлен.")
        name = Path(m.group(1).strip()).name
        lines = [x for x in out.splitlines() if x.strip()][:28]
        return self._json({"url": f"/results/{urllib.parse.quote(name)}", "name": name, "summary": lines})

    def api_diff(self, b):
        old, new = str(b.get("old") or "").strip().strip('"'), str(b.get("new") or "").strip().strip('"')
        if not old or not new:
            raise NtdError("Укажите оба файла: старую и новую редакцию.")
        for p in (old, new):
            if not Path(p).is_file():
                raise NtdError(f"Файл не найден: {p}")
        code, out = self.app.run_tool("ntd_diff.py", old, new, "--no-open", timeout=3600)
        m = re.search(r"^Отчёт: (.+)$", out, re.M)
        if code != 0 or not m:
            raise NtdError(out.strip().splitlines()[-1] if out.strip() else "Сравнение не выполнено.")
        summary = next((x for x in out.splitlines() if x.startswith("Изменено")), "")
        return self._json({"url": f"/results/{urllib.parse.quote(Path(m.group(1).strip()).name)}",
                           "summary": summary})

    def api_eval(self, b):
        """Проверка качества поиска по эталону (спецификация 00): итог для окна и отчёт Excel."""
        st = self.app.st
        if not st.index_db.exists():
            raise NtdError("Индекс ещё не создан — сначала нажмите «Обновить индекс».")
        con = self.app.db()
        try:
            res = ntd_eval.evaluate(st, con=con)
        finally:
            con.close()
        if res["created"]:
            return self._json({"created": True, "etalon": str(res["etalon"])})
        name = res["report"].name
        return self._json({"created": False, "etalon": str(res["etalon"]), "lines": ntd_eval.summary_lines(res),
                           "warnings": res["warnings"], "name": name,
                           "url": f"/results/{urllib.parse.quote(name)}"})

    def api_check(self, b):
        code, out = self.app.run_tool("ntd_check.py", timeout=600)
        return self._json({"ok": code == 0, "output": out.strip()})

    def api_settings(self, b):
        """Папки библиотеки: add — добавить одну, remove — убрать одну, library — записать весь список."""
        note = ""
        if "add" in b:
            parts, note = add_library_folder(self.app.st, b.get("add"))
        elif "remove" in b:
            parts = remove_library_folder(self.app.st, b.get("remove"))
        else:
            parts = save_library(self.app.st, b.get("library", ""))
        self.app.reload_settings()
        return self._json({"ok": True, "library": [str(p) for p in self.app.st.library], "saved": parts,
                           "note": note, "missing": any(not p.is_dir() for p in self.app.st.library)})

    def api_pick(self, b):
        kind = "folder" if b.get("kind") == "folder" else "file"
        title = "Папка с нормативами" if kind == "folder" else str(b.get("title") or "Выберите файл")
        return self._json({"path": pick_path(kind, title, str(b.get("initial") or ""))})

    def api_open(self, b):
        st, what = self.app.st, b.get("what")
        if what == "registry":
            if not st.registry.exists():
                raise NtdError("Реестра ещё нет — он появится после первой индексации.")
            open_with_system(st.registry)
        elif what == "tables":
            st.tables_dir.mkdir(parents=True, exist_ok=True)
            open_with_system(st.tables_dir)
        elif what == "folder":
            open_with_system(TOOL_DIR)
        elif what == "etalon":                    # нет эталона — создаётся шаблон
            ntd_eval.create_template(st.etalon)
            open_with_system(st.etalon)
        elif what == "result":
            name = Path(str(b.get("name") or "")).name
            open_with_system(st.results_dir / name)
        elif what == "doc":
            con = self.app.db()
            row = con.execute("SELECT path FROM docs WHERE id = ?", (int(b.get("doc_id") or 0),)).fetchone()
            con.close()
            if not row:
                raise NtdError("Документ не найден в индексе.")
            open_with_system(Path(row["path"]))
        else:
            raise NtdError("Неизвестное действие.")
        return self._json({"ok": True})

    def api_shortcut(self, b):
        return self._json({"created": make_shortcuts(self.app.config_arg)})

    def api_quit(self, b):
        if self.app.job.running:
            raise NtdError("Идёт индексация — дождитесь окончания.")
        threading.Timer(0.5, self.app.shutdown, args=("завершено пользователем",)).start()
        return self._json({"ok": True})


class LocalServer(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = os.name != "nt"   # в Windows этот флаг позволил бы занять чужой порт


def bind_server(port0: int):
    last = None
    for port in [port0] + list(range(port0 + 1, port0 + 21)):
        try:
            return LocalServer(("127.0.0.1", port), Handler)
        except OSError as e:
            last = e
    raise NtdError(f"Не удалось занять порт {port0}–{port0 + 20}: {last}")


def running_instance():
    try:
        d = json.loads(LOCK_FILE.read_text(encoding="utf-8"))
        port = int(d["port"])
    except Exception:
        return None
    try:
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        with opener.open(f"http://127.0.0.1:{port}/api/ping", timeout=1.5) as r:
            if json.load(r).get("app") == "ntd":
                return port
    except Exception:
        return None
    return None


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Окно программы «Поиск по НТД» (веб-интерфейс).")
    ap.add_argument("--no-browser", action="store_true", help="не открывать окно")
    ap.add_argument("--port", type=int, help="порт (по умолчанию из config.ini)")
    ap.add_argument("--make-shortcut", action="store_true", help="создать ярлыки и выйти")
    ap.add_argument("--config", help="другой файл настроек вместо config.ini")
    args = ap.parse_args(argv)
    setup_logging()
    st = load_settings(args.config)

    if args.make_shortcut:
        try:
            for p in make_shortcuts(args.config):
                print(f"Создан ярлык: {p}")
        except NtdError as e:
            print(e)
            return 1
        return 0

    port = running_instance()
    if port:
        log.info("Программа уже запущена на порту %s — открываю окно", port)
        if not args.no_browser:
            open_window(f"http://127.0.0.1:{port}/", st.web_app_window)
        return 0

    if not (WEB_DIR / "index.html").exists():
        raise NtdError(f"Не найдена папка web рядом с программой: {WEB_DIR}")
    app = App(st, args.config)
    Handler.app = app
    server = bind_server(args.port or st.web_port)
    app.server, app.port = server, server.server_address[1]
    LOCK_FILE.write_text(json.dumps({"port": app.port, "pid": os.getpid()}), encoding="utf-8")
    url = f"http://127.0.0.1:{app.port}/"
    log.info("Запущено: %s", url)
    try:
        print(f"Программа работает: {url}  (закройте окно программы, чтобы завершить)", flush=True)
    except Exception:
        pass
    threading.Thread(target=watchdog, args=(app,), daemon=True).start()
    if not args.no_browser:
        threading.Timer(0.3, open_window, args=(url, st.web_app_window)).start()
    try:
        server.serve_forever(poll_interval=0.5)
    finally:
        server.server_close()
        app.clear_caches()
        try:
            if json.loads(LOCK_FILE.read_text(encoding="utf-8")).get("pid") == os.getpid():
                LOCK_FILE.unlink()
        except Exception:
            pass
        log.info("Остановлено")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except NtdError as e:
        message_box(str(e))
        sys.exit(1)
    except Exception as e:
        log.exception("Сбой при запуске")
        message_box(f"Программа не запустилась: {e}\nПодробности — в файле {LOG_FILE}")
        sys.exit(1)
