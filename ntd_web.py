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
import collections
import json
import logging
import os
import secrets
import subprocess
import sys
import threading
import time
import urllib.parse
import urllib.request
from http.server import ThreadingHTTPServer
from pathlib import Path

from ntd_common import TOOL_DIR, NtdError, connect_db, load_settings, read_registry, version_label
from ntd_window.base import NO_WINDOW, WEB_DIR, clean_output, console_python, log
from ntd_window.jobs import Job
from ntd_window.library import add_library_folder, remove_library_folder, save_library
from ntd_window.server import Handler
from ntd_window.windows import make_shortcuts, message_box, open_window

# Эти имена по-прежнему доступны из ntd_web (их используют тесты).
__all__ = ["App", "Handler", "LocalServer", "main", "save_library", "add_library_folder",
           "remove_library_folder"]

try:
    import pymupdf
except ImportError:
    pymupdf = None

LOCK_FILE = TOOL_DIR / ".ntd_web.json"
LOG_FILE = TOOL_DIR / "ntd_web.log"
IDLE_LIMIT = 15 * 60      # от окна 15 минут нет сигналов — завершаемся
FIRST_LIMIT = 10 * 60     # окно так и не открылось за 10 минут — завершаемся
BYE_DELAY = 6             # окно закрыто: ждём 6 с (вдруг страницу просто обновили)
CLOSING_WAIT = 20         # с: запуск ярлыком, а прежняя копия как раз завершается — столько ждём её конца
WINDOW_SEEN = 5 * 60      # с: окно без сигнала дольше (закрылось, не попрощавшись) не держит программу; свёрнутое
                          # окно Edge шлёт сигнал реже (раз в минуту), поэтому с запасом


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
        self.windows: dict = {}                      # открытые окна: id → время сигнала (ярлык при открытой
        self._windows_lock = threading.Lock()        # программе открывает к ней второе окно)
        self.stopping = False
        self.render_lock = threading.Lock()          # PyMuPDF нельзя вызывать из нескольких потоков сразу
        self.docs = collections.OrderedDict()        # открытые PDF (последние 4)
        self.pngs = collections.OrderedDict()        # готовые картинки участков (последние 120)
        self._reg = (None, {})

    def cli_args(self) -> list:
        return ["--config", str(Path(self.config_arg).resolve())] if self.config_arg else []

    def touch(self, window: str = "") -> None:
        now = time.time()
        with self._windows_lock:
            self.last_ping, self.bye_at = now, None
            if window:
                self.windows[window] = now

    def bye(self, window: str = "") -> None:
        """Окно закрыто (или страница обновляется). Программа завершится (watchdog), только если других
        открытых окон нет: иначе второе окно осталось бы без сервера."""
        now = time.time()
        with self._windows_lock:
            self.windows.pop(window, None)
            self.windows = {w: t for w, t in self.windows.items() if now - t < WINDOW_SEEN}
            if not self.windows:
                self.bye_at = now

    def closing(self) -> bool:
        """Окно закрыли, и программа вот-вот завершится (watchdog): новое окно к ней открывать нельзя —
        оно осталось бы без сервера. Во время индексации программа не завершается."""
        return self.stopping or (self.bye_at is not None and not self.job.running)

    def why_stop(self, now: float) -> str | None:
        """Пора ли программе завершиться (спрашивает watchdog): причина или None."""
        if self.job.running:                      # во время индексации программа не завершается
            return None
        # окно закрыли во время индексации — после её конца ещё BYE_DELAY: вдруг к программе уже открыли новое окно
        if self.bye_at and now - max(self.bye_at, self.job.finished or 0) > BYE_DELAY:
            return "окно закрыто"
        last = self.last_ping or self.started
        if now - last > (IDLE_LIMIT if self.last_ping else FIRST_LIMIT):
            return "нет связи с окном программы"
        return None

    def registry(self) -> dict:
        """Статусы документов по реестру. Перечитываются, когда изменился реестр или индекс (строка документа
        находится по отпечатку файла из индекса)."""
        try:
            m = (self.st.registry.stat().st_mtime,) + tuple(
                f.stat().st_mtime for f in (self.st.index_db, Path(str(self.st.index_db) + "-wal")) if f.exists())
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
        why = app.why_stop(time.time())
        if why:
            app.shutdown(why)
            return


# ---------------------------------------------------------------------------
# Запуск
# ---------------------------------------------------------------------------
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


def running_instance(lock: Path | None = None, wait: float | None = None):
    """Порт уже запущенной копии программы или None. Если её окно только что закрыли и она вот-вот завершится,
    она не считается запущенной: новое окно к ней осталось бы без сервера («сервер не отвечает» после запуска
    ярлыком сразу после закрытия окна). Тогда ждём её конца (до CLOSING_WAIT с) — и запускаемся заново."""
    lock = lock or LOCK_FILE
    end = time.monotonic() + (CLOSING_WAIT if wait is None else wait)
    port = None
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    while True:
        try:
            p = int(json.loads(lock.read_text(encoding="utf-8"))["port"])
            with opener.open(f"http://127.0.0.1:{p}/api/ping", timeout=1.5) as r:
                reply = json.load(r)
        except Exception:
            # прежняя копия уже не отвечает; ждали её — дождаться, пока она уберёт свой .ntd_web.json
            # (она стирает его, только если он ещё её, но проверка и удаление — не одно действие)
            if port is not None and lock.exists() and time.monotonic() < end:
                time.sleep(0.3)
                continue
            return None
        if not isinstance(reply, dict) or reply.get("app") != "ntd":    # порт занят чужой программой
            return None
        if not reply.get("closing"):
            return p
        if time.monotonic() > end:
            return None
        if port is None:
            port = p
            log.info("Прежняя копия программы (порт %s) завершается — жду её конца", port)
        time.sleep(0.3)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Окно программы «Поиск по НТД» (веб-интерфейс).")
    ap.add_argument("--no-browser", action="store_true", help="не открывать окно")
    ap.add_argument("--port", type=int, help="порт (по умолчанию из config.ini)")
    ap.add_argument("--make-shortcut", action="store_true", help="создать ярлыки и выйти")
    ap.add_argument("--config", help="другой файл настроек вместо config.ini")
    args = ap.parse_args(argv)
    setup_logging()
    log.info("«Поиск по НТД», версия %s; Python %s", version_label(), sys.version.split()[0])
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
