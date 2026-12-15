# -*- coding: utf-8 -*-
"""HTTP-сервер окна: проверки доступа, ответы, таблица адресов API."""
from __future__ import annotations

import hmac
import json
import re
import subprocess
import urllib.parse
from http.server import BaseHTTPRequestHandler
from pathlib import Path

from ntd_common import NtdError

from . import api_search, api_settings, api_tools
from .base import WEB_DIR, log

STATIC_TYPES = {".css": "text/css; charset=utf-8", ".js": "text/javascript; charset=utf-8",
                ".svg": "image/svg+xml", ".ico": "image/x-icon", ".png": "image/png"}
CSP = ("default-src 'self'; img-src 'self' data:; style-src 'self'; script-src 'self'; "
       "connect-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'")

# Адреса API. Все они — за проверками Host, Origin (у POST) и токена в Handler; функция получает
# обработчик запроса req (req.app, req.reply …) и параметры адреса (GET) или тело запроса (POST).
GET_ROUTES = {
    "/api/state": api_search.api_state,
    "/api/docs": api_search.api_docs,
    "/api/snapshot": api_search.api_snapshot,
    "/api/index/status": api_tools.api_index_status,
}
POST_ROUTES = {
    "/api/search": api_search.api_search,
    "/api/places": api_search.api_places,
    "/api/index/start": api_tools.api_index_start,
    "/api/report": api_tools.api_report,
    "/api/refs": api_tools.api_refs,
    "/api/diff": api_tools.api_diff,
    "/api/check": api_tools.api_check,
    "/api/eval": api_tools.api_eval,
    "/api/settings": api_settings.api_settings,
    "/api/pick": api_settings.api_pick,
    "/api/open": api_settings.api_open,
    "/api/shortcut": api_settings.api_shortcut,
    "/api/quit": api_settings.api_quit,
}


class Handler(BaseHTTPRequestHandler):
    server_version = "NTD/1.0"
    protocol_version = "HTTP/1.1"
    app = None  # App из ntd_web.py, задаётся при запуске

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
    def reply_bytes(self, code: int, body: bytes, ctype: str, headers: dict | None = None) -> None:
        h = {"Content-Type": ctype, "Content-Length": str(len(body)), "Cache-Control": "no-store",
             "X-Content-Type-Options": "nosniff", "Referrer-Policy": "no-referrer"}
        h.update(headers or {})
        self.send_response(code)
        for k, v in h.items():
            self.send_header(k, v)
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(body)

    def reply(self, obj, code: int = 200) -> None:
        self.reply_bytes(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8")

    def reply_error(self, code: int, msg: str) -> None:
        self.reply({"error": msg}, code)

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

    def reply_file(self, path: Path, ctype: str, disposition: str, name: str | None = None) -> None:
        size = path.stat().st_size
        name = urllib.parse.quote(name or path.name)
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
                return self.reply_error(403, "Доступ только с этого компьютера.")
            u = urllib.parse.urlsplit(self.path)
            qs = urllib.parse.parse_qs(u.query)
            path = urllib.parse.unquote(u.path)
            if path == "/api/ping":
                if self._token_ok(qs):
                    self.app.touch((qs.get("w") or [""])[0][:64])     # w — id окна
                return self.reply({"app": "ntd", "ok": True, "closing": self.app.closing()})
            if path in ("/", "/index.html"):
                html_ = (WEB_DIR / "index.html").read_text(encoding="utf-8").replace("__NTD_TOKEN__", self.app.token)
                return self.reply_bytes(200, html_.encode("utf-8"), "text/html; charset=utf-8",
                                        {"Content-Security-Policy": CSP})
            if path.startswith("/static/"):
                return self._static(path[len("/static/"):])
            if not self._token_ok(qs):
                return self.reply_error(403, "Нет доступа. Закройте окно и запустите программу заново.")
            self.app.touch()
            if path in GET_ROUTES:
                return GET_ROUTES[path](self, qs)
            m = re.fullmatch(r"/file/(\d+)", path)
            if m:
                return api_search.file_doc(self, int(m.group(1)))
            m = re.fullmatch(r"/results/([^/\\]+)", path)
            if m:
                return api_tools.file_result(self, m.group(1))
            return self.reply_error(404, "Не найдено.")
        except NtdError as e:
            self.reply_error(409, str(e))
        except Exception as e:
            log.exception("GET %s", self.path)
            self.reply_error(500, f"Внутренняя ошибка: {e}")

    do_HEAD = do_GET

    def do_POST(self):
        try:
            if not self._host_ok() or not self._origin_ok():
                return self.reply_error(403, "Доступ только с этого компьютера.")
            u = urllib.parse.urlsplit(self.path)
            qs = urllib.parse.parse_qs(u.query)
            if not self._token_ok(qs):
                return self.reply_error(403, "Нет доступа. Закройте окно и запустите программу заново.")
            path = u.path
            if path == "/api/bye":                 # окно закрывается (или страница обновляется)
                self.app.bye((qs.get("w") or [""])[0][:64])
                return self.reply({"ok": True})
            self.app.touch()
            if path in POST_ROUTES:
                return POST_ROUTES[path](self, self._body())
            return self.reply_error(404, "Не найдено.")
        except NtdError as e:
            self.reply_error(409, str(e))
        except subprocess.TimeoutExpired:
            self.reply_error(504, "Действие заняло слишком много времени и было остановлено.")
        except Exception as e:
            log.exception("POST %s", self.path)
            self.reply_error(500, f"Внутренняя ошибка: {e}")

    def _static(self, name: str):
        p = (WEB_DIR / name).resolve()
        if WEB_DIR.resolve() not in p.parents or not p.is_file() or p.suffix.lower() not in STATIC_TYPES:
            return self.reply_error(404, "Не найдено.")
        return self.reply_bytes(200, p.read_bytes(), STATIC_TYPES[p.suffix.lower()])
