# -*- coding: utf-8 -*-
"""Фоновая индексация с живым журналом."""
from __future__ import annotations

import codecs
import collections
import os
import re
import subprocess
import threading
import time

from ntd_common import TOOL_DIR, NtdError

from .base import ANSI_RE, NO_WINDOW, NOISE_RE, console_python, log


REBUILD = "Пересоздание индекса"
REBUILD_NOTE = "Идёт пересоздание индекса. Поиск работает по прежнему индексу до окончания."   # спецификация 08


class Job:
    def __init__(self, app):          # app — App из ntd_web.py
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
                "progress": self.progress, "exit_code": self.exit_code,
                "note": REBUILD_NOTE if self.running and self.kind == REBUILD else ""}

    def start(self, force: bool) -> None:
        with self.lock:
            if self.running:
                raise NtdError("Индексация уже идёт.")
            self.running, self.kind = True, (REBUILD if force else "Обновление индекса")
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
                # finished — раньше running: watchdog, увидев running=False, уже видит и время конца
                self.exit_code, self.finished, self.progress, self.running = code, time.time(), "", False
            self.app.clear_caches()
            log.info("Индексация завершена, код %s", code)

    def status(self, since: int) -> dict:
        with self.lock:
            d = self.brief()
            d["lines"] = [{"n": n, "t": t} for n, t in self.lines if n > since]
            d["started"], d["finished"] = self.started, self.finished
            return d
