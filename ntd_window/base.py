# -*- coding: utf-8 -*-
"""Общее для частей окна."""
from __future__ import annotations

import logging
import re
import subprocess
import sys
from pathlib import Path

from ntd_common import TOOL_DIR

APP_NAME = "Поиск по НТД"
WEB_DIR = TOOL_DIR / "web"
NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
NOISE_RE = re.compile(r"Image too small to scale!![^\r\n]*|Line cannot be recognized!!")
ANSI_RE = re.compile(r"\x1b\[[0-9;]*m")

log = logging.getLogger("ntd_web")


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
