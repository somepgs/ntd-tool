# -*- coding: utf-8 -*-
"""
Подмена Microsoft Word для автотестов чтения .doc (спецификация 12, раздел В): говорит с программой так же, как
сценарий PowerShell из ntd_formats.WORD_SCRIPT (строки латиницей, пути — Base64 UTF-8), но вместо Word копирует
файл: тестовый «.doc» — это .docx из генератора, «копия .docx» — он же.

Поведение — по имени файла: «пароль» — ошибка «пароль неверный», «құпия» — та же ошибка Word (код 5408) словами
казахского Word, «завис» — Word не отвечает, «сбой» — другая ошибка Word. Переменные окружения: FAKE_WORD=absent —
Word нет, FAKE_WORD=policy — PowerShell ограничен политикой, FAKE_WORD=hangstart — Word завис при запуске;
FAKE_WORD_LOG — файл, куда пишется LAUNCH / START / OPEN <имя> / QUIT.
"""
import base64
import os
import shutil
import sys
import time


def say(s: str) -> None:
    sys.stdout.write(s + "\n")
    sys.stdout.flush()


def b64(s: str) -> str:
    return base64.b64encode(s.encode("utf-8")).decode("ascii")


def log(s: str) -> None:
    path = os.environ.get("FAKE_WORD_LOG")
    if path:
        with open(path, "a", encoding="utf-8") as f:
            f.write(s + "\n")


def main() -> None:
    mode = os.environ.get("FAKE_WORD", "")
    if mode == "policy":
        say("POLICY ConstrainedLanguage")
        return
    if mode == "absent":
        say("NOWORD " + b64("Класс не зарегистрирован (Exception from HRESULT: 0x80040154)"))
        return
    log("LAUNCH")
    say("BEFORE ")
    if mode == "hangstart":
        time.sleep(600)
    log("START")
    say("READY ")
    for line in sys.stdin.buffer:
        line = line.decode("ascii").strip()
        if not line:
            break
        src, dst = (base64.b64decode(x).decode("utf-8") for x in line.split("\t"))
        name = os.path.basename(src)
        log("OPEN " + name)
        if "завис" in name:
            time.sleep(600)
        if "пароль" in name:
            say("ERR -2146822880 " + b64("Неверный пароль. Word не может открыть документ."))
        elif "құпия" in name:
            say("ERR -2146822880 " + b64("Құпиясөз қате. Word құжатты аша алмайды."))
        elif "сбой" in name:
            say("ERR -2146821993 " + b64("Документ повреждён: Word не может его открыть."))
        else:
            shutil.copyfile(src, dst)
            say("OK")
    log("QUIT")


if __name__ == "__main__":
    main()
