# -*- coding: utf-8 -*-
"""
Составить requirements.txt, requirements-dev.txt и tools/requirements-compare-ocr.txt из файлов .in (спецификация 09):
все библиотеки, включая зависимости зависимостей, с точными версиями (==) и отпечатками файлов (--hash) для
Windows и Linux, Python 3.11–3.14. Нужно только при разработке; на рабочий ПК инструмент не ставится.

    python -m pip install uv
    python tests/update_requirements.py              # добавить новое, прежние версии оставить
    python tests/update_requirements.py --upgrade    # обновить все версии до последних допустимых

После --upgrade — отдельный PR: автотесты, эталон; изменилась версия PyMuPDF — в выпуске «проверить разбор».
"""
from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PYTHON_MIN = "3.11"

HEADER = {
    "requirements.txt": """\
# Библиотеки программы «Поиск по НТД» — точные версии и отпечатки файлов.
# Составлен автоматически из requirements.in (python tests/update_requirements.py) — руками не править.
# Нужен Python 3.11–3.14. Установка (в терминале VS Code, из папки программы):
#     pymanager exec "-V:3.14" -m venv --clear .venv
#     .venv\\Scripts\\python -m pip install --require-hashes -r requirements.txt
# --require-hashes: pip ставит ровно эти версии и сверяет отпечатки скачанных файлов.
""",
    "requirements-dev.txt": """\
# Для разработки и автотестов (пользователю программы не нужно): библиотеки программы в тех же версиях,
# что в requirements.txt, и pytest. Составлен автоматически из requirements-dev.in — руками не править.
#     python -m pip install --require-hashes -r requirements-dev.txt
""",
    "tools/requirements-compare-ocr.txt": """\
# Только для инструмента сравнения OCR (tools/compare_ocr.py, спецификация 03, 03.4): RapidOCR и его библиотеки;
# в программу не входит. Общие библиотеки — в тех же версиях, что в requirements.txt. Составлен автоматически
# из tools/requirements-compare-ocr.in — руками не править.
#     python -m pip install --require-hashes -r requirements.txt -r tools/requirements-compare-ocr.txt
""",
}


def compile_one(src: str, out: str, upgrade: bool, constraint: str | None = None) -> None:
    cmd = ["uv", "pip", "compile", src, "--universal", "--python-version", PYTHON_MIN, "--generate-hashes",
           "--no-header", "--quiet", "-o", out]
    if constraint:
        cmd += ["-c", constraint]
    if upgrade:
        cmd.append("--upgrade")
    subprocess.run(cmd, cwd=ROOT, check=True)
    path = ROOT / out
    path.write_text(HEADER[out] + path.read_text(encoding="utf-8"), encoding="utf-8", newline="\n")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--upgrade", action="store_true", help="обновить версии до последних допустимых")
    args = ap.parse_args(argv)
    if not shutil.which("uv"):
        print("Нужна программа uv (только для разработки):  python -m pip install uv")
        return 1
    compile_one("requirements.in", "requirements.txt", args.upgrade)
    # версии библиотек программы — ровно как в requirements.txt
    compile_one("requirements-dev.in", "requirements-dev.txt", args.upgrade, constraint="requirements.txt")
    compile_one("tools/requirements-compare-ocr.in", "tools/requirements-compare-ocr.txt", args.upgrade,
                constraint="requirements.txt")
    print("Готово: requirements.txt, requirements-dev.txt, tools/requirements-compare-ocr.txt")
    return 0


if __name__ == "__main__":
    sys.exit(main())
