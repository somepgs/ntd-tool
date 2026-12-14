# -*- coding: utf-8 -*-
"""
Текст выпуска GitHub из CHANGELOG.md (спецификация 09). Его вызывает процесс «Выпуск»
(.github/workflows/release.yml) после зелёных автотестов на main:

    python tests/release_notes.py notes.md

Печатает номер версии X.Y.Z и пишет текст выпуска в notes.md. У непроверенной сборки (X.Y.Z.devN) ничего
не печатает и файл не пишет — выпуска нет.
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
REPO_URL = "https://github.com/somepgs/ntd-tool"

HEADER = """\
**Pre-release** — автотесты пройдены, на рабочем ПК выпуск ещё не проверен; после проверки пометка сменится
на **Latest**.

## Как установить
Скачайте **Source code (zip)** ниже. Содержимое папки `ntd-tool-{v}` из архива положите в новую папку без
русских букв в пути (например, `C:\\NTD_tool_{v}`) и установите по README, раздел «Установка». Библиотеки —
командой `.venv\\Scripts\\python -m pip install --require-hashes -r requirements.txt`: она ставит ровно
проверенные версии и сверяет отпечатки файлов.

## Изменения
"""

_BLOCK = re.compile(r"\s*$|#|\s*[-*] |\s*\d+\. |\s*```|\s*>")


def app_version(root: Path = ROOT) -> str:
    """Номер версии из ntd_common.APP_VERSION (без импорта программы)."""
    m = re.search(r'^APP_VERSION = "([^"]+)"', (root / "ntd_common.py").read_text(encoding="utf-8"), re.M)
    if not m:
        raise SystemExit("В ntd_common.py нет строки APP_VERSION = \"…\"")
    return m.group(1)


def changelog_section(text: str, version: str) -> str:
    """Раздел «## [X.Y.Z] — дата» из CHANGELOG.md без заголовка."""
    m = re.search(rf"^## \[{re.escape(version)}\][^\n]*\n(.*?)(?=^## \[|\Z)", text, re.S | re.M)
    if not m:
        raise SystemExit(f"В CHANGELOG.md нет раздела [{version}]")
    return m.group(1).strip()


def reflow(md: str) -> str:
    """Склеить строки, перенесённые для удобства чтения файла: на странице выпуска GitHub каждый перевод
    строки — новая строка. Списки, заголовки, пустые строки и блоки кода не трогаются."""
    out, code = [], False
    for line in md.split("\n"):
        if line.lstrip().startswith("```"):
            code = not code
            out.append(line)
            continue
        if code or _BLOCK.match(line) or not out or not out[-1].strip() or out[-1].startswith("#"):
            out.append(line)
        else:
            out[-1] = out[-1].rstrip() + " " + line.strip()
    return "\n".join(out)


def release_notes(version: str, root: Path = ROOT) -> str:
    section = changelog_section((root / "CHANGELOG.md").read_text(encoding="utf-8"), version)
    section = re.sub(r"^### ", "#### ", section, flags=re.M)
    # ссылки на файлы репозитория — от метки выпуска, иначе со страницы выпуска они не открываются
    section = re.sub(r"\]\((?!https?://|#)([^)]+)\)", rf"]({REPO_URL}/blob/v{version}/\1)", section)
    return reflow(HEADER.format(v=version) + section) + "\n"


def main(argv=None) -> int:
    argv = sys.argv[1:] if argv is None else argv
    if len(argv) != 1:
        print(__doc__)
        return 2
    version = app_version()
    if ".dev" in version:
        return 0
    Path(argv[0]).write_text(release_notes(version), encoding="utf-8")
    print(version)
    return 0


if __name__ == "__main__":
    sys.exit(main())
