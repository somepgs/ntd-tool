# -*- coding: utf-8 -*-
"""
Точные версии библиотек (спецификация 09): requirements.txt составлен из requirements.in, у каждой
библиотеки — версия «==» и отпечатки файлов; «Проверить установку» находит расхождение версий.
"""
from __future__ import annotations

import re

from conftest import ROOT, run_tool

from ntd_check import pinned_versions, version_mismatches


def names_in(path) -> set:
    """Имена библиотек из requirements.in (без «-r …» и комментариев), в нормальном виде."""
    out = set()
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.split("#", 1)[0].strip()
        if line and not line.startswith("-"):
            out.add(norm(re.match(r"[A-Za-z0-9._-]+", line).group(0)))
    return out


def norm(name: str) -> str:
    return re.sub(r"[-_.]+", "-", name).lower()


def requirement_blocks(path) -> list:
    """Требования файла: строка «имя==версия ; условие \\» вместе с её строками --hash."""
    text = path.read_text(encoding="utf-8")
    return re.findall(r"^[A-Za-z0-9].*?(?=^[A-Za-z0-9#]|\Z)", text, re.M | re.S)


def test_every_library_is_pinned_with_hashes():
    for f in ("requirements.txt", "requirements-dev.txt", "tools/requirements-compare-ocr.txt"):
        blocks = requirement_blocks(ROOT / f)
        assert blocks, f
        for b in blocks:
            assert re.match(r"[A-Za-z0-9._-]+==\S+", b), (f, b.splitlines()[0])
            assert "--hash=sha256:" in b, (f, b.splitlines()[0])


def test_requirements_txt_is_made_from_requirements_in():
    pinned = {norm(n) for n, _v, _m in pinned_versions(ROOT / "requirements.txt")}
    assert names_in(ROOT / "requirements.in") <= pinned
    dev = {norm(n) for n, _v, _m in pinned_versions(ROOT / "requirements-dev.txt")}
    assert names_in(ROOT / "requirements-dev.in") <= dev
    # у разработки и автотестов — ровно те же версии библиотек программы, что у пользователя
    runtime = {(norm(n), v, m) for n, v, m in pinned_versions(ROOT / "requirements.txt")}
    dev_all = {(norm(n), v, m) for n, v, m in pinned_versions(ROOT / "requirements-dev.txt")}
    assert runtime <= dev_all
    # инструмент сравнения OCR (спецификация 03, 03.4): rapidocr, общие библиотеки — в версиях программы
    tool = ROOT / "tools" / "requirements-compare-ocr.txt"
    assert names_in(ROOT / "tools" / "requirements-compare-ocr.in") <= {norm(n) for n, _v, _m in pinned_versions(tool)}
    run_v = {}
    for n, v, _m in pinned_versions(ROOT / "requirements.txt"):
        run_v.setdefault(norm(n), set()).add(v)
    for n, v, _m in pinned_versions(tool):
        assert norm(n) not in run_v or v in run_v[norm(n)], (n, v, run_v.get(norm(n)))


def test_installation_check_finds_a_version_mismatch(tmp_path):
    req = tmp_path / "requirements.txt"
    req.write_text("# комментарий\n"
                   "pymupdf==2.2 \\\n    --hash=sha256:00\n    # via -r requirements.in\n"
                   "openpyxl==3.1.5 \\\n    --hash=sha256:11\n"
                   "numpy==2.4.6 ; python_full_version < '3.0' \\\n    --hash=sha256:22\n"
                   "colorama==0.4.6 ; sys_platform == 'нет такой системы' \\\n    --hash=sha256:33\n"
                   "tabulate==0.10.0 \\\n    --hash=sha256:44\n", encoding="utf-8")
    have = {"pymupdf": "2.1", "openpyxl": "3.1.5", "numpy": "1.0"}

    def installed(name):
        from importlib import metadata
        if name not in have:
            raise metadata.PackageNotFoundError(name)
        return have[name]
    assert version_mismatches(req, installed) == ["pymupdf: установлена 2.1, нужна 2.2",
                                                  "tabulate: не установлена, нужна 0.10.0"]
    have.update(pymupdf="2.2.0", tabulate="0.10.0")                     # 2.2.0 и 2.2 — одна версия
    assert version_mismatches(req, installed) == []


def test_installation_check_compares_versions_with_requirements(ws):
    rc, out = run_tool("ntd_check.py", "--config", ws["cfg"])
    assert rc == 0, out
    libs = out.split("2. Библиотеки")[1].split("3. ")[0]
    assert "версии библиотек — как в requirements.txt" in libs or (
        "версии библиотек отличаются от requirements.txt" in libs and "--require-hashes -r requirements.txt" in libs)
