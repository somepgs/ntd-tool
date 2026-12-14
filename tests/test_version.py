# -*- coding: utf-8 -*-
"""
Номер версии программы (спецификация 09): один в коде (`ntd_common.APP_VERSION`), сходится с CHANGELOG.md,
виден в окне, в «Проверить установку» и в журнале окна.
"""
from __future__ import annotations

import re

from conftest import ROOT, run_tool
from test_web import app, jcall  # noqa: F401 — фикстура окна

from ntd_common import APP_VERSION, version_label


def changelog():
    """(текст раздела «Не выпущено», [номера выпущенных версий сверху вниз])."""
    text = (ROOT / "CHANGELOG.md").read_text(encoding="utf-8")
    parts = re.split(r"^## \[", text, flags=re.M)
    unreleased = next(p for p in parts if p.startswith("Не выпущено]"))
    released = [m.group(1) for m in re.finditer(r"^## \[(\d+\.\d+\.\d+)\]", text, re.M)]
    return unreleased, released


def numbers(v: str) -> tuple:
    return tuple(int(x) for x in v.split(".")[:3])


def test_version_is_semantic_and_matches_the_changelog():
    assert re.fullmatch(r"\d+\.\d+\.\d+(\.dev\d+)?", APP_VERSION), APP_VERSION
    unreleased, released = changelog()
    assert released, "в CHANGELOG.md нет ни одной выпущенной версии"
    if ".dev" in APP_VERSION:
        # сборка из main между выпусками: номер — следующего выпуска
        assert numbers(APP_VERSION) > numbers(released[0]), (APP_VERSION, released[0])
    else:
        # выпуск: его раздел — первый в CHANGELOG.md, а «Не выпущено» пуст
        assert released[0] == APP_VERSION, (APP_VERSION, released[0])
        assert not re.search(r"^- ", unreleased, re.M), "выпуск, а в «Не выпущено» есть записи — нужен номер .devN"


def test_version_label_tells_an_unverified_build():
    assert version_label("0.2.0") == "0.2.0"
    assert version_label("0.3.0.dev0") == "0.3.0.dev0 (непроверенная сборка)"
    assert APP_VERSION in version_label()


def test_installation_check_shows_the_version(ws):
    rc, out = run_tool("ntd_check.py", "--config", ws["cfg"])
    assert rc == 0, out
    assert f"«Поиск по НТД», версия {version_label()}" in out.split("1. Python")[0]


def test_window_reports_the_version(app):  # noqa: F811
    code, s = jcall(app, "GET", "/api/state")
    assert code == 200 and s["version"] == version_label()


# --- текст выпуска GitHub (процесс «Выпуск», .github/workflows/release.yml) ---------------------------
def test_release_notes_come_from_the_changelog():
    import release_notes as rn
    _, released = changelog()
    v = released[0]
    notes = rn.release_notes(v)
    assert notes.startswith("**Pre-release**") and "## Изменения" in notes
    assert f"ntd-tool-{v}" in notes and "--require-hashes -r requirements.txt" in notes
    assert "](docs/" not in notes and f"/blob/v{v}/docs/" in notes          # ссылки открываются со страницы
    assert not [x for x in notes.splitlines() if re.match(r"\s+[^-*\s\d]", x)], "остались перенесённые строки"
    first = rn.changelog_section((ROOT / "CHANGELOG.md").read_text(encoding="utf-8"), v).splitlines()[-1]
    assert first.strip().split()[-1] in notes                                 # раздел — до последней строки


def test_release_notes_skip_an_unverified_build(tmp_path, monkeypatch):
    import release_notes as rn
    monkeypatch.setattr(rn, "app_version", lambda root=None: "0.3.0.dev0")
    out = tmp_path / "notes.md"
    assert rn.main([str(out)]) == 0 and not out.exists()


def test_reflow_joins_wrapped_lines_and_keeps_lists():
    import release_notes as rn
    md = ("Абзац\nпродолжение.\n\n- пункт\n  продолжение\n  - вложенный\n    продолжение\n"
          "#### Заголовок\nтекст\n```\nкод\n  как есть\n```")
    assert rn.reflow(md) == ("Абзац продолжение.\n\n- пункт продолжение\n  - вложенный продолжение\n"
                             "#### Заголовок\nтекст\n```\nкод\n  как есть\n```")
