# -*- coding: utf-8 -*-
"""
Лицензии (ADR 0015, docs/licenses.md): у каждой библиотеки и версии из requirements*.txt проверенная
лицензия записана в docs/licenses.md, лицензия — из списка подходящих, в данных установленных пакетов нет
некоммерческих и закрытых лицензий; LICENSE — официальный текст GNU AGPL v3 без правок.
"""
from __future__ import annotations

import hashlib
import re
from importlib import metadata

from conftest import ROOT

from ntd_check import pinned_versions

LICENSES_MD = ROOT / "docs" / "licenses.md"
HOW_TO = ("проверьте лицензию этой версии на PyPI и в файлах пакета и допишите строку в docs/licenses.md "
          "(раздел «Как проверяем библиотеку»); некоммерческая или неясная лицензия — решает владелец")

# Подходят: разрешают работу в коммерческой организации и сочетаются с AGPL v3 (docs/licenses.md, пункт 2).
# LicenseRef-Artifex-Commercial — вторая, платная, лицензия PyMuPDF: годится только как «ИЛИ» к AGPL-3.0.
ALLOWED = {"MIT", "MIT-CMU", "BSD-2-Clause", "BSD-3-Clause", "0BSD", "Apache-2.0", "PSF-2.0", "ISC", "Zlib", "CC0-1.0",
           "MPL-2.0", "LGPL-3.0", "LGPL-3.0-only", "LGPL-3.0-or-later", "GPL-3.0", "GPL-3.0-only",
           "GPL-3.0-or-later", "AGPL-3.0", "AGPL-3.0-only", "AGPL-3.0-or-later"}
EMPTY = "нет (пустой пакет)"
# Лицензии не из списка подходящих, которые владелец принял для одной библиотеки (docs/licenses.md, примечание 4):
# лицензия → библиотека. Другой библиотеке с такой лицензией тест не пропустит.
OWNER_ACCEPTED = {"LicenseRef-BSD-4-Clause-Giffin": "xlrd", "LicenseRef-BSD-4-Clause-Kiseliov": "xlwt"}
RED_FLAGS = re.compile(r"non-?commercial|polyform|proprietary|business source|\bbusl\b|\bsspl\b|"
                       r"server side public|commons clause|elastic license", re.I)

# Официальный текст https://www.gnu.org/licenses/agpl-3.0.txt (34 523 байта, переводы строк LF).
AGPL3_SHA256 = "0d96a4ff68ad6d4b6f1f30f713b18d5184912ba8dd389f86aa7710db079abcb0"


def norm(name: str) -> str:
    return re.sub(r"[-_.]+", "-", name).lower()


def documented() -> dict:
    """{(имя, версия): код лицензии} из таблицы раздела «Библиотеки» в docs/licenses.md."""
    text = LICENSES_MD.read_text(encoding="utf-8")
    section = text.split("\n## Библиотеки", 1)[1].split("\n## ", 1)[0]
    out = {}
    for line in section.splitlines():
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if len(cells) < 3 or not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._-]*", cells[0]):
            continue                                    # заголовок, черта под ним, текст вне таблицы
        key = (norm(cells[0]), cells[1])
        assert key not in out, f"docs/licenses.md: строка {cells[0]} {cells[1]} повторяется"
        out[key] = cells[2]
    return out


def pinned() -> set:
    """{(имя, версия)} — все закреплённые библиотеки программы, автотестов и инструмента сравнения OCR."""
    return {(norm(n), v) for f in ("requirements.txt", "requirements-dev.txt", "tools/requirements-compare-ocr.txt")
            for n, v, _m in pinned_versions(ROOT / f)}


def allowed(expr: str, name: str = "") -> bool:
    """Подходит ли лицензия: хотя бы один вариант «ИЛИ», в котором все части «И» — из списка подходящих
    (или приняты владельцем именно для этой библиотеки name — OWNER_ACCEPTED)."""
    def ok(part: str) -> bool:
        return part in ALLOWED or (bool(name) and OWNER_ACCEPTED.get(part) == name)
    return any(all(ok(part.strip()) for part in alt.split(" AND ")) for alt in expr.split(" OR "))


def installed(name: str, version: str):
    """Установленный пакет этой версии или None (нет на этом компьютере или другая версия)."""
    try:
        dist = metadata.distribution(name)
    except metadata.PackageNotFoundError:
        return None
    from packaging.version import Version
    return dist if Version(dist.version) == Version(version) else None


def test_every_pinned_library_has_a_checked_license():
    docs, req = documented(), pinned()
    assert docs, "docs/licenses.md: не найдена таблица в разделе «Библиотеки»"
    missing = sorted(req - set(docs))
    assert not missing, "нет в docs/licenses.md: " + ", ".join(f"{n} {v}" for n, v in missing) + " — " + HOW_TO
    extra = sorted(set(docs) - req)
    assert not extra, ("в docs/licenses.md лишние строки (этих версий нет в requirements*.txt): "
                       + ", ".join(f"{n} {v}" for n, v in extra) + " — уберите их или поправьте версию")


def test_documented_licenses_are_allowed():
    bad = {f"{n} {v}: {lic}" for (n, v), lic in documented().items() if lic != EMPTY and not allowed(lic, n)}
    assert not bad, "лицензия не из списка подходящих (docs/licenses.md, пункт 2): " + "; ".join(sorted(bad))


def test_allowed_rule():
    assert allowed("MIT") and allowed("Apache-2.0 OR BSD-2-Clause")
    assert allowed("BSD-3-Clause AND 0BSD AND MIT AND Zlib AND CC0-1.0")
    assert allowed("AGPL-3.0 OR LicenseRef-Artifex-Commercial")
    assert not allowed("LicenseRef-Artifex-Commercial")
    assert not allowed("PolyForm-Noncommercial-1.0.0 OR LicenseRef-Artifex-Commercial")
    assert not allowed("MIT AND CC-BY-NC-4.0")
    # принятое владельцем — только для своей библиотеки
    assert allowed("BSD-3-Clause AND LicenseRef-BSD-4-Clause-Giffin", "xlrd")
    assert not allowed("BSD-3-Clause AND LicenseRef-BSD-4-Clause-Giffin", "openpyxl")
    assert not allowed("BSD-3-Clause AND LicenseRef-BSD-4-Clause-Giffin")
    # слова-приметы в данных пакета: так PyPI описывал pymupdf-layout 1.28.0 и pymupdf 2.2
    assert RED_FLAGS.search("Dual Licensed - Polyform Noncommercial or Artifex Commercial License")
    assert RED_FLAGS.search("License :: Other/Proprietary License")
    assert not RED_FLAGS.search("Dual Licensed - GNU AFFERO GPL 3.0 or Artifex Commercial License")


def test_empty_packages_really_have_no_code():
    """«нет (пустой пакет)» — честно только для пакета, где кроме описания (.dist-info) ничего нет."""
    for (name, version), lic in documented().items():
        if lic != EMPTY:
            continue
        dist = installed(name, version)
        if dist is None:
            continue
        files = [str(f) for f in (dist.files or []) if ".dist-info/" not in str(f).replace("\\", "/")]
        assert not files, f"{name} {version} не пустой ({files[:3]}…) — {HOW_TO}"


def test_installed_packages_have_no_noncommercial_or_closed_license():
    found = []
    for name, version in sorted(pinned()):
        dist = installed(name, version)
        if dist is None:
            continue
        meta = dist.metadata
        fields = [meta.get("License") or "", meta.get("License-Expression") or ""]
        fields += [c for c in (meta.get_all("Classifier") or []) if c.startswith("License")]
        hits = [f for f in fields if RED_FLAGS.search(f)]
        if hits:
            found.append(f"{name} {version}: {hits}")
    assert not found, "некоммерческая или закрытая лицензия — решает владелец: " + "; ".join(found)


def test_license_file_is_the_official_agpl3_text():
    data = (ROOT / "LICENSE").read_bytes().replace(b"\r\n", b"\n")    # Windows может отдать файл с CRLF
    assert hashlib.sha256(data).hexdigest() == AGPL3_SHA256, (
        "LICENSE отличается от официального текста GNU AGPL v3 (gnu.org/licenses/agpl-3.0.txt) — "
        "верните его без правок; строка прав — в README, раздел «Лицензия и отказ от гарантий»")
