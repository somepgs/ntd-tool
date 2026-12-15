# -*- coding: utf-8 -*-
"""
ntd_check.py — проверка установки
=================================

Запуск:
    python ntd_check.py                     — проверить всё
    python ntd_check.py --download-tessdata best — заменить файлы языков OCR в папке tessdata
        на более точные (и в 2–3 раза более медленные) модели tessdata_best; «fast» — вернуть
        быстрые модели, которые идут в комплекте. Нужен доступ к raw.githubusercontent.com.

Проверяется: версия Python, библиотеки, полнотекстовый поиск SQLite (FTS5), config.ini,
папка с нормативами, какие форматы файлов читаются, файлы языков OCR (и пробное распознавание), индекс и реестр.
"""
from __future__ import annotations

import argparse
import os
import re
import sys
import urllib.request
from pathlib import Path

from ntd_common import (TOOL_DIR, NtdError, connect_db, find_tessdata, fts5_available, latest_indexed,
                        load_settings, ocr_plan, setup_console, version_label)

OK, BAD, WARN = "  [ OK ]", "  [НЕТ ]", "  [ !! ]"
TESSDATA_URL = "https://raw.githubusercontent.com/tesseract-ocr/tessdata_{variant}/main/{lang}.traineddata"
PIP_HINT = "    → в терминале VS Code: .venv\\Scripts\\python -m pip install --require-hashes -r requirements.txt"
REQ_LINE = re.compile(r"([A-Za-z0-9][A-Za-z0-9._-]*)==([^\s;\\]+)\s*(?:;\s*([^\\]+?))?\s*\\?\s*$")


def pinned_versions(path: Path) -> list:
    """[(имя, версия, условие)] из requirements.txt — строки «имя==версия ; условие»."""
    out = []
    for line in path.read_text(encoding="utf-8").splitlines():
        m = REQ_LINE.match(line)
        if m:
            out.append((m.group(1), m.group(2), (m.group(3) or "").strip()))
    return out


def _applies(marker: str):
    """Строка требования относится к этому компьютеру? (условие вида python_full_version < '3.12').
    None — проверить не удалось (нет библиотеки packaging), строку пропускаем."""
    if not marker:
        return True
    try:
        from packaging.markers import Marker
        return Marker(marker).evaluate()
    except Exception:
        return None


def _same(have: str, need: str) -> bool:
    try:
        from packaging.version import Version
        return Version(have) == Version(need)
    except Exception:
        return have == need


def version_mismatches(path: Path, installed=None) -> list:
    """Расхождения установленных версий с requirements.txt (спецификация 09): ['имя: установлена X, нужна Y']."""
    from importlib import metadata
    installed = installed or metadata.version
    out = []
    for name, need, marker in pinned_versions(path):
        if _applies(marker) is not True:
            continue
        try:
            have = installed(name)
        except metadata.PackageNotFoundError:
            out.append(f"{name}: не установлена, нужна {need}")
            continue
        if not _same(have, need):
            out.append(f"{name}: установлена {have}, нужна {need}")
    return out


VENV_HINT = ("    → создайте окружение на Python 3.14 (в терминале VS Code, в папке программы):\n"
             "        pymanager install 3.14\n"
             "        pymanager exec \"-V:3.14\" -m venv --clear .venv\n"
             "        .venv\\Scripts\\python -m pip install --require-hashes -r requirements.txt")


def python_version_status(v):
    """(метка, подсказка) для версии Python. Проверено на 3.11–3.14."""
    if v < (3, 11):
        return BAD, "    → нужен Python 3.11–3.14 (PyMuPDF 2.x не работает на версиях ниже 3.11)\n" + VENV_HINT
    if v >= (3, 15):
        return WARN, ("    → версия новее проверенных (3.11–3.14): для неё могут ещё не выйти пакеты,\n"
                      "      нужные PyMuPDF (например, onnxruntime). Если библиотеки не ставятся —\n" + VENV_HINT)
    return OK, ""


def download_tessdata(st, variant: str) -> None:
    target = TOOL_DIR / "tessdata"
    target.mkdir(exist_ok=True)
    langs = [x.strip() for x in st.ocr_languages.split("+") if x.strip()]
    for lang in langs:
        dst = target / f"{lang}.traineddata"
        url = TESSDATA_URL.format(variant=variant, lang=lang)
        print(f"  Скачиваю {url} …", flush=True)
        try:
            tmp = dst.with_suffix(".part")
            with urllib.request.urlopen(url, timeout=60) as r, open(tmp, "wb") as f:
                while True:
                    block = r.read(1 << 20)
                    if not block:
                        break
                    f.write(block)
            tmp.replace(dst)
            print(f"{OK} {dst.name}: {dst.stat().st_size / 1e6:.1f} МБ")
        except Exception as e:
            print(f"{BAD} не удалось скачать {lang}: {e}")
            print(f"    → скачайте вручную (например, дома) по ссылке выше и положите файл в {target}")


def ocr_selftest(langs: str, tessdata: str) -> str:
    """Пробное распознавание: рисуем строку текста и распознаём её."""
    import pymupdf
    doc = pymupdf.open()
    page = doc.new_page(width=420, height=80)
    fonts = [Path(r"C:\Windows\Fonts\arial.ttf"), Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf")]
    font = next((f for f in fonts if f.exists()), None)
    if font and "rus" in langs:
        page.insert_font(fontname="F0", fontfile=str(font))
        page.insert_text((20, 50), "Проверка OCR 2026", fontname="F0", fontsize=22)
        expect = ("Проверка", "2026")
    else:
        page.insert_text((20, 50), "OCR test 2026", fontname="helv", fontsize=22)
        expect = ("test", "2026")
    pix = page.get_pixmap(dpi=300)
    data = pix.pdfocr_tobytes(language=langs, tessdata=tessdata)
    with pymupdf.open("pdf", data) as od:
        text = od[0].get_text().strip()
    ok = all(e.lower() in text.lower() for e in expect)
    return ("OK", text) if ok else ("FAIL", text)


def main(argv=None) -> int:
    setup_console()
    ap = argparse.ArgumentParser(description="Проверка установки набора «Поиск по НТД».")
    ap.add_argument("--download-tessdata", choices=["fast", "best"],
                    help="скачать файлы языков OCR в папку tessdata: fast — быстрые, best — точнее, но медленнее")
    ap.add_argument("--config", help="другой файл настроек вместо config.ini")
    args = ap.parse_args(argv)
    st = load_settings(args.config)
    problems = 0

    print(f"Проверка установки: «Поиск по НТД», версия {version_label()}")
    print("\n1. Python")
    v = sys.version_info
    level, hint = python_version_status(tuple(v[:2]))
    print(f"{level} Python {v.major}.{v.minor}.{v.micro}: {sys.executable}")
    if hint:
        print(hint)
    if level == BAD:
        problems += 1
    in_venv = sys.prefix != getattr(sys, "base_prefix", sys.prefix)
    print(f"{OK if in_venv else WARN} виртуальное окружение: {'да (' + sys.prefix + ')' if in_venv else 'нет'}")
    if not in_venv:
        print("    → рекомендуется окружение .venv на Python 3.14 (README, шаги 2 и 4):\n" + VENV_HINT.split("\n", 1)[1])

    print("\n2. Библиотеки")
    from importlib import metadata
    for mod, name in (("pymupdf", "PyMuPDF"), ("snowballstemmer", "snowballstemmer"), ("pymorphy3", "pymorphy3"),
                      ("rapidfuzz", "rapidfuzz"), ("openpyxl", "openpyxl"), ("docx", "python-docx"),
                      ("xlrd", "xlrd")):
        try:
            __import__(mod)
            try:
                ver = metadata.version(name)
            except metadata.PackageNotFoundError:
                ver = ""
            print(f"{OK} {name} {ver}")
        except ImportError:
            print(f"{BAD} {name} не установлена")
            print(PIP_HINT)
            problems += 1
    req = TOOL_DIR / "requirements.txt"
    if req.exists():
        diff = version_mismatches(req)
        if diff:
            print(f"{WARN} версии библиотек отличаются от requirements.txt (с ними программа не проверялась):")
            for d in diff:
                print(f"      {d}")
            print(PIP_HINT)
        else:
            print(f"{OK} версии библиотек — как в requirements.txt")

    print("\n3. Полнотекстовый поиск SQLite (FTS5)")
    if fts5_available():
        print(f"{OK} FTS5 есть")
    else:
        print(f"{BAD} FTS5 нет — нужен Python с python.org или из Microsoft Store")
        problems += 1

    print("\n4. Настройки")
    print(f"{OK if st.config_path.exists() else BAD} файл настроек: {st.config_path}")
    if not st.library:
        print(f"{BAD} папка с нормативами не указана (строка library = … в config.ini)")
        problems += 1
    for lib in st.library:
        if lib.is_dir():
            counts = {}
            for dirpath, _d, names in os.walk(lib):
                for nm in names:
                    ext = os.path.splitext(nm)[1].lower()
                    if ext in st.extensions and not nm.startswith("~$"):
                        counts[ext] = counts.get(ext, 0) + 1
            desc = ", ".join(f"{k[1:].upper()}: {n}" for k, n in sorted(counts.items())) or "подходящих файлов нет"
            print(f"{OK} {lib} — {desc}")
        else:
            print(f"{BAD} папка не найдена: {lib}")
            print("    → исправьте путь в config.ini (строка library = …)")
            problems += 1

    print("\n5. Форматы файлов")
    from ntd_formats import format_lines
    for level, text in format_lines(st):
        print(f"{OK if level == 'ok' else WARN} {text}")

    print("\n6. OCR (распознавание сканов)")
    if args.download_tessdata:
        download_tessdata(st, args.download_tessdata)
    td, langs = find_tessdata(st)
    print(f"{OK if td else WARN} файлы языков: {td or 'не найдены'}" + (f" ({', '.join(langs)})" if langs else ""))
    on, use, tessdata, note = ocr_plan(st)
    print(f"{OK if on else WARN} {note}")
    if on:
        try:
            res, text = ocr_selftest(use, tessdata)
            print(f"{OK if res == 'OK' else WARN} пробное распознавание: «{text}»")
        except Exception as e:
            print(f"{BAD} пробное распознавание не удалось: {e}")
            problems += 1
    else:
        print("    → без OCR сканы и картинки-вставки не попадут в поиск. Как включить — README, раздел «OCR».")
        print("      Файлы языков идут в комплекте в папке tessdata; скачать заново: python ntd_check.py --download-tessdata fast")

    print("\n7. Индекс и реестр")
    if st.index_db.exists():
        import sqlite3
        try:
            con = connect_db(st)
            try:
                nd = con.execute("SELECT COUNT(*) FROM docs").fetchone()[0]
                nc = con.execute("SELECT COUNT(*) FROM chunks").fetchone()[0]
                last = latest_indexed(con)
            finally:
                con.close()
            print(f"{OK} индекс: документов {nd}, фрагментов {nc}; последнее обновление: {last or '—'}")
        except NtdError as e:
            print(f"{WARN} {e}")
        except sqlite3.Error as e:
            print(f"{WARN} индекс повреждён ({e}) → python ntd_index.py --force")
    else:
        print(f"{WARN} индекса ещё нет → запустите индексацию: python ntd_index.py")
    print(f"{OK if st.registry.exists() else WARN} реестр статусов: "
          f"{st.registry if st.registry.exists() else 'появится после первой индексации'}")

    print("\n8. Окно программы")
    web = TOOL_DIR / "web" / "index.html"
    print(f"{OK if web.exists() else BAD} файлы окна: {web.parent}")
    if not web.exists():
        print("    → распакуйте архив заново: папка web должна лежать рядом со скриптами")
        problems += 1
    if os.name == "nt":
        pw = Path(sys.executable).with_name("pythonw.exe")
        print(f"{OK if pw.exists() else WARN} запуск без консоли (pythonw.exe): {pw if pw.exists() else 'не найден'}")
        edge = [Path(b) / r"Microsoft\Edge\Application\msedge.exe" for b in
                (os.environ.get("ProgramFiles(x86)"), os.environ.get("ProgramFiles")) if b]
        has_edge = any(e.exists() for e in edge)
        print(f"{OK if has_edge else WARN} Microsoft Edge: {'есть — окно откроется как программа' if has_edge else 'не найден — окно откроется в браузере по умолчанию'}")

    print("\n" + ("Всё готово к работе." if not problems else f"Найдено проблем: {problems}. Исправьте пункты [НЕТ ]."))
    return 0 if not problems else 1


if __name__ == "__main__":
    sys.exit(main())
