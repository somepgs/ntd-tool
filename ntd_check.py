# -*- coding: utf-8 -*-
"""
ntd_check.py — проверка установки
=================================

Запуск:
    python ntd_check.py                     — проверить всё
    python ntd_check.py --download-tessdata best — скачать более точные (и примерно в 3 раза более медленные)
        модели OCR tessdata_best в папку моделей (по умолчанию C:\\ai\\models\\tessdata_best, настройка
        [ocr] tessdata_best); «fast» — вернуть быстрые модели, которые идут в комплекте, в папку tessdata.
        Нужен доступ к raw.githubusercontent.com; отпечаток (SHA-256) каждого файла сверяется.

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

from ntd_common import (TOOL_DIR, NtdError, connect_db, find_tessdata, find_tessdata_best, fts5_available,
                        latest_indexed, load_settings, ocr_plan, setup_console, tessdata_best_dir, version_label)

OK, BAD, WARN = "  [ OK ]", "  [НЕТ ]", "  [ !! ]"
# Файлы языков Tesseract — выпуск 4.1.0 репозиториев tesseract-ocr/tessdata_fast и tessdata_best (Apache-2.0);
# отпечатки SHA-256 проверены 17.12.2026 (у fast — те же файлы, что в папке tessdata программы)
TESSDATA_URL = "https://raw.githubusercontent.com/tesseract-ocr/tessdata_{variant}/4.1.0/{name}"
TESSDATA_SHA256 = {
    "fast": {"rus": "e16e5e036cce1d9ec2b00063cf8b54472625b9e14d893a169e2b0dedeb4df225",
             "kaz": "fcc01eed3815a42b9c6321c4c9d3606f39b166cbf95ade98b7d8d12063eae53d",
             "eng": "7d4322bd2a7749724879683fc3912cb542f19906c83bcc1a52132556427170b2"},
    "best": {"rus": "b617eb6830ffabaaa795dd87ea7fd251adfe9cf0efe05eb9a2e8128b7728d6b6",
             "kaz": "34cbd9204b1ff3cc813d50b29e3c0ae3752bcc201f261a4a393ceca3895aea9d",
             "eng": "8280aed0782fe27257a68ea10fe7ef324ca0f8d85bd2fd145d1c2b560bcb66ba",
             "LICENSE": "a6cba85bc92e0cff7a450b1d873c0eaa2e9fc96bf472df0247a26bec77bf3ff9"},
}
BEST_HINT = ".venv\\Scripts\\python ntd_check.py --download-tessdata best"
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


def _fetch(url: str, dst: Path, sha256: str | None) -> None:
    """Скачать файл во временный «.part», сверить отпечаток и только потом поставить на место."""
    import hashlib
    tmp = dst.with_name(dst.name + ".part")
    h = hashlib.sha256()
    try:
        with urllib.request.urlopen(url, timeout=60) as r, open(tmp, "wb") as f:
            while True:
                block = r.read(1 << 20)
                if not block:
                    break
                h.update(block)
                f.write(block)
        if sha256 and h.hexdigest() != sha256:
            raise NtdError(f"отпечаток скачанного файла не совпал (SHA-256 {h.hexdigest()[:12]}…, нужен "
                           f"{sha256[:12]}…) — файл не сохранён")
        tmp.replace(dst)
    finally:
        tmp.unlink(missing_ok=True)


def download_tessdata(st, variant: str) -> None:
    """fast — в папку tessdata программы; best — в папку моделей (C:\\ai\\models\\tessdata_best или
    [ocr] tessdata_best). Языки — из настройки [ocr] languages; у файла с известным отпечатком он сверяется."""
    target = TOOL_DIR / "tessdata" if variant == "fast" else tessdata_best_dir(st)
    try:
        target.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        print(f"{BAD} не удалось создать папку {target}: {e}")
        print("    → укажите другую папку в config.ini: [ocr] tessdata_best = …" if variant == "best" else
              "    → проверьте, можно ли записывать в папку программы (или распакуйте её в свою папку)")
        return
    pinned = TESSDATA_SHA256[variant]
    langs = [x.strip() for x in st.ocr_languages.split("+") if x.strip()]
    ok = 0
    for lang in langs:
        if lang not in pinned or lang == "LICENSE":
            print(f"{BAD} язык «{lang}»: программа скачивает только файлы с проверенным отпечатком — "
                  f"{', '.join(x for x in pinned if x != 'LICENSE')}")
            print("    → уберите этот язык из [ocr] languages в config.ini")
            continue
        dst = target / f"{lang}.traineddata"
        url = TESSDATA_URL.format(variant=variant, name=dst.name)
        print(f"  Скачиваю {url} …", flush=True)
        try:
            _fetch(url, dst, pinned[lang])
            print(f"{OK} {dst.name}: {dst.stat().st_size / 1e6:.1f} МБ")
            ok += 1
        except NtdError as e:
            print(f"{BAD} {lang}: {e}")
            print("    → файл на сервере отличается от проверенного: попробуйте позже; повторяется — сообщите "
                  "разработчику, сами такой файл не кладите")
        except Exception as e:
            print(f"{BAD} не удалось скачать {lang}: {e}")
            print("    → проверьте интернет и попробуйте позже")
    if variant == "best" and not (target / "LICENSE").exists():
        try:
            _fetch(TESSDATA_URL.format(variant=variant, name="LICENSE"), target / "LICENSE", pinned["LICENSE"])
        except Exception:
            pass                                    # лицензия Apache-2.0 есть и в папке tessdata программы
    if variant == "best" and ok and st.ocr_models != "best":
        print(f"{WARN} модели best скачаны, но включены модели fast")
        print("    → чтобы распознавать моделями best, в config.ini в разделе [ocr] поставьте: models = best")


def changed_models(folder: Path, variant: str) -> list:
    """Файлы языков в папке, отпечаток которых не совпал с проверенным (повреждены или другой версии)."""
    import hashlib
    bad = []
    for lang, sha in TESSDATA_SHA256[variant].items():
        f = folder / f"{lang}.traineddata"
        if lang == "LICENSE" or not f.is_file():
            continue
        h = hashlib.sha256()
        try:
            with open(f, "rb") as fh:
                for block in iter(lambda: fh.read(1 << 20), b""):
                    h.update(block)
        except OSError:
            bad.append(f.name)
            continue
        if h.hexdigest() != sha:
            bad.append(f.name)
    return bad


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
    print(f"{OK if td else WARN} файлы языков (модели fast): {td or 'не найдены'}"
          + (f" ({', '.join(langs)})" if langs else ""))
    btd, blangs = find_tessdata_best(st)
    if btd or st.ocr_models == "best":
        print(f"{OK if btd else WARN} модели best: {btd or 'не найдены в ' + str(tessdata_best_dir(st))}"
              + (f" ({', '.join(blangs)})" if blangs else ""))
    bad = changed_models(btd, "best") if btd else []
    if bad:
        print(f"{WARN} модели best: {', '.join(bad)} отличаются от проверенных (повреждены или другой версии)")
        print(f"    → скачайте заново: {BEST_HINT}")
    plan = ocr_plan(st)
    on, use, tessdata, note = plan.on, plan.langs, plan.tessdata, plan.note
    print(f"{OK if on and not plan.warn else WARN} {note}")
    from ntd_cache import cache_dir, cache_info
    folder = cache_dir(st)
    if folder is None:
        print(f"{OK} кэш распознанного: выключен ([ocr] cache = no) — сканы распознаются при каждой индексации")
    else:
        n, size = cache_info(folder)
        print(f"{OK} кэш распознанного: {folder} — страниц и картинок: {n}, {size / 1e6:.1f} МБ "
              "(папку можно удалить — всё распознается заново)")
    if on:
        try:
            res, text = ocr_selftest(use, tessdata)
            print(f"{OK if res == 'OK' else WARN} пробное распознавание: «{text}»")
        except Exception as e:
            print(f"{BAD} пробное распознавание не удалось: {e}")
            problems += 1
    else:
        print("    → без OCR сканы и картинки-вставки не попадут в поиск. Включить: config.ini, [ocr] enabled = yes.")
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
