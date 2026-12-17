# -*- coding: utf-8 -*-
"""
Скриншоты окна программы на тестовой библиотеке — чтобы проверить интерфейс глазами.

    python -m pip install playwright      # один раз; браузер не скачивается — берётся Chrome
    python tests/ui_shots.py              # картинки — в tests/_shots/ (в git не попадают)

Chrome ищется по переменной CHROME_PATH (в облачной сессии Claude Code она задана),
иначе — браузер, установленный самой Playwright. Ошибки JavaScript на странице печатаются.
"""
from __future__ import annotations

import argparse
import sys
import tempfile
from pathlib import Path
from urllib.parse import quote

HERE = Path(__file__).resolve().parent
sys.path[:0] = [str(HERE.parent), str(HERE)]

from conftest import run_tool, write_config  # noqa: E402
from etalon_synthetic import write_etalon  # noqa: E402
from make_test_docs import (blocks_html, build_djvu, build_library, build_partly_scanned_pdf,  # noqa: E402
                            build_scan_layer_pdf, build_scan_pdf, djvulibre_tools, story_pdf)
from test_web import start_server, stop_server  # noqa: E402

PAGES = [  # (имя файла, адрес внутри окна, ширина окна)
    ("search", "#/search?q=" + quote("противопожарные расстояния"), 1440),
    ("search_regex", "#/search?mode=re&q=" + quote(r"не менее \d+ м"), 1440),
    ("search_narrow", "#/search?q=" + quote("резервуары"), 1100),
    ("search_sections", "#/search?q=" + quote("резервуаров") + "&sec=" + quote("Пожарная безопасность", safe=""), 1440),
    ("search_soft", "#/search?q=" + quote("склад резервуар зюзябра"), 1440),    # ярусы и «Нет в пункте» (11.4)
    ("search_all_words", "#/search?all=1&q=" + quote("склад резервуар зюзябра"), 1440),
    ("search_heads", "#/search?q=" + quote("вентиляции сеткой"), 1440),       # слово в заголовке, полное место (11.2)
    ("search_dictionary", "#/search?q=" + quote("склад нефтепродуктов"), 1440),  # словарь поиска (11.3)
    ("search_dictionary_related", "#/search?q=" + quote("склад нефтепродуктов") + "&sel=8", 1440),  # ярус 3
    ("search_phrase", "#/search?q=" + quote("Найди все пункты, где упоминается склад нефтепродуктов"), 1440),  # 11.1
    ("search_phrase_filters", "#/search?q=" + quote("какие требования к ограждению резервуаров п. 4"), 1440),
    ("search_phrase_edit", "#/search?q=" + quote("какие требования к ограждению резервуаров п. 4"), 1440),  # «Изменить»
    ("search_help", "#/search", 1440),                                         # «Как искать»
    # «Все места по документам» — вид по умолчанию; «Лучшие совпадения» и «Только упоминания» (11.5)
    ("search_best", "#/search?ans=best&q=" + quote("склад резервуар зюзябра"), 1440),
    ("search_places_top", "#/search?q=" + quote("Найди все пункты, где упоминается склад нефтепродуктов"), 1440),
    # «Ещё условия» и строка «Искал:» (спецификация 02, 02.0)
    ("search_more", "#/search?q=" + quote("склад резервуар") + "&ex=" + quote("молнии"), 1440),
    ("search_more_phrase", "#/search?ans=best&q=&ph=" + quote("противопожарные расстояния"), 1440),
    ("search_more_typed", "#/search", 1440),   # поля заполнены в окне, поиск — клавишей Enter
    ("search_start", "#/search", 1440),        # примеры: часть — с «Ещё условиями»
    ("search_example", "#/search", 1440),      # нажат пример «склад или хранилище · без: жилой»
    ("search_refs", "#/search?ans=best&q=" + quote("использованы"), 1440),   # «Ссылки в пункте» (02.5)
    # подсказки при опечатках (02.6): ярусы с подсказкой; ничего не нашлось; подсказка нажата
    ("search_typo", "#/search?ans=best&q=" + quote("противопожраные расстояния"), 1440),
    ("search_typo_none", "#/search?all=1&q=" + quote("склад резирвуаров"), 1440),
    ("search_typo_clicked", "#/search?all=1&q=" + quote("склад резирвуаров"), 1440),
    # язык фрагмента (02.7): метка «каз» в списке и язык в карточке; фильтр «каз»
    ("search_lang", "#/search?ans=best&q=" + quote("IEC 62305"), 1440),
    ("search_lang_kk", "#/search?ans=best&lang=kk&q=" + quote("IEC 62305"), 1440),
    # «Число: от … до … [единица]» (02.8): со словами; одно число; вписано в окне в миллиметрах
    ("search_number", "#/search?ans=best&q=" + quote("резервуар") + "&nf=45&nt=60&nu=" + quote("м"), 1440),
    ("search_number_only", "#/search?ans=best&q=&nf=1&nt=2&nu=" + quote("м"), 1440),
    ("search_number_typed", "#/search", 1440),
    # Excel (спецификация 12): строка листа, место «лист …, строка N», пометка «ячейки Excel — сверить»
    ("search_excel", "#/search?ans=best&q=" + quote("резервный пост охраны") + "&sel=0", 1440),
    # DjVu (спецификация 12, раздел Г): «Открыть копию на стр. N» и «Открыть оригинал»; нужна DjVuLibre
    ("search_djvu", "#/search?ans=best&q=" + quote("ширина проезда вдоль навеса") + "&sel=0", 1440),
    # скан с текстовым слоем (спецификация 03, 03.2): метка «слой скана», подпись картинки участка страницы
    ("search_scan_layer", "#/search?ans=best&q=" + quote("мойку колёс самосвалов") + "&sel=0", 1440),
    # таблица со скана без текстового слоя (03.3): отдельный фрагмент, метки «таблица» и «распознано со скана»
    ("search_scan_table", "#/search?ans=best&kind=table&q=" + quote("акрилонитрил") + "&sel=0", 1440),
    ("docs", "#/docs", 1440),                 # вверху — «Не прочитаны» (спецификация 12)
    ("index", "#/index", 1440),
    ("index_eval", "#/index", 1440),        # после нажатия «Проверить качество поиска» (тестовый эталон)
    ("tools", "#/tools", 1440),
    ("settings", "#/settings", 1440),
]


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--out", default=str(HERE / "_shots"), help="куда сохранить картинки")
    ap.add_argument("--only", help="снять только страницы, в имени которых есть этот текст")
    args = ap.parse_args()
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print("Нужна Playwright:  python -m pip install playwright")
        return 1
    import os
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    tmp = Path(tempfile.mkdtemp(prefix="ntd_ui_"))
    lib = build_library(tmp)
    from test_dictionary import DOC                     # нефтебаза, резервуарные парки — ярус 3 (11.3)
    (lib["library"] / "ТЕСТ склады.txt").write_text(DOC, encoding="utf-8")
    from test_language import DOCS as LANG_DOCS       # фрагменты на казахском и русском (02.7)
    for name, lines in LANG_DOCS.items():
        (lib["library"] / name).write_text("\n\n".join(lines), encoding="utf-8")
    from test_scans import LAYER_BLOCKS, TABLE_SCAN_HTML   # скан с текстовым слоем (03.2), таблица на скане (03.3)
    src = tmp / "исходник скана.pdf"
    story_pdf(blocks_html(LAYER_BLOCKS), header="ТЕСТ 9.99-997-2026 (тестовый скан)").save(src)
    build_scan_layer_pdf(src, lib["library"] / "ТЕСТ слой сканера.pdf")
    build_partly_scanned_pdf(src, lib["library"] / "ТЕСТ сканы вперемешку.pdf")   # «Не прочитаны»: страницы (03.5)
    story_pdf(TABLE_SCAN_HTML, header="ТЕСТ 9.99-996-2026 (тестовый скан с таблицей)").save(src)
    build_scan_pdf(src, lib["library"] / "ТЕСТ скан с таблицей.pdf", pages=1)
    if djvulibre_tools():                               # DjVu с текстовым слоем (спецификация 12, раздел Г)
        build_djvu(lib["library"] / "ТЕСТ книга вымышленная.djvu")
    else:
        print("Нет программ DjVuLibre — снимок search_djvu будет пустым.")
    cfg = write_config(tmp / "config.ini", lib["library"], tmp)
    print("Индексация тестовой библиотеки…", flush=True)
    rc, log = run_tool("ntd_index.py", "--config", cfg)
    if rc not in (0, 2):
        print(log)
        return 1
    app = start_server(cfg)
    app.st.etalon = write_etalon(tmp / "эталон_поиска.xlsx")
    errors = []
    try:
        with sync_playwright() as p:
            chrome = os.environ.get("CHROME_PATH")
            browser = p.chromium.launch(executable_path=chrome) if chrome else p.chromium.launch()
            for name, frag, width in PAGES:
                if args.only and args.only not in name:
                    continue
                page = browser.new_page(viewport={"width": width, "height": 900}, device_scale_factor=1)
                page.on("pageerror", lambda e, n=name: errors.append(f"{n}: {e}"))
                page.on("console", lambda m, n=name: m.type == "error" and errors.append(f"{n}: {m.text}"))
                page.goto(f"http://127.0.0.1:{app.port}/{frag}", wait_until="load")
                page.wait_for_timeout(1500)      # «тишины» в сети не бывает: окно постоянно шлёт сигнал «я открыто»
                if name == "search_phrase_edit":
                    page.click("button[data-act=edit-plan]")
                    page.wait_for_timeout(1500)
                if name == "search_help":
                    page.click("#helpBtn")
                if name == "search_refs":           # «Ссылки в пункте» — внизу карточки
                    page.eval_on_selector("#preview", "e => { e.scrollTop = e.scrollHeight; }")
                    page.wait_for_timeout(300)
                if name == "search_example":
                    page.click(".chip >> text=без: жилой")
                    page.wait_for_timeout(1500)
                if name == "search_more_typed":
                    page.click("#moreBtn")
                    page.fill("#fany", "склад хранилище")
                    page.fill("#fexcl", "жилой")
                    page.press("#fexcl", "Enter")
                    page.wait_for_timeout(1500)
                if name == "search_number_typed":
                    page.fill("#q", "резервуар")
                    page.click("#moreBtn")
                    page.fill("#fnfrom", "45000")
                    page.fill("#fnto", "60000")
                    page.select_option("#fnunit", "мм")
                    page.press("#fnto", "Enter")
                    page.wait_for_timeout(1500)
                if name == "search_typo_clicked":
                    page.click("button[data-act=suggest]")
                    page.wait_for_timeout(1500)
                if name == "search_places_top":
                    page.click("button[data-act=levels][data-v=top]")
                    page.wait_for_timeout(300)
                if name == "index_eval":
                    page.click("button[data-act=eval]")
                    page.wait_for_selector("#evalOut pre", timeout=60000)
                    page.wait_for_timeout(300)
                path = out / f"{name}.png"
                page.screenshot(path=str(path), full_page=True)
                print(f"  {path}")
                page.close()
            browser.close()
    finally:
        stop_server(app)
    for e in errors:
        print("Ошибка на странице:", e)
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
