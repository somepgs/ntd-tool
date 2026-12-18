# -*- coding: utf-8 -*-
"""Сканы и распознавание (спецификация 03): когда страницу распознавать заново, а когда брать её текст."""
import json
from pathlib import Path

import pymupdf
import pytest

import make_test_docs as m
import ntd_index

ROOT = Path(__file__).resolve().parents[1]
TESSDATA = ROOT / "tessdata"

SENTENCE = "Акт приёмки резервуара после ремонта составляется комиссией и подписывается всеми её членами. "
BLANKS = "_" * 60


def _cp1251_in_private_use(text: str) -> str:
    """Текст шрифтом без таблицы символов: буквы попадают в область частного использования (U+F0C0 и т. п.)."""
    return "".join(chr(0xF000 + b) if b >= 0x80 else chr(b) for b in text.encode("cp1251"))


def test_form_with_blank_lines_is_not_a_broken_text_layer():
    """Бланк из приложения правил: строки «____» для заполнения — не «кракозябры»."""
    text = "\n".join(f"{SENTENCE}\n{BLANKS}\n{BLANKS}" for _ in range(5))
    assert not ntd_index.text_layer_is_bad(text)


def test_formula_symbols_are_not_a_broken_text_layer():
    """Формулы шрифтом Symbol: скобки и знаки по одному в области частного использования (\\uf0e6, \\uf0d7…)."""
    pieces = "\n".join(chr(c) for c in (0xF0E6, 0xF0F6, 0xF0E7, 0xF0F7, 0xF0E8, 0xF0F8, 0xF0D7, 0xF02D) * 4)
    text = f"{SENTENCE}\nlog\nz\nL\n{pieces}\n(А.7)\n{SENTENCE}"
    assert not ntd_index.text_layer_is_bad(text)


def test_mojibake_is_still_a_broken_text_layer():
    text = (SENTENCE * 3).encode("cp1251").decode("latin-1")         # «Àêò ïðè¸ìêè…»
    assert ntd_index.text_layer_is_bad(text)


def test_words_in_private_use_font_are_still_a_broken_text_layer():
    assert ntd_index.text_layer_is_bad(_cp1251_in_private_use(SENTENCE * 3))


def test_blank_lines_alone_do_not_make_a_page_broken():
    """Страница почти из одних линеек: букв мало — решать нечего, страница остаётся текстовой."""
    assert not ntd_index.text_layer_is_bad("Подпись " + BLANKS * 10)


@pytest.mark.skipif(not (TESSDATA / "rus.traineddata").exists(), reason="нет файлов языков OCR")
def test_form_page_keeps_its_exact_text(tmp_path):
    """Бланк с линейками индексируется своим текстом, без OCR (раньше считался «битым слоем»)."""
    path = tmp_path / "бланк.pdf"
    d = pymupdf.open()
    page = d.new_page(width=m.A4.width, height=m.A4.height)
    html = "".join(f"<p>{SENTENCE}</p><p>{BLANKS}</p><p>{BLANKS}</p>" for _ in range(6))
    page.insert_htmlbox(m.BODY, html, css=m.CSS)
    d.save(path)
    opts = ntd_index.ExtractOptions(ocr=True, langs="rus+eng", tessdata=str(TESSDATA))
    res = ntd_index.extract_pdf(path, opts)
    assert res["page_stats"][0]["ocr"] == ""
    assert res["chunks"] and all(c["kind"] == "text" for c in res["chunks"])
    assert BLANKS in "\n".join(c["text"] for c in res["chunks"])


# ---------------------------------------------------------------------------
# 03.2. Скан с текстовым слоем программы сканирования
# ---------------------------------------------------------------------------
LAYER_SOURCE = "текстовый слой скана: распознан не программой, качество неизвестно — сверить с оригиналом"
LAYER_BLOCKS = [("title", "ТЕСТ 9.99-997-2026 Площадки для техники (тестовый скан)"),
                ("h", "5 Площадки для стоянки техники"),
                ("p", "5.1 Площадки для стоянки горной техники выполняют с уклоном для отвода дождевых вод."),
                ("p", "5.2 Мойку колёс самосвалов размещают у выезда со стоянки на дорогу общего пользования.")]


@pytest.fixture(scope="module")
def scans(tmp_path_factory):
    """Вымышленные сканы одной страницы: с невидимым текстовым слоем и без текста."""
    root = tmp_path_factory.mktemp("scans")
    src = root / "исходник.pdf"
    m.story_pdf(m.blocks_html(LAYER_BLOCKS), header="ТЕСТ 9.99-997-2026 (тестовый скан)").save(src)
    lib = root / "library"
    lib.mkdir()
    m.build_scan_layer_pdf(src, lib / "ТЕСТ слой сканера.pdf")
    m.build_scan_pdf(src, lib / "ТЕСТ скан без слоя.pdf", pages=1)
    return {"root": root, "library": lib, "layer": lib / "ТЕСТ слой сканера.pdf",
            "image_only": lib / "ТЕСТ скан без слоя.pdf"}


def _ocr_opts(**kw):
    return ntd_index.ExtractOptions(ocr=True, langs="rus+eng", tessdata=str(TESSDATA), **kw)


needs_ocr = pytest.mark.skipif(not (TESSDATA / "rus.traineddata").exists(), reason="нет файлов языков OCR")


@needs_ocr
def test_scan_text_layer_is_read_once_and_marked(scans):
    """Картинка страницы не распознаётся второй раз «вставкой»; текст слоя — свой вид фрагмента."""
    res = ntd_index.extract_pdf(scans["layer"], _ocr_opts())
    text = "\n".join(c["text"] for c in res["chunks"])
    assert res["images"] == [] and "[КАРТИНКА" not in text and "[ВСТАВКА" not in text
    assert {c["kind"] for c in res["chunks"]} == {"layer"}
    assert text.count("Мойку колёс самосвалов") == 1
    assert "5.1" in {c["clause"] for c in res["chunks"]}
    assert res["page_stats"][0]["layer"] and not res["page_stats"][0]["ocr"]


@needs_ocr
def test_scan_text_layer_can_be_recognized_again(scans):
    """[ocr] scan_text_layer = reocr — страница распознаётся своим OCR, слой не берётся."""
    res = ntd_index.extract_pdf(scans["layer"], _ocr_opts(scan_layer="reocr"))
    assert res["chunks"] and {c["kind"] for c in res["chunks"]} == {"ocr"}
    assert res["page_stats"][0]["ocr"] and res["page_stats"][0]["layer"]
    assert res["images"] == []


def test_reocr_without_ocr_keeps_the_layer_without_warning(scans):
    """reocr, а OCR выключен: страница читается по слою, без предупреждения «скан без OCR» (страница прочитана)."""
    res = ntd_index.extract_pdf(scans["layer"], ntd_index.ExtractOptions(ocr=False, scan_layer="reocr"))
    assert res["chunks"] and {c["kind"] for c in res["chunks"]} == {"layer"}
    assert not any("без OCR" in w for w in res["warnings"]), res["warnings"]


@needs_ocr
def test_compare_editions_follows_scan_layer_setting(scans, tmp_path, capsys):
    """Сравнение редакций читает скан со слоем по той же настройке, что и индекс: keep — по слою, reocr — заново.
    Старая редакция: та же картинка, но в слое п. 5.2 другой — по слою пункт изменён, по картинке — нет."""
    import ntd_diff
    from conftest import write_config
    src2 = tmp_path / "исходник 2.pdf"
    m.story_pdf(m.blocks_html(LAYER_BLOCKS[:-1] + [("p", "5.2 Пункт исключён.")]),
                header="ТЕСТ 9.99-997-2026 (тестовый скан)").save(src2)
    old = tmp_path / "слой другой.pdf"
    m.build_scan_layer_pdf(scans["root"] / "исходник.pdf", old, layer_src=src2)
    for value, changed in (("keep", 1), ("reocr", 0)):
        cfg = write_config(tmp_path / "config.ini", scans["library"], tmp_path)
        cfg.write_text(cfg.read_text(encoding="utf-8").replace("[ocr]\n", f"[ocr]\nscan_text_layer = {value}\n"),
                       encoding="utf-8")
        assert ntd_diff.main([str(old), str(scans["layer"]), "--config", str(cfg), "--no-open"]) == 0
        assert f"Изменено: {changed}," in capsys.readouterr().out, value


def test_invisible_text_without_page_image_stays_ordinary_text(tmp_path):
    """Невидимый текст без картинки страницы — не скан: обычный текстовый слой, как раньше."""
    path = tmp_path / "невидимый.pdf"
    d = pymupdf.open()
    page = d.new_page(width=m.A4.width, height=m.A4.height)
    tw = pymupdf.TextWriter(page.rect)
    for i, line in enumerate((SENTENCE, SENTENCE)):
        tw.append((70, 120 + 20 * i), line[:80], font=pymupdf.Font("tiro"), fontsize=11)
    tw.write_text(page, render_mode=3)
    d.save(path)
    res = ntd_index.extract_pdf(path, ntd_index.ExtractOptions())
    assert {c["kind"] for c in res["chunks"]} == {"text"}
    assert not res["page_stats"][0]["layer"]


@needs_ocr
def test_text_under_page_image_is_a_scan_layer(scans, tmp_path):
    """Текст обычным шрифтом, закрытый картинкой страницы (ABBYY и др.), — тоже текстовый слой скана: картинка
    не распознаётся ещё раз «вставкой», дублей нет (проверка 0.5.0 на ПК: так 33 PDF из 118). Строка,
    нарисованная поверх картинки (отметка сайта), остаётся обычным текстом."""
    path = tmp_path / "слой под картинкой.pdf"
    m.build_scan_layer_pdf(scans["root"] / "исходник.pdf", path, under_image=True, stamp="Отметка: документ действует")
    with pymupdf.open(path) as d:                       # проверка самого файла: текст виден, но закрыт картинкой
        kinds = [k for k, _ in d[0].get_bboxlog()]
        assert "fill-text" in kinds and kinds.index("fill-text") < kinds.index("fill-image")
    res = ntd_index.extract_pdf(path, _ocr_opts())
    text = "\n".join(c["text"] for c in res["chunks"])
    assert res["images"] == [] and "[ВСТАВКА" not in text and "[КАРТИНКА" not in text
    assert text.count("Мойку колёс самосвалов") == 1
    by_kind = {c["kind"] for c in res["chunks"] if "самосвалов" in c["text"]}
    assert by_kind == {"layer"}
    assert {c["kind"] for c in res["chunks"] if "Отметка" in c["text"]} == {"text"}
    assert res["page_stats"][0]["layer"] and not res["page_stats"][0]["ocr"]


def test_text_over_a_background_picture_stays_text(tmp_path):
    """Картинка во весь лист нарисована раньше текста (фон, бланк) — текст виден: это обычный текст, не слой."""
    path = tmp_path / "фон.pdf"
    d = pymupdf.open()
    page = d.new_page(width=m.A4.width, height=m.A4.height)
    pix = pymupdf.Pixmap(pymupdf.csGRAY, pymupdf.IRect(0, 0, 300, 420), False)
    pix.clear_with(240)
    page.insert_image(page.rect, stream=pix.tobytes("png"))
    tw = pymupdf.TextWriter(page.rect)
    for i in range(3):
        tw.append((70, 120 + 20 * i), SENTENCE[:80], font=pymupdf.Font("tiro"), fontsize=11)
    tw.write_text(page)
    d.save(path)
    res = ntd_index.extract_pdf(path, ntd_index.ExtractOptions())
    assert {c["kind"] for c in res["chunks"] if "Акт приёмки" in c["text"]} == {"text"}
    assert not res["page_stats"][0]["layer"]


TURN_BLOCKS = LAYER_BLOCKS + [("p", f"5.{i} " + SENTENCE * 2) for i in range(3, 9)]


@pytest.fixture(scope="module")
def turned(tmp_path_factory):
    """Скан страницы, напечатанной вдоль листа: картинка повёрнута на 90°."""
    root = tmp_path_factory.mktemp("turned")
    src = root / "исходник.pdf"
    m.story_pdf(m.blocks_html(TURN_BLOCKS), header="ТЕСТ 9.99-997-2026 (тестовый скан)").save(src)
    path = root / "скан лёжа.pdf"
    m.build_turned_scan_pdf(src, path, turn=90)
    return {"path": path, "src": src}


@needs_ocr
def test_turned_scan_page_is_recognized_with_a_turn(turned):
    """Страница «лёжа» без поворота даёт обрывки букв; программа распознаёт её с поворотом, помечает это,
    а места строк — на исходной странице (подсветка в окне)."""
    res = ntd_index.extract_pdf(turned["path"], _ocr_opts())
    text = "\n".join(c["text"] for c in res["chunks"])
    assert "Мойку колёс самосвалов" in text and "Площадки для стоянки горной техники" in text
    assert any(ntd_index.TURNED_NOTE in w and w.startswith("стр. 1:") for w in res["warnings"]), res["warnings"]
    assert res["page_stats"][0]["ocr"]
    with pymupdf.open(turned["path"]) as d:
        W, H = d[0].rect.width, d[0].rect.height
    boxes = [b for c in res["chunks"] if c["spans"] for b in json.loads(c["spans"]).values()]
    assert boxes and all(-2 <= x0 < x1 <= W + 2 and -2 <= y0 < y1 <= H + 2 for x0, y0, x1, y1 in boxes)
    got = pymupdf.Rect(next(b for c in res["chunks"] if "Мойку колёс" in c["text"]
                            for b in json.loads(c["spans"]).values()))
    assert got.height > 2 * got.width                    # строка идёт поперёк страницы: узкая и высокая
    with pymupdf.open(turned["src"]) as d:               # где эта строка на повёрнутой странице на самом деле
        mat = pymupdf.Matrix(1, 1).prerotate(90)
        origin = (d[0].rect * mat).tl
        want = pymupdf.Rect(d[0].search_for("Мойку колёс самосвалов")[0]) * mat
    want = pymupdf.Rect(want.x0 - origin.x, want.y0 - origin.y, want.x1 - origin.x, want.y1 - origin.y)
    assert want in got + (-8, -8, 8, 8), (got, want)       # фрагмент (весь п. 5.2) накрывает эти слова


def test_words_share_tells_words_from_scraps():
    assert ntd_index.words_share(SENTENCE * 3)[0] > 0.8
    scraps = "шS X а» * о с; х к Q. Ю С О >>О х I - со о нX > чо ас шн -8 - 0) X X н -8- 0)X кXXсо со оа " * 3
    assert ntd_index.words_share(scraps)[0] < ntd_index.OCR_TURN_BAD
    assert ntd_index.layer_is_scrambled(scraps * 2) and not ntd_index.layer_is_scrambled(SENTENCE * 3)


@needs_ocr
def test_scrambled_scan_layer_is_recognized_again(scans, tmp_path):
    """Слой программы сканирования из обрывков букв (она прочитала страницу боком) — «битый»: страница
    распознаётся своим OCR."""
    garbage = tmp_path / "обрывки.pdf"
    scraps = "шS X а» * о с; х к Q. Ю С О >>О х I - со о нX > чо ас шн -8 - 0) X кXXсо"
    m.story_pdf(m.blocks_html([("p", scraps)] * 6), header="ТЕСТ 9.99-997-2026 (тестовый скан)").save(garbage)
    path = tmp_path / "слой обрывками.pdf"
    m.build_scan_layer_pdf(scans["root"] / "исходник.pdf", path, layer_src=garbage)
    res = ntd_index.extract_pdf(path, _ocr_opts())
    assert res["page_stats"][0]["ocr"] == "битый текстовый слой"
    assert "Мойку колёс самосвалов" in "\n".join(c["text"] for c in res["chunks"])


@needs_ocr
def test_scanner_layer_of_short_tokens_stays_when_own_ocr_is_not_better(tmp_path):
    """Слой сканера из коротких обозначений (таблица чисел и единиц) похож на обрывки, но свой OCR даёт то же
    самое — тогда остаётся слой сканера, а не своё распознавание."""
    src = tmp_path / "единицы.pdf"
    row = "мм кг МПа кН м2 л/с 12,5 мм 30 кг 0,6 МПа 15 кН 4 м2 2,5 л/с " * 2
    m.story_pdf(m.blocks_html([("p", row)] * 8), header="ТЕСТ 9.99-997-2026 (тестовый скан)").save(src)
    path = tmp_path / "слой единиц.pdf"
    m.build_scan_layer_pdf(src, path, dpi=200)
    res = ntd_index.extract_pdf(path, _ocr_opts())
    assert ntd_index.layer_is_scrambled("\n".join(c["text"] for c in res["chunks"]))
    assert res["page_stats"][0]["ocr"] == "" and res["page_stats"][0]["layer"]
    assert {c["kind"] for c in res["chunks"]} == {"layer"}


def test_second_pass_reports_progress(scans):
    """После «страница N/N» второй проход (картинки, таблицы) тоже сообщает ход — иначе похоже на зависание."""
    calls = []
    ntd_index.extract_pdf(scans["layer"], ntd_index.ExtractOptions(), lambda pno, n, stage="страница": calls.append(stage))
    assert calls == ["страница", ntd_index.PASS2_STAGE]


def test_quiet_native_stderr_hides_only_what_is_written_inside(tmp_path):
    """Служебные строки Tesseract в поток ошибок на время распознавания не попадают; после — поток как был."""
    import subprocess
    import sys
    code = ("import os, sys; sys.path.insert(0, sys.argv[1]); import ntd_index\n"
            "with ntd_index.quiet_native_stderr():\n    os.write(2, b'Line cannot be recognized!!\\n')\n"
            "os.write(2, b'after\\n')\n")
    p = subprocess.run([sys.executable, "-c", code, str(ROOT)], capture_output=True, timeout=120)
    assert p.returncode == 0, p.stderr
    assert b"after" in p.stderr and b"Line cannot" not in p.stderr


def test_heading_of_scan_text_layer_is_a_clause_without_bold():
    """У слоя скана нет признака «жирный» — заголовок раздела узнаётся, как у OCR."""
    assert ntd_index.detect_clause("5 Площадки для стоянки техники", kind="layer") == "5"


def test_scan_text_layer_setting(tmp_path):
    from ntd_common import load_settings
    from conftest import write_config
    cfg = write_config(tmp_path / "config.ini", tmp_path, tmp_path)
    assert load_settings(cfg).ocr_scan_text_layer == "keep"                    # по умолчанию — брать слой
    for value, want in (("reocr", "reocr"), ("KEEP", "keep"), ("что-то", "keep")):
        cfg.write_text(cfg.read_text(encoding="utf-8").replace("[ocr]\n", f"[ocr]\nscan_text_layer = {value}\n"),
                       encoding="utf-8")
        assert load_settings(cfg).ocr_scan_text_layer == want
        cfg = write_config(tmp_path / "config.ini", tmp_path, tmp_path)


@needs_ocr
def test_scan_kinds_in_index_search_and_etalon(scans, tmp_path):
    """Индекс → поиск → эталон: слой скана помечен «сверить», ищется среди распознанного, вид в эталоне свой."""
    from conftest import run_tool, write_config
    from ntd_common import connect_db, load_settings
    from ntd_eval import answer_kind
    from ntd_search import SearchRequest, doc_report, search
    cfg = write_config(tmp_path / "config.ini", scans["library"], tmp_path)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    assert "текстовый слой скана стр.: 1" in out and "OCR стр.: 1" in out         # итог индексации по файлам
    st = load_settings(cfg)
    con = connect_db(st)
    try:
        res = search(con, st, SearchRequest(text="мойку колёс самосвалов", limit=20))
        by_file = {h["relpath"]: h for h in res.hits}
        assert by_file["ТЕСТ слой сканера.pdf"]["source"] == LAYER_SOURCE
        assert by_file["ТЕСТ скан без слоя.pdf"]["source"] == "распознано с картинки (OCR) — сверить с оригиналом"
        only = search(con, st, SearchRequest(text="мойку колёс самосвалов", kind="ocr", limit=20))
        assert {h["relpath"] for h in only.hits} == {"ТЕСТ слой сканера.pdf", "ТЕСТ скан без слоя.pdf"}
        assert answer_kind(con, [("слой сканера", "5.2")]) == "скан с текстовым слоем"
        assert answer_kind(con, [("скан без слоя", "стр. 1")]) == "скан без слоя"
        doc_id = con.execute("SELECT id FROM docs WHERE relpath = 'ТЕСТ слой сканера.pdf'").fetchone()[0]
        page = doc_report(con, st, {}, "слой сканера", ids=[doc_id]).read_text(encoding="utf-8")
        assert "страниц с OCR: 0, страниц со слоем скана (сверить с оригиналом): 1 (1)," in page   # отчёт по документу
    finally:
        con.close()


# ---------------------------------------------------------------------------
# 03.3. Таблицы на страницах-сканах
# ---------------------------------------------------------------------------
TABLE_SCAN_HTML = (
    "<p><b>Приложение 1</b></p><p>Таблица 1 — Предельные количества опасных веществ</p>"
    "<table><tr><th>№ п/п</th><th>Наименование опасного вещества</th><th>Предельное количество, т</th></tr>"
    + "".join(f"<tr><td>{i}.</td><td>{name}</td><td>{q}</td></tr>" for i, (name, q) in enumerate(
        (("Аммиак", "5"), ("Акрилонитрил", "200"), ("Хлор", "5"), ("Оксид этилена", "50"),
         ("Сероводород", "1"), ("Диоксид серы", "200")), 1))
    + "</table><p>Примечание. Количества указаны для одного объекта.</p>")
OCR_TABLE_NOTE = "распознана с картинки (OCR) — сверить с оригиналом"
LAYER_TABLE_NOTE = "из текстового слоя скана: распознан не программой, качество неизвестно — сверить с оригиналом"


@pytest.fixture(scope="module")
def table_scans(tmp_path_factory):
    root = tmp_path_factory.mktemp("table_scans")
    src = root / "исходник.pdf"
    m.story_pdf(TABLE_SCAN_HTML, header="ТЕСТ 9.99-996-2026 (тестовый скан с таблицей)").save(src)
    m.build_scan_pdf(src, root / "таблица без слоя.pdf", pages=1, dpi=200)
    m.build_scan_layer_pdf(src, root / "таблица со слоем.pdf")
    return root


def _check_scan_table(res, note, kind):
    tables = [c for c in res["chunks"] if c["kind"] == "table"]
    assert len(tables) == 1 and len(res["tables"]) == 1          # отдельный фрагмент и копия в Excel
    t = tables[0]
    assert t["note"] == note
    assert "Наименование" in t["text"] and "Предельное" in t["text"]          # шапка — в таблице
    assert any("Хлор" in line and "5" in line for line in t["text"].splitlines())
    rest = "\n".join(c["text"] for c in res["chunks"] if c["kind"] != "table")
    assert "Хлор" not in rest and "Акрилонитрил" not in rest                   # строки — не «пункты»
    assert not {"1", "2", "3", "4", "5", "6"} & {c["clause"] for c in res["chunks"] if c["kind"] != "table"}
    # метка «таблица вынесена» — в тексте скана, а не отдельный фрагмент «текст PDF» (страница — скан)
    marker = [c for c in res["chunks"] if "вынесена в отдельный фрагмент" in c["text"]]
    assert len(marker) == 1 and marker[0]["kind"] == kind


@needs_ocr
def test_table_on_scan_without_text_layer(table_scans):
    res = ntd_index.extract_pdf(table_scans / "таблица без слоя.pdf", _ocr_opts())
    assert res["page_stats"][0]["ocr"] == "скан" and res["page_stats"][0]["tables"] == 1
    _check_scan_table(res, OCR_TABLE_NOTE, "ocr")


def test_table_on_scan_with_text_layer(table_scans):
    res = ntd_index.extract_pdf(table_scans / "таблица со слоем.pdf", ntd_index.ExtractOptions())
    assert res["page_stats"][0]["layer"] and res["page_stats"][0]["tables"] == 1
    _check_scan_table(res, LAYER_TABLE_NOTE, "layer")


@needs_ocr
def test_scan_table_in_search_is_marked(table_scans, tmp_path):
    """Таблица со скана в поиске: «сверить с оригиналом» и откуда текст таблицы."""
    from conftest import run_tool, write_config
    from ntd_common import connect_db, load_settings
    from ntd_search import SearchRequest, search
    lib = tmp_path / "library"
    lib.mkdir()
    for name in ("таблица без слоя.pdf", "таблица со слоем.pdf"):
        (lib / name).write_bytes((table_scans / name).read_bytes())
    cfg = write_config(tmp_path / "config.ini", lib, tmp_path)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    st = load_settings(cfg)
    con = connect_db(st)
    try:
        res = search(con, st, SearchRequest(text="акрилонитрил", kind="table", limit=20))
        by_file = {h["relpath"]: h["source"] for h in res.hits}
        assert by_file == {"таблица без слоя.pdf": "таблица, извлечена автоматически — сверить; " + OCR_TABLE_NOTE,
                           "таблица со слоем.pdf": "таблица, извлечена автоматически — сверить; " + LAYER_TABLE_NOTE}
        # откуда текст — явным полем для окна, а не по словам пометки
        assert {h["relpath"]: h["scan"] for h in res.hits} == {"таблица без слоя.pdf": "ocr",
                                                               "таблица со слоем.pdf": "layer"}
        plain = search(con, st, SearchRequest(text="количества указаны для одного объекта", limit=20))
        assert {h["relpath"]: h["scan"] for h in plain.hits} == {"таблица без слоя.pdf": "ocr",
                                                                 "таблица со слоем.pdf": "layer"}
    finally:
        con.close()
    assert (tmp_path / "tables").is_dir() and len(list((tmp_path / "tables").glob("*.xlsx"))) == 2   # копии в Excel


def test_scan_tables_can_be_switched_off(table_scans):
    """[index] tables = no: таблицы не ищутся и на сканах."""
    res = ntd_index.extract_pdf(table_scans / "таблица со слоем.pdf", ntd_index.ExtractOptions(tables=False))
    assert res["tables"] == [] and not any(c["kind"] == "table" for c in res["chunks"])
    assert "Акрилонитрил" in "\n".join(c["text"] for c in res["chunks"])


@needs_ocr
def test_table_search_failure_keeps_recognized_text(table_scans, monkeypatch):
    """Сбой поиска таблиц на распознанной странице не выбрасывает распознанный текст страницы."""
    def broken(page):
        raise RuntimeError("сбой анализа страницы")
    monkeypatch.setattr(ntd_index, "extract_tables", lambda page: [])
    monkeypatch.setattr(ntd_index, "tables_from_layout", broken)
    res = ntd_index.extract_pdf(table_scans / "таблица без слоя.pdf", _ocr_opts())
    assert res["page_stats"][0]["ocr"] == "скан"
    assert "Акрилонитрил" in "\n".join(c["text"] for c in res["chunks"])
    assert not any("ошибка OCR страницы" in w for w in res["warnings"]), res["warnings"]
    assert any("таблицы не найдены" in w and "сбой анализа страницы" in w for w in res["warnings"]), res["warnings"]


def _w(x0, y0, x1, text, block=0, line=0):
    """Слово, как у page.get_text("words"): x0, y0, x1, y1, текст, блок, строка, номер слова."""
    return (x0, y0, x1, y0 + 10, text, block, line, 0)


def test_table_from_words_splits_columns_by_gaps():
    words = [_w(50, 100 + 20 * i, 60, f"{i}.", 0, i) for i in range(1, 5)]
    words += [_w(100, 100 + 20 * i, 180, name, 0, i) for i, name in enumerate(("Аммиак", "Хлор", "Сера", "Азот"), 1)]
    words += [_w(300, 100 + 20 * i, 320, q, 0, i) for i, q in enumerate(("5", "5", "200", "1"), 1)]
    t = ntd_index._table_from_words(words)
    assert t["rows"] == [["1.", "Аммиак", "5"], ["2.", "Хлор", "5"], ["3.", "Сера", "200"], ["4.", "Азот", "1"]]
    assert t["bbox"] == (50, 120, 320, 190)


def test_table_from_words_needs_two_columns():
    """Абзацы, которые анализ страницы принял за таблицу: после склейки столбцов — один столбец, это не таблица."""
    words = [_w(50, 100 + 20 * i, 400, f"Строка абзаца номер {i} без столбцов", 0, i) for i in range(1, 12)]
    words.append(_w(450, 120, 470, "1"))                 # одно слово справа — столбец «почти только в шапке»
    assert ntd_index._table_from_words(words) is None


def test_table_words_leave_lines_that_cross_the_table_frame():
    """Строка, которая выходит за рамку таблицы, — текст пункта, а не строка таблицы: ни одно её слово
    не уходит в таблицу (иначе часть строки пропала бы из текста)."""
    box = pymupdf.Rect(40, 90, 340, 200)
    inside = [_w(50, 100, 90, "Аммиак", 1, 0), _w(300, 100, 320, "5", 1, 0)]
    crossing = [_w(50, 190, 200, "Длинная", 2, 0), _w(210, 190, 500, "строка абзаца за рамкой", 2, 0)]
    outside = [_w(50, 300, 200, "Ниже таблицы", 3, 0)]
    assert ntd_index._table_words(inside + crossing + outside, box) == inside


def _pix_with_rules(colorspace, alpha):
    """Лист A4 при 200 dpi: рамка таблицы (линейка по горизонтали и по вертикали) и «буква» высотой 40 точек
    (кегль 14 при 200 dpi)."""
    pix = pymupdf.Pixmap(colorspace, pymupdf.IRect(0, 0, 1654, 2339), alpha)
    pix.clear_with(255)
    if alpha:
        pix.set_alpha(bytes([255]) * (1654 * 2339))
    dark = (0,) * colorspace.n + ((255,) if alpha else ())
    pix.set_rect(pymupdf.IRect(100, 1000, 1550, 1003), dark)     # линейка по горизонтали
    pix.set_rect(pymupdf.IRect(800, 1000, 803, 1400), dark)      # линейка по вертикали
    pix.set_rect(pymupdf.IRect(200, 400, 225, 440), dark)        # «буква»
    return pix


@pytest.mark.parametrize("colorspace,alpha", [(pymupdf.csGRAY, False), (pymupdf.csRGB, False),
                                               (pymupdf.csRGB, True)])
def test_rules_are_removed_before_ocr_but_letters_stay(colorspace, alpha):
    out = ntd_index._without_rules(_pix_with_rules(colorspace, alpha))
    assert (out.width, out.height) == (1654, 2339) and out.n == 3 and not out.alpha
    assert out.pixel(700, 1001) == (255, 255, 255)               # линейки нет
    assert out.pixel(801, 1200) == (255, 255, 255)
    assert out.pixel(212, 420) == (0, 0, 0)                      # буква на месте
    assert out.pixel(700, 900) == (255, 255, 255)


def test_rules_removal_survives_a_tiny_picture():
    pix = pymupdf.Pixmap(pymupdf.csGRAY, pymupdf.IRect(0, 0, 2, 36), False)
    pix.clear_with(0)
    out = ntd_index._without_rules(pix)
    assert (out.width, out.height) == (2, 36)


# ---------------------------------------------------------------------------
# 03.5. Нераспознанные страницы видны в «Не прочитаны»
# ---------------------------------------------------------------------------
@pytest.fixture(scope="module")
def mixed(tmp_path_factory):
    """Стр. 1 — текст, стр. 2 — скан текста, стр. 3 — скан пустого листа, стр. 4 — скан чертежа."""
    root = tmp_path_factory.mktemp("mixed")
    src = root / "исходник.pdf"
    m.story_pdf(m.blocks_html(LAYER_BLOCKS), header="ТЕСТ 9.99-997-2026 (тестовый скан)").save(src)
    lib = root / "library"
    lib.mkdir()
    m.build_partly_scanned_pdf(src, lib / "ТЕСТ сканы вперемешку.pdf")
    return {"root": root, "library": lib, "pdf": lib / "ТЕСТ сканы вперемешку.pdf"}


@needs_ocr
def test_pages_without_recognized_text_are_listed(mixed):
    """OCR не дал текста (пустой лист, чертёж) — страницы с причиной и советом; документ ищется по остальным."""
    res = ntd_index.extract_pdf(mixed["pdf"], _ocr_opts())
    assert res["unread_pages"] == ("стр. 3–4: " + ntd_index.PAGE_NO_TEXT + "; остальные страницы — в поиске")
    text = "\n".join(c["text"] for c in res["chunks"])
    assert "Мойку колёс самосвалов" in text and {c["kind"] for c in res["chunks"]} == {"text", "ocr"}


def test_scan_pages_without_ocr_are_listed_with_advice(mixed):
    res = ntd_index.extract_pdf(mixed["pdf"], ntd_index.ExtractOptions(ocr=False, no_ocr_why="OCR выключен — включите"))
    assert res["unread_pages"] == "стр. 2–4: OCR выключен — включите; остальные страницы — в поиске"
    assert ntd_index.ExtractOptions().no_ocr_why == ntd_index.NO_OCR_WHY
    assert "README" in ntd_index.NO_OCR_WHY and "Пересоздать индекс" in ntd_index.NO_OCR_WHY


@needs_ocr
def test_ocr_error_on_a_page_is_listed(mixed, monkeypatch):
    real = ntd_index.ocr_page

    def fail_on_scan_of_text(page, opts):
        if page.number == 1:
            raise RuntimeError("сбой Tesseract")
        return real(page, opts)
    monkeypatch.setattr(ntd_index, "ocr_page", fail_on_scan_of_text)
    res = ntd_index.extract_pdf(mixed["pdf"], _ocr_opts())
    assert res["unread_pages"].startswith("стр. 2: " + ntd_index.PAGE_OCR_ERROR + "; стр. 3–4: ")


@needs_ocr
def test_all_pages_unread_says_nothing_about_other_pages(scans):
    """Скан целиком без OCR: «остальных страниц» нет."""
    res = ntd_index.extract_pdf(scans["image_only"], ntd_index.ExtractOptions(ocr=False))
    assert res["unread_pages"] == "стр. 1: " + ntd_index.NO_OCR_WHY
    assert ntd_index.extract_pdf(scans["image_only"], _ocr_opts())["unread_pages"] == ""
    assert ntd_index.extract_pdf(scans["layer"], ntd_index.ExtractOptions(ocr=False))["unread_pages"] == ""


def test_unread_pages_in_index_documents_list_and_window(mixed, tmp_path):
    """Индекс: документ в поиске и в «Не прочитаны» (вид «pages»); прочитан заново — запись обновлена; файла
    больше нет — записи нет."""
    import shutil

    from conftest import run_tool, write_config
    from ntd_common import connect_db, load_settings
    from ntd_formats import UNREAD_PAGES, unread_files
    lib = tmp_path / "library"
    shutil.copytree(mixed["library"], lib)
    cfg = write_config(tmp_path / "config.ini", lib, tmp_path, ocr=False)
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    assert "не распознаны стр.: 2–4" in out
    st = load_settings(cfg)
    con = connect_db(st)
    try:
        (x,) = unread_files(con, st.library)
        assert (x["name"], x["kind"]) == ("ТЕСТ сканы вперемешку.pdf", UNREAD_PAGES)
        assert x["reason"].startswith("стр. 2–4: OCR выключен — включите его в config.ini ([ocr] enabled = yes)")
        assert con.execute("SELECT COUNT(*) FROM docs").fetchone()[0] == 1
    finally:
        con.close()
    if (TESSDATA / "rus.traineddata").exists():
        write_config(cfg, lib, tmp_path)
        rc, out = run_tool("ntd_index.py", "--config", cfg, "--force")
        assert rc == 0, out
        con = connect_db(st)
        try:
            (x,) = unread_files(con, st.library)
            assert x["reason"].startswith("стр. 3–4: текст не распознан")
        finally:
            con.close()
    (lib / "ТЕСТ сканы вперемешку.pdf").unlink()
    (lib / "другой.txt").write_text("Текст другого документа.", encoding="utf-8")
    rc, out = run_tool("ntd_index.py", "--config", cfg)
    assert rc == 0, out
    con = connect_db(st)
    try:
        assert unread_files(con, st.library) == []
    finally:
        con.close()


@needs_ocr
def test_short_or_numeric_scan_pages_are_not_listed(tmp_path):
    """Титульный лист и таблица из одних чисел распознаны — это не «текст не распознан»."""
    src = tmp_path / "исходник.pdf"
    m.story_pdf("<p style='font-size:20pt'><b>ПРИКАЗ №125 от 12.03.2020</b></p>"
                "<table><tr><td>0,51</td><td>12,5</td><td>1:100</td></tr>"
                "<tr><td>0,75</td><td>18,0</td><td>1:200</td></tr></table>", header="").save(src)
    m.build_scan_pdf(src, tmp_path / "скан.pdf", pages=1)
    res = ntd_index.extract_pdf(tmp_path / "скан.pdf", _ocr_opts())
    assert res["page_stats"][0]["ocr"] == "скан" and res["unread_pages"] == ""


def test_unread_pages_reasons_from_index_settings(mixed, tmp_path, monkeypatch, capsys):
    """Причина — по тому, почему нет OCR: ключ --no-ocr, нет файлов языков; файл стал битым — он один раз
    в «Не прочитаны» (как не открывшийся)."""
    import shutil

    from conftest import write_config
    from ntd_common import OcrPlan, connect_db, load_settings
    from ntd_formats import unread_files
    lib = tmp_path / "library"
    shutil.copytree(mixed["library"], lib)
    cfg = write_config(tmp_path / "config.ini", lib, tmp_path)
    st = load_settings(cfg)

    def reasons():
        con = connect_db(st)
        try:
            return [(x["kind"], x["reason"]) for x in unread_files(con, st.library)]
        finally:
            con.close()
    assert ntd_index.main(["--config", str(cfg), "--no-ocr"]) == 0
    assert reasons() == [("pages", "стр. 2–4: " + ntd_index.OCR_KEY_WHY + "; остальные страницы — в поиске")]
    monkeypatch.setattr(ntd_index, "ocr_plan", lambda st: OcrPlan(False, "", None, "нет файлов языков"))
    assert ntd_index.main(["--config", str(cfg), "--force"]) == 0
    assert reasons() == [("pages", "стр. 2–4: " + ntd_index.NO_LANGS_WHY + "; остальные страницы — в поиске")]
    assert "--download-tessdata fast" in ntd_index.NO_LANGS_WHY and "README, «Установка», шаг 4" in ntd_index.NO_LANGS_WHY
    (lib / "ТЕСТ сканы вперемешку.pdf").write_bytes(b"%PDF-1.4 broken")
    assert ntd_index.main(["--config", str(cfg)]) == 2
    assert [k for k, _r in reasons()] == ["error"]
    capsys.readouterr()
