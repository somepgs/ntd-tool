# -*- coding: utf-8 -*-
"""Сканы и распознавание (спецификация 03): когда страницу распознавать заново, а когда брать её текст."""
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
    finally:
        con.close()
    assert (tmp_path / "tables").is_dir() and len(list((tmp_path / "tables").glob("*.xlsx"))) == 2   # копии в Excel
