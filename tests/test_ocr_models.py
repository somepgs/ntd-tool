# -*- coding: utf-8 -*-
"""
Выбор OCR (спецификация 03, часть 03.4; ADR 0016): модели Tesseract fast или best — настройка [ocr] models;
модели best лежат вне программы (C:\\ai\\models\\tessdata_best) и скачиваются с проверкой отпечатка; без них —
запасной вариант fast с предупреждением. Инструмент сравнения OCR tools/compare_ocr.py строит отчёт.
"""
from __future__ import annotations

import hashlib
import re
import sys
from pathlib import Path

import pymupdf
import pytest
from conftest import ROOT, run_tool, write_config

import ntd_check
import ntd_common
from ntd_common import NtdError, load_settings, ocr_plan

TESSDATA = ROOT / "tessdata"
needs_ocr = pytest.mark.skipif(not (TESSDATA / "rus.traineddata").exists(), reason="нет файлов языков OCR")


def _config(tmp_path, *ocr_lines) -> Path:
    cfg = write_config(tmp_path / "config.ini", tmp_path / "lib", tmp_path / "work")
    text = cfg.read_text(encoding="utf-8").replace("[ocr]\n", "[ocr]\n" + "".join(x + "\n" for x in ocr_lines))
    cfg.write_text(text, encoding="utf-8")
    return cfg


def _fake_models(folder: Path, *langs) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    for lang in langs:
        (folder / f"{lang}.traineddata").write_bytes(b"\0" * 16)
    return folder


def test_best_models_are_the_default():
    """Решение владельца 17.12.2026 по сравнению OCR (ADR 0016): по умолчанию — модели best, fast — запасной."""
    assert ntd_common.OCR_MODELS_DEFAULT == "best"


def test_models_setting(tmp_path):
    st = load_settings(_config(tmp_path, "models = best", f"tessdata_best = {tmp_path / 'best'}"))
    assert st.ocr_models == "best" and st.tessdata_best_cfg == str(tmp_path / "best")
    assert load_settings(_config(tmp_path, "models = Best")).ocr_models == "best"
    assert load_settings(_config(tmp_path, "models = непонятно")).ocr_models == ntd_common.OCR_MODELS_DEFAULT
    assert load_settings(_config(tmp_path)).ocr_models == ntd_common.OCR_MODELS_DEFAULT       # строки нет
    ex = load_settings(ROOT / "config.example.ini")
    assert ex.ocr_models == ntd_common.OCR_MODELS_DEFAULT and ex.tessdata_best_cfg == ""


def test_best_models_are_used_when_all_languages_are_there(tmp_path):
    best = _fake_models(tmp_path / "модели best", "rus", "kaz", "eng")
    plan = ocr_plan(load_settings(_config(tmp_path, "models = best", f"tessdata_best = {best}")))
    assert plan.on and plan.models == "best" and not plan.warn
    assert plan.tessdata == str(best) and plan.langs == "rus+kaz+eng"
    assert "модели best" in plan.note


def test_without_best_models_fast_is_the_fallback_with_a_warning(tmp_path):
    plan = ocr_plan(load_settings(_config(tmp_path, "models = best", f"tessdata_best = {tmp_path / 'нет'}")))
    assert plan.on and plan.models == "fast" and plan.warn
    assert Path(plan.tessdata) == TESSDATA
    assert "модели best не найдены" in plan.note and "--download-tessdata best" in plan.note


def test_best_models_without_one_language_are_not_mixed_with_fast(tmp_path):
    best = _fake_models(tmp_path / "best", "rus")
    plan = ocr_plan(load_settings(_config(tmp_path, "models = best", f"tessdata_best = {best}")))
    assert plan.models == "fast" and plan.warn and "нет файлов для kaz, eng" in plan.note


def test_fast_models_by_setting(tmp_path):
    _fake_models(tmp_path / "best", "rus", "kaz", "eng")
    plan = ocr_plan(load_settings(_config(tmp_path, "models = fast", f"tessdata_best = {tmp_path / 'best'}")))
    assert plan.models == "fast" and not plan.warn and Path(plan.tessdata) == TESSDATA


def test_best_models_default_folder_is_outside_the_program(tmp_path, monkeypatch):
    """Новая версия в новой папке находит модели сама: по умолчанию они в C:\\ai\\models\\tessdata_best."""
    monkeypatch.setattr(ntd_common, "MODELS_DIR", tmp_path / "models")
    _fake_models(tmp_path / "models" / "tessdata_best", "rus", "kaz", "eng")
    st = load_settings(_config(tmp_path, "models = best"))
    assert ntd_common.tessdata_best_dir(st) == tmp_path / "models" / "tessdata_best"
    assert ocr_plan(st).models == "best"


def test_download_keeps_only_a_file_with_the_right_fingerprint(tmp_path):
    src = tmp_path / "src.bin"
    src.write_bytes(b"model data")
    good = hashlib.sha256(b"model data").hexdigest()
    dst = tmp_path / "rus.traineddata"
    ntd_check._fetch(src.as_uri(), dst, good)
    assert dst.read_bytes() == b"model data"
    dst2 = tmp_path / "kaz.traineddata"
    with pytest.raises(NtdError, match="отпечаток"):
        ntd_check._fetch(src.as_uri(), dst2, "0" * 64)
    assert not dst2.exists() and not list(tmp_path.glob("*.part"))


def test_download_best_goes_to_the_models_folder(tmp_path, monkeypatch, capsys):
    server = tmp_path / "server"
    server.mkdir()
    sums = {}
    for lang in ("rus", "kaz", "eng"):
        data = f"best {lang}".encode()
        (server / f"{lang}.traineddata").write_bytes(data)
        sums[lang] = hashlib.sha256(data).hexdigest()
    (server / "LICENSE").write_text("Apache License", encoding="utf-8")
    sums["LICENSE"] = hashlib.sha256(b"Apache License").hexdigest()
    monkeypatch.setattr(ntd_check, "TESSDATA_URL", server.as_uri() + "/{name}")
    monkeypatch.setattr(ntd_check, "TESSDATA_SHA256", {"best": sums, "fast": {}})
    best = tmp_path / "models" / "tessdata_best"
    st = load_settings(_config(tmp_path, "models = best", f"tessdata_best = {best}"))
    ntd_check.download_tessdata(st, "best")
    assert sorted(p.name for p in best.iterdir()) == ["LICENSE", "eng.traineddata", "kaz.traineddata",
                                                       "rus.traineddata"]
    assert (ROOT / "tessdata" / "rus.traineddata").read_bytes() != b"best rus"     # модели fast не тронуты
    sums["kaz"] = "0" * 64                                                         # подменённый файл на сайте
    (best / "kaz.traineddata").unlink()
    ntd_check.download_tessdata(st, "best")
    assert not (best / "kaz.traineddata").exists()
    assert "отпечаток скачанного файла не совпал" in capsys.readouterr().out


def _server(tmp_path, monkeypatch, *langs) -> None:
    server = tmp_path / "server"
    server.mkdir(exist_ok=True)
    sums = {}
    for lang in langs:
        (server / f"{lang}.traineddata").write_bytes(f"best {lang}".encode())
        sums[lang] = hashlib.sha256(f"best {lang}".encode()).hexdigest()
    monkeypatch.setattr(ntd_check, "TESSDATA_URL", server.as_uri() + "/{name}")
    monkeypatch.setattr(ntd_check, "TESSDATA_SHA256", {"best": sums, "fast": {}})


def test_download_refuses_a_language_without_a_pinned_fingerprint(tmp_path, monkeypatch, capsys):
    """Отпечаток сверяется у каждого файла: язык без проверенного отпечатка (и «язык»-путь) не скачивается."""
    _server(tmp_path, monkeypatch, "rus")
    (tmp_path / "server" / "deu.traineddata").write_bytes(b"other")
    best = tmp_path / "models" / "tessdata_best"
    st = load_settings(_config(tmp_path, "models = best", f"tessdata_best = {best}"))
    st.ocr_languages = "rus+deu+../../x"
    ntd_check.download_tessdata(st, "best")
    assert sorted(p.name for p in best.iterdir()) == ["rus.traineddata"]
    out = capsys.readouterr().out
    assert "язык «deu»: программа скачивает только файлы с проверенным отпечатком — rus" in out
    assert "язык «../../x»" in out and not (tmp_path / "x.traineddata").exists()


def test_download_best_tells_how_to_switch_them_on(tmp_path, monkeypatch, capsys):
    _server(tmp_path, monkeypatch, "rus", "kaz", "eng")
    st = load_settings(_config(tmp_path, "models = fast", f"tessdata_best = {tmp_path / 'best'}"))
    ntd_check.download_tessdata(st, "best")
    assert "поставьте: models = best" in capsys.readouterr().out
    st.ocr_models = "best"
    ntd_check.download_tessdata(st, "best")
    assert "поставьте: models = best" not in capsys.readouterr().out


def test_changed_best_model_files_are_reported(tmp_path, monkeypatch):
    _server(tmp_path, monkeypatch, "rus", "kaz")
    best = tmp_path / "best"
    best.mkdir()
    (best / "rus.traineddata").write_bytes(b"best rus")
    (best / "kaz.traineddata").write_bytes(b"<html>proxy error</html>")       # вместо модели — страница ошибки
    assert ntd_check.changed_models(best, "best") == ["kaz.traineddata"]


def test_complete_best_folder_wins_over_a_partial_one(tmp_path, monkeypatch):
    monkeypatch.setattr(ntd_common, "TOOL_DIR", tmp_path / "программа")
    full = _fake_models(tmp_path / "программа" / "tessdata_best", "rus", "kaz", "eng")
    partial = _fake_models(tmp_path / "best", "rus")
    st = load_settings(_config(tmp_path, "models = best", f"tessdata_best = {partial}"))
    assert ntd_common.find_tessdata_best(st) == (full, ["eng", "kaz", "rus"])
    st.ocr_languages = "rus"
    assert ntd_common.find_tessdata_best(st) == (partial, ["rus"])


def test_pinned_fingerprints_match_the_fast_models_in_the_program():
    for lang, sha in ntd_check.TESSDATA_SHA256["fast"].items():
        f = TESSDATA / f"{lang}.traineddata"
        if f.exists():
            assert hashlib.sha256(f.read_bytes()).hexdigest() == sha, lang
    assert "/4.1.0/" in ntd_check.TESSDATA_URL                     # выпуск, а не меняющаяся ветка main


@needs_ocr
def test_installation_check_warns_when_best_models_are_missing(tmp_path):
    rc, out = run_tool("ntd_check.py", "--config", _config(tmp_path, "models = best",
                                                            f"tessdata_best = {tmp_path / 'нет'}"))
    ocr = out.split("6. OCR")[1].split("7. ")[0]
    assert "[ !! ] модели best: не найдены" in ocr
    assert re.search(r"\[ !! \] OCR: модели fast.*модели best не найдены", ocr)
    assert "[ OK ] пробное распознавание" in ocr


# ---------------------------------------------------------------------------
# Инструмент сравнения OCR
# ---------------------------------------------------------------------------
LINES = ["Склады нефтепродуктов размещаются", "на расстоянии от зданий", "Таблица 5 расстояния"]


def _small_text_pdf(path: Path) -> None:
    doc = pymupdf.open()
    page = doc.new_page(width=320, height=160)
    page.insert_htmlbox(pymupdf.Rect(10, 10, 310, 150),
                        "<p style='font-size:14pt; line-height:1.4'>" + "<br>".join(LINES) + "</p>")
    doc.save(path)


@needs_ocr
def test_compare_ocr_tool_builds_a_report(tmp_path):
    text_pdf = tmp_path / "текст.pdf"
    _small_text_pdf(text_pdf)
    scan_pdf = tmp_path / "скан.pdf"
    with pymupdf.open(text_pdf) as d:
        out = pymupdf.open()
        p = out.new_page(width=d[0].rect.width, height=d[0].rect.height)
        p.insert_image(p.rect, stream=d[0].get_pixmap(dpi=200, colorspace=pymupdf.csGRAY).tobytes("png"))
        out.save(scan_pdf)
    truth = tmp_path / "правильный.txt"
    truth.write_text("\n".join(LINES), encoding="utf-8")
    (tmp_path / "набор.toml").write_text(f'''
[[sample]]
name = "Скан"
file = "скан.pdf"
truth = "правильный.txt"

[[sample]]
name = "Синтетический"
file = "текст.pdf"
synthetic = true

[[region]]
name = "Первая строка"
file = "скан.pdf"
page = 1
rect = [0, 0, 320, 40]
truth = "{LINES[0]}"
checked = "выверено вручную"
''', encoding="utf-8")
    rc, out = run_tool("tools/compare_ocr.py", tmp_path / "набор.toml", "--variants", "fast:rus+eng:300",
                       "fast:rus+eng:300:рамки", "best:rus+eng:300", "--tessdata-best", tmp_path / "нет",
                       "--out", tmp_path / "отчёт", "--config", _config(tmp_path))
    assert rc == 0, out
    assert "best:rus+eng:300 не измеряется: нет моделей best" in out
    report = Path(re.search(r"^Отчёт: (.+)$", out, re.M).group(1).strip())
    html = report.read_text(encoding="utf-8")
    assert report.name.startswith("сравнение_OCR_") and "Content-Security-Policy" in html
    for part in ("Сканы (правильный текст", "Синтетические сканы", "Трудные участки", "Первая строка",
                 "выверено вручную", "fast:rus+eng:300:рамки", "Не измерены"):
        assert part in html, part
    try:                                    # Pillow — только из tools/requirements-compare-ocr.txt
        import PIL  # noqa: F401
        assert "<h3>Синтетический <small>(synthetic" in html
    except ImportError:
        assert "Синтетический скан «Синтетический» не измеряется: нет библиотеки Pillow" in out
        assert "Синтетический — нет библиотеки Pillow" in html
    assert "data:image/png;base64," in html                               # картинка участка
    assert "Склады" in html and "нефтепродуктов" in html


def test_compare_ocr_metrics():
    import importlib.util
    spec = importlib.util.spec_from_file_location("compare_ocr", ROOT / "tools" / "compare_ocr.py")
    co = importlib.util.module_from_spec(spec)
    sys.modules["compare_ocr"] = co                     # нужно dataclass при отложенных аннотациях
    spec.loader.exec_module(co)
    truth = "Склад нефтепродуктов 5"
    s = co.score_text("Склaд нефтепродуктов 5", set(co.words(truth)), truth)     # латинская «a» — как у поиска
    assert (s.ok_words, s.all_words, s.found, s.truth_words) == (3, 3, 3, 3) and s.cer_sum == 0
    s = co.score_text("Салад нефтепродуктов", set(co.words(truth)), truth)
    assert (s.ok_words, s.all_words, s.found, s.truth_words) == (1, 2, 1, 3) and s.cer_sum > 0
    assert co.parse_pages("1-3,5", 4) == [1, 2, 3]
    v = co.parse_variant("best:rus:400:рамки", TESSDATA, None)
    assert (v.models, v.langs, v.dpi, v.strip_rules, v.skip) == ("best", "rus", 400, False, "нет моделей best")
    v = co.parse_variant("fast:rus+kaz+eng:300", TESSDATA, None)
    assert v.strip_rules and v.tessdata == str(TESSDATA)
