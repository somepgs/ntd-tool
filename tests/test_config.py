# -*- coding: utf-8 -*-
"""Настройки: config.ini создаётся из шаблона и не затирается обновлением программы."""
import shutil

import pytest
from conftest import ROOT

import ntd_common
import ntd_web
from ntd_common import NtdError, load_settings


def test_first_run_creates_config_from_example(tmp_path, monkeypatch):
    shutil.copy(ROOT / "config.example.ini", tmp_path / "config.example.ini")
    monkeypatch.setattr(ntd_common, "TOOL_DIR", tmp_path)
    st = load_settings()
    cfg = tmp_path / "config.ini"
    assert cfg.exists()
    assert cfg.read_bytes() == (tmp_path / "config.example.ini").read_bytes()
    assert st.config_path == cfg
    assert st.web_port == 8765


def test_existing_config_is_not_overwritten(tmp_path, monkeypatch):
    (tmp_path / "config.example.ini").write_text("[paths]\nlibrary = Пример\n", encoding="utf-8")
    mine = "[paths]\nlibrary = Мои нормативы\n"
    (tmp_path / "config.ini").write_text(mine, encoding="utf-8")
    monkeypatch.setattr(ntd_common, "TOOL_DIR", tmp_path)
    st = load_settings()
    assert (tmp_path / "config.ini").read_text(encoding="utf-8") == mine
    assert st.library == [tmp_path / "Мои нормативы"]


def test_explicit_config_file_is_never_created(tmp_path):
    st = load_settings(tmp_path / "нет такого.ini")
    assert not (tmp_path / "нет такого.ini").exists()
    assert st.library == []


def test_example_config_is_valid():
    st = load_settings(ROOT / "config.example.ini")
    assert len(st.library) == 1
    assert st.extensions == (".pdf", ".docx", ".doc", ".txt", ".xlsx", ".xlsm", ".xls", ".djvu", ".djv")
    assert st.djvulibre == "" and st.word_timeout == 120     # пусто — программа ищет DjVuLibre сама
    # без строки extensions — то же самое (load_settings, спецификация 12)
    assert load_settings(ROOT / "нет такого файла.ini").extensions == st.extensions
    assert st.ocr_enabled and st.ocr_languages == "rus+kaz+eng"
    assert st.web_port == 8765 and st.web_app_window


def test_save_library_changes_only_the_library_line(tmp_path):
    cfg = tmp_path / "config.ini"
    shutil.copy(ROOT / "config.example.ini", cfg)
    before = cfg.read_text(encoding="utf-8").splitlines()
    folder = tmp_path / "НТД"
    folder.mkdir()
    ntd_web.save_library(load_settings(cfg), str(folder))
    after = cfg.read_text(encoding="utf-8").splitlines()
    changed = [(a, b) for a, b in zip(before, after) if a != b]
    assert len(before) == len(after)
    assert changed == [(next(x for x in before if x.startswith("library =")), f"library = {folder}")]


def test_save_library_without_config_keeps_comments_from_example(tmp_path):
    shutil.copy(ROOT / "config.example.ini", tmp_path / "config.example.ini")
    folder = tmp_path / "НТД"
    folder.mkdir()
    st = load_settings(tmp_path / "config.ini")        # файла ещё нет
    ntd_web.save_library(st, str(folder))
    text = (tmp_path / "config.ini").read_text(encoding="utf-8")
    assert f"library = {folder}" in text
    assert "[ocr]" in text and "; Папка с нормативами" in text


def test_save_library_rejects_missing_folder(tmp_path):
    shutil.copy(ROOT / "config.example.ini", tmp_path / "config.ini")
    with pytest.raises(NtdError):
        ntd_web.save_library(load_settings(tmp_path / "config.ini"), str(tmp_path / "нет такой папки"))
