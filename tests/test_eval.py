# -*- coding: utf-8 -*-
"""Проверка качества поиска по эталону — спецификация 00."""
import csv
import dataclasses

import openpyxl
import pytest
from conftest import MAIN_PDF, run_tool
from etalon_synthetic import ROWS, write_etalon

import ntd_eval
from ntd_common import NtdError
from ntd_eval import (HEADERS, HISTORY_NAME, answer_matches, create_template, evaluate, first_correct,
                      read_etalon, summary_lines)

# Известный результат тестового эталона: № вопроса → место первого правильного (None — не найден).
EXPECTED_RANKS = {"1": 1, "2": 1, "3": 1, "4": 2, "5": 2, "6": None, "7": 1, "8": None, "9": None, "10": 7}


@pytest.fixture
def est(st, tmp_path):
    """Настройки с отдельной папкой результатов: история прогонов у каждого теста своя."""
    return dataclasses.replace(st, results_dir=tmp_path / "results", etalon=tmp_path / "эталон_поиска.xlsx")


# ---- 1. Шаблон -------------------------------------------------------------------------------------
def test_template_has_columns_examples_and_text_clause_cells(tmp_path):
    p = tmp_path / "эталон_поиска.xlsx"
    assert create_template(p) is True
    wb = openpyxl.load_workbook(p)
    ws = wb["Эталон"]
    assert [c.value for c in ws[1]] == HEADERS
    examples = [r for r in ws.iter_rows(min_row=2, values_only=True) if r[0]]
    assert len(examples) == 2 and all(r[0] == "пример" for r in examples)
    assert ws["F10"].number_format == "@"          # «Пункт» — текст: 4.10 не станет 4,1
    assert "Как заполнять" in wb.sheetnames
    # шаблон сам по себе — ни одного вопроса (примеры не считаются)
    assert read_etalon(p).questions == []


def test_template_never_overwrites_filled_file(tmp_path):
    p = write_etalon(tmp_path / "эталон_поиска.xlsx")
    before = p.read_bytes()
    assert create_template(p) is False
    assert p.read_bytes() == before


# ---- Чтение эталона ----------------------------------------------------------------------------------
def test_read_etalon_skips_examples_and_explains_bad_rows(tmp_path):
    et = read_etalon(write_etalon(tmp_path / "e.xlsx"))
    assert [q.no for q in et.questions] == [str(i) for i in range(1, 11)]
    assert et.questions[1].mode == "слова"                      # пустой режим — «слова»
    assert et.questions[3].mode == "шаблон"
    reasons = {label: why for _, label, why in et.skipped}
    assert set(reasons) == {"11", "12", "13"}
    assert "нет вопроса" in reasons["11"] and "Файл 1" in reasons["12"] and "позже" in reasons["13"]


def test_open_in_excel_is_reported_not_fatal(tmp_path):
    p = write_etalon(tmp_path / "e.xlsx")
    (tmp_path / "~$e.xlsx").write_bytes(b"lock")
    assert read_etalon(p).open_in_excel is True


def test_locked_etalon_gives_clear_message(tmp_path, monkeypatch):
    p = write_etalon(tmp_path / "e.xlsx")

    def locked(*a, **k):
        raise PermissionError(13, "Permission denied")
    monkeypatch.setattr(openpyxl, "load_workbook", locked)
    with pytest.raises(NtdError, match="закройте его в Excel"):
        read_etalon(p)


def test_not_an_excel_file(tmp_path):
    p = tmp_path / "e.xlsx"
    p.write_text("это не Excel", encoding="utf-8")
    with pytest.raises(NtdError, match="не читается как файл Excel"):
        read_etalon(p)


# ---- 2. Совпадение -----------------------------------------------------------------------------------
def hit(clause="", page=0, page_end=0, relpath=MAIN_PDF):
    return {"relpath": relpath, "name": relpath.split("/")[-1], "clause": clause, "page": page,
            "page_end": page_end or page}


@pytest.mark.parametrize("h, f, c, ok", [
    (hit("4.2.3"), "ТЕСТ 9.99", "4.2.3", True),
    (hit("4.2.3"), "тест 9.99", "4.2", True),                       # вложенный пункт, регистр
    (hit("4.2.3 / Таблица 1"), "9.99", "4.2.3", True),              # таблица внутри пункта
    (hit("4.20"), "9.99", "4.2", False),                            # 4.20 — не подпункт 4.2
    (hit("4.2"), "9.99", "4.2.3", False),                           # общий пункт не засчитывает частный
    (hit("4.2.3"), "9.99", "п. 4.2.3.", True),                      # «п.» и точка в конце
    (hit("А.1"), "9.99", "A.1", True),                              # латинская A
    (hit("Статья 5"), "9.99", "статья 5", True),
    (hit("Статья 50"), "9.99", "Статья 5", False),
    (hit("4.1", page=3), "9.99", "стр. 3", True),
    (hit("4.1", page=3, page_end=5), "9.99", "стр.5", True),         # фрагмент на нескольких страницах
    (hit("4.1", page=3), "9.99", "стр. 4", False),
    (hit("4.1"), "9.99", "", True),                                 # пустой пункт — любое место в файле
    (hit("4.1"), "docx-версия", "4.1", False),                      # другой файл
    (hit("4.1", relpath="Пожарная безопасность/Ёлка.pdf"), "пожарная безопасность/елка", "4.1", True),
])
def test_answer_matches(h, f, c, ok):
    assert answer_matches(h, f, c) is ok


def test_first_correct_counts_any_of_the_answers():
    hits = [hit("1.1"), hit("4.2.3"), hit("5.2")]
    assert first_correct(hits, [("нет такого", "1.1"), ("9.99", "5.2")]) == 3
    assert first_correct(hits, [("9.99", "4.2"), ("9.99", "5.2")]) == 2
    assert first_correct(hits, [("9.99", "6.1")]) is None


# ---- 3–6, 8. Прогон тестового эталона ---------------------------------------------------------------
def test_synthetic_etalon_gives_known_metrics(est, db, tmp_path):
    res = evaluate(est, write_etalon(tmp_path / "e.xlsx"), con=db)
    ranks = {r["q"].no: r["rank"] for r in res["results"]}
    assert ranks == EXPECTED_RANKS
    m = res["metrics"]
    assert m["Всего"]["n"] == 10 and m["Всего"]["found"] == 7
    assert m["Всего"]["recall"] == pytest.approx(0.7)
    assert m["Всего"]["mrr"] == pytest.approx((1 + 1 + 1 + 1 / 2 + 1 / 2 + 1 + 1 / 7) / 10)
    assert m["Пожарная безопасность"]["n"] == 2 and m["Пожарная безопасность"]["recall"] == pytest.approx(0.5)
    assert m["нефть"]["recall"] == 0
    notes = {r["q"].no: r["note"] for r in res["results"]}
    assert "раздела нет в индексе: нефть" in notes["9"]
    # раздел действительно сужает поиск: docx лежит вне «Пожарной безопасности»
    q8 = next(r for r in res["results"] if r["q"].no == "8")
    assert q8["hits"] and all(h["relpath"].startswith("Пожарная безопасность") for h in q8["hits"])


def test_top_limits_the_window(est, db, tmp_path):
    res = evaluate(est, write_etalon(tmp_path / "e.xlsx"), top=1, con=db, write=False)
    # места 2 и 7 (вопросы 4, 5, 10) в первую 1 не попадают
    assert {r["q"].no for r in res["results"] if r["rank"]} == {"1", "2", "3", "7"}


def test_forced_mode_applies_to_all_questions(est, db, tmp_path):
    res = evaluate(est, write_etalon(tmp_path / "e.xlsx"), mode="шаблон", con=db, write=False)
    assert all(r["mode"] == "шаблон" for r in res["results"])
    with pytest.raises(NtdError, match="Неизвестный режим"):
        evaluate(est, tmp_path / "e.xlsx", mode="смысл", con=db)


def test_report_and_history_and_comparison_with_previous_run(est, db, tmp_path):
    p = write_etalon(tmp_path / "e.xlsx")
    first = evaluate(est, p, con=db)
    assert first["prev"] is None and first["report"].exists()
    wb = openpyxl.load_workbook(first["report"])
    assert wb.sheetnames == ["Итог", "По вопросам"]
    per_q = list(wb["По вопросам"].iter_rows(min_row=2, values_only=True))
    assert len(per_q) == 10
    row6 = next(r for r in per_q if r[0] == "6")
    assert row6[5] == "не найдено"
    itog = "\n".join(str(c) for r in wb["Итог"].iter_rows(values_only=True) for c in r if c)
    assert "авто, проверить" in itog and "пропущены: 3" in itog

    # Исправили ответ на вопрос 6 и испортили вопрос 1 — второй прогон показывает разницу.
    rows = [list(r) for r in ROWS]
    rows[6][4:6] = ["docx-версия", "4.2.3"]          # «сварочный» — в таблице 1 к п. 4.2.3
    rows[1][5] = "9.9"
    write_etalon(p, rows)
    second = evaluate(est, p, con=db)
    assert second["prev"] is not None
    assert [r["q"].no for r in second["became"]] == ["6"]
    assert [r["q"].no for r in second["lost"]] == ["1"]
    text = "\n".join(summary_lines(second))
    assert "Сравнение с прогоном" in text and "Стали находиться: 1. Перестали находиться: 1." in text and "№1" in text
    with open(est.results_dir / HISTORY_NAME, encoding="utf-8-sig", newline="") as f:
        runs = {r["Прогон"] for r in csv.DictReader(f, delimiter=";")}
    assert len(runs) == 2


def test_locked_history_is_a_warning_not_a_failure(est, db, tmp_path, monkeypatch):
    real_open = open

    def guarded(path, *a, **k):
        if str(path).endswith(HISTORY_NAME) and a and a[0] == "a":
            raise PermissionError(13, "Permission denied")
        return real_open(path, *a, **k)
    monkeypatch.setattr(ntd_eval, "open", guarded, raising=False)
    res = evaluate(est, write_etalon(tmp_path / "e.xlsx"), con=db)
    assert res["report"].exists()
    assert any("История прогонов не дописана" in w for w in res["warnings"])


def test_empty_etalon_says_what_to_do(est, db, tmp_path):
    p = tmp_path / "e.xlsx"
    create_template(p)
    with pytest.raises(NtdError, match="нет ни одного заполненного вопроса"):
        evaluate(est, p, con=db)


# ---- 7. Команда ---------------------------------------------------------------------------------------
def test_command_line_creates_template_then_runs(ws, tmp_path):
    cfg = tmp_path / "config.ini"
    etalon = tmp_path / "мой эталон.xlsx"
    cfg.write_text(ws["cfg"].read_text(encoding="utf-8") +
                   f"\n[eval]\netalon = {etalon}\n", encoding="utf-8")
    cfg.write_text(cfg.read_text(encoding="utf-8").replace(f"results = {ws['work'] / 'results'}",
                                                         f"results = {tmp_path / 'results'}"), encoding="utf-8")
    rc, out = run_tool("ntd_eval.py", "--config", cfg)
    assert rc == 0 and "создан шаблон" in out and etalon.exists()
    rc, out = run_tool("ntd_eval.py", "--config", cfg)
    assert rc == 1 and "нет ни одного заполненного вопроса" in out
    write_etalon(etalon)
    rc, out = run_tool("ntd_eval.py", "--config", cfg, "--no-open")
    assert rc == 0, out
    assert "10 вопросов" in out and "recall@10" in out and "Отчёт:" in out
    rc, out = run_tool("ntd_eval.py", "--config", cfg, "--template")
    assert rc == 0 and "уже есть, не трогаю" in out
