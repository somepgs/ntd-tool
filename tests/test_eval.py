# -*- coding: utf-8 -*-
"""Проверка качества поиска по эталону — спецификация 00."""
import csv
import dataclasses

import openpyxl
import pytest
from conftest import MAIN_PDF, run_tool
from etalon_synthetic import LIST_QUESTION, LIST_ROWS, ROWS, write_etalon

import ntd_eval
from ntd_common import NtdError
from ntd_eval import (HEADERS, HISTORY_COLS, HISTORY_NAME, LIST_HEADERS, LIST_SHEET, Place, answer_matches,
                      create_template, evaluate, first_correct, place_matches, read_etalon, summary_lines)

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
    wl = wb[LIST_SHEET]                            # вопросы-перечни (спецификация 11, часть 11.7)
    assert [c.value for c in wl[1]] == LIST_HEADERS
    assert [r[0] for r in wl.iter_rows(min_row=2, values_only=True) if r[0]] == ["пример"]
    assert wl["E10"].number_format == "@"
    assert any("прямое" in str(dv.formula1) for dv in wl.data_validations.dataValidation)
    assert any("Перечни" in str(c.value) for c in wb["Как заполнять"]["A"])
    # шаблон сам по себе — ни одного вопроса (примеры не считаются)
    et = read_etalon(p)
    assert et.questions == [] and et.lists == []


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


# ---- Вопросы-перечни (спецификация 11, часть 11.7) -----------------------------------------------------
def lst(text="", **kw):
    return {**hit(**kw), "text": text}


@pytest.mark.parametrize("h, place, ok", [
    (lst("1.1 Настоящий документ", clause="1.1", page=1), Place(2, "9.99", "1.1", "", "прямое"), True),
    (lst("1.1 Настоящий документ", clause="1.1", page=1), Place(2, "9.99", "стр. 1", "тестовый документ",
                                                              "прямое"), False),
    (lst("ТЕСТОВЫЙ  ДОКУМЕНТ\nСклады", page=1), Place(2, "9.99", "стр. 1", "Тестовый документ", "прямое"), True),
    (lst("…и далее Ёлка стоит", relpath="a.docx"), Place(2, "a.docx", "", "елка  стоит", "прямое"), True),
    (lst("другой текст", relpath="a.docx"), Place(2, "a.docx", "", "елка стоит", "прямое"), False),
    (lst("4.2.3 Расстояния", clause="4.2.3"), Place(2, "9.99", "4.2", "", "связано"), True),     # вложенный пункт
    (lst("4.2.3 Расстояния", clause="4.2.3"), Place(2, "другой", "4.2.3", "", "прямое"), False),
])
def test_place_matches(h, place, ok):
    assert place_matches(h, place) is ok


def test_read_lists_groups_rows_by_number_and_explains_bad_rows(tmp_path):
    et = read_etalon(write_etalon(tmp_path / "e.xlsx", lists=LIST_ROWS))
    assert len(et.questions) == 10                                 # лист «Эталон» читается как раньше
    assert len(et.lists) == 1
    lq = et.lists[0]
    assert lq.no == "П1" and lq.text == LIST_QUESTION and lq.section == ""
    assert [p.clause for p in lq.places] == ["стр. 1", "1.1", "", "А.1", "6.1", "7.1"]
    assert lq.places[1].kind == "прямое"                            # пустой вид — «прямое»
    assert lq.places[2].start == "1.1 настоящий документ"
    reasons = [why for _, label, why in et.skipped if label.startswith("Перечни")]
    assert len(reasons) == 2
    assert any("не указан файл" in w for w in reasons) and any("«прямой»" in w for w in reasons)


def test_synthetic_list_gives_known_recall_precision_and_documents(est, db, tmp_path):
    p = write_etalon(tmp_path / "e.xlsx", lists=LIST_ROWS)
    res = evaluate(est, p, con=db, write=False, all_words=True)
    assert res["metrics"]["Всего"]["recall"] == pytest.approx(0.7)       # обычные вопросы — как раньше
    (r,) = res["lists"]
    m = r["m"]
    # строгий поиск «склад нефтепродуктов» находит 4 фрагмента: заголовок и п. 1.1 в PDF и в DOCX
    assert m["n"] == 6 and m["found"] == 3 and m["recall"] == pytest.approx(0.5)
    assert m["by_kind"] == {"прямое": (3, 3), "связано": (0, 3)}
    assert m["docs"] == (2, 3)                                           # «переносы» не нашёлся
    # заголовок DOCX — сверх списка, «проверить»; скан даёт ещё два, если на компьютере есть OCR (Tesseract)
    scan = sum(1 for h in r["hits"] if "скан" in h["relpath"])
    assert scan in (0, 2)
    assert m["hits"] == 4 + scan and m["correct"] == 3 and m["precision"] == pytest.approx(3 / (4 + scan))
    assert [h["relpath"] for h in r["extras"] if "скан" not in h["relpath"]] == ["ТЕСТ docx-версия.docx"]
    text = "\n".join(summary_lines(res))
    assert "Перечень №П1" in text and "полнота 0,500 (3 из 6" in text and "прямое 3 из 3" in text
    assert "документы 2 из 3" in text and f"точность {3 / (4 + scan):.3f}".replace(".", ",") in text
    # «склад нефтепродуктов» — фраза словаря: все три места «прямое» стоят рядом, уровень 1 (спецификация 11, 11.5)
    assert m["top"] == (3, 3) and "прямое на уровнях 1–2: 3 из 3" in text
    # мягкое совпадение (спецификация 11, 11.4) находит и пункты только со «складом» — связанные места
    (soft,) = evaluate(est, p, con=db, write=False)["lists"]
    assert soft["m"]["found"] == 6 and soft["m"]["docs"] == (3, 3)
    assert soft["m"]["correct"] >= 6 and soft["m"]["hits"] > m["hits"]


def test_list_report_history_and_comparison(est, db, tmp_path):
    p = write_etalon(tmp_path / "e.xlsx", lists=LIST_ROWS)
    first = evaluate(est, p, con=db, all_words=True)          # строгий поиск — известные цифры
    wb = openpyxl.load_workbook(first["report"])
    assert wb.sheetnames == ["Итог", "По вопросам", "Перечни — места", "Перечни — проверить"]
    places = list(wb["Перечни — места"].iter_rows(min_row=2, values_only=True))
    assert len(places) == 6 and sum(1 for r in places if r[5] == "да") == 3
    extra = [r for r in wb["Перечни — проверить"].iter_rows(min_row=2, values_only=True) if r[1]]
    scan = sum(1 for r in extra if "скан" in r[1])
    assert len(extra) == 1 + scan and "docx-версия" in extra[0][1]
    assert "авто, проверить" in str(wb["Перечни — проверить"]["C1"].value)
    itog = "\n".join(str(c) for r in wb["Итог"].iter_rows(values_only=True) for c in r if c)
    assert "Вопросы-перечни" in itog and "П1" in itog
    with open(est.results_dir / HISTORY_NAME, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f, delimiter=";"))
    (row,) = [r for r in rows if r["Строка"] == "перечень"]
    assert row["recall"] == "0,500" and row["Документы"] == "0,667"
    assert row["Точность"] == f"{3 / (4 + scan):.3f}".replace(".", ",")
    assert row["Вопросов"] == "6" and row["Место"] == "3"

    # Список пополнили заголовком DOCX — полнота и точность растут, сравнение с прошлым прогоном видно.
    lists = [list(r) for r in LIST_ROWS] + [["П1", "", LIST_QUESTION, "docx-версия", "", "ТЕСТОВЫЙ ДОКУМЕНТ",
                                              "прямое", ""]]
    write_etalon(p, lists=lists)
    second = evaluate(est, p, con=db, all_words=True)
    (r2,) = second["lists"]
    assert r2["m"]["found"] == 4 and r2["m"]["precision"] == pytest.approx(4 / (4 + scan))
    assert all("скан" in h["relpath"] for h in r2["extras"])
    assert r2["prev"] == {"recall": pytest.approx(0.5), "precision": pytest.approx(3 / (4 + scan), abs=5e-4)}
    assert "было 0,500" in "\n".join(summary_lines(second))


def test_lists_only_etalon_is_enough(est, db, tmp_path):
    p = write_etalon(tmp_path / "e.xlsx", rows=[], lists=LIST_ROWS)
    res = evaluate(est, p, con=db, write=False)
    assert res["questions"] == 0 and len(res["lists"]) == 1
    text = "\n".join(summary_lines(res))
    assert "recall@" not in text and "Перечень №П1" in text


def test_history_with_old_columns_is_kept_aside(est, db, tmp_path):
    est.results_dir.mkdir(parents=True)
    old = est.results_dir / HISTORY_NAME
    old.write_text(";".join(HISTORY_COLS[:11]) + "\nстарый;e.xlsx;по эталону;10;итог;Всего;;10;0,700;0,600;\n",
                   encoding="utf-8-sig")
    res = evaluate(est, write_etalon(tmp_path / "e.xlsx", lists=LIST_ROWS), con=db)
    assert res["prev"] is not None and res["prev"][0] == "старый"      # старая история ещё сравнивается
    assert any("прежняя история сохранена" in w for w in res["warnings"])
    kept = [f for f in est.results_dir.iterdir() if f.name != HISTORY_NAME and f.suffix == ".csv"]
    assert len(kept) == 1 and "старый" in kept[0].read_text(encoding="utf-8-sig")
    with open(old, encoding="utf-8-sig", newline="") as f:
        assert next(csv.reader(f, delimiter=";")) == HISTORY_COLS
