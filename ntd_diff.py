# -*- coding: utf-8 -*-
"""
ntd_diff.py — сравнение двух редакций документа по пунктам
==========================================================

Запуск:
    python ntd_diff.py "старая редакция.pdf" "новая редакция.pdf"

Путь к файлу удобно взять в Проводнике: правый щелчок по файлу → «Копировать как путь».
Кавычки вокруг пути можно оставить.

Результат — HTML-отчёт в папке results:
  • изменённые пункты: удалённые слова зачёркнуты красным, добавленные — зелёным;
  • новые пункты, исключённые пункты;
  • перенумерованные/перенесённые пункты (текст похож, номер другой);
  • список пунктов без изменений.

Пункты сопоставляются по номерам, которые программа нашла сама. Если в новой редакции
сильно поменялась нумерация или структура, смотрите раздел «Перенумерованные». Отчёт — это
подсказка, где искать изменения; выводы делайте по самим документам.
"""
from __future__ import annotations

import argparse
import difflib
import html
import re
import sys
from collections import OrderedDict
from pathlib import Path

from ntd_common import (NtdError, load_settings, now_human, now_stamp, ocr_plan, open_file, safe_filename,
                        setup_console)
from ntd_formats import close_word, copies_dir
from ntd_index import ExtractOptions, extract_document
from ntd_search import html_page

EXTRA_CSS = """<style>
del{background:#fde2e2;color:#9b1c1c} ins{background:#d9f3e1;color:#14532d;text-decoration:none}
.diff{white-space:pre-wrap;line-height:1.6;font-size:14.5px} .gap{color:#999}
.added{border-left:4px solid #2f9e55} .removed{border-left:4px solid #d92d2d} .moved{border-left:4px solid #c08a00}
.changed{border-left:4px solid #1f4fbf} h2{font-size:17px;margin:22px 0 6px}
</style>"""
PAGE_MARK_RE = re.compile(r"\s?\(стр\. \d+(?:–\d+)?\)")
LEAD_NUM_RE = re.compile(r"^\s*(?:[А-ЯЁA-Z]\.)?\d+(?:\.\d+)*\.?\s+")


def norm(t: str) -> str:
    return re.sub(r"\s+", " ", PAGE_MARK_RE.sub("", t)).strip()


def clause_map(chunks):
    """Фрагменты → {пункт: (текст, страница)}; части одного пункта склеиваются."""
    out = OrderedDict()
    for ch in chunks:
        key = ch["clause"] or "(текст до первого пункта)"
        if key in out:
            out[key] = (out[key][0] + "\n" + ch["text"], out[key][1])
        else:
            out[key] = (ch["text"], ch["page"])
    return out


def word_diff(a: str, b: str, context: int = 25) -> str:
    aw, bw = norm(a).split(), norm(b).split()
    sm = difflib.SequenceMatcher(None, aw, bw, autojunk=False)
    out = []
    ops = sm.get_opcodes()
    for n, (op, i1, i2, j1, j2) in enumerate(ops):
        if op == "equal":
            words = aw[i1:i2]
            if len(words) > 2 * context + 10:          # длинный неизменённый кусок — сокращаем
                head = words[:context] if n > 0 else []
                tail = words[-context:] if n < len(ops) - 1 else []
                out.append(html.escape(" ".join(head)) + " <span class='gap'>[…]</span> " +
                           html.escape(" ".join(tail)))
            else:
                out.append(html.escape(" ".join(words)))
        if op in ("delete", "replace"):
            out.append("<del>" + html.escape(" ".join(aw[i1:i2])) + "</del>")
        if op in ("insert", "replace"):
            out.append("<ins>" + html.escape(" ".join(bw[j1:j2])) + "</ins>")
    return " ".join(x for x in out if x)


def similarity(a: str, b: str) -> float:
    aw, bw = LEAD_NUM_RE.sub("", norm(a)).split(), LEAD_NUM_RE.sub("", norm(b)).split()
    if not aw or not bw or min(len(aw), len(bw)) / max(len(aw), len(bw)) < 0.5:
        return 0.0
    sm = difflib.SequenceMatcher(None, aw, bw, autojunk=False)
    if sm.real_quick_ratio() < 0.7 or sm.quick_ratio() < 0.7:
        return 0.0
    return sm.ratio()


def main(argv=None) -> int:
    setup_console()
    ap = argparse.ArgumentParser(description="Сравнение двух редакций документа по пунктам.")
    ap.add_argument("old", help="старая редакция (PDF, DOCX, DOC, TXT, Excel, DjVu)")
    ap.add_argument("new", help="новая редакция (PDF, DOCX, DOC, TXT, Excel, DjVu)")
    ap.add_argument("--no-ocr", action="store_true", help="не распознавать сканы")
    ap.add_argument("--no-open", action="store_true", help="не открывать отчёт автоматически")
    ap.add_argument("--config", help="другой файл настроек вместо config.ini")
    args = ap.parse_args(argv)

    st = load_settings(args.config)
    paths = [Path(p.strip().strip('"').strip("'")) for p in (args.old, args.new)]
    for p in paths:
        if not p.is_file():
            raise NtdError(f"Файл не найден: {p}")
    plan = ocr_plan(st)
    ocr_on, langs, tessdata, note = plan.on, plan.langs, plan.tessdata, plan.note
    opts = ExtractOptions(ocr=ocr_on and not args.no_ocr, langs=langs or "eng", tessdata=tessdata,
                          dpi=st.ocr_dpi, ocr_bad=st.ocr_bad_text_layer, tables=st.tables_enabled,
                          djvulibre=st.djvulibre, copies=str(copies_dir(st)),   # DjVu, DOC: копия — рядом с индексом
                          word_timeout=st.word_timeout, scan_layer=st.ocr_scan_text_layer)
    maps = []
    try:
        for label, p in zip(("старую", "новую"), paths):
            print(f"Читаю {label} редакцию: {p.name}")
            maps.append(clause_map(extract_document(p, opts)["chunks"]))
    finally:
        close_word()                              # свой Word (если запускался для .doc) — закрыть
    old, new = maps

    same, changed = [], []
    for k in new:
        if k in old:
            (same if norm(old[k][0]) == norm(new[k][0]) else changed).append(k)
    removed = [k for k in old if k not in new]
    added = [k for k in new if k not in old]
    cand = sorted(((similarity(old[ko][0], new[kn][0]), ko, kn) for ko in removed for kn in added), reverse=True)
    moved, used_o, used_n = [], set(), set()
    for r, ko, kn in cand:
        if r < 0.75:
            break
        if ko in used_o or kn in used_n:
            continue
        moved.append((ko, kn, r))
        used_o.add(ko)
        used_n.add(kn)
    removed = [k for k in removed if k not in used_o]
    added = [k for k in added if k not in used_n]

    def pg(m, k):
        return f"стр. {m[k][1]}" if m[k][1] else ""

    def num(k):
        return k if k.startswith(("(", "Статья", "Глава", "Параграф", "Раздел", "Приложение", "Таблица")) else f"п. {k}"

    parts = [EXTRA_CSS,
             "<div class='note'>Пункты сопоставлены по номерам, найденным программой. Это подсказка, где искать "
             "изменения: формулировки и числа проверяйте по самим документам. Картинки (формулы, рисунки) "
             "не сравниваются — только отметки о них.</div>",
             f"<div class='box'><b>Итого:</b> изменено {len(changed)}, новых {len(added)}, исключено {len(removed)}, "
             f"перенумеровано/перенесено {len(moved)}, без изменений {len(same)}.</div>"]

    def section(title, items):
        if items:
            parts.append(f"<h2>{html.escape(title)} ({len(items)})</h2>")
            parts.extend(items)

    section("Изменённые пункты", [
        f"<div class='hit changed'><div class='meta'><b>{html.escape(num(k))}</b> "
        f"<span class='file'>{pg(old, k)} → {pg(new, k)}</span></div>"
        f"<div class='diff'>{word_diff(old[k][0], new[k][0])}</div></div>" for k in changed])
    section("Новые пункты", [
        f"<div class='hit added'><div class='meta'><b>{html.escape(num(k))}</b> "
        f"<span class='file'>{pg(new, k)}</span></div><div class='diff'><ins>{html.escape(norm(new[k][0]))}</ins>"
        f"</div></div>" for k in added])
    section("Исключённые пункты", [
        f"<div class='hit removed'><div class='meta'><b>{html.escape(num(k))}</b> "
        f"<span class='file'>{pg(old, k)}</span></div><div class='diff'><del>{html.escape(norm(old[k][0]))}</del>"
        f"</div></div>" for k in removed])
    section("Перенумерованные / перенесённые (текст похож, номер другой)", [
        f"<div class='hit moved'><div class='meta'><b>{html.escape(num(ko))} → {html.escape(num(kn))}</b> "
        f"<span class='file'>сходство {r:.0%}; {pg(old, ko)} → {pg(new, kn)}</span></div>"
        f"<div class='diff'>{word_diff(old[ko][0], new[kn][0])}</div></div>" for ko, kn, r in moved])
    if same:
        parts.append(f"<h2>Без изменений ({len(same)})</h2><div class='box'>" +
                     html.escape(", ".join(num(k) for k in same)) + "</div>")

    sub = (f"{html.escape(paths[0].name)} → {html.escape(paths[1].name)} · {now_human()}")
    st.results_dir.mkdir(parents=True, exist_ok=True)
    out = st.results_dir / f"сравнение_{now_stamp()}_{safe_filename(paths[1].stem, 40)}.html"
    out.write_text(html_page("Сравнение редакций", sub, "".join(parts)), encoding="utf-8")
    print(f"Изменено: {len(changed)}, новых: {len(added)}, исключено: {len(removed)}, "
          f"перенумеровано: {len(moved)}, без изменений: {len(same)}")
    print(f"Отчёт: {out}")
    if st.open_report and not args.no_open:
        open_file(out)
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except NtdError as e:
        print(f"\n{e}")
        sys.exit(1)
