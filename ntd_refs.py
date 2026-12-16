# -*- coding: utf-8 -*-
"""
ntd_refs.py — на какие документы ссылаются нормативы из вашей библиотеки
========================================================================

Запуск:
    python ntd_refs.py                — по всей библиотеке
    python ntd_refs.py --doc "2.04"   — только по документам, в имени которых есть «2.04»

Результат — Excel в папке results, три листа:
  «Сводка»        — каждое найденное обозначение (СП РК, СН РК, СТ РК, ГОСТ, СНиП, ПУЭ, ТР ТС,
                    законы, кодексы, приказы, постановления): сколько раз и где упомянуто, есть ли
                    такой файл в библиотеке, статус из реестра и пометка «проверить применимость
                    в РК» для российских, советских и межгосударственных документов;
  «Упоминания»    — каждое упоминание: документ, страница, пункт, текст вокруг;
  «По документам» — на что ссылается каждый документ.

Обозначения находятся по шаблонам: возможны пропуски и ошибки, особенно в тексте после OCR.
Пометка о применимости — подсказка по виду обозначения, а не вывод о статусе документа.
"""
from __future__ import annotations

import argparse
import re
import sys
from collections import OrderedDict
from pathlib import Path

from ntd_common import (NtdError, connect_db, designation_base, find_designations, load_settings,
                        norm_name_for_match, now_stamp, open_file, path_key, read_registry, setup_console, status_info)

NOT_FILES = ("Закон РК", "Кодекс РК", "Приказ", "Постановление")
IN_LIB, OTHER_EDITION, NOT_IN_LIB = "есть", "другая редакция?", "нет в библиотеке"


# ---------------------------------------------------------------------------
# Обозначение → документ библиотеки (перечень ссылок, «Ссылки в пункте» и «На этот документ ссылаются», 02.5)
# ---------------------------------------------------------------------------
def library_docs(con, reg) -> list:
    """
    Документы индекса для сопоставления с обозначениями: key — имя файла и обозначение, подтверждённое в реестре
    (без пометки «(авто)»); auto — обозначение, найденное программой в тексте (только если подтверждённого нет).
    """
    out = []
    for r in con.execute("SELECT id, path, relpath, name, title, ext FROM docs"):
        d = dict(r)
        v = (reg.get(path_key(d["path"])) or {}).get("designation", "")
        confirmed = "" if v.endswith("(авто)") else v
        d["key"] = norm_name_for_match(Path(d["name"]).stem + " " + confirmed)
        d["auto"] = norm_name_for_match(d["title"]) if d["title"] and not confirmed else ""
        out.append(d)
    return out


def match_designation(desig: str, kind: str, lib: list) -> dict:
    """
    Есть ли документ с обозначением в библиотеке: {lib, docs, auto}. lib — IN_LIB (по имени файла или
    обозначению из реестра; иначе — по обозначению из текста, тогда auto=True: «(авто, проверить)»),
    OTHER_EDITION (то же без года), NOT_IN_LIB; для законов, кодексов, приказов и постановлений — "" (файлы
    с ними не сопоставляются).
    """
    if kind in NOT_FILES:
        return {"lib": "", "docs": [], "auto": False}
    key = desig.upper()
    exact = [d for d in lib if key in d["key"]]
    if exact:
        return {"lib": IN_LIB, "docs": exact, "auto": False}
    auto = [d for d in lib if d["auto"] == key]
    if auto:
        return {"lib": IN_LIB, "docs": auto, "auto": True}
    base = designation_base(key)
    other = [d for d in lib if base != key and base in d["key"]]
    auto_other = [d for d in lib if base != key and d["auto"] and base in d["auto"] and d not in other]
    if other or auto_other:
        return {"lib": OTHER_EDITION, "docs": other + auto_other, "auto": not other}
    return {"lib": NOT_IN_LIB, "docs": [], "auto": False}


def lib_text(m: dict) -> str:
    """«есть: файл; …», «есть (авто, проверить): …», «другая редакция?: …», «нет в библиотеке», «—»."""
    if not m["lib"]:
        return "—"
    if not m["docs"]:
        return m["lib"]
    return (m["lib"] + (" (авто, проверить)" if m["auto"] else "") + ": " +
            "; ".join(d["relpath"] for d in m["docs"][:3]))


def referring_docs(con, reg, doc_id: int, lib: list | None = None) -> list:
    """
    «На этот документ ссылаются» (02.5): какие другие документы библиотеки упоминают этот — по обозначениям
    во фрагментах (таблица refs). → [{doc, desig, lib, auto, places: [(стр., пункт)]}] по документам.
    """
    lib = library_docs(con, reg) if lib is None else lib
    cache, out = {}, OrderedDict()
    rows = con.execute("SELECT r.doc_id, r.desig, r.kind, c.page, c.clause, c.seq FROM refs r "
                       "JOIN chunks c ON c.id = r.chunk_id WHERE r.doc_id <> ? ORDER BY r.doc_id, c.seq", (doc_id,))
    by_id = {d["id"]: d for d in lib}
    for r in rows:
        k = (r["desig"], r["kind"])
        if k not in cache:
            cache[k] = match_designation(r["desig"], r["kind"], lib)
        m = cache[k]
        if m["lib"] not in (IN_LIB, OTHER_EDITION) or doc_id not in {d["id"] for d in m["docs"]}:
            continue
        e = out.setdefault((r["doc_id"], r["desig"]), {"doc": by_id.get(r["doc_id"]), "desig": r["desig"],
                                                       "lib": m["lib"], "auto": m["auto"], "places": []})
        place = (r["page"] or None, r["clause"] or "")
        if place not in e["places"]:
            e["places"].append(place)
    return [e for e in out.values() if e["doc"]]


def main(argv=None) -> int:
    setup_console()
    ap = argparse.ArgumentParser(description="Перечень документов, на которые ссылается библиотека НТД.")
    ap.add_argument("-d", "--doc", help="только документы с этим текстом в имени/обозначении")
    ap.add_argument("--no-open", action="store_true", help="не открывать Excel автоматически")
    ap.add_argument("--config", help="другой файл настроек вместо config.ini")
    args = ap.parse_args(argv)

    try:
        import openpyxl
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        raise NtdError("Не установлена библиотека openpyxl: python -m pip install -r requirements.txt")

    st = load_settings(args.config)
    con = connect_db(st)
    reg = read_registry(st)
    docs = {r["id"]: dict(r) for r in con.execute("SELECT id, path, relpath, name, title FROM docs")}
    if args.doc:
        f = args.doc.casefold()
        ids = {i for i, d in docs.items() if f in f"{d['relpath']} {d['title'] or ''}".casefold()}
        if not ids:
            print(f"Документ «{args.doc}» не найден в индексе.")
            return 1
    else:
        ids = set(docs)

    def confirmed_designation(d) -> str:
        """Обозначение, подтверждённое вами в реестре (без пометки «(авто)»)."""
        v = (reg.get(path_key(d["path"])) or {}).get("designation", "")
        return "" if v.endswith("(авто)") else v

    # сопоставление — по имени файла и подтверждённому обозначению, иначе — по обозначению из текста «(авто)»
    library = library_docs(con, reg)

    mentions = []
    for row in con.execute("SELECT doc_id, page, clause, kind, text FROM chunks ORDER BY doc_id, seq"):
        if row["doc_id"] not in ids:
            continue
        src = docs[row["doc_id"]]
        own = norm_name_for_match(Path(src["name"]).stem + " " + confirmed_designation(src))
        flat = re.sub(r"\s+", " ", row["text"])
        for desig, kind, flag, a, b in find_designations(row["text"]):
            if desig.upper() in own:
                continue                       # документ упоминает сам себя
            mentions.append({"doc": src, "page": row["page"], "clause": row["clause"], "ocr": row["kind"] in ("ocr", "layer"),
                             "desig": desig, "kind": kind, "flag": flag,
                             "ctx": ("…" if a > 90 else "") + flat[max(0, a - 90): b + 90] + ("…" if b + 90 < len(flat) else "")})
    con.close()
    if not mentions:
        print("Ссылок на документы не найдено.")
        return 0

    summary = OrderedDict()
    for m in sorted(mentions, key=lambda m: (m["kind"], m["desig"].upper())):
        s = summary.setdefault(m["desig"].upper(), {"desig": m["desig"], "kind": m["kind"], "flag": m["flag"],
                                                     "n": 0, "docs": OrderedDict()})
        s["n"] += 1
        s["docs"][m["doc"]["relpath"]] = 1
    for s in summary.values():
        m = match_designation(s["desig"], s["kind"], library)
        s["lib"] = lib_text(m)
        s["status"] = status_info(reg.get(path_key(m["docs"][0]["path"])))[1] if m["lib"] == IN_LIB else ""

    wb = openpyxl.Workbook()
    head_fill = PatternFill("solid", fgColor="DDEBF7")
    warn_fill = PatternFill("solid", fgColor="FFF1D6")

    def sheet(ws, headers, rows, widths):
        ws.append(headers)
        for c in ws[1]:
            c.font, c.fill = Font(bold=True), head_fill
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for r in rows:
            ws.append(r)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    ws = wb.active
    ws.title = "Сводка"
    sheet(ws, ["Обозначение (как найдено)", "Тип", "Упоминаний", "В скольких документах", "В каких документах",
               "Есть в библиотеке", "Статус по реестру", "Пометка для проверки"],
          [[s["desig"], s["kind"], s["n"], len(s["docs"]), "\n".join(list(s["docs"])[:15]), s["lib"],
            s["status"], s["flag"]] for s in summary.values()],
          (34, 14, 12, 12, 50, 40, 24, 46))
    for row in ws.iter_rows(min_row=2):
        if row[7].value:
            row[7].fill = warn_fill
    ws2 = wb.create_sheet("Упоминания")
    sheet(ws2, ["Документ (файл)", "Стр.", "Пункт", "Найденное обозначение", "Тип", "Текст вокруг", "Источник текста"],
          [[m["doc"]["relpath"], m["page"] or "", m["clause"], m["desig"], m["kind"], m["ctx"],
            "OCR — сверить" if m["ocr"] else "текстовый слой"] for m in mentions],
          (44, 7, 14, 30, 14, 90, 16))
    ws3 = wb.create_sheet("По документам")
    by_doc = OrderedDict()
    for m in mentions:
        by_doc.setdefault(m["doc"]["relpath"], OrderedDict())[m["desig"]] = m["kind"]
    sheet(ws3, ["Документ (файл)", "Ссылается на", "Тип"],
          [[rel, d, k] for rel, refs in by_doc.items() for d, k in refs.items()], (50, 40, 16))
    ws.cell(row=ws.max_row + 2, column=1,
            value="Обозначения найдены автоматически по шаблонам: возможны пропуски и ошибки. Пометка о "
                  "применимости — подсказка по виду обозначения, а не вывод о статусе документа.").font = Font(italic=True)

    st.results_dir.mkdir(parents=True, exist_ok=True)
    out = st.results_dir / f"ссылки_на_документы_{now_stamp()}.xlsx"
    wb.save(out)

    print(f"Упоминаний: {len(mentions)}, разных обозначений: {len(summary)}, "
          f"документов просмотрено: {len(ids)}.\n")
    for s in list(summary.values())[:40]:
        line = f"  {s['desig']:<36} {s['n']:>3} упом. в {len(s['docs'])} док. — {s['lib']}"
        if s["flag"]:
            line += f"  [{s['flag']}]"
        print(line)
    if len(summary) > 40:
        print(f"  … всего {len(summary)} — полностью в Excel.")
    print(f"\nExcel: {out}")
    if st.open_report and not args.no_open:
        open_file(out)
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except NtdError as e:
        print(f"\n{e}")
        sys.exit(1)
