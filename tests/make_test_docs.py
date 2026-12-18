# -*- coding: utf-8 -*-
"""
Генератор синтетических тестовых документов для «Поиск по НТД».

Все документы вымышленные: обозначение «ТЕСТ 9.99-999-2026», значения и требования
выдуманы. Это не нормативы — только материал для проверки программы.

Нужны только PyMuPDF, python-docx и openpyxl (они уже есть в requirements.txt) и xlwt (только для автотестов,
пишет старые файлы Excel .xls — requirements-dev.txt): без LibreOffice и без системных шрифтов, поэтому генератор
одинаково работает в облаке и на Windows.

Запуск вручную:   python tests/make_test_docs.py <папка>
В тестах:         build_library(папка) — см. tests/conftest.py
"""
from __future__ import annotations

import datetime
import io
import random
import re
import sys
import zipfile
from pathlib import Path

import docx
import pymupdf
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

DESIG = "ТЕСТ 9.99-999-2026"
HEADER = f"{DESIG} (тестовый документ)"
FILL = ("Требования настоящего раздела распространяются на проектируемые и реконструируемые объекты. "
        "Решения принимаются с учётом исходных данных задания на проектирование и технических условий. ")
REFS_TEXT = ("2.1 Использованы: СНиП 2.07.01-89*, СП 4.13130.2013, ГОСТ Р 50571.5.54-2013, "
             "СТ РК ГОСТ Р 12.4.026-2002, ТР ТС 004/2011, ПУЭ, Закон Республики Казахстан от 11 апреля "
             "2014 года № 188-V «О гражданской защите», приказ Министра по чрезвычайным ситуациям "
             "Республики Казахстан от 21 февраля 2022 года № 55.")
SCAN_LINES = ["Резервуары для хранения топлива размещаются",
              "на расстоянии не менее 40 м от зданий",
              "вахтового посёлка и мест отдыха персонала."]
TABLE_ROWS = [("Здания вахтового посёлка", "{dist}", "от стенки резервуара"),
              ("Автомобильная дорога", "1,5", "от бровки"),
              ("Сварочный пост", "30", "—"),
              ("Ангар горной техники", "25", "при степени огнестойкости II")]
A4 = pymupdf.paper_rect("a4")
BODY = A4 + (62, 72, -56, -72)          # поле текста: колонтитулы остаются в верхних/нижних 8 % страницы
CSS = ("body {font-size: 11pt; line-height: 1.35} p {margin: 0 0 5pt 0} "
       "table {border-collapse: collapse; margin: 4pt 0 8pt 0} "
       "td, th {border: 0.8pt solid black; padding: 2pt 5pt; font-size: 10pt}")


# ---------------------------------------------------------------------------
# Содержание основного документа (две редакции — для проверки сравнения)
# ---------------------------------------------------------------------------
def main_blocks(edition: int = 1) -> list:
    """Блоки документа: (вид, текст). Виды: title, p, h (заголовок жирным), table, img."""
    dist = "50" if edition == 1 else "60"
    b = [("title", "ТЕСТОВЫЙ ДОКУМЕНТ ДЛЯ ПРОВЕРКИ ПРОГРАММЫ (НЕ НОРМАТИВ)"),
         ("p", "Склады нефтепродуктов. Требования (вымышленный текст)"),
         ("h", "1 Область применения"),
         ("p", "1.1 Настоящий документ устанавливает требования к складам нефтепродуктов и ГСМ. " + FILL),
         ("p", "1.2 Документ разработан в развитие СП РК 2.02-101-2014 и ГОСТ 12.1.004-91. " + FILL * 2),
         ("h", "2 Нормативные ссылки"),
         ("p", REFS_TEXT),
         ("h", "3 Общие положения")]
    b += [("p", f"3.{i} Положение номер {i} общего раздела. " + FILL * 3) for i in range(1, 9)]
    b += [("h", "4 Размещение"),
          ("p", "4.1 Склады следует размещать с подветренной стороны по отношению к жилой застройке. " + FILL * 2),
          ("p", "4.2 Расстояния"),
          ("p", f"4.2.3 Противопожарные расстояния от резервуаров склада до зданий вахтового посёлка "
                f"принимаются не менее {dist} м, до автомобильных дорог — не менее 1,5 м от бровки. "
                f"Расстояния определяются по таблице 1.")]
    if edition == 2:
        b.append(("p", "4.2.4 Расстояние до площадок хранения б/у оборудования принимается не менее 15 м."))
    b += [("p", "Таблица 1 – Противопожарные расстояния (вымышленные значения)"),
          ("table", dist),
          ("h", "5 Расчёты"),
          ("p", "5.1 Расчётный тепловой поток определяется по формуле:"),
          ("img", "formula"),
          ("p", "где k — коэффициент теплопередачи; F — площадь поверхности; η — коэффициент полезного действия."),
          ("p", "5.2 Дополнительные требования к размещению резервуаров приведены во вставке:"),
          ("img", "scan")]
    if edition == 1:
        b.append(("p", "5.3 Этот пункт будет исключён во второй редакции. " + FILL))
    b.append(("h", "6 Требования к молниезащите"))
    num = "6.1" if edition == 1 else "6.2"
    b.append(("p", f"{num} Резервуары склада должны быть защищены от прямых ударов молнии и вторичных "
                   f"проявлений. " + FILL))
    b += [("p", f"6.{i} Требование по заземлению номер {i}: сопротивление растеканию тока определяется "
                f"расчётом. " + FILL * 2) for i in range(3, 9)]
    b += [("h", "Приложение А (обязательное)"),
          ("p", "А.1 Перечень исходных данных для проектирования складов ГСМ. " + FILL)]
    return b


# ---------------------------------------------------------------------------
# Картинки: формула и «скан-вставка» с текстом (для проверки OCR)
# ---------------------------------------------------------------------------
def png_of_html(html: str, width: float, height: float, dpi: int = 200, noise: int = 0) -> bytes:
    d = pymupdf.open()
    page = d.new_page(width=width, height=height)
    page.insert_htmlbox(page.rect + (4, 4, -4, -4), html)
    pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY)
    rnd = random.Random(1)
    for _ in range(noise):                         # немного «грязи», как на настоящем скане
        pix.set_pixel(rnd.randrange(pix.width), rnd.randrange(pix.height), (rnd.choice((120, 200)),))
    return pix.tobytes("png")


def images() -> dict:
    formula = png_of_html("<p style='font-size:16pt'><i>Q</i> = <i>k</i> · <i>F</i> · "
                          "(<i>t</i><sub>в</sub> − <i>t</i><sub>н</sub>) · η</p>", 260, 40)
    scan = png_of_html("<p style='font-size:14pt; line-height:1.5'>" + "<br>".join(SCAN_LINES) + "</p>",
                       430, 92, noise=2500)
    return {"formula": formula, "scan": scan}


# ---------------------------------------------------------------------------
# PDF
# ---------------------------------------------------------------------------
def _esc(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def blocks_html(blocks) -> str:
    out = []
    for kind, text in blocks:
        if kind == "title":
            out.append(f"<p><b>{_esc(text)}</b></p>")
        elif kind == "h":
            out.append(f"<p style='margin-top:6pt'><b>{_esc(text)}</b></p>")
        elif kind == "table":
            rows = "".join("<tr>" + "".join(f"<td>{_esc(c.format(dist=text))}</td>" for c in r) + "</tr>"
                           for r in TABLE_ROWS)
            out.append("<table><tr><th>Объект</th><th>Расстояние, м</th><th>Примечание</th></tr>"
                       + rows + "</table>")
        elif kind == "img":
            width = 200 if text == "formula" else 420
            out.append(f"<p><img src='{text}.png' width='{width}'></p>")
        else:
            out.append(f"<p>{_esc(text)}</p>")
    return "\n".join(out)


def stamp_page(page, number: int, header: str = HEADER) -> None:
    """Колонтитулы: одинаковая шапка и номер страницы внизу."""
    page.insert_htmlbox(pymupdf.Rect(62, 26, 540, 44), f"<p style='font-size:9pt'>{_esc(header)}</p>")
    page.insert_htmlbox(pymupdf.Rect(62, A4.height - 44, 540, A4.height - 26),
                        f"<p style='font-size:9pt; text-align:right'>Страница {number}</p>")


def story_pdf(html: str, imgs: dict | None = None, header: str = HEADER) -> pymupdf.Document:
    arch = pymupdf.Archive()
    for name, data in (imgs or {}).items():
        arch.add(data, f"{name}.png")
    buf = io.BytesIO()
    story = pymupdf.Story(html=html, user_css=CSS, archive=arch)
    writer = pymupdf.DocumentWriter(buf)
    more = True
    while more:
        dev = writer.begin_page(A4)
        more, _ = story.place(BODY)
        story.draw(dev)
        writer.end_page()
    writer.close()
    doc = pymupdf.open("pdf", buf.getvalue())
    for i, page in enumerate(doc, 1):
        stamp_page(page, i, header)
    return doc


def build_main_pdf(path: Path, edition: int = 1, imgs: dict | None = None) -> None:
    doc = story_pdf(blocks_html(main_blocks(edition)), imgs or images())
    doc.save(path)


def build_scan_pdf(src: Path, path: Path, pages: int = 3, dpi: int = 200) -> None:
    """Полностью сканированная копия: только картинки, без текстового слоя."""
    s = pymupdf.open(src)
    out = pymupdf.open()
    for page in list(s)[:pages]:
        pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY)
        p = out.new_page(width=page.rect.width, height=page.rect.height)
        p.insert_image(p.rect, stream=pix.tobytes("jpg", jpg_quality=75))
    out.save(path)


def build_partly_scanned_pdf(src: Path, path: Path, dpi: int = 200) -> None:
    """Документ, где сканы вперемешку с текстом (спецификация 03, 03.5): стр. 1 — текст, стр. 2 — скан текста,
    стр. 3 — скан пустого листа (OCR не даст текста), стр. 4 — скан чертежа (линии без слов)."""
    s = pymupdf.open(src)
    out = pymupdf.open()
    out.insert_pdf(s, from_page=0, to_page=0)
    page = s[0]
    w, h = page.rect.width, page.rect.height
    pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY)
    out.new_page(width=w, height=h).insert_image(pymupdf.Rect(0, 0, w, h), stream=pix.tobytes("jpg", jpg_quality=75))
    blank = pymupdf.Pixmap(pymupdf.csGRAY, pymupdf.IRect(0, 0, int(w * dpi / 72), int(h * dpi / 72)), False)
    blank.clear_with(255)
    out.new_page(width=w, height=h).insert_image(pymupdf.Rect(0, 0, w, h), stream=blank.tobytes("png"))
    drawing = pymupdf.open()
    dp = drawing.new_page(width=w, height=h)
    for i in range(12):                                         # «чертёж»: рамка, оси и окружности
        dp.draw_rect(pymupdf.Rect(40 + i * 10, 60 + i * 12, w - 40 - i * 10, h - 60 - i * 12), width=1.5)
        dp.draw_circle(pymupdf.Point(w / 2, h / 2), 20 + i * 9, width=1)
    dp.draw_line(pymupdf.Point(20, h / 2), pymupdf.Point(w - 20, h / 2), width=2)
    dpix = dp.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY)
    out.new_page(width=w, height=h).insert_image(pymupdf.Rect(0, 0, w, h), stream=dpix.tobytes("jpg", jpg_quality=75))
    out.save(path)


def build_scan_layer_pdf(src: Path, path: Path, dpi: int = 150, layer_src: Path | None = None,
                         under_image: bool = False, stamp: str = "") -> None:
    """Скан с текстовым слоем, как у программ сканирования (NAPS2 и др.): картинка страницы во весь лист,
    под ней тот же текст невидимым (режим вывода 3) — по местам строк исходного PDF. layer_src — взять слой
    из другого PDF (слой не совпадает с картинкой, как у плохо распознанного скана). under_image — как у ABBYY
    и др.: текст обычным шрифтом, а картинка страницы нарисована поверх и закрывает его. stamp — строка, видимая
    поверх картинки (отметка сайта «Действующий» и т. п.), — нарисована после картинки."""
    s = pymupdf.open(src)
    ls = pymupdf.open(layer_src) if layer_src else s
    out = pymupdf.open()
    font = pymupdf.Font("tiro")
    for page, lpage in zip(s, ls):
        pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY)
        p = out.new_page(width=page.rect.width, height=page.rect.height)
        if not under_image:
            p.insert_image(p.rect, stream=pix.tobytes("jpg", jpg_quality=75))
        tw = pymupdf.TextWriter(p.rect)
        for b in lpage.get_text("dict")["blocks"]:
            for ln in b.get("lines", []):
                for sp in ln["spans"]:
                    if sp["text"].strip():
                        tw.append(sp["origin"], sp["text"], font=font, fontsize=sp["size"])
        tw.write_text(p, render_mode=0 if under_image else 3)
        if under_image:
            p.insert_image(p.rect, stream=pix.tobytes("jpg", jpg_quality=75))
        if stamp:
            tw = pymupdf.TextWriter(p.rect)
            tw.append((70, p.rect.height * 0.6), stamp, font=font, fontsize=11)
            tw.write_text(p)
    out.save(path)


def build_turned_scan_pdf(src: Path, path: Path, dpi: int = 200, turn: int = 90) -> None:
    """Скан страницы, напечатанной вдоль листа (таблица «лёжа»): картинка страницы повёрнута на turn°."""
    s = pymupdf.open(src)
    out = pymupdf.open()
    for page in s:
        pix = page.get_pixmap(matrix=pymupdf.Matrix(dpi / 72, dpi / 72).prerotate(turn), colorspace=pymupdf.csGRAY)
        p = out.new_page(width=pix.width * 72 / dpi, height=pix.height * 72 / dpi)
        p.insert_image(p.rect, stream=pix.tobytes("jpg", jpg_quality=80))
    out.save(path)


def build_hyphen_pdf(path: Path) -> None:
    """Перенос слова на следующую строку и номер пункта отдельным блоком."""
    d = pymupdf.open()
    page = d.new_page()

    def line(x0, y, x1, text):
        page.insert_htmlbox(pymupdf.Rect(x0, y - 12, x1, y + 6), f"<p style='font-size:11pt'>{text}</p>")
    line(72, 100, 98, "7.1")
    line(100, 100, 540, "Противопожарные мероприятия на складе")
    line(72, 116, 540, "должны обеспечивать безопасность и включать противопо-")
    line(72, 132, 540, "жарные разрывы между резервуарами.")
    line(72, 156, 540, "7.2 Второй пункт про молниезащиту и заземление резервуаров.")
    d.save(path)


def build_long_pdf(path: Path, pages: int = 35) -> None:
    """Длинный документ: ровно `pages` страниц, на каждой — раздел с двумя пунктами."""
    d = pymupdf.open()
    for i in range(1, pages + 1):
        page = d.new_page(width=A4.width, height=A4.height)
        html = (f"<p><b>{i} Раздел номер {i}</b></p>"
                f"<p>{i}.1 Требование раздела {i} к проездам и площадкам. {FILL * 2}</p>"
                f"<p>{i}.2 Требование раздела {i} к освещению территории. {FILL}</p>")
        if i == 17:
            html += "<p>17.3 Уникальная фраза для поиска: светоотражающая разметка проездов.</p>"
        page.insert_htmlbox(BODY, html, css=CSS)
        stamp_page(page, i, "ТЕСТ 9.99-998-2026 (длинный тестовый документ)")
    d.save(path)


def build_blank_pdf(path: Path) -> None:
    d = pymupdf.open()
    d.new_page()
    d.save(path)


def build_password_pdf(path: Path) -> None:
    d = pymupdf.open()
    page = d.new_page()
    page.insert_htmlbox(BODY, "<p>1.1 Этот файл защищён паролем на открытие.</p>")
    d.save(path, encryption=pymupdf.PDF_ENCRYPT_AES_256, owner_pw="owner-test", user_pw="user-test")


def build_broken_pdf(path: Path) -> None:
    path.write_bytes(b"This is not a PDF file. " * 20)


# ---------------------------------------------------------------------------
# DOCX и TXT
# ---------------------------------------------------------------------------
def _page_field(paragraph) -> None:
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    paragraph._p.append(fld)


def build_docx(path: Path, edition: int = 1, imgs: dict | None = None) -> None:
    imgs = imgs or images()
    d = docx.Document()
    sec = d.sections[0]
    sec.top_margin = sec.bottom_margin = Cm(2)
    sec.header.paragraphs[0].text = HEADER
    fp = sec.footer.paragraphs[0]
    fp.text = "Страница "
    _page_field(fp)
    d.styles["Normal"].font.size = Pt(11)
    for kind, text in main_blocks(edition):
        if kind == "table":
            t = d.add_table(rows=1, cols=3)
            t.style = "Table Grid"
            for c, h in zip(t.rows[0].cells, ("Объект", "Расстояние, м", "Примечание")):
                c.text = h
            for row in TABLE_ROWS:
                for c, v in zip(t.add_row().cells, row):
                    c.text = v.format(dist=text)
        elif kind == "img":
            d.add_picture(io.BytesIO(imgs[text]), width=Cm(7 if text == "formula" else 15))
        else:
            r = d.add_paragraph().add_run(text)
            r.bold = kind in ("title", "h")
    d.save(path)


# Вымышленные «правила» со строением приказа: пункты приказа, приложения с главами и параграфами, нумерация
# пунктов в каждом приложении заново, статьи (спецификация 11, часть 11.2 — заголовки и полное место).
RULES_NAME = "ТЕСТ правила хранения пиротехники.docx"
RULES_LINES = [
    ("title", "ТЕСТОВЫЕ ПРАВИЛА ДЛЯ ПРОВЕРКИ ПРОГРАММЫ (НЕ НОРМАТИВ)"),
    ("p", "Приказ об утверждении правил хранения пиротехнических изделий (вымышленный текст)"),
    ("p", "1. Утвердить прилагаемые Правила хранения пиротехнических изделий."),
    ("p", "2. Настоящий приказ вводится в действие со дня подписания."),
    ("p", "Приложение 1 к приказу (вымышленному)"),
    ("p", "Правила хранения пиротехнических изделий"),
    ("p", "Глава 1. Общие положения Сноска. Заголовок главы 1 – в редакции вымышленного приказа."),
    ("p", "1. Настоящие Правила определяют порядок хранения пиротехнических изделий в кладовых."),
    ("p", "2. Пиротехнические изделия хранятся в заводской упаковке."),
    ("p", "Глава 2. Порядок устройства кладовых"),
    ("p", "Параграф 1. Порядок устройства наземных кладовых"),
    ("p", "3. Кладовые оборудуются стеллажами из негорючих материалов."),
    ("p", "4. Высота штабеля с изделиями не более 1,8 метра."),
    ("p", "Параграф 2. Порядок вентиляции кладовых"),
    ("p", "5. Вытяжные решётки устанавливаются под потолком кладовой."),
    ("p", "6. Приточные отверстия закрываются металлической сеткой."),
    ("p", "Приложение 2 к приказу (вымышленному)"),
    ("p", "Положение об учёте изделий"),
    ("p", "Статья 1. Журнал учёта"),
    ("p", "1. Учёт поступления изделий ведётся в журнале."),
    ("p", "2. Журнал прошнуровывается и хранится у заведующего кладовой."),
    ("p", "Статья 2. Списание изделий"),
    ("p", "1. Списание оформляется актом комиссии."),
    ("p", "2. Акт хранится вместе с журналом учёта."),
]


def build_rules_docx(path: Path) -> None:
    d = docx.Document()
    d.styles["Normal"].font.size = Pt(11)
    for kind, text in RULES_LINES:
        d.add_paragraph().add_run(text).bold = kind == "title"
    d.save(path)


TXT_CP1251 = f"""{DESIG} (текстовая версия в кодировке Windows-1251)

1 Общие положения
1.1 Текстовый файл в кодировке Windows-1251 должен читаться без искажений: ёлка, щётка, объём, подъезд.
1.2 Для проверки перечня ссылок упомянут СН РК 3.02-07-2014.
"""


def build_txt_cp1251(path: Path) -> None:
    path.write_bytes(TXT_CP1251.replace("\n", "\r\n").encode("cp1251"))


# ---------------------------------------------------------------------------
# Excel (спецификация 12): строки листов, шапка, объединённые ячейки, форматы чисел, скрытое, формулы
# ---------------------------------------------------------------------------
XLSX_NAME = "ТЕСТ расстояния до боксов.xlsx"
XLS_NAME = "ТЕСТ старый формат Excel.xls"
XLSX_TITLE = "Таблица 7 — Расстояния до боксов горной техники (вымышленные значения)"
XLSX_HEADER = ("Объект", "Расстояние, м", "Примечание")


def build_xlsx(path: Path) -> None:
    """
    Вымышленная таблица Excel. Лист «Таблица 7»: строка 1 — название таблицы (объединена на три столбца),
    строка 2 — шапка, дальше строки. Формула B9 — со значением, записанным «как Excel» (вписано в файл),
    B10 — без значения (так сохраняют не Excel). Скрытые строка 11, столбец E и лист «Справочно».
    """
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Таблица 7"
    ws["A1"] = XLSX_TITLE
    ws.merge_cells("A1:C1")
    ws.append(list(XLSX_HEADER))
    ws.append(["Бокс горной техники", 15, "без проёмов"])
    ws.append(["Вахтовый городок", 12.5, "от стены"])
    ws["B4"].number_format = "0.0"
    ws.append(["Доля площади остекления", 0.125, "не более"])
    ws["B5"].number_format = "0.0%"
    ws.append(["Дата пересмотра таблицы", datetime.datetime(2026, 12, 15), ""])
    ws["B6"].number_format = "DD.MM.YYYY"
    ws.append(["Шиномонтажная площадка", "по расчёту"])
    ws.merge_cells("B7:C7")                                  # объединённая ячейка — в тексте один раз
    ws.append(["4.2.7 Компрессорная станция", 9, "п. 4.2.7"])
    ws.append(["Мойка самосвалов", "=B3*2", "формула со значением"])
    ws.append(["Аккумуляторная", "=B4+1", "формула без значения"])
    ws.append(["Резервный пост охраны", 6, "скрытая строка"])
    ws.row_dimensions[11].hidden = True
    ws["E3"] = "внутренняя отметка рамп"
    ws.column_dimensions["E"].hidden = True
    hid = wb.create_sheet("Справочно")
    hid.append(["Пояснение", "Значение"])
    hid.append(["Шифр учёта", "КЛ-77 скрытого листа"])
    hid.sheet_state = "hidden"
    wb.save(path)
    _set_cached_value(path, "xl/worksheets/sheet1.xml", "B9", "30")


def _set_cached_value(path: Path, part: str, cell: str, value: str) -> None:
    """Вписать в формулу ячейки сохранённое значение — как это делает Excel (openpyxl значений формул не пишет)."""
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            if info.filename == part:
                text = data.decode("utf-8")
                text, n = re.subn(rf'(<c r="{cell}"[^>]*>\s*<f>[^<]*</f>\s*)<v\s*/?>(?:</v>)?', rf"\g<1><v>{value}</v>", text)
                assert n == 1, f"в {part} нет формулы {cell}"
                data = text.encode("utf-8")
            z.writestr(info, data)


def build_xls(path: Path) -> None:
    """Вымышленный старый файл Excel (.xls, Excel 97–2003) — пишет xlwt (только для автотестов)."""
    import xlwt
    wb = xlwt.Workbook(encoding="utf-8")
    ws = wb.add_sheet("Перечень")
    ws.write_merge(0, 0, 0, 2, "Перечень вымышленных требований к освещению")
    for c, v in enumerate(("Помещение", "Освещённость, лк", "Примечание")):
        ws.write(1, c, v)
    ws.write(2, 0, "Диспетчерская карьера")
    ws.write(2, 1, 300)
    ws.write(2, 2, "рабочее освещение")
    ws.write(3, 0, "Доля аварийного освещения")
    ws.write(3, 1, 0.25, xlwt.easyxf(num_format_str="0%"))
    ws.write(4, 0, "Дата утверждения перечня")
    ws.write(4, 1, datetime.date(2026, 3, 1), xlwt.easyxf(num_format_str="DD.MM.YYYY"))
    ws.write(5, 0, "Тамбур насосной")
    ws.write_merge(5, 5, 1, 2, "по проекту")
    ws.write(6, 0, "Кладовая инвентаря")
    ws.write(6, 1, 75)
    ws.row(6).hidden = True
    hid = wb.add_sheet("Служебный")
    hid.write(0, 0, "Пометка служебного листа")
    hid.write(0, 1, "ЗК-15")
    hid.visibility = 1                               # скрытый лист
    wb.save(str(path))


def build_password_xlsx(path: Path) -> None:
    """Заготовка файла Excel с паролем: так он выглядит изнутри — контейнер Office 97–2003 с разделом
    EncryptedPackage вместо обычного ZIP (зашифрованный .xlsx; программа его не открывает, а сообщает)."""
    head = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 504
    entry = "EncryptedPackage".encode("utf-16-le") + b"\x00" * 94
    path.write_bytes(head + entry + b"\x00" * 1024)


# ---------------------------------------------------------------------------
# DjVu (спецификация 12): страницы-картинки и текстовый слой. Настоящий .djvu делает DjVuLibre (cjb2, djvused,
# djvm — пакет djvulibre-bin в автотесте Linux); без неё тесты берут страницы-картинки и вывод djvutxt отсюда же.
# ---------------------------------------------------------------------------
DJVU_LINES = [
    ["4.2.3 Расстояние от склада вымышленных изделий до бытовки 25 м",
     "4.2.4 Ширина проезда вдоль навеса для тележек 3,5 м"],
    [],                                                       # страница без текстового слоя (скан)
    ["Қазақша жол: қойманың ауданы 120 м2"],
]
DJVU_DPI = 150


def djvu_page_pdf(lines_by_page=None, dpi: int = DJVU_DPI):
    """Страницы будущего DjVu: PDF, страница — картинка с текстом (как скан), и рамки строк для текстового слоя
    в точках картинки от левого нижнего угла, как их пишет DjVu: [(ширина, высота, [(x0, y0, x1, y1, текст)]) | None]."""
    lines_by_page = DJVU_LINES if lines_by_page is None else lines_by_page
    font = pymupdf.Font("helv")
    out, layer = pymupdf.open(), []
    for lines in lines_by_page:
        src = pymupdf.open()
        page = src.new_page(width=595, height=842)
        k = dpi / 72
        rects = []
        tw = pymupdf.TextWriter(page.rect)
        for i, text in enumerate(lines or ["(рисунок без текста)"]):
            y = 100 + i * 30
            tw.append((60, y), text, font=font, fontsize=12)
            rects.append((60, y - 11, 60 + font.text_length(text, 12), y + 3, text))
        tw.write_text(page)
        pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY)
        dst = out.new_page(width=pix.width / k, height=pix.height / k)
        dst.insert_image(dst.rect, pixmap=pix)
        W, H = pix.width, pix.height
        layer.append((W, H, [(round(x0 * k), round(H - y1 * k), round(x1 * k), round(H - y0 * k), t)
                             for x0, y0, x1, y1, t in rects]) if lines else None)
    return out, layer


def djvutxt_output(layer) -> bytes:
    """Вывод `djvutxt --detail=line` для текстового слоя (как его печатает DjVuLibre)."""
    parts = []
    for p in layer:
        if not p:
            parts.append("()")
            continue
        w, h, lines = p
        body = "".join(f'\n  (line {x0} {y0} {x1} {y1} \n    "{t}" )' for x0, y0, x1, y1, t in lines)
        parts.append(f"(page 0 0 {w} {h} {body} )")
    return ("\n".join(parts) + "\n").encode("utf-8")


def djvulibre_tools() -> bool:
    """Есть ли программы DjVuLibre для настоящих тестовых .djvu (cjb2, djvused, djvm, djvutxt, ddjvu)."""
    import shutil
    return all(shutil.which(t) for t in ("cjb2", "djvused", "djvm", "djvutxt", "ddjvu"))


def build_djvu(path: Path, lines_by_page=None, indirect: bool = False) -> None:
    """Настоящий вымышленный DjVu (нужна DjVuLibre): страницы — чёрно-белые картинки (cjb2), текстовый слой —
    djvused set-txt. indirect — многофайловый: главный файл и файл на каждую страницу рядом."""
    import subprocess
    import tempfile
    pdf, layer = djvu_page_pdf(lines_by_page)
    tmp = Path(tempfile.mkdtemp())
    names = []
    for i, page in enumerate(pdf):
        pix = page.get_pixmap(dpi=DJVU_DPI, colorspace=pymupdf.csGRAY)
        pgm = tmp / f"p{i + 1}.pgm"
        pix.save(str(pgm))
        name = f"p{i + 1}.djvu"
        subprocess.run(["cjb2", "-dpi", str(DJVU_DPI), pgm.name, name], cwd=tmp, check=True, capture_output=True)
        if layer[i]:
            w, h, lines = layer[i]
            body = "".join(f'\n (line {x0} {y0} {x1} {y1} "{t}")' for x0, y0, x1, y1, t in lines)
            (tmp / f"p{i + 1}.dsed").write_text(f"select 1\nset-txt\n(page 0 0 {w} {h}{body})\n.\n",
                                                encoding="utf-8")
            subprocess.run(["djvused", name, "-f", f"p{i + 1}.dsed", "-s"], cwd=tmp, check=True, capture_output=True)
        names.append(name)
    if indirect:
        out_dir = path.parent
        subprocess.run(["djvm", "-c", "book.djvu", *names], cwd=tmp, check=True, capture_output=True)
        subprocess.run(["djvmcvt", "-i", "book.djvu", str(out_dir), path.name], cwd=tmp, check=True,
                       capture_output=True)
    else:
        subprocess.run(["djvm", "-c", "book.djvu", *names], cwd=tmp, check=True, capture_output=True)
        path.write_bytes((tmp / "book.djvu").read_bytes())


# ---------------------------------------------------------------------------
# Вся тестовая библиотека
# ---------------------------------------------------------------------------
def build_library(root: Path) -> dict:
    """
    root/library — что индексируется; root/diff — две редакции для сравнения.
    Возвращает словарь путей.
    """
    root = Path(root)
    lib, diff = root / "library", root / "diff"
    for p in (lib / "Пожарная безопасность", lib / "Ошибки", diff):
        p.mkdir(parents=True, exist_ok=True)
    imgs = images()
    main_pdf = lib / "Пожарная безопасность" / f"{DESIG}.pdf"
    build_main_pdf(main_pdf, 1, imgs)
    build_docx(lib / "ТЕСТ docx-версия.docx", 1, imgs)
    build_scan_pdf(main_pdf, lib / "ТЕСТ скан 3 стр.pdf")
    build_hyphen_pdf(lib / "ТЕСТ переносы.pdf")
    build_long_pdf(lib / "ТЕСТ 35 страниц.pdf")
    build_txt_cp1251(lib / "ТЕСТ кодировка 1251.txt")
    build_rules_docx(lib / RULES_NAME)
    build_blank_pdf(lib / "Ошибки" / "ТЕСТ пустой.pdf")
    build_password_pdf(lib / "Ошибки" / "ТЕСТ с паролем.pdf")
    build_broken_pdf(lib / "Ошибки" / "ТЕСТ битый.pdf")
    build_xlsx(lib / XLSX_NAME)
    build_xls(lib / XLS_NAME)
    build_password_xlsx(lib / "Ошибки" / "ТЕСТ Excel с паролем.xlsx")
    (lib / "Ошибки" / "~$ТЕСТ расстояния до боксов.xlsx").write_bytes(b"\x00" * 165)   # временный файл Excel
    (lib / "Ошибки" / "ТЕСТ двоичная книга.xlsb").write_bytes(b"PK\x03\x04" + b"\x00" * 60)
    (lib / "Ошибки" / "ТЕСТ письмо.rtf").write_text("{\\rtf1\\ansi Тест}", encoding="ascii", errors="replace")
    build_main_pdf(diff / "old.pdf", 1, imgs)
    build_main_pdf(diff / "new.pdf", 2, imgs)
    return {"root": root, "library": lib, "main_pdf": main_pdf,
            "old": diff / "old.pdf", "new": diff / "new.pdf"}


if __name__ == "__main__":
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("test_lib")
    paths = build_library(target)
    files = sorted(str(p.relative_to(target)) for p in target.rglob("*") if p.is_file())
    print("Готово:", target.resolve())
    for f in files:
        print("  ", f)
