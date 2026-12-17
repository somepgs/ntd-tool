# -*- coding: utf-8 -*-
"""
tools/compare_ocr.py — сравнение вариантов OCR на сканах (спецификация 03, часть 03.4)
=====================================================================================

Инструмент разработки: на рабочий ПК не нужен, в программу не входит. Распознаёт одни и те же страницы
разными вариантами OCR и строит HTML-отчёт: доля верных слов, доля найденных слов, CER (доля ошибочных
символов), время на страницу; для участков — картинка и тексты вариантов с подсвеченными ошибками.

    python tools/compare_ocr.py набор.toml                       # варианты по умолчанию
    python tools/compare_ocr.py набор.toml --variants fast:rus+kaz+eng:300 best:rus+kaz+eng:300
    python tools/compare_ocr.py набор.toml --tessdata-best C:\\ai\\models\\tessdata_best --out results

Вариант — «модели:языки:dpi[:рамки]»: модели fast (папка tessdata программы) или best (tessdata_best);
«рамки» — не убирать рамки таблиц перед OCR (программа убирает, 03.3). «rapid+best:rus+kaz+eng:300» — строки
на странице ищет модель RapidOCR, читает их Tesseract; «rapidocr:cyrillic» — RapidOCR целиком (модели PP-OCRv5,
скачивает сам RapidOCR). Для вариантов RapidOCR и синтетических сканов (нужна Pillow) — отдельный набор библиотек:
    python -m pip install --require-hashes -r tools/requirements-compare-ocr.txt

Набор — файл TOML (пути — абсолютные или от папки набора):
    [[sample]]                       # страницы скана; правильный текст — документ целиком (необязательно)
    name = "Приказ МЧС 89, скан без слоя"
    file = "…/Скан приказа МЧС 89 …, без текста.pdf"
    pages = "1-4"
    truth = "…/Приказ МЧС 89 … adilet.pdf"     # PDF с текстом, DOCX или TXT; только доля верных слов
    language = "rus"

    [[sample]]                       # синтетический скан: страница текстового PDF → картинка с шумом и наклоном
    name = "СН РК 3.02-29"
    file = "…/СН РК 3.02-29-2023 Складские здания.pdf"
    pages = "5-7"
    synthetic = true                 # правильный текст — текст той же страницы: доля слов и CER
    quality = "плохой"               # необязательно: «обычный» (по умолчанию) или «плохой» скан

    [[region]]                       # участок страницы, правильный текст переписан по картинке
    name = "МЧС 240, шапка таблицы"
    file = "…"
    page = 2
    rect = [60, 120, 540, 170]       # пункты PDF: x0, y0, x1, y1
    truth = "Критерии (предельное количество опасного вещества) в тоннах"
    checked = "выверено Claude"

Метрики считаются по словам после той же нормализации, что у поиска (строчные, ё → е, латинские буквы-двойники
→ кириллица): доля верных слов — сколько распознанных слов есть в правильном тексте; доля найденных слов
и CER — только там, где правильный текст той же страницы или участка.
"""
from __future__ import annotations

import argparse
import base64
import html
import io
import re
import sys
import time
import tomllib
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pymupdf  # noqa: E402

from ntd_common import (find_tessdata, find_tessdata_best, load_settings, normalize_text, now_stamp,  # noqa: E402
                        setup_console)
from ntd_index import ExtractOptions, _ocr_lines, _ocr_pdf, _text_flags, merge_rows, page_lines  # noqa: E402

DEFAULT_VARIANTS = ["fast:rus+kaz+eng:300", "fast:rus+kaz+eng:300:рамки", "fast:rus+kaz+eng:400",
                    "best:rus+kaz+eng:300", "best:rus+kaz+eng:300:рамки", "best:rus+eng:300", "best:rus:300",
                    "best:rus+kaz+eng:400"]
WORD = re.compile(r"\w+")


# ---------------------------------------------------------------------------
# Варианты OCR
# ---------------------------------------------------------------------------
@dataclass
class Variant:
    name: str
    engine: str = "tesseract"           # tesseract | rapid+tess | rapidocr
    models: str = "fast"
    langs: str = "rus+kaz+eng"
    dpi: int = 300
    strip_rules: bool = True
    tessdata: str | None = None
    skip: str = ""                      # почему вариант не измерен (нет моделей, нет библиотеки)


def parse_variant(spec: str, fast_dir, best_dir) -> Variant:
    parts = spec.split(":")
    head = parts[0]
    if head == "rapidocr":
        return Variant(spec, engine="rapidocr", models=parts[1] if len(parts) > 1 else "cyrillic", langs="")
    engine, models = ("rapid+tess", head.split("+", 1)[1]) if head.startswith("rapid+") else ("tesseract", head)
    if models not in ("fast", "best"):
        raise SystemExit(f"неизвестные модели «{models}» в варианте {spec}: нужно fast или best")
    v = Variant(spec, engine=engine, models=models, langs=parts[1] if len(parts) > 1 else "rus+kaz+eng",
                dpi=int(parts[2]) if len(parts) > 2 else 300, strip_rules="рамки" not in parts[3:])
    td = best_dir if models == "best" else fast_dir
    v.tessdata = str(td) if td else None
    if not td:
        v.skip = f"нет моделей {models}"
    elif any(not (Path(td) / f"{x}.traineddata").exists() for x in v.langs.split("+")):
        v.skip = f"в {td} нет файлов для {v.langs}"
    if engine == "rapid+tess" and not v.skip:
        try:
            import rapidocr  # noqa: F401
        except ImportError:
            v.skip = "нет библиотеки rapidocr (tools/requirements-compare-ocr.txt)"
    return v


def ocr_lines(page, v: Variant) -> list:
    """Строки распознанного текста страницы (Line программы) в координатах страницы, как их собирает программа."""
    if v.engine == "tesseract":
        opts = ExtractOptions(ocr=True, langs=v.langs, tessdata=v.tessdata, dpi=v.dpi, strip_rules=v.strip_rules)
        with pymupdf.open("pdf", _ocr_pdf(page, page.rect, opts, strip_rules=v.strip_rules)) as od:
            return merge_rows(_ocr_lines(od[0], page.rect))
    if v.engine == "rapid+tess":
        return _rapid_tess_lines(page, v)
    return _rapidocr_lines(page, v)


_RAPID = {}


def _rapid_engine(kind: str, lang: str = ""):
    if (kind, lang) not in _RAPID:
        import logging

        from rapidocr import RapidOCR
        logging.getLogger("RapidOCR").setLevel(logging.CRITICAL)
        params = {"Global.use_det": True, "Global.use_cls": False, "Global.use_rec": kind == "full"}
        if kind == "full":
            from rapidocr import LangRec, ModelType, OCRVersion
            params.update({"Rec.lang_type": LangRec(lang), "Rec.ocr_version": OCRVersion("PP-OCRv5"),
                           "Rec.model_type": ModelType("mobile")})
        _RAPID[(kind, lang)] = RapidOCR(params=params)
    return _RAPID[(kind, lang)]


def _page_image(page, dpi: int, strip_rules: bool):
    import numpy as np

    from ntd_index import _without_rules
    pix = page.get_pixmap(dpi=dpi)
    if strip_rules:
        pix = _without_rules(pix)
    if pix.n != 3 or pix.alpha:
        pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
    img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.stride)[:, :pix.width * 3]
    return pix, img.reshape(pix.height, pix.width, 3).copy()


def _rapid_tess_lines(page, v: Variant) -> list:
    """Строки ищет RapidOCR (модель поиска строк из пакета), читает Tesseract: строки складываются друг под другом
    на одну картинку с промежутками — один запуск Tesseract на страницу, строка возвращается на своё место."""
    from ntd_index import Line
    pix, img = _page_image(page, v.dpi, v.strip_rules)
    res = _rapid_engine("det")(img)
    boxes = [] if res.boxes is None else [b for b in res.boxes]
    rects = sorted((pymupdf.IRect(min(p[0] for p in b), min(p[1] for p in b), max(p[0] for p in b),
                                  max(p[1] for p in b)) & pix.irect for b in boxes), key=lambda r: (r.y0, r.x0))
    rects = [r for r in rects if r.width > 3 and r.height > 3]
    if not rects:
        return []
    gap = 20
    width = max(r.width for r in rects) + 2 * gap
    height = sum(r.height + gap for r in rects) + gap
    sheet = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, width, height), False)
    sheet.clear_with(255)
    sheet.set_dpi(v.dpi, v.dpi)
    slots, y = [], gap
    for r in rects:
        sub = pymupdf.Pixmap(pymupdf.csRGB, r, False)
        sub.copy(pix, r)
        sub.set_origin(gap, y)
        sheet.copy(sub, sub.irect)
        slots.append((y, y + r.height, r))
        y += r.height + gap
    with pymupdf.open("pdf", sheet.pdfocr_tobytes(language=v.langs, tessdata=v.tessdata)) as od:
        op = od[0]
        sy = op.rect.height / height
        sx = op.rect.width / width
        words = op.get_text("words")
    per = {i: [] for i in range(len(slots))}
    for w in words:
        yc = (w[1] + w[3]) / 2 / sy
        for i, (y0, y1, _r) in enumerate(slots):
            if y0 - gap / 2 <= yc <= y1 + gap / 2:
                per[i].append((w[0] / sx, w[4]))
                break
    k = page.rect.width / pix.width
    out = []
    for i, (_y0, _y1, r) in enumerate(slots):
        if per[i]:
            text = " ".join(t for _x, t in sorted(per[i]))
            out.append(Line(text, (r.x0 * k, r.y0 * k, r.x1 * k, r.y1 * k), kind="ocr"))
    return merge_rows(out)


def _rapidocr_lines(page, v: Variant) -> list:
    from ntd_index import Line
    pix, img = _page_image(page, v.dpi, False)
    res = _rapid_engine("full", v.models)(img)
    k = page.rect.width / pix.width
    out = []
    for b, t in zip(res.boxes if res.boxes is not None else [], res.txts or []):
        if t.strip():
            x0, y0 = min(p[0] for p in b), min(p[1] for p in b)
            x1, y1 = max(p[0] for p in b), max(p[1] for p in b)
            out.append(Line(t, (x0 * k, y0 * k, x1 * k, y1 * k), kind="ocr"))
    return merge_rows(out)


def check_rapidocr(v: Variant) -> None:
    """RapidOCR целиком: модели скачивает сам RapidOCR (ModelScope); не скачались — вариант не измерен."""
    if v.engine != "rapidocr" or v.skip:
        return
    try:
        import rapidocr  # noqa: F401
    except ImportError:
        v.skip = "нет библиотеки rapidocr (tools/requirements-compare-ocr.txt)"
        return
    try:
        doc = pymupdf.open()
        page = doc.new_page(width=300, height=60)
        page.insert_htmlbox(page.rect, "<p style='font-size:20pt'>Проверка 2026</p>")
        _rapidocr_lines(page, v)                            # модели грузятся при первом распознанном тексте
    except Exception as e:                                  # не скачались — сайт закрыт и т. п.
        v.skip = f"модели RapidOCR не загрузились: {str(e)[:160]}"


# ---------------------------------------------------------------------------
# Набор страниц и правильный текст
# ---------------------------------------------------------------------------
def parse_pages(spec, n: int) -> list:
    if not spec:
        return list(range(1, n + 1))
    out = []
    for part in str(spec).split(","):
        a, _, b = part.strip().partition("-")
        out += list(range(int(a), int(b or a) + 1))
    return [p for p in out if 1 <= p <= n]


def read_truth(path: Path, pages=None) -> str:
    ext = path.suffix.lower()
    if ext == ".docx":
        import docx
        d = docx.Document(str(path))
        parts = [p.text for p in d.paragraphs]
        for t in d.tables:
            for row in t.rows:
                parts += [c.text for c in row.cells]
        return "\n".join(parts)
    if ext == ".pdf":
        with pymupdf.open(str(path)) as doc:
            nums = parse_pages(pages, len(doc))
            return "\n".join(doc[p - 1].get_text() for p in nums)
    return path.read_text(encoding="utf-8-sig")


def words(text: str) -> list:
    return [w.replace("ё", "е") for w in WORD.findall(normalize_text(text or "").lower()) if not w.isdigit() or
            len(w) <= 6]


def cer(ocr: str, truth: str) -> float:
    from rapidfuzz.distance import Levenshtein
    a = " ".join(words(ocr))
    b = " ".join(words(truth))
    return Levenshtein.distance(a, b) / max(1, len(b))


QUALITY = {   # синтетический скан: dpi сканера, наклон (градусы), размытие, шум, доля тёмных точек, качество JPEG
    "обычный": (300, 0.6, 0.6, 12, 0.0008, 70),
    "плохой": (200, 1.2, 0.9, 28, 0.003, 45),         # старый копир, серая бумага, сильное сжатие
}


def has_pillow() -> bool:
    try:
        import PIL  # noqa: F401
        return True
    except ImportError:
        return False


def synthetic_scan(page, seed: int, quality: str = "обычный"):
    """Страница текстового PDF → «скан»: серая картинка с небольшим наклоном, шумом и сжатием JPEG, как у сканера.
    Возвращает (документ с одной страницей-картинкой, правильный текст страницы)."""
    import numpy as np
    from PIL import Image, ImageFilter
    dpi, tilt, blur, noise, dots, jpeg = QUALITY.get(quality, QUALITY["обычный"])
    rng = np.random.default_rng(seed)
    pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY)
    im = Image.frombytes("L", (pix.width, pix.height), pix.samples)
    im = im.rotate(float(rng.uniform(-tilt, tilt)), resample=Image.BICUBIC, expand=False, fillcolor=255)
    im = im.filter(ImageFilter.GaussianBlur(blur))
    a = np.asarray(im, dtype=np.int16) + rng.normal(0, noise, (im.height, im.width)).astype(np.int16)
    a[rng.random(a.shape) < dots] = 0                       # тёмные точки
    im = Image.fromarray(np.clip(a, 0, 255).astype(np.uint8), "L")
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=jpeg)
    doc = pymupdf.open()
    p = doc.new_page(width=page.rect.width, height=page.rect.height)
    p.insert_image(p.rect, stream=buf.getvalue())
    truth = "\n".join(ln.text for ln in sorted(page_lines(page, _text_flags()), key=lambda l: (l.bbox[1], l.bbox[0])))
    return doc, truth


# ---------------------------------------------------------------------------
# Замер
# ---------------------------------------------------------------------------
@dataclass
class Score:
    ok_words: int = 0           # распознанных слов, которые есть в правильном тексте
    all_words: int = 0          # распознанных слов
    found: int = 0              # слов правильного текста, найденных в распознанном (только по странице / участку)
    truth_words: int = 0
    cer_sum: float = 0.0        # CER, сумма по страницам / участкам с правильным текстом той же страницы
    cer_n: int = 0
    seconds: float = 0.0
    pages: int = 0

    def add(self, other: "Score") -> None:
        for k in self.__dataclass_fields__:
            setattr(self, k, getattr(self, k) + getattr(other, k))

    def row(self) -> tuple:
        prec = self.ok_words / self.all_words if self.all_words else None
        rec = self.found / self.truth_words if self.truth_words else None
        c = self.cer_sum / self.cer_n if self.cer_n else None
        sp = self.seconds / self.pages if self.pages else None
        return prec, rec, c, sp


def score_text(text: str, truth_vocab: set, truth_text: str | None) -> Score:
    w = words(text)
    s = Score(ok_words=sum(1 for x in w if x in truth_vocab), all_words=len(w))
    if truth_text is not None:
        tw = Counter(words(truth_text))
        have = Counter(w)
        s.found = sum(min(n, have[x]) for x, n in tw.items())
        s.truth_words = sum(tw.values())
        s.cer_sum, s.cer_n = cer(text, truth_text), 1
    return s


@dataclass
class Item:
    kind: str                   # sample | synthetic | region
    name: str
    language: str = "rus"
    scores: dict = field(default_factory=dict)      # вариант → Score
    texts: dict = field(default_factory=dict)       # вариант → текст (участки и страницы сканов)
    truth: str = ""
    image: str = ""             # PNG участка (base64)
    checked: str = ""


def _page_of(file: str, pno: int, synthetic: str):
    """Страница для OCR: страница файла или синтетический скан страницы (тогда и правильный текст страницы)."""
    doc = pymupdf.open(file)
    if not synthetic:
        return doc, doc[pno - 1], None
    sdoc, truth = synthetic_scan(doc[pno - 1], seed=pno * 7919 + len(Path(file).name), quality=synthetic)
    doc.close()
    return sdoc, sdoc[0], truth


def _ocr_task(task) -> tuple:
    """Одно распознавание (для параллельной работы): (файл, стр., синтетический, вариант) → (строки, секунды)."""
    file, pno, synthetic, v = task
    doc, page, _truth = _page_of(file, pno, synthetic)
    with doc:
        t0 = time.perf_counter()
        lines = [(l.text, l.bbox) for l in ocr_lines(page, v)]
        return lines, time.perf_counter() - t0


def run(set_path: Path, variants: list, out_dir: Path, log=print, jobs: int = 1) -> tuple:
    data = tomllib.loads(set_path.read_text(encoding="utf-8"))
    base = set_path.parent

    def path_of(p):
        q = Path(p)
        return str(q if q.is_absolute() else base / q)

    live = [v for v in variants if not v.skip]
    samples, not_measured = [], []
    pillow = has_pillow()
    for s in data.get("sample", []):
        f = path_of(s["file"])
        synthetic = "" if not s.get("synthetic") else (s.get("quality") or "обычный")
        if synthetic and not pillow:
            why = "нет библиотеки Pillow (tools/requirements-compare-ocr.txt)"
            not_measured.append((s.get("name", Path(f).stem), why))
            log(f"Синтетический скан «{s.get('name', Path(f).stem)}» не измеряется: {why}")
            continue
        with pymupdf.open(f) as doc:
            samples.append((s, f, synthetic, parse_pages(s.get("pages"), len(doc))))
    regions = [(r, path_of(r["file"])) for r in data.get("region", [])]
    tasks = list(dict.fromkeys([(f, pno, syn, v.name) for _s, f, syn, pages in samples for pno in pages
                                for v in live] + [(f, int(r["page"]), "", v.name) for r, f in regions for v in live]))
    by_name = {v.name: v for v in live}
    results = {}
    log(f"Распознаваний: {len(tasks)} (вариантов {len(live)}), параллельно: {jobs}")
    if jobs > 1:
        from concurrent.futures import ProcessPoolExecutor
        with ProcessPoolExecutor(jobs) as ex:
            for t, res in zip(tasks, ex.map(_ocr_task, [(f, p, s, by_name[n]) for f, p, s, n in tasks])):
                results[t] = res
                log(f"  {Path(t[0]).name[:50]}, стр. {t[1]}{' (синт.)' if t[2] else ''}: {t[3]} — {res[1]:.1f} с")
    else:
        for t in tasks:
            results[t] = _ocr_task((t[0], t[1], t[2], by_name[t[3]]))
            log(f"  {Path(t[0]).name[:50]}, стр. {t[1]}{' (синт.)' if t[2] else ''}: {t[3]} — {results[t][1]:.1f} с")

    items = []
    for s, f, synthetic, pages in samples:
        it = Item("synthetic" if synthetic else "sample", s.get("name", Path(f).stem), s.get("language", "rus"))
        vocab = set(words(read_truth(Path(path_of(s["truth"])), s.get("truth_pages")))) if s.get("truth") else None
        for pno in pages:
            truth = None
            if synthetic:
                doc, _page, truth = _page_of(f, pno, synthetic)
                doc.close()
            page_vocab = set(words(truth)) if truth is not None else vocab
            for v in live:
                lines, sec = results[(f, pno, synthetic, v.name)]
                text = "\n".join(t for t, _b in lines)
                sc = score_text(text, page_vocab, truth) if page_vocab is not None else Score(all_words=len(words(text)))
                sc.seconds, sc.pages = sec, 1
                it.scores.setdefault(v.name, Score()).add(sc)
                if not synthetic:
                    it.texts.setdefault(v.name, []).append(f"— стр. {pno} —\n{text}")
        it.truth = "(правильный текст — документ " + Path(s["truth"]).name + ")" if s.get("truth") else ""
        items.append(it)

    for r, f in regions:
        it = Item("region", r.get("name", Path(f).stem), r.get("language", "rus"), truth=r["truth"],
                  checked=r.get("checked", ""))
        rect = pymupdf.Rect(r["rect"])
        with pymupdf.open(f) as doc:
            it.image = base64.b64encode(doc[int(r["page"]) - 1].get_pixmap(clip=rect, dpi=150).tobytes("png")
                                        ).decode("ascii")
        for v in live:
            lines, _sec = results[(f, int(r["page"]), "", v.name)]
            inside = [t for t, b in lines if rect.contains(pymupdf.Point((b[0] + b[2]) / 2, (b[1] + b[3]) / 2))]
            text = " ".join(inside)
            it.texts[v.name] = text
            it.scores[v.name] = score_text(text, set(words(r["truth"])), r["truth"])
        items.append(it)
    report = write_report(items, variants, out_dir, set_path, not_measured)
    return items, report


# ---------------------------------------------------------------------------
# Отчёт
# ---------------------------------------------------------------------------
CSS = """body{font:14px/1.45 Segoe UI,Arial,sans-serif;margin:0;color:#222}header{background:#2d4a6b;color:#fff;
padding:12px 20px}h1{font-size:20px;margin:0}.wrap{padding:16px 20px}table{border-collapse:collapse;margin:8px 0 18px}
td,th{border:1px solid #ccc;padding:3px 8px;text-align:right}th{background:#eef2f6}td:first-child,th:first-child{
text-align:left}.best{background:#d8f0d8;font-weight:bold}.note{background:#fff8e0;border:1px solid #e8d48a;
padding:8px 12px;margin:8px 0}pre{white-space:pre-wrap;background:#f7f7f7;padding:6px;margin:2px 0}mark{
background:#ffc9c9}.reg{border:1px solid #ddd;padding:8px;margin:10px 0}img{max-width:100%;border:1px solid #aaa}"""


def _fmt(x, kind):
    if x is None:
        return "—"
    return f"{x:.1f}" if kind == "s" else f"{x:.3f}"


def summary_rows(items, variants, kinds) -> list:
    rows = []
    for v in variants:
        if v.skip:
            continue
        tot = Score()
        for it in items:
            if it.kind in kinds and v.name in it.scores:
                tot.add(it.scores[v.name])
        rows.append((v.name, *tot.row()))
    return rows


def _table(rows, head) -> str:
    if not rows:
        return "<p>нет данных</p>"
    best = {}
    for k, better in ((1, max), (2, max), (3, min), (4, min)):
        vals = [r[k] for r in rows if r[k] is not None]
        best[k] = better(vals) if vals else None
    out = ["<table><tr>" + "".join(f"<th>{html.escape(h)}</th>" for h in head) + "</tr>"]
    for r in rows:
        cells = [f"<td>{html.escape(r[0])}</td>"]
        for k, kind in ((1, "p"), (2, "p"), (3, "p"), (4, "s")):
            cls = " class='best'" if r[k] is not None and r[k] == best[k] and len(rows) > 1 else ""
            cells.append(f"<td{cls}>{_fmt(r[k], kind)}</td>")
        out.append("<tr>" + "".join(cells) + "</tr>")
    return "".join(out) + "</table>"


def _marked(text: str, vocab: set) -> str:
    out, pos = [], 0
    for m in WORD.finditer(text):
        out.append(html.escape(text[pos:m.start()]))
        w = normalize_text(m.group()).lower().replace("ё", "е")
        out.append(html.escape(m.group()) if w in vocab or w.isdigit() else f"<mark>{html.escape(m.group())}</mark>")
        pos = m.end()
    out.append(html.escape(text[pos:]))
    return "".join(out)


def write_report(items, variants, out_dir: Path, set_path: Path, not_measured=()) -> Path:
    head = ["Вариант", "доля верных слов", "доля найденных слов", "CER", "с/стр."]
    parts = ["<div class='note'>Доля верных слов — сколько распознанных слов есть в правильном тексте; доля "
             "найденных слов и CER (доля ошибочных символов, меньше — лучше) — только там, где правильный текст той "
             "же страницы или участка. Время — в этом компьютере; лучшее значение — зелёным. Распознанный текст "
             "— сверять с оригиналом.</div>"]
    skipped = [(v.name, v.skip) for v in variants if v.skip] + list(not_measured)
    if skipped:
        parts.append("<p><b>Не измерены:</b> " + "; ".join(f"{html.escape(n)} — {html.escape(why)}"
                                                              for n, why in skipped) + "</p>")
    for title, kinds in (("Все страницы и участки", {"sample", "synthetic", "region"}),
                         ("Сканы (правильный текст — документ целиком)", {"sample"}),
                         ("Синтетические сканы (правильный текст — та же страница)", {"synthetic"}),
                         ("Трудные участки (переписаны по картинке)", {"region"})):
        parts.append(f"<h2>{html.escape(title)}</h2>" + _table(summary_rows(items, variants, kinds), head))
    parts.append("<h2>По документам</h2>")
    for it in items:
        rows = [(v, *sc.row()) for v, sc in it.scores.items()]
        parts.append(f"<h3>{html.escape(it.name)} <small>({html.escape(it.kind)}, {html.escape(it.language)})"
                     f"</small></h3>" + _table(rows, head))
        if it.kind == "region":
            vocab = set(words(it.truth))
            parts.append(f"<div class='reg'><img src='data:image/png;base64,{it.image}' alt=''>"
                         f"<p><b>Правильный текст</b> ({html.escape(it.checked or 'по картинке')}): "
                         f"{html.escape(it.truth)}</p>"
                         + "".join(f"<p><b>{html.escape(v)}:</b> {_marked(t, vocab)}</p>" for v, t in it.texts.items())
                         + "</div>")
        elif it.texts:
            parts.append("<details><summary>Распознанный текст</summary>" + "".join(
                f"<p><b>{html.escape(v)}</b></p><pre>{html.escape(chr(10).join(t))}</pre>"
                for v, t in it.texts.items()) + "</details>")
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / f"сравнение_OCR_{now_stamp()}.html"
    path.write_text(f"<!DOCTYPE html><html lang='ru'><head><meta charset='utf-8'><meta http-equiv="
                    f"'Content-Security-Policy' content=\"default-src 'none'; img-src data:; style-src 'unsafe-inline'\">"
                    f"<title>Сравнение OCR</title><style>{CSS}</style></head><body><header><h1>Сравнение OCR"
                    f"</h1><div>Набор: {html.escape(set_path.name)}</div></header><div class='wrap'>"
                    + "".join(parts) + "</div></body></html>", encoding="utf-8")
    return path


def main(argv=None) -> int:
    setup_console()
    ap = argparse.ArgumentParser(description="Сравнение вариантов OCR на сканах (спецификация 03, 03.4).")
    ap.add_argument("set", help="набор страниц и правильного текста (TOML)")
    ap.add_argument("--variants", nargs="+", default=DEFAULT_VARIANTS, help="варианты «модели:языки:dpi[:рамки]»")
    ap.add_argument("--config", help="файл настроек (папки tessdata и tessdata_best)")
    ap.add_argument("--tessdata-best", help="папка моделей best (вместо настройки)")
    ap.add_argument("--out", help="папка отчёта (по умолчанию — results из настроек)")
    ap.add_argument("--jobs", type=int, default=1, help="сколько распознаваний вести одновременно (по ядрам)")
    args = ap.parse_args(argv)
    st = load_settings(args.config)
    if args.tessdata_best:
        st.tessdata_best_cfg = args.tessdata_best
    fast_dir, _ = find_tessdata(st)
    best_dir, _ = find_tessdata_best(st)
    variants = [parse_variant(s, fast_dir, best_dir) for s in args.variants]
    for v in variants:
        check_rapidocr(v)
        if v.skip:
            print(f"Вариант {v.name} не измеряется: {v.skip}")
    items, report = run(Path(args.set), variants, Path(args.out) if args.out else st.results_dir, jobs=args.jobs)
    print(f"Отчёт: {report}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
