Файлы языков для распознавания сканов (OCR):
  rus.traineddata — русский, kaz.traineddata — казахский, eng.traineddata — английский.

Источник: https://github.com/tesseract-ocr/tessdata_fast — официальные «быстрые» модели Tesseract.
Лицензия: Apache License 2.0 — текст в файле LICENSE в этой папке.

Более точные, но в 2–3 раза более медленные модели (tessdata_best) можно скачать командой
    python ntd_check.py --download-tessdata best
или вручную со страницы https://github.com/tesseract-ocr/tessdata_best (положить файлы сюда же).
