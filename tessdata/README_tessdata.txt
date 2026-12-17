Файлы языков для распознавания сканов (OCR):
  rus.traineddata — русский, kaz.traineddata — казахский, eng.traineddata — английский.

Источник: https://github.com/tesseract-ocr/tessdata_fast — официальные «быстрые» модели Tesseract.
Лицензия: Apache License 2.0 — текст в файле LICENSE в этой папке.

Более точные, но примерно в 3 раза более медленные модели (tessdata_best) скачиваются командой
    python ntd_check.py --download-tessdata best
в папку C:\ai\models\tessdata_best (настройка [ocr] tessdata_best), а не сюда: эта папка остаётся с моделями fast —
запасной вариант. Вручную: https://github.com/tesseract-ocr/tessdata_best, выпуск 4.1.0. Какие модели работают —
настройка [ocr] models (fast или best).
