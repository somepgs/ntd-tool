# Лицензии библиотек и файлов

Что ставится вместе с программой, под какой лицензией и где это проверено. Проверено 15.12.2026 по данным
пакетов на PyPI для точных версий из `requirements.txt` и `requirements-dev.txt` и по файлам лицензий внутри
пакетов; библиотеки инструмента сравнения OCR (`tools/requirements-compare-ocr.txt`, в программу не входят) —
17.12.2026. Это сведения для разработки, а не юридическое заключение.

## Программа
«Поиск по НТД» — GNU Affero General Public License версии 3 (GNU AGPL v3), текст — [LICENSE](../LICENSE),
без правок, как на gnu.org. Строка прав: Copyright (C) 2026 авторы ntd-tool (somepgs). Решение —
[ADR 0015](decisions/0015-publichnyy-do-1-0-zatem-privatnyy.md).

## Как проверяем библиотеку
1. Лицензию берём из данных пакета на PyPI для **точной версии** (`License-Expression`, `License`,
   классификаторы `License ::`) и из файлов лицензии внутри пакета. Поле пустое или данные расходятся —
   смотрим репозиторий проекта.
2. **Подходят** (разрешают работу в коммерческой организации и сочетаются с AGPL v3): MIT, MIT-CMU, BSD-2-Clause,
   BSD-3-Clause, 0BSD, Apache-2.0, PSF-2.0, ISC, Zlib, CC0-1.0, MPL-2.0, LGPL-3.0, GPL-3.0, AGPL-3.0.
   MIT-CMU (вариант MIT, его носит Pillow) добавлена 17.12.2026: разрешает использование, изменение и
   распространение без ограничений, кроме сохранения уведомления; одобрена OSI.
3. **Стоп, решает владелец:** некоммерческие (PolyForm Noncommercial, CC BY-NC и подобные), «исходники
   открыты, но с ограничениями» (BUSL, SSPL, Elastic License, Commons Clause), только коммерческая лицензия,
   лицензия не указана у пакета с кодом. Claude не добавляет такую библиотеку, а показывает владельцу варианты.
4. Строка таблицы — на каждую **версию**: лицензия может смениться между версиями (пример — pymupdf-layout
   ниже). Обновили версию — проверили лицензию заново и поправили строку.
5. Автотест `tests/test_licenses.py` не пропустит библиотеку или версию из `requirements*.txt`, которой нет
   в таблице ниже, лишнюю строку, лицензию не из пункта 2 и слова «noncommercial», «proprietary», «PolyForm»
   и подобные в данных установленного пакета. Он же сверяет `LICENSE` с официальным текстом.

## Библиотеки
Код лицензии — обозначение SPDX ([spdx.org/licenses](https://spdx.org/licenses/)); `LicenseRef-…` — лицензия
не из списка SPDX. «Через» — какая библиотека её требует.

| Библиотека | Версия | Код лицензии | Где проверено (PyPI, данные версии) | Зачем |
|---|---|---|---|---|
| pymupdf | 2.2 | AGPL-3.0 OR LicenseRef-Artifex-Commercial | License: «Dual Licensed - GNU AFFERO GPL 3.0 or Artifex Commercial License»; в пакете — текст AGPL v3 | PDF: текст, таблицы, OCR; с версии 2.0 внутри — код бывших pymupdf-layout и pymupdf4llm |
| pymupdf-layout | 2.2 | нет (пустой пакет) | пакет без кода: только описание «This is an empty package that is required by pymupdf-2.x»; код — в pymupdf 2.2 | через pymupdf |
| pymupdf4llm | 2.2 | нет (пустой пакет) | пакет без кода, как pymupdf-layout | через pymupdf |
| snowballstemmer | 3.2.1 | BSD-3-Clause | License: BSD-3-Clause | основы слов |
| pymorphy3 | 2.0.6 | MIT | License: MIT license; классификатор MIT | формы слова |
| pymorphy3-dicts-ru | 2.4.417150.4580142 | MIT | License: MIT license; словарь собран из данных OpenCorpora — см. примечание 2 | словарь форм слова, через pymorphy3 |
| dawg2-python | 0.9.0 | MIT | License: MIT | через pymorphy3 |
| setuptools | 84.2.1 | MIT | License-Expression: MIT | через pymorphy3 (Python 3.12–3.14) |
| rapidfuzz | 3.14.7 | MIT | License-Expression: MIT | подсказки при опечатках |
| openpyxl | 3.1.5 | MIT | License: MIT | Excel |
| et-xmlfile | 2.0.0 | MIT | License: MIT | через openpyxl |
| python-docx | 1.2.0 | MIT | License: MIT | Word (DOCX) |
| xlrd | 2.0.2 | BSD-3-Clause AND LicenseRef-BSD-4-Clause-Giffin | License: BSD; классификатор «BSD License»; файл LICENSE в пакете — две лицензии, см. примечание 4 | Excel .xls (спецификация 12) |
| lxml | 6.2.1 | BSD-3-Clause | License: BSD-3-Clause | через python-docx |
| typing-extensions | 4.16.0 | PSF-2.0 | License-Expression: PSF-2.0 | через python-docx |
| onnxruntime | 1.32.0 | MIT | License: MIT License; классификатор MIT | через pymupdf |
| flatbuffers | 26.12.11 | Apache-2.0 | License: Apache 2.0; файл LICENSE | через onnxruntime |
| protobuf | 7.37.0 | BSD-3-Clause | License: BSD-3-Clause | через onnxruntime |
| packaging | 26.4 | Apache-2.0 OR BSD-2-Clause | License-Expression: Apache-2.0 OR BSD-2-Clause | через onnxruntime |
| numpy | 2.4.6 | BSD-3-Clause AND 0BSD AND MIT AND Zlib AND CC0-1.0 | License-Expression — то же | напрямую (рамки таблиц на сканах, спецификация 03) и через pymupdf, onnxruntime (Python 3.11) |
| numpy | 2.5.5 | BSD-3-Clause AND 0BSD AND MIT AND Zlib AND CC0-1.0 | License-Expression — то же | напрямую (рамки таблиц на сканах, спецификация 03) и через pymupdf, onnxruntime (Python 3.12–3.14) |
| networkx | 3.6.1 | BSD-3-Clause | License-Expression: BSD-3-Clause | через pymupdf (Python 3.11) |
| networkx | 3.7 | BSD-3-Clause | License-Expression: BSD-3-Clause | через pymupdf (Python 3.12–3.14) |
| psutil | 7.2.2 | BSD-3-Clause | License: BSD-3-Clause | через pymupdf |
| pyyaml | 6.0.4 | MIT | License: MIT | через pymupdf |
| tabulate | 0.10.0 | MIT | License-Expression: MIT | через pymupdf |
| pytest | 9.2.0 | MIT | License-Expression: MIT | только автотесты |
| iniconfig | 2.3.1 | MIT | License-Expression: MIT | только автотесты, через pytest |
| pluggy | 1.7.0 | MIT | License: MIT | только автотесты, через pytest |
| pygments | 2.21.0 | BSD-2-Clause | License-Expression: BSD-2-Clause | только автотесты, через pytest |
| colorama | 0.4.6 | BSD-3-Clause | классификатор «BSD License»; файл LICENSE.txt — BSD из трёх условий | только автотесты на Windows, через pytest |
| xlwt | 1.3.0 | BSD-3-Clause AND LicenseRef-BSD-4-Clause-Kiseliov | License: BSD; классификатор «BSD License»; docs/licenses.rst в исходниках — см. примечание 4 | только автотесты: пишет вымышленные .xls |
| rapidocr | 3.10.1 | Apache-2.0 | License-Expression: Apache-2.0 | только инструмент сравнения OCR (спецификация 03, 03.4) |
| opencv-python-headless | 5.1.0.95 | Apache-2.0 | License: Apache 2.0; классификатор Apache; внутри — сторонние библиотеки, см. примечание 5 | только инструмент сравнения OCR, через rapidocr |
| pillow | 13.0.0 | MIT-CMU | License-Expression: MIT-CMU | только инструмент сравнения OCR, через rapidocr; синтетические сканы |
| shapely | 2.2.0 | BSD-3-Clause | License-Expression: BSD-3-Clause | только инструмент сравнения OCR, через rapidocr |
| pyclipper | 1.4.0 | MIT | License: MIT; классификатор MIT | только инструмент сравнения OCR, через rapidocr |
| omegaconf | 2.4.0 | BSD-3-Clause | классификатор «BSD License»; файл LICENSE в пакете — BSD из трёх условий | только инструмент сравнения OCR, через rapidocr |
| six | 1.17.0 | MIT | License: MIT | только инструмент сравнения OCR, через rapidocr |
| tqdm | 4.70.2 | MPL-2.0 AND MIT | License: MPL-2.0 AND MIT | только инструмент сравнения OCR, через rapidocr |
| colorlog | 6.12.0 | MIT | License: MIT License; классификатор MIT | только инструмент сравнения OCR, через rapidocr |
| requests | 2.34.2 | Apache-2.0 | License: Apache-2.0; классификатор Apache | только инструмент сравнения OCR, через rapidocr (скачивает модели) |
| urllib3 | 2.8.1 | MIT | License-Expression: MIT | только инструмент сравнения OCR, через requests |
| idna | 3.22 | BSD-3-Clause | License-Expression: BSD-3-Clause | только инструмент сравнения OCR, через requests |
| charset-normalizer | 3.5.3 | MIT | License: MIT | только инструмент сравнения OCR, через requests |
| certifi | 2026.11.20 | MPL-2.0 | License: MPL-2.0; классификатор MPL 2.0 | только инструмент сравнения OCR, через requests |

**Примечания**
1. **PyMuPDF, pymupdf-layout, pymupdf4llm.** У pymupdf-layout лицензия менялась (PyPI): 1.26.6 —
   «Commercial license. See artifex.com for details.»; 1.27.2.3 и 1.28.0 — «Dual Licensed - Polyform
   Noncommercial or Artifex Commercial License»; 1.28.2 — «Dual Licensed - GNU AFFERO GPL 3.0 or Artifex
   Commercial License»; другие версии 1.x не проверялись. С PyMuPDF 2.0 код layout и 4llm входит в сам
   pymupdf («PyMuPDF now includes PyMuPDF Layout and PyMuPDF4LLM by default», changes.txt PyMuPDF,
   версия 2.0), а пакеты pymupdf-layout и pymupdf4llm 2.x пустые. pymupdf4llm 0.2.9 и 1.27.2.3 —
   «Dual Licensed - GNU AFFERO GPL 3.0 or Artifex Commercial License». Некоммерческой лицензии
   в закреплённых версиях нет; pymupdf-layout версий 1.x не ставить (пункт 3).
2. **Словарь pymorphy3-dicts-ru.** Пакет — MIT. Данные собраны из OpenCorpora (`source: opencorpora.org`
   в `meta.json` пакета). В исходниках сайта OpenCorpora: «Корпус будет доступен бесплатно и в полном объёме
   (под лицензией CC-BY-SA)» (репозиторий OpenCorpora/opencorpora, `templates/static/about.tpl`). Версию
   CC BY-SA подтвердить не удалось: сайт opencorpora.org сейчас не открывается. CC BY-SA не запрещает
   коммерческое использование, но требует указывать авторство и распространять переделки данных на тех же
   условиях.
3. **pymupdf (внутри — библиотека MuPDF) и onnxruntime** содержат сторонние библиотеки; их лицензии —
   в файлах внутри пакетов. Отдельно не проверялись.
4. **xlrd и xlwt — «BSD» с оговоркой.** В файле LICENSE пакета xlrd 2.0.2 две лицензии: основная — BSD из трёх
   условий (Stephen John Machin, Lingfo Pty Ltd), и «некоторая более ранняя работа» — David Giffin (2001), старая
   BSD с пунктами «All advertising materials mentioning features or use of this software must display the
   following acknowledgment» и «Redistributions of any form whatsoever must retain the following
   acknowledgment». В модулях `formula.py`, `formatting.py`, `compdoc.py`, `xldate.py` написано, что из этой
   работы в них ничего нет; про остальные модули — не написано. У xlwt 1.3.0 так же: основная — BSD из трёх
   условий (Machin), xlwt выросла из pyExcelerator — Roman V. Kiseliov (2005), старая BSD с теми же двумя
   пунктами (`docs/licenses.rst` в исходниках). Фонд свободного ПО считает такую BSD («с пунктом о рекламе»)
   несовместимой с GNU GPL; это важно при совместном распространении. Программа xlrd и xlwt не распространяет:
   они ставятся с PyPI, xlwt — только для автотестов. Не из списка пункта 2 — решал владелец: на карточке
   решения 15.12.2026 выбрал «Оставить xlrd с оговоркой». Тест лицензий принимает эту оговорку только для xlrd
   и xlwt. Раздавать программу вместе с xlrd на сторону — только после консультации юриста.
5. **Инструмент сравнения OCR** (`tools/requirements-compare-ocr.txt`) в программу не входит и на рабочий ПК
   не ставится: он нужен Claude, чтобы выбрать OCR по цифрам (спецификация 03, 03.4; `rapidocr` с зависимостями
   владелец разрешил только для него 16.12.2026). Пакет opencv-python-headless содержит готовые сторонние
   библиотеки (в том числе FFmpeg — LGPL-2.1, libgfortran — GPL с исключением для программ), их лицензии —
   в `LICENSE-3RD-PARTY.txt` внутри пакета. Отдельно не проверялись: инструмент не распространяется.

## Файлы в репозитории
| Файлы | Лицензия | Где проверено |
|---|---|---|
| `tessdata/*.traineddata` | Apache-2.0 | `tessdata/LICENSE`, `tessdata/README_tessdata.txt` (источник — tesseract-ocr/tessdata_fast) |
| модели `tessdata_best` (rus, kaz, eng; в репозитории их нет — `ntd_check.py --download-tessdata best` скачивает их в `C:\ai\models\tessdata_best`) | Apache-2.0 | файл `LICENSE` выпуска 4.1.0 tesseract-ocr/tessdata_best (скачивается вместе с моделями) |
| остальные файлы | AGPL v3 | `LICENSE` |
