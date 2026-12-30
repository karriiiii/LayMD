---
name: laymd
description: >-
  Create, edit, validate, pack, unpack, and import Microsoft Word (.docx) documents
  via Layout Markdown (lmd / laymd). Use when generating structured DOCX reports
  (including GOST / ГОСТ formatting), editing existing .docx files while preserving
  original Word layout (--preserve-word), converting between Markdown/YAML/LaTeX
  formulas and native Office Math (OMML), or inspecting document structure with lmd outline.
---

# LayMD (Layout Markdown)

`lmd` собирает редактируемые `.docx` из папки проекта или ZIP-архива `.lmd` (Markdown + YAML + LaTeX → нативный Office Math OMML) и импортирует Word-документы обратно в проект без установленного Word или LibreOffice.

## Установка и вызов

Проверьте наличие CLI:

```shell
lmd --version
```

Если команда не найдена, установите пакет (дистрибутив на PyPI называется `laymd`, CLI и модуль — `lmd`):

```shell
pip install laymd
```

Также доступен запуск через `python -m lmd` (удобно, если каталог скриптов не в `PATH`).

## Команды CLI

```shell
lmd init <folder>
lmd outline <folder_or_lmd> [--json]
lmd validate <folder_or_lmd>
lmd build <folder_or_lmd> -o <output.docx>
lmd pack <folder> -o <archive.lmd>
lmd unpack <archive.lmd> <folder>
lmd import-docx <input.docx> -o <folder_or_lmd> [--preserve-word] [--simplify-styles] [--compact]
lmd portable <folder_or_lmd> -o <folder_or_lmd>
```

- `build` и `pack` автоматически выполняют `validate`. При ошибке код возврата равен `1`.
- Явный путь `-o out.docx` перезаписывает целевой файл.
- Python API: `from lmd import LmdError, Project, build, import_docx, load_project, make_portable, outline, pack, render, unpack`.

## Три основных сценария

### 1. Новый документ с нуля
```shell
lmd init report
# Отредактируйте report/manifest.yaml, report/layout.yaml, cells/*.md, cells/*.yaml, assets/*
lmd validate report
lmd build report -o output/report.docx
```

### 2. Точечная правка существующего `.docx` с сохранением вёрстки
```shell
lmd import-docx input.docx -o work --preserve-word
# Правьте cells/*.md, cells/*.yaml, .tex, заменяйте изображения в assets/,
# добавляйте/удаляйте/переставляйте ячейки или меняйте role/layout.yaml.
# Нетронутые ячейки сохраняют исходный XML Word (гибридный word-layout v3).
lmd validate work
lmd build work -o output/result.docx
```

### 3. Рефакторинг или полный рестайл существующего `.docx`
```shell
lmd import-docx input.docx -o work --simplify-styles --compact
# Или отвяжите ранее импортированный проект с --preserve-word от XML Word:
lmd portable raw -o work
lmd validate work
lmd build work -o output/result.docx
```

## Экономия контекста

- При работе с незнакомым проектом сначала запускайте `lmd outline <folder_or_lmd> --json` вместо чтения всех файлов.
- Объединяйте связные абзацы, подзаголовки и формулы внутри одной ячейки `text` (Markdown), а не дробите документ на десятки мелких файлов.
- При импорте для рестайла используйте `--simplify-styles --compact`: это устраняет шум стилей в `layout.yaml` и инлайнит короткие тексты в `manifest.yaml`.

## Схема `manifest.yaml`

Все текстовые файлы — UTF-8. Пути — относительно корня проекта через `/`.

```yaml
schema_version: 1
math: true
meta:
  title: 'Название'
  author: 'Автор'
  subject: 'Тема'
  keywords: 'ключевые слова'
  description: 'Описание'
  language: 'ru-RU'
  date: 2026-12-15   # ISO 8601
layout: ./layout.yaml
default_page_layout: default
# word_layout: true  # выставляет import-docx --preserve-word
cells:
  - id: intro
    type: text
    page_layout: default              # опционально; действует до следующей смены
    new_section: false                # опционально; новый раздел с тем же page_layout
    role: body                        # опционально; переопределяет стиль блоков ячейки
    bookmarks: [ch_intro]             # опционально; 1..40 символов \w, уникально
    numbering: {id: chapters, level: 1}  # опционально; level 1..9
    source: cells/01_intro.md         # ИЛИ content: "..." (ровно одно)

  - id: eq_main
    type: formula
    latex: '\frac{1}{n}\sum_{i=1}^{n}{x_i}'  # ИЛИ source: cells/eq.tex (без $)
    align: center                            # left | center | right

  - id: fig_1
    type: image
    source: assets/chart.png          # PNG, JPG или JPEG
    width_percent: 88                 # ИЛИ width_cm: 12.0 (ровно одно)
    align: center                     # left | center | right
    caption: 'Подпись рисунка'
    alt_text: 'Описание'              # опционально

  - id: tbl_1
    type: table
    page_layout: a4_landscape
    source: cells/table.yaml          # ИЛИ data: { ... } (ровно одно)
    caption: 'Подпись таблицы'
    repeat_header: true               # по умолчанию true

  - id: col_break
    type: page_break
    kind: column                      # page (по умолчанию) | column
```

Markdown в `text`: заголовки `#`–`###` (H4–H6 наследуют H3), `**жирный**`, `*курсив*`, `~~зачёркнутый~~`, `` `код` ``, `<u>подчёркнутый</u>`, `<sup>верх</sup>`, `<sub>низ</sub>`, вложенные списки, цитаты `>`, блоки кода, ссылки `[к разделу](#ch_intro)` и `http`/`https`/`mailto`. Изображения вставляются ячейкой `type: image`, не `![](...)`. Пустая строка `content: ''` создаёт пустой абзац. `block_roles: [null, quote, null]` задаёт роли по позициям блоков верхнего уровня.

## Схема `layout.yaml`

Встроенный пресет: `extends: presets/gost_basic.yaml` (зоны `default`, `front_matter`, `a4_landscape`, `a3_landscape`; роли `body`, `h1`, `h2`, `h3`, `code`, `quote`, `table_header`, `table_cell`, `caption`).

```yaml
schema_version: 1
extends: presets/gost_basic.yaml
page_layouts:
  default:
    size: A4                  # A4 | A3 | Letter | Legal | custom
    orientation: portrait     # portrait | landscape
    start_type: new_page      # new_page | continuous | new_column | even_page | odd_page
    margins_mm: {top: 20, bottom: 20, left: 30, right: 15}
    gutter_mm: 0
    header_text: ''
    header_align: left        # left | center | right
    footer_text: ''
    footer_align: left
    header_distance_mm: 12.7
    footer_distance_mm: 12.7
    page_number:
      show: true
      align: center           # left | center | right
      position: bottom        # top | bottom
      start_at: null          # int >= 0 или null
      format: decimal         # decimal | decimalZero | upperRoman | lowerRoman | upperLetter | lowerLetter
      text_offset: null
  two_col:
    size: A4
    columns: {count: 2, gap_mm: 10, separator: true}
    # либо items: [{width_mm: 70, gap_mm: 10}, {width_mm: 90}]

block_rules:
  body:
    font: Times New Roman
    size_pt: 14
    color_hex: '000000'       # обязательно в кавычках
    align: justify            # left | center | right | justify
    line_spacing: 1.5
    line_spacing_rule: multiple  # multiple | exact | at_least
    left_indent_cm: 0
    right_indent_cm: 0
    first_line_indent_cm: 1.25
    character_spacing_pt: 0
    space_before_pt: 0
    space_after_pt: 0
    page_break_before: false
    keep_with_next: false
    keep_together: false
    widow_control: null
    outline_level: null       # 1..9 или null
    tab_stops: []             # [{position_cm: 15, align: right, leader: dots}]
  formula:
    font: Cambria Math
    size_pt: 14
    align: center
    first_line_indent_cm: 0
    line_spacing: 1

numbering:
  chapters:
    - {template: '%1.', format: decimal, start: 1, suffix: space}
    - {template: '%1.%2.', format: decimal, start: 1, suffix: space}

captions:
  table: {template: 'Таблица {index} – {title}', position: above}
  figure: {template: 'Рисунок {index} – {title}', position: below}
```

## Таблицы (`cells/*.yaml` или `data:`)

```yaml
align: center                 # left | center | right
width_percent: 100            # ИЛИ width_cm
border_width_pt: 0.5          # 0..12; 0 отключает границы
border_color_hex: '000000'    # 6 hex-цифр в кавычках или 'auto'
col_widths_percent: [20, 40, 40]  # сумма строго 100
col_aligns: [left, center, right]
row_heights_pt: [24, 18, null]        # длина == len(headers) + len(rows)
row_height_rules: [at_least, at_least, null]  # auto | at_least | exact
headers:
  - - {text: 'Показатель', rowspan: 2, background_hex: 'D9E2EC', bold: true}
    - {text: 'Значения', colspan: 2, align: center, background_hex: 'D9E2EC'}
  - - {text: 'План', background_hex: 'D9E2EC'}
    - {text: 'Факт', background_hex: 'D9E2EC'}
rows:
  - ['Выручка', 100, {text: 120, bold: true, background_hex: 'F2F6FA', align: right}]
```

Поля ячейки таблицы: `text`, `colspan`, `rowspan`, `role`, `align`, `vertical_align` (`top`/`center`/`bottom`), `background_hex`, `hidden_borders` (`top`/`left`/`bottom`/`right`), `bold`, `italic`, `underline`.

## Формулы Office Math (LaTeX → OMML)

- В Markdown и ячейках таблиц: `$...$` (строчная) и `$$...$$` (блочная).
- В ячейке `type: formula` и файлах `.tex`: только тело выражения без `$`.
- Используйте одинарные кавычки в YAML (`'\frac{a}{b}'`), чтобы не экранировать `\`.
- Поддерживаются: `\frac`, `\sqrt`, `x_i`, `x^2`, `\sum`, `\prod`, `\int`, греческие буквы, `\le`/`\ge`/`\ne`/`\pm`/`\cdot`/`\times`, функции (`\sin`, `\cos`, `\log`, `\lim` и др.), `\left`/`\right`, акценты (`\bar`, `\hat`, `\vec`, `\tilde`), `\text{...}`, `\mathrm{...}`, `\mathbf{...}`, окружения `matrix`, `pmatrix`, `bmatrix`, `cases`, `aligned`.
- Аргументы из нескольких символов оборачивайте в `{...}`. Буквальный доллар при `math: true`: `\$`.

## Частые ошибки валидации Pydantic

1. `color_hex`, `background_hex`, `border_color_hex` всегда берите в кавычки (`'000000'`, `'D9E2EC'`), иначе YAML парсит их как числа.
2. Числовые `id` ячеек берите в кавычки (`id: '1'`).
3. Позиции, занятые объединёнными ячейками (`colspan`/`rowspan`), в следующих строках/столбцах пропускаются.
4. Длина `row_heights_pt` и `row_height_rules` должна строго равняться `len(headers) + len(rows)`.
5. Указывайте ровно одно из `source`/`content` (`source`/`data`, `source`/`latex`, `width_cm`/`width_percent`).
6. Неизвестные ключи запрещены (`extra="forbid"`). Поле `formatting` удалено в `0.5.0`.
