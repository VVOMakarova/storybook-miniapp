# Ключи профиля требований и `overrides.json`

`overrides.json` — это плоский словарь `{ключ: значение}`. Значение-список означает, что допустимо любое из перечисленных значений; при исправлении используется первое. Ключи с префиксом `aref:` задают требования к автореферату. `_sources` хранит источник каждого ключа, `_notes` — требования, которые не выражаются ключами.

## Страница
| Ключ | Тип / значения | Пример формулировки в методичке |
|---|---|---|
| `page.width_mm`, `page.height_mm` | число, мм | «формат А4» → 210 / 297 |
| `page.margin_left_mm` | число, мм | «левое поле — 30 мм» → 30 |
| `page.margin_right_mm` | число, мм | «правое — 15 мм» → 15 |
| `page.margin_top_mm`, `page.margin_bottom_mm` | число, мм | «верхнее и нижнее — 20 мм» → 20 |
| `page_numbers.position` | `top` \| `bottom` | «номер страницы внизу» → `bottom` |
| `page_numbers.alignment` | `center` \| `right` \| `left` | «по центру» → `center` |
| `page_numbers.title_hidden` | `true` \| `false` | «на титульном листе номер не ставится» → `true` |

## Основной текст
| Ключ | Тип / значения | Пример |
|---|---|---|
| `body.font_name` | строка | «Times New Roman» |
| `body.font_size_pt` | число или список | «14 пт» → 14; «12–14 пт» → [14, 13, 12] |
| `body.line_spacing` | множитель | «полуторный» → 1.5; «одинарный» → 1.0 |
| `body.first_line_indent_cm` | число, см | «абзацный отступ 1,25 см» → 1.25 |
| `body.alignment` | `justify` \| `left` | «выравнивание по ширине» → `justify` |
| `body.space_before_pt`, `body.space_after_pt` | число, пт | «без интервалов между абзацами» → 0 |

## Заголовки и структура
| Ключ | Тип / значения | Пример |
|---|---|---|
| `headings.trailing_period` | `false` | «точку в конце заголовка не ставят» |
| `headings.level1_case` | `upper` \| `as_is` | «названия глав — прописными буквами» → `upper` |
| `headings.level1_alignment` | `center` \| `left` | «заголовки глав — по центру» |
| `headings.chapter_new_page` | `true` \| `false` | «каждая глава начинается с новой страницы» |
| `headings.chapter_prefix` | `ГЛАВА` \| `none` | «Глава 1. Название» → `ГЛАВА` |
| `structure.toc_title` | строка или список | «ОГЛАВЛЕНИЕ» |

## Рисунки, таблицы
| Ключ | Тип / значения | Пример |
|---|---|---|
| `captions.figure_label` | `Рисунок` \| `Рис.` | «Рисунок 1.1 – Название» → `Рисунок` |
| `captions.figure_separator` | `–` \| `.` \| `:` | «через тире» → `–` |
| `captions.figure_alignment` | `center` \| `left` | |
| `captions.figure_numbering` | `chapter` \| `through` | «нумерация в пределах главы» → `chapter` |
| `captions.table_label` | `Таблица` | |
| `captions.table_separator` | `–` | |
| `captions.table_alignment` | `left` \| `right` \| `center` | «слово „Таблица“ справа» → `right` |
| `captions.table_numbering` | `chapter` \| `through` | |

## Список литературы и ссылки
| Ключ | Тип / значения | Пример |
|---|---|---|
| `bibliography.heading` | строка или список | «СПИСОК ЛИТЕРАТУРЫ» |
| `bibliography.order` | `alphabetical` \| `citation_or_other` | «в алфавитном порядке» → `alphabetical`; «в порядке упоминания» → `citation_or_other` |
| `bibliography.separator_style` | `dot_dash` \| `dot` | «разделитель точка и тире» → `dot_dash` |
| `bibliography.city_style` | `full` \| `abbrev` | «Москва» → `full`; «М.» → `abbrev` |
| `bibliography.electronic_marker` | `Текст : электронный` \| `[Электронный ресурс]` | если методичка ещё требует «[Электронный ресурс]», так и указывайте |
| `citations.style` | `brackets` \| `footnotes` | «подстрочные ссылки» → `footnotes` |
| `citations.with_pages` | `true` \| `false` | «с указанием страниц» → `true` |

## Автореферат и публикации
| Ключ | Тип / значения | Пример |
|---|---|---|
| `autoreferat.max_chars` | число знаков с пробелами | «объём до 1,5 п. л.» → 60000 (1 а. л. = 40 000 знаков) |
| `publications.min_vak` | число | обычно не задаётся: берётся из Положения по `field_group` |
| `aref:<любой ключ>` | — | `aref:body.font_size_pt: 12`, `aref:body.line_spacing: 1.0`, `aref:page.width_mm: 148` (брошюра А5) |

## Как переводить формулировки
- Требование в виде диапазона («кегль 12–14») записывайте списком: [14, 13, 12]. Первым ставьте значение, к которому приводить при исправлении (обычно то, что в образцах).
- «Поля: левое 30, правое 10, верхнее 20, нижнее 20» — это четыре отдельных ключа.
- «Оформление списка литературы по ГОСТ Р 7.0.100-2018»: ключ не нужен, это значение по умолчанию.
- Не записывайте ключ, если требование сформулировано неоднозначно. Отметьте это в `_notes` и скажите пользователю.
- В `_sources` указывайте документ и пункт: так пользователь увидит в отчёте, откуда требование.
