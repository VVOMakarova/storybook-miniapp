"""Проверки диссертации, автореферата и списка публикаций.

Каждая находка — словарь:
  id, doc, category, severity, found, expected, rule, fix ('auto' | 'llm' | 'manual'),
  how (что сделать), examples [{para, loc, snippet}], count
"""
import datetime
import difflib
import re
from collections import Counter, defaultdict

from docx.oxml.ns import qn

import biblio
from docxlib import (CHAPTER_RE, NUMHEAD_RE, FIG_CAP_RE, TAB_CAP_RE, PAGE_TAIL_RE, has_drawing, has_math,
                     known_l1, norm_heading, page_break_at_start, field_instructions, para_text, M_NS)
from vakprofile import human, LABELS

CRIT = "критично"
MAJOR = "существенно"
REC = "рекомендация"
MANUAL = "проверить вручную"
SEV_ORDER = {CRIT: 0, MAJOR: 1, REC: 2, MANUAL: 3}

DOC_NAMES = {"dissertation": "Диссертация", "autoreferat": "Автореферат", "publications": "Список публикаций", "cross": "Согласованность документов"}

FIO_RE = re.compile(r"^[А-ЯЁ][а-яё]+(?:-[А-ЯЁ][а-яё]+)?\s+[А-ЯЁ][а-яё]+\s+[А-ЯЁ][а-яё]+(?:\s+(?:оглы|кызы|улы))?$")
INITIALS_NAME_RE = re.compile(r"([А-ЯЁ][а-яё]+(?:-[А-ЯЁ][а-яё]+)?\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.|[А-ЯЁ]\.\s?[А-ЯЁ]\.\s?[А-ЯЁ][а-яё]+|[А-ЯЁ][а-яё]+\s+[А-ЯЁ][а-яё]+\s+[А-ЯЁ][а-яё]+(?:вич|вна|ична|чна|ич))")
SPEC_NEW_RE = re.compile(r"(?<![\d.])(\d\.\d{1,2}\.\d{1,2})(?![\d])")
SPEC_OLD_RE = re.compile(r"(?<![\d.])(\d{2}\.\d{2}\.\d{2})(?![\d.])")
DEGREE_RE = re.compile(r"(диссертаци\w*|автореферат\w*)[^.]{0,40}?соискани\w+\s+уч[её]н\w+\s+степени\s+(кандидата|доктора)\s+([а-яё\-\s]+?)\s*наук", re.I)

INTRO_REQUIRED = [
    ("Актуальность темы исследования", r"актуальн"),
    ("Степень разработанности темы", r"степен\w*\s+(научной\s+)?(разработанност|изученност)|разработанност\w*\s+(темы|проблемы)|изученност\w*\s+(темы|проблемы)"),
    ("Цель исследования", r"\bцел[ьи]\b|\bцелью\b"),
    ("Задачи исследования", r"\bзадач"),
    ("Научная новизна", r"новизн"),
    ("Теоретическая значимость", r"теоретическ\w+\s+(и\s+практическ\w+\s+)?значимост"),
    ("Практическая значимость", r"практическ\w+\s+значимост|(теоретическ\w+\s+и\s+)?практическ\w+\s+значимост"),
    ("Методология и методы исследования", r"методолог|метод\w*\s+исследован"),
    ("Положения, выносимые на защиту", r"положени\w+[^.]{0,40}выносим|выносятся\s+следующие|на\s+защиту\s+выносятся|выносимые\s+на\s+защиту"),
    ("Степень достоверности результатов", r"достоверност"),
    ("Апробация результатов", r"апробаци"),
]
INTRO_RECOMMENDED = [
    ("Объект исследования", r"объект\w*\s+(диссертационного\s+)?исследован"),
    ("Предмет исследования", r"предмет\w*\s+(диссертационного\s+)?исследован"),
    ("Соответствие паспорту научной специальности", r"паспорт\w*\s+(научной\s+)?специальност"),
    ("Личный вклад автора", r"личн\w+\s+вклад"),
    ("Публикации по теме", r"публикаци|опубликован"),
    ("Структура и объём работы", r"структур\w+\s+и\s+объ[её]м|объ[её]м\s+и\s+структур|структура\s+(работы|диссертации)"),
]
BACK_COVER = [
    ("Где выполнена работа («Работа выполнена в …»)", r"работа\s+выполнена"),
    ("Научный руководитель", r"научн\w+\s+руководител|научн\w+\s+консультант"),
    ("Официальные оппоненты", r"официальн\w+\s+оппонент"),
    ("Ведущая организация", r"ведущ\w+\s+организаци"),
    ("Дата, время и место защиты («Защита состоится …»)", r"защита\s+(диссертации\s+)?состоится"),
    ("Где можно ознакомиться с диссертацией", r"ознакомиться"),
    ("Дата рассылки («Автореферат разослан …»)", r"автореферат\s+разослан"),
    ("Учёный секретарь диссертационного совета", r"уч[её]н\w+\s+секретар"),
]
COMMON_ABBR = {"РФ", "СССР", "США", "ООН", "ВАК", "ГОСТ", "ФЗ", "ЕС", "ВВП", "НИР", "НИОКР", "ООО", "ОАО", "ПАО", "АО", "ЗАО",
               "ДНК", "РНК", "ЭВМ", "ИТ", "СМИ", "МВФ", "ВТО", "ВОЗ", "МГУ", "РАН", "СПБГУ", "ЦБ", "ГК", "УК", "КоАП", "НК",
               "ТК", "ГПК", "АПК", "РСФСР", "ЮНЕСКО", "НАТО", "ЕАЭС", "СНГ", "ИНН", "ОКВЭД", "ВУЗ", "РИНЦ", "DOI", "URL", "ISBN", "ISSN"}
NUM_WORDS = {"один": 1, "одна": 1, "две": 2, "два": 2, "три": 3, "четыре": 4, "пять": 5, "шесть": 6, "семь": 7, "восемь": 8,
             "девять": 9, "десять": 10, "одиннадцать": 11, "двенадцать": 12, "тринадцать": 13, "четырнадцать": 14,
             "пятнадцать": 15, "шестнадцать": 16, "семнадцать": 17, "восемнадцать": 18, "девятнадцать": 19, "двадцать": 20}
VAK_MARK_RE = re.compile(r"ВАК|рецензируем|перечн|Scopus|Web\s+of\s+Science|WoS|RSCI|К1|К2|К3|K1|K2|K3", re.I)


class Findings:
    def __init__(self, doc):
        self.doc = doc
        self.items = []

    def add(self, category, severity, found, expected="", rule="", fix="manual", how="", paras=None, model=None, count=None, where=""):
        examples = []
        if paras:
            for p in paras[:5]:
                examples.append({"para": p.idx, "loc": p.loc(), "snippet": p.snippet()})
        self.items.append({
            "doc": self.doc, "category": category, "severity": severity, "found": found,
            "expected": expected, "rule": rule, "fix": fix, "how": how,
            "examples": examples, "count": count if count is not None else (len(paras) if paras else None),
            "where": where,
        })


def _cnt(n, forms=("абзац", "абзаца", "абзацев")):
    n10, n100 = n % 10, n % 100
    f = forms[0] if n10 == 1 and n100 != 11 else (forms[1] if 2 <= n10 <= 4 and not 12 <= n100 <= 14 else forms[2])
    return f"{n} {f}"


# =================================================================== параметры страницы
def check_page_setup(m, prof, F):
    secs = m.doc.sections
    bad_size, bad_margin, landscape = [], defaultdict(list), []
    for i, s in enumerate(secs):
        if s.page_width is None or s.page_height is None:
            continue
        w, h = s.page_width.mm, s.page_height.mm
        if w > h:
            landscape.append(i + 1)
            w, h = h, w
        if not (prof.ok("page.width_mm", w) and prof.ok("page.height_mm", h)):
            bad_size.append((i + 1, round(w), round(h)))
        if s.page_width.mm > s.page_height.mm:
            continue
        for key, val in (("page.margin_left_mm", s.left_margin), ("page.margin_right_mm", s.right_margin),
                         ("page.margin_top_mm", s.top_margin), ("page.margin_bottom_mm", s.bottom_margin)):
            if val is not None and not prof.ok(key, val.mm):
                bad_margin[key].append((i + 1, round(val.mm, 1)))
    if bad_size:
        F.add("Формат листа", MAJOR, "; ".join(f"раздел {i}: {w}×{h} мм" for i, w, h in bad_size),
              "А4 (210×297 мм)", prof.src("page.width_mm"), "auto", "Установить формат А4 во всех разделах документа.")
    for key, lst in bad_margin.items():
        vals = sorted({v for _, v in lst})
        F.add("Поля страницы", MAJOR,
              f"{LABELS[key]}: {', '.join(human(v) for v in vals)}" + (f" (разделы {', '.join(str(i) for i, _ in lst[:8])})" if len(secs) > 1 else ""),
              human(prof.get(key)) + " мм", prof.src(key), "auto", "Установить поля по профилю во всех разделах с книжной ориентацией.")
    if landscape:
        F.add("Альбомные страницы", MANUAL, f"разделы с альбомной ориентацией: {', '.join(map(str, landscape))}",
              "поля альбомных страниц должны соответствовать полям книжных с учётом подшивки",
              "ГОСТ Р 7.0.11-2011", "manual", "Проверьте поля и положение номера страницы на альбомных листах вручную.")


# =================================================================== основной текст
def check_body(m, prof, F):
    r = m.res
    groups = defaultdict(list)
    actual_vals = defaultdict(Counter)
    targets = [p for p in m.paras if p.region == "main" and p.kind in ("body", "list", "bib_entry", "pub_entry", "abbrev_entry")]
    for p in targets:
        el = p.el
        f, s, fonts, sizes = r.dominant_run_props(el)
        if f is None:
            continue
        if not prof.ok("body.font_name", f) or any(not prof.ok("body.font_name", ff) for ff, n in fonts.items() if n >= 3):
            bad = [ff for ff in fonts if not prof.ok("body.font_name", ff)]
            groups["font"].append(p)
            actual_vals["font"].update(bad or [f])
        if not prof.ok("body.font_size_pt", s) or any(not prof.ok("body.font_size_pt", ss) for ss, n in sizes.items() if n >= 3):
            groups["size"].append(p)
            actual_vals["size"].update([x for x in sizes if not prof.ok("body.font_size_pt", x)] or [s])
        v, rule = r.line_spacing(el)
        want = prof.get("body.line_spacing")
        if want is not None:
            if rule != "auto":
                groups["ls"].append(p)
                actual_vals["ls"][f"{rule} {v} пт"] += 1
            elif not prof.ok("body.line_spacing", v):
                groups["ls"].append(p)
                actual_vals["ls"][v] += 1
        long_ = len(p.text.strip()) >= 80
        if p.kind == "body" and long_:
            fl = r.first_line_cm(el)
            if not prof.ok("body.first_line_indent_cm", fl):
                groups["indent"].append(p)
                actual_vals["indent"][fl] += 1
            al = r.alignment(el)
            if not prof.ok("body.alignment", al):
                groups["align"].append(p)
                actual_vals["align"][al] += 1
        if p.kind == "body":
            for which, key in (("before", "body.space_before_pt"), ("after", "body.space_after_pt")):
                val = r.spacing_pt(el, which)
                if not prof.ok(key, val):
                    groups["sp_" + which].append(p)
                    actual_vals["sp_" + which][val] += 1
    spec = {
        "font": ("Шрифт", "body.font_name", MAJOR),
        "size": ("Кегль", "body.font_size_pt", MAJOR),
        "ls": ("Межстрочный интервал", "body.line_spacing", MAJOR),
        "indent": ("Абзацный отступ", "body.first_line_indent_cm", MAJOR),
        "align": ("Выравнивание текста", "body.alignment", REC),
        "sp_before": ("Интервал перед абзацем", "body.space_before_pt", REC),
        "sp_after": ("Интервал после абзаца", "body.space_after_pt", REC),
    }
    units = {"size": " пт", "indent": " см", "sp_before": " пт", "sp_after": " пт"}
    for g, paras in groups.items():
        cat, key, sev = spec[g]
        u = units.get(g, "")
        vals = ", ".join(human(v) + (u if isinstance(v, (int, float)) else "") for v, _ in actual_vals[g].most_common(4))
        F.add(cat, sev, f"{_cnt(len(paras))} основного текста: {vals}", human(prof.get(key)) + u, prof.src(key), "auto",
              "Привести форматирование абзацев к профилю (скрипт исправит на этапе ДАЛЕЕ).", paras)
    # шрифт в таблицах
    bad_tbl = Counter()
    for tp in m.table_paragraph_elements():
        for run, txt in r.runs(tp):
            if len(txt.strip()) < 2:
                continue
            fnt = r.r_font(run, tp, bool(re.search(r"[^\x00-\x7f]", txt)))
            if fnt.lower() not in ("symbol", "wingdings", "cambria math") and not prof.ok("body.font_name", fnt):
                bad_tbl[fnt] += 1
    if bad_tbl:
        F.add("Шрифт в таблицах", REC, "в таблицах используется: " + ", ".join(f for f, _ in bad_tbl.most_common(3)),
              human(prof.get("body.font_name")) + " (кегль в таблицах допускается меньше основного)", prof.src("body.font_name"), "auto",
              "Привести гарнитуру в таблицах к основной.")
    # шрифт в заголовках
    bad_head = [p for p in m.headings() if p.region == "main" and (lambda f: f is not None and not prof.ok("body.font_name", f))(r.dominant_run_props(p.el)[0])]
    if bad_head:
        F.add("Шрифт заголовков", MAJOR, f"{_cnt(len(bad_head), ('заголовок', 'заголовка', 'заголовков'))} набраны другим шрифтом",
              human(prof.get("body.font_name")), prof.src("body.font_name"), "auto", "Привести гарнитуру заголовков к основной.", bad_head)


# =================================================================== номера страниц
def _page_fields(m):
    res = []
    for si, sec in enumerate(m.doc.sections):
        for where, kind, part in (("top", "default", sec.header), ("top", "first", sec.first_page_header), ("top", "even", sec.even_page_header),
                                  ("bottom", "default", sec.footer), ("bottom", "first", sec.first_page_footer), ("bottom", "even", sec.even_page_footer)):
            try:
                if part.is_linked_to_previous:
                    continue
                for p in part.paragraphs:
                    if re.search(r"\bPAGE\b", field_instructions(p._p)):
                        al = m.res.alignment(p._p)
                        txt = "".join(t.text or "" for t in p._p.iter(qn("w:t")))
                        if al == "left" and p._p.find(".//" + qn("w:tab")) is not None:
                            al = "center/tab"
                        res.append({"section": si, "where": where, "kind": kind, "alignment": al})
            except Exception:
                continue
    return res


def check_page_numbers(m, prof, F):
    fields = _page_fields(m)
    if not fields:
        F.add("Нумерация страниц", MAJOR, "в колонтитулах нет поля номера страницы",
              f"{human(prof.get('page_numbers.position'))}, {human(prof.get('page_numbers.alignment'))}, арабскими цифрами, сквозная",
              prof.src("page_numbers.position"), "auto", "Добавить поле PAGE в колонтитул.")
        return
    main = [f for f in fields if f["kind"] in ("default", "even")]
    if main:
        wh = Counter(f["where"] for f in main).most_common(1)[0][0]
        al = Counter(f["alignment"] for f in main).most_common(1)[0][0]
        if not prof.ok("page_numbers.position", wh):
            F.add("Нумерация страниц", MAJOR, f"номер страницы {human(wh)}", human(prof.get("page_numbers.position")),
                  prof.src("page_numbers.position"), "auto", "Перенести номер страницы в нужный колонтитул.")
        if al != "center/tab" and not prof.ok("page_numbers.alignment", al):
            F.add("Нумерация страниц", REC, f"номер страницы выровнен {human(al)}", human(prof.get("page_numbers.alignment")),
                  prof.src("page_numbers.alignment"), "auto", "Изменить выравнивание номера страницы.")
    s0 = m.doc.sections[0]
    if prof.get("page_numbers.title_hidden") and not s0.different_first_page_header_footer:
        if any(f["section"] == 0 and f["kind"] == "default" for f in fields):
            F.add("Номер на титульном листе", MAJOR, "на титульном листе печатается номер страницы",
                  "титульный лист входит в нумерацию, но номер на нём не ставится", prof.src("page_numbers.title_hidden"), "auto",
                  "Включить «Особый колонтитул для первой страницы».")
    for i, sec in enumerate(m.doc.sections[1:], start=1):
        pg = sec._sectPr.find(qn("w:pgNumType"))
        if pg is not None and pg.get(qn("w:start")) is not None:
            F.add("Нумерация страниц", MAJOR, f"в разделе {i + 1} нумерация начинается заново (с {pg.get(qn('w:start'))})",
                  "сквозная нумерация по всему документу", "ГОСТ Р 7.0.11-2011", "auto", "Убрать перезапуск нумерации.")


# =================================================================== структура
DISS_REQUIRED = [("toc", "Оглавление", MAJOR), ("intro", "Введение", CRIT), ("conclusion", "Заключение", CRIT), ("bibliography", "Список литературы", CRIT)]
AREF_REQUIRED = [("general", "Общая характеристика работы", CRIT), ("main_content", "Основное содержание работы", MAJOR),
                 ("conclusion", "Заключение", MAJOR), ("author_pubs", "Список работ, опубликованных автором по теме диссертации", CRIT)]


def check_structure(m, prof, F, doc_type):
    l1 = [p for p in m.paras if p.kind == "heading" and p.level == 1 and p.region in ("main", "toc")]
    keys = [known_l1(p.text) or ("chapter" if p.section == "chapter" else None) for p in l1]
    req = DISS_REQUIRED if doc_type == "dissertation" else AREF_REQUIRED
    for key, name, sev in req:
        if key not in keys:
            F.add("Структура", sev, f"не найден раздел «{name}»", f"обязательный структурный элемент ({'ГОСТ Р 7.0.11-2011, разд. 4' if doc_type == 'dissertation' else 'ГОСТ Р 7.0.11-2011, разд. 9'})",
                  "ГОСТ Р 7.0.11-2011", "manual",
                  "Добавьте раздел или оформите его заголовок стилем «Заголовок 1», если раздел есть, но не распознан.")
    if doc_type == "dissertation":
        if "chapter" not in keys:
            F.add("Структура", MANUAL, "не удалось распознать главы основной части", "основная часть разделена на главы",
                  "ГОСТ Р 7.0.11-2011", "manual", "Проверьте, что заголовки глав оформлены стилем «Заголовок 1».")
        order = ["intro", "chapter", "conclusion", "bibliography", "appendix"]
        seq = [k for k in keys if k in order]
        pos = [order.index(k) for k in seq]
        if any(b < a for a, b in zip(pos, pos[1:])):
            F.add("Структура", MAJOR, "нарушен порядок разделов: " + " → ".join(dict.fromkeys(seq)),
                  "введение → главы → заключение → (сокращения, словарь) → список литературы → приложения",
                  "ГОСТ Р 7.0.11-2011, разд. 4", "manual", "Переставьте разделы.")
        bib_h = [p for p in l1 if known_l1(p.text) == "bibliography"]
        if bib_h and not prof.ok("bibliography.heading", norm_heading(bib_h[0].text)):
            F.add("Заголовки", REC, f"заголовок списка: «{bib_h[0].text.strip()}»", human(prof.get("bibliography.heading")),
                  prof.src("bibliography.heading"), "auto", "Переименовать заголовок списка литературы.", bib_h[:1])
        toc_h = [p for p in l1 if known_l1(p.text) == "toc"]
        if toc_h and not prof.ok("structure.toc_title", norm_heading(toc_h[0].text)):
            F.add("Заголовки", REC, f"заголовок оглавления: «{toc_h[0].text.strip()}»", human(prof.get("structure.toc_title")),
                  prof.src("structure.toc_title"), "auto", "Переименовать заголовок оглавления.", toc_h[:1])


def check_headings(m, prof, F):
    r = m.res
    heads = [p for p in m.headings() if p.region == "main"]
    dots = [p for p in heads if re.search(r"[^.]\.$", p.text.strip())]
    if dots and prof.get("headings.trailing_period") is False:
        F.add("Заголовки", MAJOR, f"{_cnt(len(dots), ('заголовок', 'заголовка', 'заголовков'))} с точкой в конце", "без точки в конце",
              prof.src("headings.trailing_period"), "auto", "Удалить точку в конце заголовков.", dots)
    l1 = [p for p in heads if p.level == 1]
    if prof.get("headings.level1_case") == "upper":
        low = [p for p in l1 if not p.text.strip().isupper() and not r.caps(p.el)]
        if low:
            F.add("Заголовки", REC, f"{_cnt(len(low), ('заголовок', 'заголовка', 'заголовков'))} 1-го уровня не прописными",
                  "ПРОПИСНЫМИ (как в защищённых работах / по практике)", prof.src("headings.level1_case"), "auto",
                  "Перевести заголовки 1-го уровня в верхний регистр.", low)
    want_al = prof.get("headings.level1_alignment")
    if want_al:
        bad = [p for p in l1 if not prof.ok("headings.level1_alignment", r.alignment(p.el))]
        if bad:
            F.add("Заголовки", REC, f"{_cnt(len(bad), ('заголовок', 'заголовка', 'заголовков'))} 1-го уровня выровнены иначе",
                  human(want_al), prof.src("headings.level1_alignment"), "auto", "Выровнять заголовки 1-го уровня.", bad)
    if prof.get("headings.chapter_new_page"):
        nonew = []
        for p in l1[1:]:
            prev = m.paras[p.idx - 1] if p.idx > 0 else None
            if r.page_break_before(p.el) or page_break_at_start(p.el):
                continue
            # разрыв может стоять в предыдущих пустых абзацах
            j = p.idx - 1
            brk = False
            while j >= 0 and not m.paras[j].text.strip():
                if m.paras[j].page_break:
                    brk = True
                    break
                j -= 1
            if brk or (j >= 0 and m.paras[j].page_break):
                continue
            nonew.append(p)
        if nonew:
            F.add("Заголовки", MAJOR, f"{_cnt(len(nonew), ('раздел', 'раздела', 'разделов'))} 1-го уровня не начинаются с новой страницы",
                  "каждая глава (структурный элемент) — с новой страницы", prof.src("headings.chapter_new_page"), "auto",
                  "Установить «С новой страницы» для заголовков 1-го уровня.", nonew)
    pref = prof.get("headings.chapter_prefix")
    chapters = [p for p in l1 if p.section == "chapter"]
    if pref in ("ГЛАВА", "none") and chapters:
        bad = [p for p in chapters if bool(CHAPTER_RE.match(p.text.strip())) != (pref == "ГЛАВА")]
        if bad:
            F.add("Заголовки", REC, f"{_cnt(len(bad), ('заголовок', 'заголовка', 'заголовков'))} глав оформлены иначе, чем в защищённых работах",
                  "со словом «ГЛАВА»" if pref == "ГЛАВА" else "без слова «ГЛАВА» (только номер)", prof.src("headings.chapter_prefix"), "manual",
                  "Приведите заголовки глав к единому виду.", bad)
    # нумерация глав и подразделов
    issues = []
    ch_no = 0
    sub_expected = {}
    for p in heads:
        t = p.text.strip()
        if p.level == 1 and p.section == "chapter":
            mm = CHAPTER_RE.match(t) or re.match(r"^(\d+)\.?\s", t)
            if mm:
                try:
                    n = int(mm.group(2) if mm.re is CHAPTER_RE else mm.group(1))
                except (ValueError, IndexError):
                    continue
                if n != ch_no + 1:
                    issues.append((p, f"глава {n} после главы {ch_no}"))
                ch_no = n
                sub_expected = {}
        elif p.level and p.level >= 2:
            mm = re.match(r"^(\d+(?:\.\d+)+)\.?\s", t)
            if not mm:
                continue
            parts = [int(x) for x in mm.group(1).split(".")]
            if ch_no and parts[0] != ch_no:
                issues.append((p, f"подраздел {mm.group(1)} в главе {ch_no}"))
                continue
            parent = tuple(parts[:-1])
            expect = sub_expected.get(parent, 0) + 1
            if parts[-1] != expect:
                issues.append((p, f"подраздел {mm.group(1)}, ожидался {'.'.join(map(str, parent + (expect,)))}"))
            sub_expected[parent] = parts[-1]
    if issues:
        F.add("Нумерация разделов", MAJOR, "; ".join(x for _, x in issues[:6]), "последовательная нумерация глав и подразделов",
              "ГОСТ Р 7.0.11-2011", "manual", "Исправьте номера заголовков.", [p for p, _ in issues])


def check_toc(m, prof, F):
    toc_entries = [p for p in m.paras if p.kind == "toc_entry" and p.text.strip()]
    if not toc_entries:
        return
    is_field = any(re.search(r"\bTOC\b", field_instructions(p.el)) for p in m.paras[: max(p.idx for p in toc_entries) + 2])
    styled = any(p.style.lower().startswith(("toc", "оглавление")) for p in toc_entries)
    if not is_field and not styled:
        F.add("Оглавление", REC, "оглавление набрано вручную", "автоматическое оглавление (Ссылки → Оглавление)",
              "практика", "manual", "Соберите оглавление автоматически, чтобы номера страниц и заголовки совпадали.")

    def norm(s):
        s = PAGE_TAIL_RE.sub("", s)
        s = re.sub(r"[\t.…·_]{2,}", " ", s)
        return re.sub(r"[^\wа-яё]", "", s.lower().replace("ё", "е"))

    toc_norm = [norm(p.text) for p in toc_entries]
    heads = [p for p in m.headings() if p.region == "main" and p.level <= 2 and known_l1(p.text) != "toc"]
    missing = []
    for h in heads:
        hn = norm(h.text)
        if not hn:
            continue
        if not any(hn == t or difflib.SequenceMatcher(None, hn, t).ratio() > 0.92 for t in toc_norm):
            missing.append(h)
    if missing:
        F.add("Оглавление", MAJOR, f"{_cnt(len(missing), ('заголовок', 'заголовка', 'заголовков'))} отсутствуют в оглавлении или сформулированы иначе",
              "оглавление полностью повторяет заголовки текста", "ГОСТ Р 7.0.11-2011", "manual",
              "Обновите оглавление (правый клик → Обновить поле → целиком) или исправьте формулировки.", missing)


# =================================================================== введение
def _section_text(m, keys):
    return "\n".join(p.text for p in m.paras if p.section in keys)


def check_intro(m, prof, F, doc_type):
    keys = ("intro",) if doc_type == "dissertation" else ("general",)
    txt = _section_text(m, keys)
    if not txt.strip():
        return
    low = txt.lower()
    missing = [name for name, rx in INTRO_REQUIRED if not re.search(rx, low)]
    where = "во введении" if doc_type == "dissertation" else "в общей характеристике работы"
    if missing:
        F.add("Обязательные элементы введения", CRIT, f"{where} не найдено: " + "; ".join(missing),
              "актуальность, степень разработанности, цели и задачи, новизна, теоретическая и практическая значимость, методология и методы, положения на защиту, достоверность и апробация",
              "ГОСТ Р 7.0.11-2011, разд. 4 (введение) и разд. 9 (автореферат)", "manual",
              "Добавьте недостающие подразделы (скилл не пишет научное содержание — только указывает на пропуск).")
    rec = [name for name, rx in INTRO_RECOMMENDED if not re.search(rx, low)]
    if rec:
        F.add("Элементы введения (по практике)", REC, f"{where} не найдено: " + "; ".join(rec),
              "обычно присутствуют во введении / общей характеристике", "Положение о присуждении учёных степеней; практика советов", "manual",
              "Проверьте по защищённым работам совета, нужны ли эти элементы.")


# =================================================================== титул
def extract_title_info(m, page=0):
    lines = m.front_lines(page)
    info = {"lines": lines}
    joined = " ".join(lines)
    info["na_pravah"] = bool(re.search(r"на\s+правах\s+рукописи", joined, re.I))
    dm = DEGREE_RE.search(joined)
    info["degree_line"] = dm.group(0) if dm else None
    info["degree"] = (dm.group(2).lower() + " " + dm.group(3).strip().lower() + " наук") if dm else None
    codes = SPEC_NEW_RE.findall(joined)
    info["spec_code"] = codes[0] if codes else None
    info["spec_old_code"] = (SPEC_OLD_RE.findall(joined) or [None])[0]
    info["spec_name"] = None
    for ln in lines:
        mm = SPEC_NEW_RE.search(ln) or SPEC_OLD_RE.search(ln)
        if mm:
            rest = ln[mm.end():].strip(" .–—-:«»\"")
            if len(rest) < 4:
                idx = lines.index(ln)
                rest = lines[idx + 1].strip(" .«»\"") if idx + 1 < len(lines) else ""
            info["spec_name"] = rest.strip("«»\" ")
            break
    info["author"] = next((ln for ln in lines if FIO_RE.match(ln)), None)
    sup = None
    for i, ln in enumerate(lines):
        if re.search(r"научн\w+\s+руководител", ln, re.I):
            chunk = " ".join(lines[i:i + 4])
            names = INITIALS_NAME_RE.findall(chunk)
            sup = names[0] if names else chunk[:120]
            info["supervisor_block"] = chunk
            break
    info["supervisor"] = sup
    years = re.findall(r"(?<!\d)(20\d\d)(?!\d)", " ".join(lines[-4:])) if lines else []
    info["year"] = int(years[-1]) if years else None
    # название работы: строки между ФИО и строкой степени / шифра
    title = []
    if lines:
        start = lines.index(info["author"]) + 1 if info["author"] in lines else 0
        for ln in lines[start:]:
            if DEGREE_RE.search(ln) or re.search(r"^(диссертация|автореферат)\b", ln, re.I) or SPEC_NEW_RE.search(ln) or SPEC_OLD_RE.search(ln) or re.search(r"специальность", ln, re.I):
                break
            if re.search(r"на\s+правах\s+рукописи|^УДК", ln, re.I):
                continue
            title.append(ln)
    org_rx = r"университет|институт|академи|учреждени|министерств|федеральн|образовани|РАН\b|центр"
    title = [ln for ln in title if not re.search(org_rx, ln, re.I)]
    if not title or len(" ".join(title)) <= 10:
        # ФИО не найдено или между ним и степенью пусто: берём строки, набранные прописными
        def mostly_upper(ln):
            letters = [c for c in ln if c.isalpha()]
            return len(letters) > 12 and sum(c.isupper() for c in letters) / len(letters) > 0.8
        title = [ln for ln in lines if mostly_upper(ln) and not re.search(org_rx + r"|АВТОРЕФЕРАТ|ДИССЕРТАЦИ|НА ПРАВАХ", ln, re.I)]
    info["title"] = " ".join(title).strip() if title and len(" ".join(title)) > 10 else None
    org = [ln for ln in lines[:8] if re.search(r"университет|институт|академи|учреждени|центр|организаци|министерств|РАН\b", ln, re.I)]
    info["org"] = " ".join(org) if org else None
    return info


def check_title(m, prof, F, doc_type, session):
    info = extract_title_info(m, 0)
    lines = info["lines"]
    if not lines:
        F.add("Титульный лист", CRIT, "титульный лист не распознан", "титульный лист по ГОСТ Р 7.0.11-2011",
              "ГОСТ Р 7.0.11-2011", "manual", "Проверьте, что титульный лист стоит первым и отделён разрывом страницы.")
        return info
    what = "Титульный лист" if doc_type == "dissertation" else "Обложка автореферата"
    if not info["na_pravah"]:
        F.add(what, CRIT, "нет надписи «На правах рукописи»", "«На правах рукописи» в правом верхнем углу", "ГОСТ Р 7.0.11-2011", "llm",
              "Добавить надпись «На правах рукописи».")
    if not info["degree_line"]:
        exp = ("«Диссертация на соискание учёной степени кандидата … наук»" if doc_type == "dissertation"
               else "«АВТОРЕФЕРАТ диссертации на соискание учёной степени кандидата … наук»")
        F.add(what, CRIT, "не найдена формулировка вида работы и степени", exp, "ГОСТ Р 7.0.11-2011", "llm", "Добавить/исправить строку о виде работы.")
    elif doc_type == "autoreferat" and not re.search(r"автореферат", " ".join(lines), re.I):
        F.add(what, CRIT, "нет слова «АВТОРЕФЕРАТ»", "«АВТОРЕФЕРАТ диссертации на соискание …»", "ГОСТ Р 7.0.11-2011", "llm", "")
    if info["spec_old_code"] and not info["spec_code"]:
        F.add(what, CRIT, f"шифр специальности по старой номенклатуре: {info['spec_old_code']}",
              "шифр по номенклатуре 2021 г. (вида 5.2.3)", "Номенклатура научных специальностей (приказ Минобрнауки № 118 от 24.02.2021)", "llm",
              "Заменить шифр и наименование специальности на актуальные (используется специальность, указанная при START).")
    elif not info["spec_code"]:
        F.add(what, CRIT, "не найден шифр научной специальности", "шифр и наименование специальности (например, 5.2.3. Региональная и отраслевая экономика)",
              "ГОСТ Р 7.0.11-2011", "llm", "Добавить шифр и наименование специальности.")
    want = (session or {}).get("specialty_code")
    if want and info["spec_code"] and info["spec_code"].rstrip(".") != str(want).rstrip("."):
        F.add(what, CRIT, f"шифр специальности {info['spec_code']}", f"{want} (указан при START)", "данные соискателя", "llm",
              "Исправить шифр специальности.")
    if not info["author"]:
        F.add(what, MAJOR, "не найдена строка с фамилией, именем и отчеством автора полностью", "ФИО автора полностью отдельной строкой",
              "ГОСТ Р 7.0.11-2011", "manual", "Проверьте ФИО автора на титуле.")
    if not info["org"] and doc_type == "dissertation":
        F.add(what, MAJOR, "в верхней части титула не найдено наименование организации", "полное наименование организации, где выполнена работа",
              "ГОСТ Р 7.0.11-2011", "manual", "Сверьте наименование организации с титулами защищённых работ совета.")
    if doc_type == "dissertation":
        if not info["supervisor"]:
            F.add(what, CRIT, "не найден научный руководитель", "«Научный руководитель: учёная степень, учёное звание, ФИО»",
                  "ГОСТ Р 7.0.11-2011", "manual", "Добавьте данные научного руководителя.")
        elif not re.search(r"(доктор|кандидат)\w*\s+[\w\-]+\s+наук|д\.\s?[а-я]+\.\s?н\.|к\.\s?[а-я]+\.\s?н\.", info.get("supervisor_block", ""), re.I):
            F.add(what, MAJOR, "у научного руководителя не указана учёная степень", "учёная степень и звание руководителя",
                  "ГОСТ Р 7.0.11-2011", "manual", "Укажите степень и звание научного руководителя.")
    year = datetime.date.today().year
    if info["year"] is None:
        F.add(what, MAJOR, "внизу титула не найден год", "место (город) и год", "ГОСТ Р 7.0.11-2011", "manual", "Добавьте город и год.")
    elif info["year"] not in (year, year + 1):
        F.add(what, REC, f"год на титуле: {info['year']}", "год представления работы в совет (уточните)", "ГОСТ Р 7.0.11-2011", "manual",
              "Проверьте год на титульном листе.")
    if doc_type == "autoreferat":
        back = " ".join(m.front_lines(1)) or " ".join(lines)
        missing = [name for name, rx in BACK_COVER if not re.search(rx, back, re.I)]
        if missing:
            F.add("Оборот обложки автореферата", MAJOR, "не найдено: " + "; ".join(missing),
                  "сведения о месте выполнения работы, руководителе, оппонентах, ведущей организации, защите, рассылке, учёном секретаре",
                  "ГОСТ Р 7.0.11-2011, разд. 9", "manual", "Добавьте недостающие сведения (данные выдаёт совет).")
        if re.search(r"ознакомиться", back, re.I) and not re.search(r"сайт|https?://|www\.", back, re.I):
            F.add("Оборот обложки автореферата", REC, "не указан сайт, где размещена диссертация",
                  "«С диссертацией можно ознакомиться в библиотеке и на сайте …»", "Положение о присуждении учёных степеней", "manual",
                  "Добавьте адрес сайта организации.")
    return info


# =================================================================== подписи, рисунки, таблицы
def _next_nonempty(m, idx, step):
    j = idx + step
    while 0 <= j < len(m.paras):
        p = m.paras[j]
        if p.text.strip() or p.kind in ("image", "formula"):
            return p
        j += step
    return None


def _table_after(m, para_idx):
    """Есть ли таблица сразу после абзаца (через пустые)."""
    for prev_idx, tbl in m.tables:
        if prev_idx == para_idx:
            return True
        if prev_idx > para_idx:
            between = m.paras[para_idx + 1: prev_idx + 1]
            if all(not x.text.strip() for x in between):
                return True
    return False


def check_captions(m, prof, F):
    r = m.res
    caps_f = [p for p in m.by_kind("caption_fig") if p.region == "main"]
    caps_t = [p for p in m.by_kind("caption_tab") if p.region == "main"]
    for caps, kind in ((caps_f, "figure"), (caps_t, "table")):
        rx = FIG_CAP_RE if kind == "figure" else TAB_CAP_RE
        want_label = prof.get(f"captions.{kind}_label")
        want_sep = prof.get(f"captions.{kind}_separator")
        bad_label, bad_sep, bad_al, numbering = [], [], [], []
        for p in caps:
            t = p.text.strip()
            mm = rx.match(t)
            if not mm:
                continue
            label = mm.group(1)
            if want_label and label.lower() != want_label.lower():
                bad_label.append(p)
            rest = t[mm.end():]
            sm = re.match(r"^\s*([–—\-.:])\s*", rest)
            sep = sm.group(1) if sm else ("none" if not rest.strip() else "space")
            sep = {"—": "–"}.get(sep, sep)
            if want_sep and sep != "none" and sep != want_sep:
                bad_sep.append(p)
            want_al = prof.get(f"captions.{kind}_alignment")
            if want_al and not prof.ok(f"captions.{kind}_alignment", r.alignment(p.el)):
                bad_al.append(p)
            numbering.append((p, mm.group(3)))
        noun = "рисунков" if kind == "figure" else "таблиц"
        forms = ("рисунок", "рисунка", "рисунков") if kind == "figure" else ("таблица", "таблицы", "таблиц")
        what = "Подписи рисунков" if kind == "figure" else "Названия таблиц"
        if bad_label:
            F.add(what, MAJOR, f"{_cnt(len(bad_label), forms)}: слово «{rx.match(bad_label[0].text.strip()).group(1)}»",
                  f"«{want_label}»", prof.src(f"captions.{kind}_label"), "auto", "Заменить слово в подписи.", bad_label)
        if bad_sep:
            F.add(what, MAJOR, f"{_cnt(len(bad_sep), forms)}: разделитель после номера не «{want_sep}»",
                  f"«{want_label} 1.1 {want_sep} Название»", prof.src(f"captions.{kind}_separator"), "auto", "Заменить разделитель на тире.", bad_sep)
        dot_end = [p for p, _ in numbering if re.search(r"[^.]\.\s*$", p.text)]
        if dot_end:
            F.add(what, REC, f"{_cnt(len(dot_end), forms)}: точка в конце подписи", "без точки в конце", "ГОСТ 7.32-2017", "auto",
                  "Удалить точку.", dot_end)
        if bad_al:
            F.add(what, REC, f"{_cnt(len(bad_al), forms)}: выравнивание не {human(prof.get(f'captions.{kind}_alignment'))}",
                  human(prof.get(f"captions.{kind}_alignment")), prof.src(f"captions.{kind}_alignment"), "auto", "Выровнять подписи.", bad_al)
        # тип и последовательность нумерации
        styles = Counter("chapter" if re.search(r"[.\-]", n) else "through" for _, n in numbering)
        if len(styles) > 1:
            F.add(what, MAJOR, f"смешанная нумерация {noun}: сквозная и поглавная", "единый способ нумерации", "ГОСТ 7.32-2017", "manual",
                  "Приведите нумерацию к одному виду.")
        want_num = prof.get(f"captions.{kind}_numbering")
        if want_num and styles and styles.most_common(1)[0][0] != want_num:
            F.add(what, REC, f"нумерация {noun}: {human(styles.most_common(1)[0][0])}", human(want_num), prof.src(f"captions.{kind}_numbering"),
                  "manual", "Принятая в совете нумерация отличается — по желанию приведите к ней.")
        seq_issues = []
        last = {}
        seen = set()
        for p, n in numbering:
            if p.section == "appendix":
                continue
            parts = re.split(r"[.\-]", n)
            try:
                parts = [int(x) for x in parts]
            except ValueError:
                continue
            key = tuple(parts[:-1])
            exp = last.get(key, 0) + 1
            if n in seen:
                seq_issues.append((p, f"повтор номера {n}"))
            elif parts[-1] != exp:
                seq_issues.append((p, f"{n} вместо {'.'.join(map(str, key + (exp,)))}"))
            seen.add(n)
            last[key] = parts[-1]
        if seq_issues:
            F.add(what, MAJOR, "сбой нумерации: " + "; ".join(x for _, x in seq_issues[:6]), "последовательная нумерация без пропусков и повторов",
                  "ГОСТ 7.32-2017", "manual", "Исправьте номера (лучше вставлять подписи через «Вставить название», тогда нумерация автоматическая).",
                  [p for p, _ in seq_issues])
        # ссылки в тексте
        body_txt = "\n".join(p.text for p in m.paras if p.region == "main" and p.kind in ("body", "list"))
        word = r"(?:рис\.|рисун\w*)" if kind == "figure" else r"(?:табл\.|таблиц\w*)"
        mentioned = set()
        for mm in re.finditer(word + r"\s*((?:[А-ЯA-Z]\.)?\d+(?:[.\-]\d+)*(?:\s*(?:,|и|–|-)\s*(?:[А-ЯA-Z]\.)?\d+(?:[.\-]\d+)*)*)", body_txt, re.I):
            for n in re.findall(r"(?:[А-ЯA-Z]\.)?\d+(?:[.\-]\d+)*", mm.group(1)):
                mentioned.add(n.replace("-", "."))
        unref = [p for p, n in numbering if n.replace("-", ".") not in mentioned]
        if unref:
            F.add(what, MAJOR, f"на {len(unref)} из {len(numbering)} {noun} нет ссылки в тексте", "на каждый рисунок/таблицу есть ссылка в тексте",
                  "ГОСТ 7.32-2017; ГОСТ 2.105", "manual", "Добавьте в текст ссылки вида «(рисунок 1.2)» / «в таблице 2.1».", unref)
    # подпись под рисунком, рисунки без подписи
    above = []
    for p in caps_f:
        if has_drawing(p.el):
            continue
        prev = _next_nonempty(m, p.idx, -1)
        nxt = _next_nonempty(m, p.idx, 1)
        if (prev is None or prev.kind != "image") and nxt is not None and nxt.kind == "image":
            above.append(p)
    if above:
        F.add("Подписи рисунков", MAJOR, f"{len(above)} подписей стоят над рисунком", "подпись под рисунком", "ГОСТ 7.32-2017",
              "manual", "Перенесите подписи под рисунки.", above)
    nocap = []
    for p in m.by_kind("image"):
        if p.region != "main":
            continue
        nxt = _next_nonempty(m, p.idx, 1)
        prev = _next_nonempty(m, p.idx, -1)
        if not ((nxt and nxt.kind == "caption_fig") or (prev and prev.kind == "caption_fig")):
            nocap.append(p)
    if nocap:
        F.add("Подписи рисунков", MAJOR, f"{_cnt(len(nocap), ('рисунок', 'рисунка', 'рисунков'))} без подписи", "каждый рисунок подписан: «Рисунок 1.1 – Название»",
              "ГОСТ 7.32-2017", "manual", "Добавьте подписи.", nocap)
    # таблицы без названия
    untitled = 0
    examples = []
    for prev_idx, tbl in m.tables:
        if prev_idx >= 0 and m.paras[prev_idx].region != "main":
            continue
        if tbl.find(".//{%s}oMath" % M_NS) is not None:
            continue
        rows = tbl.findall(qn("w:tr"))
        if len(rows) <= 1:
            continue
        j = prev_idx
        ok = False
        steps = 0
        while j >= 0 and steps < 3:
            pj = m.paras[j]
            if pj.kind == "caption_tab" or re.match(r"^\s*(Таблица|Продолжение\s+таблицы|Окончание\s+таблицы)", pj.text.strip(), re.I):
                ok = True
                break
            if pj.text.strip() and pj.kind not in ("empty",):
                steps += 1
                # название может быть отдельной строкой под «Таблица 1»
                if j - 1 >= 0 and m.paras[j - 1].kind == "caption_tab":
                    ok = True
                    break
            j -= 1
        if not ok:
            untitled += 1
            if prev_idx >= 0:
                examples.append(m.paras[prev_idx])
    if untitled:
        F.add("Названия таблиц", MAJOR, f"{_cnt(untitled, ('таблица', 'таблицы', 'таблиц'))} без названия над таблицей", "«Таблица 1.1 – Название» над таблицей",
              "ГОСТ 7.32-2017", "manual", "Добавьте названия таблиц.", examples)
    # формулы без номера
    nonum = [p for p in m.by_kind("formula") if p.region == "main" and not re.search(r"\(\s*[А-ЯA-Z]?\.?\d+(?:[.\-]\d+)*\s*\)\s*$", p.text)]
    if len(nonum) >= 3:
        F.add("Формулы", REC, f"{len(nonum)} выключных формул без номера", "номер в круглых скобках у правого края: (1.1)",
              "ГОСТ 7.32-2017", "manual", "Пронумеруйте формулы, на которые есть ссылки в тексте.", nonum)


# =================================================================== литература и ссылки
def bib_entries(m):
    return [p for p in m.by_kind("bib_entry") if p.text.strip() and len(p.text.strip()) > 10]


def check_bibliography(m, prof, F):
    entries = bib_entries(m)
    if not entries:
        return
    texts = [p.text.strip() for p in entries]
    # нумерация
    manual_nums = sum(1 for t in texts if biblio.LEADING_NUM_RE.match(t))
    auto_nums = sum(1 for p in entries if p.is_list)
    if manual_nums and auto_nums:
        F.add("Список литературы", REC, "часть записей пронумерована вручную, часть — автоматически", "единый способ нумерации",
              prof.src("bibliography.standard"), "manual", "Используйте автоматическую нумерацию списка.")
    # проверки записей
    per_issue = defaultdict(list)
    for p, t in zip(entries, texts):
        for code, desc, fixable in biblio.check_entry(t, prof):
            per_issue[(code, desc, fixable)].append(p)
    sev_map = {"no_year": MAJOR, "access_date": MAJOR, "url_prefix": MAJOR, "no_pages": MAJOR, "no_extent": REC,
               "old_marker": REC, "hyphen_dash": REC, "page_range": REC, "no_comma": MAJOR, "initials_space": REC,
               "city_abbr": REC, "city_full": REC, "slash_spacing": REC, "no_resp": REC}
    for (code, desc, fixable), paras in sorted(per_issue.items(), key=lambda kv: SEV_ORDER[sev_map.get(kv[0][0], REC)]):
        fix = "auto" if fixable is True else ("llm" if fixable == "llm" else "manual")
        how = {"auto": "Исправит скрипт на этапе ДАЛЕЕ.", "llm": "Записи будут переписаны по ГОСТ Р 7.0.100-2018 на этапе ДАЛЕЕ.",
               "manual": "Нужны недостающие данные — дополните записи (скилл не выдумывает выходные данные)."}[fix]
        F.add("Список литературы", sev_map.get(code, REC), f"{_cnt(len(paras), ('запись', 'записи', 'записей'))}: {desc}",
              "описание по ГОСТ Р 7.0.100-2018", prof.src("bibliography.standard"), fix, how, paras)
    style, dd, d = biblio.separator_style(texts)
    if dd and d and min(dd, d) > max(2, len(texts) // 10):
        F.add("Список литературы", REC, f"разделитель областей: «. – » в {dd} записях, «. » в {d}", "единый разделитель",
              "ГОСТ Р 7.0.100-2018", "llm", "Привести все записи к одному варианту.")
    want_sep = prof.get("bibliography.separator_style")
    if want_sep and dd + d >= 5 and style != want_sep and min(dd, d) <= len(texts) // 10:
        F.add("Список литературы", REC, f"преобладает разделитель {human(style)}", f"{human(want_sep)} (как в защищённых работах)",
              prof.src("bibliography.separator_style"), "llm", "По желанию привести к варианту, принятому в совете.")
    # дубликаты
    norm = Counter(re.sub(r"[^\wа-яё]", "", biblio.strip_number(t).lower())[:80] for t in texts)
    dups = [p for p, t in zip(entries, texts) if norm[re.sub(r"[^\wа-яё]", "", biblio.strip_number(t).lower())[:80]] > 1]
    if dups:
        F.add("Список литературы", MAJOR, f"{len(dups)} записей повторяются", "каждый источник указан один раз", "ГОСТ Р 7.0.100-2018",
              "manual", "Удалите дубли и поправьте ссылки.", dups)
    # порядок
    order = prof.get("bibliography.order")
    if order == "alphabetical":
        bad = biblio.is_sorted_alpha(texts)
        if bad:
            fix = "manual" if m.uses_reference_manager() else "auto"
            F.add("Список литературы", MAJOR, f"нарушен алфавитный порядок ({len(bad)} мест)",
                  "алфавитный порядок: сначала источники на русском, затем на иностранных языках", prof.src("bibliography.order"), fix,
                  "Отсортировать список и перенумеровать ссылки в тексте." if fix == "auto" else
                  "В документе ссылки вставлены менеджером библиографии (Zotero/Mendeley/EndNote) — отсортируйте средствами менеджера.",
                  [entries[i] for i in bad])
    elif order is None:
        # в документе должна быть хотя бы внутренняя логика: алфавит или порядок упоминания
        pass
    return entries


def check_citations(m, prof, F, entries):
    n = len(entries)
    body = [p for p in m.paras if p.region == "main" and p.section not in ("bibliography", "author_pubs") and p.kind in ("body", "list", "caption_fig", "caption_tab")]
    cited = []
    bad_refs = []
    for p in body:
        for _, _, parsed in biblio.find_citations(p.text):
            for nums, seg, loc in parsed:
                for k in nums:
                    cited.append(k)
                    if n and k > n:
                        bad_refs.append((p, k))
    style = prof.get("citations.style")
    if not cited:
        if n and style in (None, "brackets"):
            # возможно, подстрочные ссылки
            fn = 0
            for rel in m.doc.part.rels.values():
                if rel.reltype.endswith("/footnotes"):
                    fn = rel.target_part.blob.count(b"<w:footnote ")
            if fn < 5:
                F.add("Ссылки на источники", MAJOR, "в тексте не найдено ссылок на список литературы",
                      "затекстовые ссылки [12, с. 45] или подстрочные", "ГОСТ Р 7.0.5-2008", "manual", "Проверьте оформление ссылок.")
        return
    if style == "footnotes":
        F.add("Ссылки на источники", REC, "в тексте используются затекстовые ссылки [n]", "подстрочные ссылки (как в защищённых работах)",
              prof.src("citations.style"), "manual", "Уточните в совете, обязательны ли подстрочные ссылки.")
    if bad_refs:
        F.add("Ссылки на источники", CRIT, "ссылки на несуществующие номера: " + ", ".join(sorted({str(k) for _, k in bad_refs}, key=int)[:15]),
              f"номера от 1 до {n}", "ГОСТ Р 7.0.5-2008", "manual", "Исправьте номера ссылок.", [p for p, _ in bad_refs])
    if n:
        uncited = [i for i in range(1, n + 1) if i not in set(cited)]
        if uncited:
            F.add("Ссылки на источники", MAJOR, f"источники списка без ссылок в тексте ({len(uncited)}): " + ", ".join(biblio.compress(uncited)[:20]),
                  "на каждый источник списка есть ссылка в тексте", "ГОСТ Р 7.0.5-2008; практика советов", "manual",
                  "Добавьте ссылки в текст или удалите лишние источники.")
    if prof.get("bibliography.order") == "citation_or_other":
        first = []
        for k in cited:
            if k not in first:
                first.append(k)
        if first and first != sorted(first) and sum(1 for a, b in zip(first, first[1:]) if b < a) > len(first) // 10:
            F.add("Ссылки на источники", REC, "источники в списке не идут в порядке первого упоминания",
                  "в защищённых работах совета список упорядочен не по алфавиту — вероятно, по порядку упоминания", prof.src("bibliography.order"),
                  "manual", "Уточните принятый порядок.")
    if prof.get("citations.with_pages") and n:
        no_pages = sum(1 for p in body for _, _, parsed in biblio.find_citations(p.text) for _, _, loc in parsed if not loc)
        if no_pages > len(cited) * 0.7:
            F.add("Ссылки на источники", REC, "в большинстве ссылок не указаны страницы", "[12, с. 45] при цитировании",
                  "ГОСТ Р 7.0.5-2008", "manual", "При прямом цитировании указывайте страницы.")


# =================================================================== типографика
def check_typography(m, prof, F):
    targets = [p for p in m.paras if p.region == "main" and p.kind in ("body", "list", "bib_entry", "caption_fig", "caption_tab")]
    dbl = [p for p in targets if re.search(r"(?<=\S) {2,}(?=\S)", p.text)]
    hyph = [p for p in targets if p.kind != "bib_entry" and re.search(r"\s-\s", p.text)]
    quotes = [p for p in targets if re.search(r"\"[^\"]*[А-Яа-яЁё][^\"]*\"|“[^”]*[А-Яа-яЁё][^”]*”|„", p.text)]
    spc = [p for p in targets if p.kind in ("body", "list") and re.search(r"[А-Яа-яЁёA-Za-z\d»)]\s+[,.;!?](?=\s|$)", p.text)]
    for paras, what, exp in ((dbl, "двойные пробелы", "одинарные пробелы"), (hyph, "дефис « - » вместо тире", "тире « – »"),
                             (quotes, "кавычки \"…\" / “…”", "кавычки-«ёлочки» «…»"), (spc, "пробел перед знаком препинания", "без пробела перед , . ; ! ?")):
        if paras:
            F.add("Типографика", REC, f"{_cnt(len(paras))}: {what}", exp, "ГОСТ Р 7.0.11-2011; правила набора", "auto",
                  "Исправит скрипт на этапе ДАЛЕЕ.", paras)
    # пустые абзацы вместо интервалов/разрывов
    runs = []
    cur = []
    for p in m.paras:
        if p.region != "main":
            continue
        if p.kind == "empty":
            cur.append(p)
        else:
            if len(cur) >= 3:
                runs.append(cur[0])
            cur = []
    if runs:
        F.add("Вёрстка", REC, f"{len(runs)} мест, где отступы сделаны серией пустых абзацев", "разрыв страницы / интервалы в стиле",
              "практика", "manual", "Замените пустые строки разрывом страницы (Ctrl+Enter) или интервалом.", runs)


def check_abbreviations(m, prof, F):
    txt_paras = [p for p in m.paras if p.region == "main" and p.kind in ("body", "list") and p.section not in ("bibliography", "abbrev")]
    abbr_list_text = " ".join(p.text for p in m.paras if p.section == "abbrev")
    counts = Counter()
    first = {}
    for p in txt_paras:
        for a in re.findall(r"(?<![А-ЯЁA-Za-zа-яё])([А-ЯЁ]{2,}(?:-[А-ЯЁ]+)?)(?![А-ЯЁа-яёA-Za-z])", p.text):
            if a in COMMON_ABBR or len(a) > 8:
                continue
            counts[a] += 1
            first.setdefault(a, p)
    unexplained = []
    for a, c in counts.items():
        if c < 3:
            continue
        if abbr_list_text and re.search(r"(?<![А-ЯЁ])" + re.escape(a) + r"(?![А-ЯЁ])", abbr_list_text):
            continue
        p = first[a]
        if re.search(r"\(\s*(далее\s*[–—-]?\s*)?" + re.escape(a) + r"\s*\)", p.text):
            continue
        unexplained.append(a)
    if unexplained:
        F.add("Сокращения", REC, f"{_cnt(len(unexplained), ('сокращение', 'сокращения', 'сокращений'))} не расшифрованы при первом упоминании и не внесены в список сокращений: "
              + ", ".join(sorted(unexplained)[:20]),
              "расшифровка при первом упоминании «… (далее – АБВ)» или список сокращений", "ГОСТ Р 7.0.11-2011; ГОСТ Р 7.0.12-2011",
              "manual", "Добавьте расшифровки или список сокращений.")


# =================================================================== положения на защиту, публикации
def defense_points(m, keys):
    paras = [p for p in m.paras if p.section in keys]
    start = None
    for i, p in enumerate(paras):
        if re.search(r"положени\w+[^.]{0,60}(выносим|на\s+защиту)|на\s+защиту\s+выносятся", p.text, re.I):
            start = i
            break
    if start is None:
        return []
    items = []
    head = paras[start].text
    inline = re.split(r"(?:^|\s)(?:\d{1,2}[.)])\s+", head)
    for p in paras[start + 1: start + 30]:
        t = p.text.strip()
        if not t:
            if items:
                continue
            continue
        if p.is_list or re.match(r"^(\d{1,2}[.)]|[-–—•])\s", t):
            items.append(t)
            continue
        if items:
            break
        if len(t) > 400:
            break
    if not items and len(inline) > 2:
        items = [x.strip() for x in inline[1:] if len(x.strip()) > 20]
    return items


def claimed_publications(m, keys):
    txt = _section_text(m, keys)
    total = vak = None
    for sent in re.split(r"(?<=[.!?])\s+", txt):
        if not re.search(r"опубликован|публикаци", sent, re.I):
            continue
        s = sent.lower()
        for w, n in NUM_WORDS.items():
            s = re.sub(r"\b" + w + r"\b", str(n), s)
        mt = re.search(r"(\d+)\s+(научн\w+\s+|печатн\w+\s+)?(работ|публикаци|стат|труд)", s)
        if mt and total is None:
            total = int(mt.group(1))
        mv = re.search(r"в\s+том\s+числе\s+(\d+)", s) or re.search(r"(\d+)(?:(?!\d)[^.;]){0,90}?(вак|рецензируем|перечн|scopus|web of science)", s)
        if mv and vak is None:
            vak = int(mv.group(1))
    return total, vak


def publication_entries_from_section(m, keys):
    """Записи публикаций с группой (подзаголовком)."""
    res = []
    group = ""
    for p in m.paras:
        if p.section not in keys or p.kind == "heading" and p.level == 1:
            continue
        t = p.text.strip()
        if not t:
            continue
        if biblio.YEAR_RE.search(t) and len(t) > 40:
            res.append((p, t, group))
        elif len(t) < 250:
            group = t
    return res


def publications_doc_entries(m):
    entries = []
    if m.tables:
        for _, tbl in m.tables:
            group = ""
            for tr in tbl.findall(qn("w:tr")):
                cells = [" ".join(para_text(x) for x in tc.iter(qn("w:p"))).strip() for tc in tr.findall(qn("w:tc"))]
                joined = " | ".join(c for c in cells if c)
                nonempty = [c for c in cells if c]
                if len(nonempty) == 1 and not biblio.YEAR_RE.search(joined):
                    group = joined
                    continue
                if biblio.YEAR_RE.search(joined) and len(joined) > 30:
                    entries.append((None, joined, group, cells))
    if not entries:
        group = ""
        for p in m.paras:
            t = p.text.strip()
            if not t:
                continue
            if biblio.YEAR_RE.search(t) and len(t) > 40 and not re.search(r"на\s+правах|соискател|список\s+верен", t, re.I):
                entries.append((p, t, group, None))
            elif len(t) < 250:
                group = t
    return entries


def check_publications_doc(m, prof, F, session):
    entries = publications_doc_entries(m)
    if not entries:
        F.add("Список публикаций", CRIT, "не удалось выделить записи публикаций", "перечень работ с выходными данными",
              "Положение о присуждении учёных степеней", "manual", "Проверьте документ.")
        return entries
    vak = [e for e in entries if VAK_MARK_RE.search(e[1]) or VAK_MARK_RE.search(e[2] or "")]
    need = prof.get("publications.min_vak")
    if vak and need and len(vak) < need:
        F.add("Публикации ВАК", CRIT, f"отмечено публикаций в изданиях ВАК / Scopus / WoS: {len(vak)}", f"не менее {need}",
              prof.src("publications.min_vak"), "manual", "Проверьте число публикаций по требованиям п. 13 Положения.")
    F.add("Публикации ВАК", MANUAL, f"всего записей: {len(entries)}, с пометкой ВАК/Scopus/WoS/RSCI: {len(vak)}",
          f"каждое издание из перечня ВАК должно входить в перечень на дату публикации; учитываются категории К1–К3; минимум — {need}",
          prof.src("publications.min_vak"), "manual",
          "Сверьте журналы с актуальным перечнем ВАК (vak.minobrnauki.gov.ru) и категориями; укажите номер версии перечня, если требует совет.")
    # таблица формы «Список научных трудов»
    if m.tables:
        hdr = " ".join(para_text(x) for x in m.tables[0][1].iter(qn("w:p"))).lower()[:600]
        need_cols = [("№ п/п", r"№"), ("наименование работы", r"наименовани"), ("форма работы", r"форм"), ("выходные данные", r"выходн"),
                     ("объём (п. л. или с.)", r"объ[её]м"), ("соавторы", r"соавтор")]
        miss = [n for n, rx in need_cols if not re.search(rx, hdr)]
        if miss:
            F.add("Список публикаций", REC, "в таблице нет граф: " + ", ".join(miss),
                  "графы: № п/п; наименование работы, её вид; форма работы; выходные данные; объём; соавторы",
                  "распространённая форма «Список научных трудов» (уточните форму в совете)", "manual", "Сверьте с формой, принятой в организации.")
    all_txt = " ".join(p.text for p in m.paras)
    miss_sign = [x for x, rx in (("«Соискатель ____ И. О. Фамилия»", r"соискател"), ("«Список верен: учёный секретарь (научный руководитель) ____»", r"список\s+верен")) if not re.search(rx, all_txt, re.I)]
    if miss_sign:
        F.add("Список публикаций", REC, "нет строки для подписи: " + "; ".join(miss_sign),
              "подписи соискателя и заверяющего лица", "практика организаций", "manual", "Добавьте строки подписей, если их требует совет.")
    # оформление записей (берём «выходные данные»)
    per_issue = defaultdict(int)
    for p, t, g, cells in entries:
        target = t
        if cells:
            cand = [c for c in cells if biblio.YEAR_RE.search(c)]
            target = max(cand, key=len) if cand else t
        for code, desc, fixable in biblio.check_entry(target, prof):
            if code in ("no_comma",) and cells:
                continue
            per_issue[(code, desc, fixable)] += 1
    for (code, desc, fixable), c in per_issue.items():
        if code in ("no_extent",):
            continue
        F.add("Оформление публикаций", REC if code not in ("no_year", "no_pages") else MAJOR, f"{_cnt(c, ('запись', 'записи', 'записей'))}: {desc}",
              "описание по ГОСТ Р 7.0.100-2018", "ГОСТ Р 7.0.100-2018", "auto" if fixable is True else ("llm" if fixable == "llm" else "manual"),
              "")
    return entries


def check_autoreferat_volume(m, prof, F):
    n = len(m.full_text())
    limit = prof.get("autoreferat.max_chars")
    al = n / 40000
    if limit and n > limit * 1.05:
        sev = MAJOR if n > limit * 1.5 else REC
        F.add("Объём автореферата", sev, f"≈{n:,} знаков (≈{al:.2f} а. л.)".replace(",", " "), f"до {limit:,} знаков (≈{limit / 40000:.1f} а. л.)".replace(",", " "),
              prof.src("autoreferat.max_chars"), "manual", "Сократите автореферат или уточните допустимый объём в совете.")


# =================================================================== согласованность
def _norm(s):
    return re.sub(r"[^\wа-яё]", "", (s or "").lower().replace("ё", "е"))


def _surnames(s):
    return {w.lower() for w in re.findall(r"[А-ЯЁ][а-яё]{2,}", s or "") if not re.match(r"(Научн|Доктор|Кандидат|Профессор|Доцент)", w)}


def cross_check(models, infos, prof, F, session):
    d, a, pubs = models.get("dissertation"), models.get("autoreferat"), models.get("publications")
    di, ai = infos.get("dissertation"), infos.get("autoreferat")
    if di and ai:
        for key, name in (("title", "Название работы"), ("spec_code", "Шифр специальности"), ("author", "ФИО автора"), ("degree", "Искомая степень")):
            x, y = di.get(key), ai.get(key)
            if x and y and _norm(x) != _norm(y):
                ratio = difflib.SequenceMatcher(None, _norm(x), _norm(y)).ratio()
                F.add("Титул диссертации и обложка автореферата", CRIT if ratio < 0.97 else MAJOR, f"{name} различается: «{x[:150]}» / «{y[:150]}»",
                      "полное совпадение в диссертации и автореферате", "Положение о присуждении учёных степеней; ГОСТ Р 7.0.11-2011",
                      "llm", "Привести к единой формулировке (по диссертации).")
        if di.get("spec_name") and ai.get("spec_name") and _norm(di["spec_name"])[:40] != _norm(ai["spec_name"])[:40]:
            F.add("Титул диссертации и обложка автореферата", CRIT, f"наименование специальности различается: «{di['spec_name']}» / «{ai['spec_name']}»",
                  "совпадение с номенклатурой", "Номенклатура научных специальностей", "llm", "Привести к официальному наименованию.")
        if di.get("supervisor") and ai.get("supervisor"):
            if not (_surnames(di["supervisor"]) & _surnames(ai.get("supervisor_block", "") + " " + " ".join(a.front_lines(1)))):
                F.add("Научный руководитель", MAJOR, f"руководитель в диссертации: {di['supervisor']}; в автореферате не найден",
                      "одни и те же данные руководителя", "ГОСТ Р 7.0.11-2011", "manual", "Сверьте данные руководителя.")
    if d and a:
        pd = defense_points(d, ("intro",))
        pa = defense_points(a, ("general",))
        if pd and pa and len(pd) != len(pa):
            F.add("Положения на защиту", MAJOR, f"в диссертации {len(pd)}, в автореферате {len(pa)}", "одинаковый набор положений",
                  "Положение о присуждении учёных степеней", "manual", "Приведите положения к единому составу.")
        elif pd and pa:
            diff = [i + 1 for i, (x, y) in enumerate(zip(pd, pa)) if difflib.SequenceMatcher(None, _norm(x), _norm(y)).ratio() < 0.85]
            if diff:
                F.add("Положения на защиту", REC, "формулировки различаются: положения № " + ", ".join(map(str, diff)),
                      "формулировки положений совпадают дословно", "практика советов", "manual", "Сверьте формулировки.")
    # публикации
    aref_pubs = publication_entries_from_section(a, ("author_pubs",)) if a else []
    doc_pubs = publications_doc_entries(pubs) if pubs else []
    if aref_pubs and doc_pubs:
        if len(aref_pubs) != len(doc_pubs):
            F.add("Публикации", MAJOR, f"в автореферате {_cnt(len(aref_pubs), ('работа', 'работы', 'работ'))}, в списке публикаций {len(doc_pubs)}",
                  "одинаковый перечень (или объяснимое различие: в автореферате — основные работы)", "практика советов", "manual",
                  "Сверьте перечни публикаций.")
        dn = [_norm(t)[:120] for _, t, _, _ in doc_pubs]
        missing = []
        for p, t, g in aref_pubs:
            nt = _norm(biblio.strip_number(t))[:120]
            if not any(difflib.SequenceMatcher(None, nt[:80], x[:200]).find_longest_match(0, min(80, len(nt)), 0, len(x)).size >= 30 for x in dn):
                missing.append(p)
        if missing:
            F.add("Публикации", MAJOR, f"{len(missing)} работ из автореферата не найдены в списке публикаций", "все работы есть в обоих документах",
                  "практика советов", "manual", "Сверьте перечни.", missing)
    for model, keys, name in ((d, ("intro",), "диссертации"), (a, ("general",), "автореферате")):
        if not model:
            continue
        total, vak = claimed_publications(model, keys)
        actual = len(doc_pubs) if doc_pubs else (len(aref_pubs) if aref_pubs else None)
        if total and actual and total != actual:
            F.add("Публикации", MAJOR, f"в {name} заявлено публикаций: {total}, в перечне — {actual}", "цифры совпадают с перечнем работ",
                  "Положение о присуждении учёных степеней", "manual", "Исправьте число публикаций в тексте или перечне.")
        need = prof.get("publications.min_vak")
        if vak is not None and need and vak < need:
            F.add("Публикации ВАК", CRIT, f"в {name} заявлено публикаций в рецензируемых изданиях: {vak}", f"не менее {need}",
                  prof.src("publications.min_vak"), "manual", "Недостаточно публикаций для допуска к защите.")
        vak_marked = [e for e in doc_pubs if VAK_MARK_RE.search(e[1]) or VAK_MARK_RE.search(e[2] or "")] if doc_pubs else []
        if vak is not None and doc_pubs and vak_marked and vak != len(vak_marked):
            F.add("Публикации ВАК", MAJOR, f"в {name} заявлено публикаций в рецензируемых изданиях: {vak}, в списке трудов отмечено: {len(vak_marked)}",
                  "цифры совпадают", "Положение о присуждении учёных степеней", "manual", "Приведите цифры к фактическому перечню.")
        if vak is None and total:
            F.add("Публикации ВАК", MANUAL, f"в {name} не указано число публикаций в изданиях из перечня ВАК",
                  "«… в том числе N в рецензируемых научных изданиях, рекомендованных ВАК»", "практика советов", "manual",
                  "Добавьте формулировку.")


# =================================================================== запуск
def run_document(model, doc_type, prof, session):
    F = Findings(doc_type)
    info = None
    body = model.doc.element.body
    if body.find(".//" + qn("w:ins")) is not None or body.find(".//" + qn("w:del")) is not None:
        F.add("Режим исправлений", MAJOR, "в документе есть непринятые исправления (режим рецензирования)",
              "все исправления приняты, примечания удалены", "подготовка к подаче в совет", "manual",
              "Рецензирование → Принять все исправления; затем повторите проверку.")
    if doc_type in ("dissertation", "autoreferat"):
        check_page_setup(model, prof, F)
        check_page_numbers(model, prof, F)
        info = check_title(model, prof, F, doc_type, session)
        check_structure(model, prof, F, doc_type)
        check_headings(model, prof, F)
        if doc_type == "dissertation":
            check_toc(model, prof, F)
        check_intro(model, prof, F, doc_type)
        check_body(model, prof, F)
        check_captions(model, prof, F)
        if doc_type == "dissertation":
            entries = check_bibliography(model, prof, F) or []
            check_citations(model, prof, F, entries)
            check_abbreviations(model, prof, F)
        else:
            check_autoreferat_volume(model, prof, F)
            pubs = publication_entries_from_section(model, ("author_pubs",))
            per = defaultdict(int)
            for p, t, g in pubs:
                for code, desc, fixable in biblio.check_entry(t, prof):
                    per[(code, desc, fixable)] += 1
            for (code, desc, fixable), c in per.items():
                if code == "no_extent":
                    continue
                F.add("Список работ автора", MAJOR if code in ("no_year", "no_pages") else REC, f"{_cnt(c, ('запись', 'записи', 'записей'))}: {desc}",
                      "описание по ГОСТ Р 7.0.100-2018", "ГОСТ Р 7.0.100-2018", "auto" if fixable is True else ("llm" if fixable == "llm" else "manual"), "")
        check_typography(model, prof, F)
    elif doc_type == "publications":
        check_publications_doc(model, prof, F, session)
    F.items.sort(key=lambda x: SEV_ORDER.get(x["severity"], 9))
    return F, info
