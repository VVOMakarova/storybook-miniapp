"""Профиль требований к оформлению.

Приоритет источников (от высшего к низшему):
  1. письменные требования диссертационного совета / организации (overrides.json);
  2. сложившаяся практика совета — согласованное значение по недавно
     защищённым в нём диссертациям (эталонам);
  3. ГОСТ Р 7.0.11-2011 и смежные стандарты / общепринятая практика.
"""
import json
import math
from collections import Counter

GOST = "ГОСТ Р 7.0.11-2011"
PRACTICE = "общепринятая практика (стандарт не задаёт)"

# ключ: (значение, источник). Список значений = допустимы любые из них.
DEFAULTS = {
    "page.width_mm": (210, f"{GOST}: формат А4"),
    "page.height_mm": (297, f"{GOST}: формат А4"),
    "page.margin_left_mm": (25, f"{GOST}, разд. 5: левое поле 25 мм"),
    "page.margin_right_mm": (10, f"{GOST}, разд. 5: правое поле 10 мм"),
    "page.margin_top_mm": (20, f"{GOST}, разд. 5: верхнее поле 20 мм"),
    "page.margin_bottom_mm": (20, f"{GOST}, разд. 5: нижнее поле 20 мм"),
    "body.font_name": ("Times New Roman", PRACTICE),
    "body.font_size_pt": ([14, 13, 12], f"{GOST}: кегль 12–14 пт"),
    "body.line_spacing": (1.5, f"{GOST}: полуторный интервал"),
    "body.first_line_indent_cm": (1.25, f"{GOST}: одинаковый абзацный отступ по всему тексту; 1,25 см — практика"),
    "body.alignment": ("justify", PRACTICE),
    "body.space_before_pt": (0, PRACTICE),
    "body.space_after_pt": (0, PRACTICE),
    "page_numbers.position": ("top", f"{GOST}: номер страницы в центре верхней части листа"),
    "page_numbers.alignment": ("center", f"{GOST}: номер страницы в центре верхней части листа"),
    "page_numbers.title_hidden": (True, f"{GOST}: титульный лист включают в нумерацию, номер на нём не ставят"),
    "headings.trailing_period": (False, f"{GOST}: заголовки без точки в конце"),
    "headings.level1_case": ("upper", PRACTICE),
    "headings.level1_alignment": ("center", PRACTICE),
    "headings.chapter_new_page": (True, PRACTICE),
    "headings.chapter_prefix": (None, "не проверяется (допустимы оба варианта)"),
    "structure.toc_title": (["ОГЛАВЛЕНИЕ", "СОДЕРЖАНИЕ"], f"{GOST}: «Оглавление»"),
    "captions.figure_label": ("Рисунок", "ГОСТ 7.32-2017 / ГОСТ 2.105: «Рисунок 1.1 – Название»"),
    "captions.figure_separator": ("–", "ГОСТ 7.32-2017: тире между номером и названием"),
    "captions.figure_alignment": ("center", "ГОСТ 7.32-2017: подпись рисунка по центру, под рисунком"),
    "captions.figure_numbering": (None, "допустима сквозная или поглавная нумерация — главное единообразие"),
    "captions.table_label": ("Таблица", "ГОСТ 7.32-2017: «Таблица 1.1 – Название»"),
    "captions.table_separator": ("–", "ГОСТ 7.32-2017: тире между номером и названием"),
    "captions.table_alignment": ("left", "ГОСТ 7.32-2017: название таблицы над таблицей слева"),
    "captions.table_numbering": (None, "допустима сквозная или поглавная нумерация — главное единообразие"),
    "captions.table_title_layout": (None, "не проверяется"),
    "bibliography.heading": (["СПИСОК ЛИТЕРАТУРЫ", "СПИСОК ИСПОЛЬЗОВАННОЙ ЛИТЕРАТУРЫ", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", "СПИСОК ЛИТЕРАТУРЫ И ИСТОЧНИКОВ", "БИБЛИОГРАФИЧЕСКИЙ СПИСОК"], f"{GOST}: «Список литературы»"),
    "bibliography.standard": ("ГОСТ Р 7.0.100-2018", "ГОСТ Р 7.0.100-2018 (библиографическое описание)"),
    "bibliography.order": (None, "порядок (алфавитный / по упоминанию) выбирает автор — главное единообразие"),
    "bibliography.separator_style": (None, "ГОСТ Р 7.0.100-2018 допускает «. – » и «. » — главное единообразие"),
    "bibliography.city_style": (None, "единообразие написания места издания"),
    "bibliography.electronic_marker": ("Текст : электронный", "ГОСТ Р 7.0.100-2018 (вместо «[Электронный ресурс]» по ГОСТ 7.1-2003)"),
    "bibliography.content_type_area": (None, "по требованию совета"),
    "citations.style": (None, "ГОСТ Р 7.0.5-2008: затекстовые [12, с. 45] или подстрочные — определяется по документу"),
    "citations.with_pages": (None, "ГОСТ Р 7.0.5-2008"),
    "autoreferat.max_chars": (40000, f"{GOST}: объём автореферата кандидатской — около 1 а. л. (40 000 знаков)"),
    "publications.min_vak": (2, "Положение о присуждении учёных степеней (ПП РФ № 842), п. 13"),
}

NUM_TOL = {
    "page.margin_left_mm": 1.0, "page.margin_right_mm": 1.0, "page.margin_top_mm": 1.0, "page.margin_bottom_mm": 1.0,
    "page.width_mm": 2.0, "page.height_mm": 2.0,
    "body.font_size_pt": 0.01, "body.line_spacing": 0.06, "body.first_line_indent_cm": 0.06,
    "body.space_before_pt": 0.6, "body.space_after_pt": 0.6,
}

LABELS = {
    "page.width_mm": "Ширина листа, мм", "page.height_mm": "Высота листа, мм",
    "page.margin_left_mm": "Левое поле, мм", "page.margin_right_mm": "Правое поле, мм",
    "page.margin_top_mm": "Верхнее поле, мм", "page.margin_bottom_mm": "Нижнее поле, мм",
    "body.font_name": "Шрифт основного текста", "body.font_size_pt": "Кегль основного текста, пт",
    "body.line_spacing": "Межстрочный интервал", "body.first_line_indent_cm": "Абзацный отступ, см",
    "body.alignment": "Выравнивание основного текста", "body.space_before_pt": "Интервал перед абзацем, пт",
    "body.space_after_pt": "Интервал после абзаца, пт", "page_numbers.position": "Номер страницы: верх/низ",
    "page_numbers.alignment": "Номер страницы: выравнивание", "page_numbers.title_hidden": "Номер на титульном листе не ставится",
    "headings.trailing_period": "Точка в конце заголовков", "headings.level1_case": "Регистр заголовков 1-го уровня",
    "headings.level1_alignment": "Выравнивание заголовков 1-го уровня", "headings.chapter_new_page": "Главы с новой страницы",
    "headings.chapter_prefix": "Слово «ГЛАВА» в заголовках глав", "structure.toc_title": "Заголовок оглавления",
    "captions.figure_label": "Подпись рисунка: слово", "captions.figure_separator": "Подпись рисунка: разделитель",
    "captions.figure_alignment": "Подпись рисунка: выравнивание", "captions.figure_numbering": "Нумерация рисунков",
    "captions.table_label": "Название таблицы: слово", "captions.table_separator": "Название таблицы: разделитель",
    "captions.table_alignment": "Название таблицы: выравнивание", "captions.table_numbering": "Нумерация таблиц",
    "captions.table_title_layout": "Название таблицы: на одной строке с номером",
    "bibliography.heading": "Заголовок списка литературы", "bibliography.standard": "Стандарт описания источников",
    "bibliography.order": "Порядок списка литературы", "bibliography.separator_style": "Разделитель областей описания",
    "bibliography.city_style": "Место издания", "bibliography.electronic_marker": "Обозначение электронных ресурсов",
    "bibliography.content_type_area": "Область «Текст : непосредственный/электронный»",
    "citations.style": "Вид ссылок на источники", "citations.with_pages": "Страницы в ссылках",
    "autoreferat.max_chars": "Объём автореферата, знаков", "publications.min_vak": "Минимум публикаций ВАК",
}

VALUE_LABELS = {
    "justify": "по ширине", "left": "по левому краю", "center": "по центру", "right": "по правому краю",
    "top": "вверху", "bottom": "внизу", "upper": "ПРОПИСНЫМИ", "as_is": "как в тексте",
    "chapter": "поглавная (1.1)", "through": "сквозная (1, 2, 3)", "alphabetical": "алфавитный",
    "citation_or_other": "по порядку упоминания / иной", "dot_dash": "«. – »", "dot": "«. »",
    "full": "полностью (Москва)", "abbrev": "сокращённо (М.)", "brackets": "в квадратных скобках [12, с. 45]",
    "footnotes": "подстрочные", "same_line": "да", "next_line": "нет (номер отдельной строкой)",
    True: "да", False: "нет", "none": "нет", "ГЛАВА": "да (ГЛАВА 1. …)",
}


def human(v):
    if isinstance(v, list):
        return " / ".join(human(x) for x in v)
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return (str(int(v)) if float(v).is_integer() else str(v)).replace(".", ",")
    if isinstance(v, bool) or v in VALUE_LABELS:
        try:
            return VALUE_LABELS.get(v, str(v))
        except TypeError:
            return str(v)
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


class Profile:
    def __init__(self, data):
        self.values = data.get("values", {})
        self.sources = data.get("sources", {})
        self.data = data

    def for_doc(self, doc_type):
        """Профиль для конкретного документа (у автореферата — свой)."""
        if doc_type == "autoreferat" and "aref" in self.data:
            return Profile(self.data["aref"])
        return self

    def get(self, key, default=None):
        return self.values.get(key, default)

    def src(self, key):
        return self.sources.get(key, "")

    def first(self, key):
        v = self.values.get(key)
        return v[0] if isinstance(v, list) else v

    def ok(self, key, actual):
        """Соответствует ли фактическое значение профилю."""
        exp = self.values.get(key)
        if exp is None or actual is None:
            return True
        exps = exp if isinstance(exp, list) else [exp]
        for e in exps:
            if isinstance(e, (int, float)) and not isinstance(e, bool) and isinstance(actual, (int, float)):
                if abs(float(e) - float(actual)) <= NUM_TOL.get(key, 0.01):
                    return True
            elif isinstance(e, str) and isinstance(actual, str):
                if e.strip().lower() == actual.strip().lower():
                    return True
            elif e == actual:
                return True
        return False

    @staticmethod
    def load(path):
        with open(path, encoding="utf-8") as f:
            return Profile(json.load(f))


def _consensus(values):
    vals = [v for v in values if v is not None]
    if not vals:
        return None, 0, 0
    c = Counter(json.dumps(v, ensure_ascii=False, sort_keys=True) for v in vals)
    top, cnt = c.most_common(1)[0]
    return json.loads(top), cnt, len(vals)


AREF_DEFAULTS = {
    "page.width_mm": ([210, 148], f"{GOST}: автореферат — А4 или брошюра А5"),
    "page.height_mm": ([297, 210], f"{GOST}: автореферат — А4 или брошюра А5"),
    "page.margin_left_mm": (None, "не проверяется без эталонов/требований (зависит от формата печати)"),
    "page.margin_right_mm": (None, "не проверяется без эталонов/требований"),
    "page.margin_top_mm": (None, "не проверяется без эталонов/требований"),
    "page.margin_bottom_mm": (None, "не проверяется без эталонов/требований"),
    "body.font_size_pt": ([14, 13, 12, 11], "автореферат печатается типографским способом — кегль обычно 11–14 пт"),
    "body.line_spacing": ([1.0, 1.15, 1.5], "для автореферата допускается одинарный интервал"),
    "body.first_line_indent_cm": (None, "не проверяется без эталонов (главное — единообразие)"),
    "page_numbers.position": (["top", "bottom"], "не проверяется без эталонов"),
    "page_numbers.alignment": (["center", "right"], "не проверяется без эталонов"),
    "headings.chapter_new_page": (False, "в автореферате разделы не обязаны начинаться с новой страницы"),
}


def build(refs, overrides=None, session=None):
    """refs — эталоны (диссертации и авторефераты); overrides — {ключ: значение},
    ключи с префиксом «aref:» относятся к автореферату."""
    overrides = dict(overrides or {})
    session = session or {}
    diss_refs = [r for r in refs if r.get("_ref_kind", "dissertation") == "dissertation"]
    aref_refs = [r for r in refs if r.get("_ref_kind") == "autoreferat"]
    ov_sources = overrides.pop("_sources", {})
    ov_notes = overrides.pop("_notes", [])
    ov_main = {k: v for k, v in overrides.items() if not k.startswith("aref:")}
    ov_aref = {k[5:]: v for k, v in overrides.items() if k.startswith("aref:")}
    src_main = {k: v for k, v in ov_sources.items() if not k.startswith("aref:")}
    src_aref = {k[5:]: v for k, v in ov_sources.items() if k.startswith("aref:")}
    main = _build(diss_refs, ov_main, src_main, session, {})
    # автореферат: наследует общие правила (шрифт, подписи, библиография), но со своими параметрами страницы/текста
    inherit = {k: (main["values"][k], main["sources"][k]) for k in main["values"]}
    for k in ("page.margin_left_mm", "page.margin_right_mm", "page.margin_top_mm", "page.margin_bottom_mm",
              "body.font_size_pt", "body.line_spacing", "body.first_line_indent_cm", "page.width_mm", "page.height_mm",
              "page_numbers.position", "page_numbers.alignment", "headings.chapter_new_page"):
        # параметры страницы и текста диссертации к автореферату не применяются:
        # для автореферата их задают только ключи с префиксом aref: или эталонные авторефераты
        inherit.pop(k, None)
    aref = _build(aref_refs, ov_aref, src_aref, session, {**{k: v for k, v in inherit.items()}, **AREF_DEFAULTS})
    main["notes"] = ov_notes
    main["aref"] = {"values": aref["values"], "sources": aref["sources"], "conflicts": aref["conflicts"],
                    "refs": aref["refs"]}
    main["refs_aref"] = aref["refs"]
    return main


def _build(refs, overrides, ov_sources, session, extra_defaults):
    values, sources, evidence, conflicts = {}, {}, {}, []

    # минимум публикаций по отрасли
    defaults = dict(DEFAULTS)
    defaults.update(extra_defaults)
    if session.get("field_group") == "social_humanities":
        defaults["publications.min_vak"] = (3, "Положение о присуждении учёных степеней, п. 13: для общественных, гуманитарных, социально-экономических наук, искусствоведения и культурологии — не менее 3")
    elif session.get("field_group"):
        defaults["publications.min_vak"] = (2, "Положение о присуждении учёных степеней, п. 13: для остальных отраслей — не менее 2")
    if session.get("degree") == "doctor":
        defaults["publications.min_vak"] = (15 if session.get("field_group") == "social_humanities" else 10, "Положение о присуждении учёных степеней, п. 13 (докторская)")
        defaults["autoreferat.max_chars"] = (80000, f"{GOST}: объём автореферата докторской — около 2 а. л.")

    keys = set(defaults) | {k for r in refs for k in r if not k.startswith("_")} | set(overrides)
    docx_refs = [r for r in refs if r.get("_kind") == "docx"]
    for key in sorted(keys):
        if key in overrides:
            values[key] = overrides[key]
            sources[key] = ov_sources.get(key, "требования диссертационного совета / организации")
        pool = refs
        if key.startswith("page.margin") and docx_refs:
            pool = docx_refs  # в PDF поля оцениваются приблизительно
        ref_vals = [r.get(key) for r in pool]
        cons, cnt, n = _consensus(ref_vals)
        evidence[key] = [r.get(key) for r in refs]
        if key in overrides:
            if cons is not None and n and not Profile({"values": {key: overrides[key]}}).ok(key, cons):
                conflicts.append(f"{LABELS.get(key, key)}: требования совета — {human(overrides[key])}, в защищённых диссертациях — {human(cons)} ({cnt} из {n}). Применяются требования совета.")
            continue
        if cons is not None and (n == 1 or cnt * 2 > n or (n == 2 and cnt == 2)):
            values[key] = cons
            pdf_note = " (оценка по PDF)" if all(r.get("_kind") == "pdf" for r in pool) and key.startswith("page.margin") else ""
            sources[key] = f"практика совета: {cnt} из {n} защищённых диссертаций{pdf_note}"
            if key in defaults:
                d, dsrc = defaults[key]
                if d is not None and not Profile({"values": {key: d}}).ok(key, cons):
                    conflicts.append(f"{LABELS.get(key, key)}: в защищённых диссертациях — {human(cons)}, по умолчанию ({dsrc}) — {human(d)}. Применяется практика совета.")
            continue
        if key in defaults:
            d, dsrc = defaults[key]
            values[key] = d
            sources[key] = dsrc
            if cons is not None and n > 1:
                conflicts.append(f"{LABELS.get(key, key)}: защищённые диссертации расходятся между собой ({', '.join(human(v) for v in ref_vals if v is not None)}); применено значение по умолчанию — {human(d)}.")
    return {
        "values": values,
        "sources": sources,
        "evidence": evidence,
        "conflicts": conflicts,
        "notes": [],
        "refs": [r.get("_source") for r in refs],
        "ref_title_lines": {r.get("_source"): r.get("_title_lines", []) for r in refs},
        "ref_bib_samples": {r.get("_source"): r.get("_bib_samples", []) for r in refs},
        "ref_structure": {r.get("_source"): r.get("_structure", []) for r in refs},
    }
