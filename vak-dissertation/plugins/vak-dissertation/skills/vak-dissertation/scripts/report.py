"""Отчёты в формате Word: о нарушениях (этап START) и об исправлениях (ДАЛЕЕ)."""
import datetime
import os
from collections import Counter, defaultdict

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

from checks import CRIT, MAJOR, REC, MANUAL, SEV_ORDER, DOC_NAMES
from vakprofile import LABELS, human

SEV_COLORS = {CRIT: "F4CCCC", MAJOR: "FCE5CD", REC: "FFF2CC", MANUAL: "D9E2F3"}
FIX_LABEL = {"auto": "Автоматически (ДАЛЕЕ)", "llm": "Claude перепишет (ДАЛЕЕ)", "manual": "Вручную"}
PROFILE_KEYS = ["page.margin_left_mm", "page.margin_right_mm", "page.margin_top_mm", "page.margin_bottom_mm",
                "body.font_name", "body.font_size_pt", "body.line_spacing", "body.first_line_indent_cm", "body.alignment",
                "page_numbers.position", "page_numbers.alignment", "headings.level1_case", "headings.level1_alignment",
                "headings.chapter_new_page", "headings.chapter_prefix", "structure.toc_title", "captions.figure_label",
                "captions.figure_separator", "captions.figure_numbering", "captions.table_label", "captions.table_alignment",
                "captions.table_numbering", "bibliography.heading", "bibliography.order", "bibliography.separator_style",
                "bibliography.city_style", "bibliography.electronic_marker", "citations.style", "autoreferat.max_chars",
                "publications.min_vak"]


def _shade(cell, color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def _repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def _base_doc(landscape=True):
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    st.font.size = Pt(11)
    st.paragraph_format.space_after = Pt(4)
    for name in ("Heading 1", "Heading 2", "Title"):
        s = doc.styles[name]
        s.font.name = "Times New Roman"
        s.font.color.rgb = RGBColor(0x1F, 0x2A, 0x44)
    sec = doc.sections[0]
    if landscape:
        sec.orientation = WD_ORIENT.LANDSCAPE
        sec.page_width, sec.page_height = Mm(297), Mm(210)
    for a in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, a, Mm(15))
    return doc


def _table(doc, header, rows, widths=None, sev_col=None):
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0]
    _repeat_header(hdr)
    for i, h in enumerate(header):
        c = hdr.cells[i]
        c.text = ""
        run = c.paragraphs[0].add_run(h)
        run.bold = True
        run.font.size = Pt(10)
        _shade(c, "D9D9D9")
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            run = cells[i].paragraphs[0].add_run(str(v) if v is not None else "")
            run.font.size = Pt(10)
            if sev_col is not None and i == sev_col and v in SEV_COLORS:
                _shade(cells[i], SEV_COLORS[v])
    if widths:
        t.autofit = False
        grid = t._tbl.tblGrid
        for i, gc in enumerate(grid.findall(qn("w:gridCol"))):
            if i < len(widths):
                gc.set(qn("w:w"), str(int(widths[i] * 56.7)))
        tblPr = t._tbl.tblPr
        layout = OxmlElement("w:tblLayout")
        layout.set(qn("w:type"), "fixed")
        tblPr.append(layout)
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Mm(w)
    return t


def _where(f):
    parts = []
    if f.get("where"):
        parts.append(f["where"])
    for ex in f.get("examples", [])[:2]:
        snip = ex["snippet"] if len(ex["snippet"]) <= 45 else ex["snippet"][:45].rstrip() + "…"
        parts.append(f"{ex['loc']}: «{snip}»")
    more = (f.get("count") or 0) - len(f.get("examples", [])[:2])
    if f.get("examples") and more > 0:
        parts.append(f"… и ещё {more}")
    return "\n".join(parts) if parts else "весь документ"


def _meta(doc, session, profile_data, files):
    rows = [
        ("Организация", session.get("university", "—")),
        ("Диссертационный совет", session.get("council_code", "—") + (f" ({session['council_url']})" if session.get("council_url") else "")),
        ("Научная специальность", " ".join(x for x in (session.get("specialty_code", ""), session.get("specialty_name", "")) if x) or "—"),
        ("Отрасль науки / степень", f"{session.get('science_branch', '—')} / {'доктор' if session.get('degree') == 'doctor' else 'кандидат'} наук"),
        ("Проверенные документы", "\n".join(f"{DOC_NAMES.get(k, k)}: {os.path.basename(v)}" for k, v in files.items() if v) or "—"),
        ("Эталоны (защищённые работы)", "\n".join(os.path.basename(x) for x in profile_data.get("refs", [])) or "не представлены — использованы ГОСТ и общепринятая практика"),
        ("Требования совета", "\n".join(os.path.basename(x) for x in session.get("requirements", [])) or "не представлены"),
        ("Дата", datetime.date.today().strftime("%d.%m.%Y")),
    ]
    _table(doc, ["Параметр", "Значение"], rows, widths=[70, 190])


def build_check_report(path, session, profile_data, findings, files):
    doc = _base_doc()
    doc.add_heading("Отчёт о проверке оформления диссертационных материалов", level=0)
    p = doc.add_paragraph("Этап 1 (START): выявление нарушений. Исправления не вносились. Научное содержание и оригинальность текста "
                          "(«Антиплагиат») не оцениваются.")
    p.runs[0].italic = True
    doc.add_heading("1. Исходные данные", level=1)
    _meta(doc, session, profile_data, files)

    doc.add_heading("2. Сводка", level=1)
    by_doc = defaultdict(Counter)
    autos = Counter()
    for f in findings:
        by_doc[f["doc"]][f["severity"]] += 1
        if f["fix"] in ("auto", "llm"):
            autos[f["doc"]] += 1
    rows = []
    for d in ("dissertation", "autoreferat", "publications", "cross"):
        if d in by_doc:
            c = by_doc[d]
            rows.append((DOC_NAMES[d], c[CRIT], c[MAJOR], c[REC], c[MANUAL], autos[d]))
    tot = Counter(f["severity"] for f in findings)
    rows.append(("Итого", tot[CRIT], tot[MAJOR], tot[REC], tot[MANUAL], sum(autos.values())))
    _table(doc, ["Документ", "Критично", "Существенно", "Рекомендации", "Проверить вручную", "Будет исправлено на этапе ДАЛЕЕ"], rows,
           widths=[60, 30, 30, 30, 35, 55])
    doc.add_paragraph()
    legend = doc.add_paragraph()
    legend.add_run("Уровни: ").bold = True
    legend.add_run("«критично» — может стать основанием для отказа в приёме к защите или серьёзных замечаний; "
                   "«существенно» — нарушение ГОСТ / требований совета; «рекомендация» — единообразие и качество набора; "
                   "«проверить вручную» — автоматически не проверяется.")

    doc.add_heading("3. Профиль требований, по которому шла проверка", level=1)
    doc.add_paragraph("Приоритет: письменные требования совета → практика совета (недавно защищённые диссертации) → ГОСТ Р 7.0.11-2011 и смежные стандарты.")
    vals, srcs = profile_data["values"], profile_data["sources"]
    rows = [(LABELS.get(k, k), human(vals.get(k)), srcs.get(k, "")) for k in PROFILE_KEYS if vals.get(k) is not None]
    _table(doc, ["Параметр", "Значение", "Источник"], rows, widths=[75, 70, 120])
    if profile_data.get("conflicts"):
        doc.add_paragraph()
        doc.add_paragraph("Расхождения источников:").runs[0].bold = True
        for c in profile_data["conflicts"]:
            doc.add_paragraph(c, style="List Bullet")

    if profile_data.get("notes"):
        doc.add_paragraph()
        doc.add_paragraph("Требования совета, которые проверены вручную или требуют уточнения:").runs[0].bold = True
        for n in profile_data["notes"]:
            doc.add_paragraph(n, style="List Bullet")

    sec_no = 4
    for d in ("dissertation", "autoreferat", "publications", "cross"):
        items = [f for f in findings if f["doc"] == d]
        if not items:
            continue
        doc.add_heading(f"{sec_no}. {DOC_NAMES[d]}: нарушения ({len(items)})", level=1)
        sec_no += 1
        items.sort(key=lambda f: (SEV_ORDER.get(f["severity"], 9), f["category"]))
        rows = []
        for i, f in enumerate(items, 1):
            rows.append((i, f["severity"], f["category"], _where(f), f["found"], f["expected"], f["rule"],
                         FIX_LABEL.get(f["fix"], f["fix"]) + (f"\n{f['how']}" if f.get("how") and f["fix"] == "manual" else "")))
        _table(doc, ["№", "Уровень", "Категория", "Где", "Найдено", "Требуется", "Основание", "Исправление"], rows,
               widths=[9, 27, 25, 56, 45, 40, 37, 28], sev_col=1)

    doc.add_heading(f"{sec_no}. Что нужно сделать вручную", level=1)
    manual = [f for f in findings if f["fix"] == "manual" and f["severity"] in (CRIT, MAJOR, MANUAL)]
    if manual:
        for f in sorted(manual, key=lambda f: SEV_ORDER[f["severity"]]):
            doc.add_paragraph(f"[{DOC_NAMES[f['doc']]}] {f['category']}: {f['found']}. {f.get('how', '')}", style="List Number")
    else:
        doc.add_paragraph("Критичных и существенных нарушений, требующих ручной работы, не выявлено.")
    doc.add_paragraph("Рекомендации, которые нужно выполнить вручную, указаны в таблицах выше (графа «Исправление»).").runs[0].italic = True
    sec_no += 1
    doc.add_heading(f"{sec_no}. Ограничения проверки", level=1)
    for t in ("Скилл не оценивает научное содержание и не заменяет проверку в системе «Антиплагиат».",
              "Номера страниц указаны приблизительно (по конвертации в PDF); привязка «раздел, абзац» точнее.",
              "Вхождение журналов в перечень ВАК и их категории (К1–К3) нужно сверить на сайте ВАК на дату публикации.",
              "Окончательные требования определяет диссертационный совет — при сомнениях уточните у учёного секретаря."):
        doc.add_paragraph(t, style="List Bullet")
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.add_run("Следующий шаг: ").bold = True
    p.add_run("напишите ДАЛЕЕ — будут подготовлены исправленные копии документов (исходные файлы не изменяются) и отчёт об исправлениях.")
    doc.save(path)


def build_fix_report(path, session, logs, warnings, before, after, outputs, edits_count):
    doc = _base_doc()
    doc.add_heading("Отчёт об исправлениях", level=0)
    p = doc.add_paragraph("Этап 2 (ДАЛЕЕ). Исходные файлы не изменялись — исправления внесены в копии.")
    p.runs[0].italic = True
    doc.add_heading("1. Исправленные файлы", level=1)
    _table(doc, ["Документ", "Файл"], [(DOC_NAMES.get(k, k), os.path.basename(v)) for k, v in outputs.items()], widths=[70, 190])
    doc.add_heading("2. Итог", level=1)
    rows = []
    for d in ("dissertation", "autoreferat", "publications", "cross"):
        b = Counter(f["severity"] for f in before if f["doc"] == d)
        a = Counter(f["severity"] for f in after if f["doc"] == d)
        if b or a:
            rows.append((DOC_NAMES[d], f"{b[CRIT]} → {a[CRIT]}", f"{b[MAJOR]} → {a[MAJOR]}", f"{b[REC]} → {a[REC]}", f"{b[MANUAL]} → {a[MANUAL]}"))
    _table(doc, ["Документ", "Критично (было → стало)", "Существенно", "Рекомендации", "Проверить вручную"], rows, widths=[60, 50, 45, 45, 45])
    doc.add_heading("3. Внесённые изменения", level=1)
    for d, items in logs.items():
        if not items:
            continue
        doc.add_heading(DOC_NAMES.get(d, d), level=2)
        _table(doc, ["Категория", "Изменение"], [(x["category"], x["detail"]) for x in items], widths=[70, 190])
    if warnings:
        doc.add_heading("4. Предупреждения", level=1)
        for w in warnings:
            doc.add_paragraph(w, style="List Bullet")
    doc.add_heading("5. Осталось исправить вручную", level=1)
    rest = [f for f in after if f["severity"] in (CRIT, MAJOR, REC)]
    if rest:
        rows = []
        for i, f in enumerate(sorted(rest, key=lambda f: (SEV_ORDER[f["severity"]], f["doc"])), 1):
            rows.append((i, DOC_NAMES[f["doc"]], f["severity"], f["category"], _where(f), f["found"], f.get("how") or f["expected"]))
        _table(doc, ["№", "Документ", "Уровень", "Категория", "Где", "Найдено", "Что сделать"], rows,
               widths=[8, 28, 20, 30, 60, 55, 55], sev_col=2)
    else:
        doc.add_paragraph("Нарушений, выявляемых автоматически, не осталось.")
    doc.add_heading("6. Что сделать после открытия файлов в Word", level=1)
    for t in ("При открытии Word предложит обновить поля — согласитесь (или Ctrl+A, затем F9): обновятся оглавление и номера страниц.",
              "Пролистайте документ: проверьте переносы таблиц и рисунков, пустые страницы перед главами, титульный лист.",
              "Сверьте список литературы: записи, переписанные по ГОСТ Р 7.0.100-2018, нужно проверить по источникам.",
              "Отправьте исправленные файлы научному руководителю / учёному секретарю для финальной сверки."):
        doc.add_paragraph(t, style="List Number")
    doc.save(path)
