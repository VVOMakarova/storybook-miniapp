"""Генератор синтетических тестовых документов (все данные вымышлены).

  python3 tests/make_samples.py OUT_DIR

Создаёт:
  reference_dissertation.docx (+ .pdf, если есть LibreOffice) — «защищённая в совете» работа,
      оформленная по практике совета: поля 30/15/20/20, TNR 14, 1,5, номер сверху по центру;
  dissertation.docx — работа соискателя с типичными ошибками;
  autoreferat.docx — автореферат с ошибками и расхождениями с диссертацией;
  publications.docx — список научных трудов (таблица);
  requirements.txt — «требования совета» в свободной форме.
"""
import os
import shutil
import subprocess
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, Cm

LOREM = ("Развитие региональной экономики определяется совокупностью институциональных, инфраструктурных и человеческих факторов, "
         "влияние которых на темпы роста валового регионального продукта различается в зависимости от отраслевой структуры. ")


def base(doc, margins=(30, 15, 20, 20), font="Times New Roman", size=14):
    s = doc.sections[0]
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = [Mm(x) for x in margins]
    st = doc.styles["Normal"]
    st.font.name = font
    st.element.rPr.rFonts.set(qn("w:hAnsi"), font)
    st.font.size = Pt(size)
    pf = st.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after = Pt(0)
    pf.space_before = Pt(0)
    for h in ("Heading 1", "Heading 2"):
        hs = doc.styles[h]
        hs.font.name = font
        hs.element.rPr.rFonts.set(qn("w:hAnsi"), font)
        hs.font.size = Pt(size)
        hs.font.bold = True
        hs.font.color.rgb = None
        hs.paragraph_format.space_before = Pt(0)
        hs.paragraph_format.space_after = Pt(12)


def page_number(doc, where="top", align="center"):
    sec = doc.sections[0]
    sec.different_first_page_header_footer = (where == "top")
    part = sec.header if where == "top" else sec.footer
    p = part.paragraphs[0]
    p.alignment = {"center": WD_ALIGN_PARAGRAPH.CENTER, "right": WD_ALIGN_PARAGRAPH.RIGHT}[align]
    for kind, val in (("begin", None), ("instr", " PAGE "), ("separate", None), ("t", "2"), ("end", None)):
        r = OxmlElement("w:r")
        if kind in ("begin", "separate", "end"):
            fc = OxmlElement("w:fldChar"); fc.set(qn("w:fldCharType"), kind); r.append(fc)
        elif kind == "instr":
            it = OxmlElement("w:instrText"); it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); it.text = val; r.append(it)
        else:
            t = OxmlElement("w:t"); t.text = val; r.append(t)
        p._p.append(r)


def para(doc, text, indent=1.25, align=WD_ALIGN_PARAGRAPH.JUSTIFY, font=None, size=None, ls=None, italic_part=None):
    p = doc.add_paragraph()
    if italic_part and italic_part in text:
        a, b = text.split(italic_part, 1)
        p.add_run(a)
        r = p.add_run(italic_part); r.italic = True
        p.add_run(b)
    else:
        p.add_run(text)
    p.paragraph_format.first_line_indent = Cm(indent)
    p.alignment = align
    if ls:
        p.paragraph_format.line_spacing = ls
    for r in p.runs:
        if font:
            r.font.name = font
            r._element.rPr.rFonts.set(qn("w:hAnsi"), font)
        if size:
            r.font.size = Pt(size)
    return p


def center(doc, text, bold=False, upper=False):
    p = doc.add_paragraph()
    r = p.add_run(text.upper() if upper else text)
    r.bold = bold
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    return p


def right(doc, text):
    p = doc.add_paragraph(text)
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.first_line_indent = Cm(0)
    return p


def page_break(doc):
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def heading(doc, text, level=1, new_page=True):
    h = doc.add_heading(text, level=level)
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT
    h.paragraph_format.page_break_before = new_page and level == 1
    h.paragraph_format.first_line_indent = Cm(0) if level == 1 else Cm(1.25)
    return h


def image(doc, path):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.add_run().add_picture(path, width=Cm(8))


def table(doc, rows=3):
    t = doc.add_table(rows=rows, cols=3)
    t.style = "Table Grid"
    for i in range(rows):
        for j in range(3):
            t.cell(i, j).text = "Показатель" if i == 0 else f"{i * 10 + j}"


def make_png(path):
    try:
        from PIL import Image, ImageDraw
        im = Image.new("RGB", (400, 200), "white")
        d = ImageDraw.Draw(im)
        d.rectangle([20, 20, 380, 180], outline="black")
        d.line([20, 180, 380, 20], fill="black", width=3)
        im.save(path)
    except ImportError:
        import base64
        png = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")
        open(path, "wb").write(png)


INTRO_FULL = [
    ("Актуальность темы исследования. ", LOREM * 2),
    ("Степень разработанности темы. ", LOREM),
    ("Цель и задачи исследования. ", "Целью работы является разработка методики оценки. Задачи: 1) обобщить подходы; 2) построить модель. " + LOREM),
    ("Объект и предмет исследования. ", "Объект исследования — экономика регионов; предмет исследования — факторы роста. " + LOREM),
    ("Научная новизна. ", LOREM),
    ("Теоретическая и практическая значимость работы. ", LOREM),
    ("Методология и методы исследования. ", LOREM),
    ("Положения, выносимые на защиту:", ""),
    ("Степень достоверности и апробация результатов. ", "Результаты докладывались на конференциях. " + LOREM),
    ("Соответствие паспорту научной специальности. ", LOREM),
    ("Публикации. ", "По теме диссертации опубликовано 4 научные работы, в том числе 3 в рецензируемых научных изданиях, рекомендованных ВАК. "),
]
POINTS = ["1. Предложена классификация факторов регионального роста, учитывающая отраслевую структуру экономики.",
          "2. Разработана эконометрическая модель оценки вклада инфраструктурных факторов.",
          "3. Обоснованы рекомендации по совершенствованию региональной экономической политики."]

BIB_GOOD = [
    "Белов, А. В. Региональная экономика : учебник / А. В. Белов. – Москва : Наука, 2020. – 312 с.",
    "Гранберг, А. Г. Основы региональной экономики : учебник / А. Г. Гранберг. – Москва : ГУ ВШЭ, 2019. – 495 с.",
    "Иванов, И. И. Факторы роста регионов / И. И. Иванов // Вопросы экономики. – 2021. – № 5. – С. 45–60.",
    "Петров, П. П. Инфраструктура и рост / П. П. Петров, С. С. Сидоров // Регион: экономика и социология. – 2022. – № 2. – С. 12–30.",
    "Росстат. Регионы России. Социально-экономические показатели. – Текст : электронный. – URL: https://rosstat.gov.ru/folder/210 (дата обращения: 10.09.2024).",
    "Barro, R. J. Economic growth in a cross section of countries / R. J. Barro // The Quarterly Journal of Economics. – 1991. – Vol. 106, № 2. – P. 407–443.",
]


def reference(out, png):
    doc = Document()
    base(doc)
    page_number(doc, "top", "center")
    center(doc, "Федеральное государственное бюджетное образовательное учреждение высшего образования «Северный государственный университет»")
    right(doc, "На правах рукописи")
    center(doc, "Сидорова Анна Петровна")
    center(doc, "ИНСТИТУЦИОНАЛЬНЫЕ ФАКТОРЫ РАЗВИТИЯ РЕГИОНАЛЬНЫХ ЭКОНОМИЧЕСКИХ СИСТЕМ", bold=True)
    center(doc, "Специальность 5.2.3. Региональная и отраслевая экономика")
    center(doc, "Диссертация на соискание ученой степени кандидата экономических наук")
    right(doc, "Научный руководитель: доктор экономических наук, профессор Кузнецов Олег Иванович")
    center(doc, "Архангельск – 2024")
    heading(doc, "ОГЛАВЛЕНИЕ", new_page=True)
    for t in ("ВВЕДЕНИЕ\t3", "ГЛАВА 1. ТЕОРЕТИЧЕСКИЕ ОСНОВЫ\t8", "ЗАКЛЮЧЕНИЕ\t20", "СПИСОК ЛИТЕРАТУРЫ\t22"):
        p = doc.add_paragraph(t); p.style = doc.styles["toc 1"] if "toc 1" in [s.name for s in doc.styles] else p.style
    heading(doc, "ВВЕДЕНИЕ")
    for a, b in INTRO_FULL:
        para(doc, a + b)
        if a.startswith("Положения"):
            for pt in POINTS:
                para(doc, pt)
    heading(doc, "ГЛАВА 1. ТЕОРЕТИЧЕСКИЕ ОСНОВЫ ИССЛЕДОВАНИЯ")
    heading(doc, "1.1 Понятие регионального роста", level=2, new_page=False)
    for k in range(6):
        para(doc, LOREM * 3 + f"Это подтверждается исследованиями [{k % 6 + 1}, с. {10 + k}]. Динамика показана на рисунке 1.1 и в таблице 1.1.")
    image(doc, png)
    center(doc, "Рисунок 1.1 – Динамика валового регионального продукта")
    p = doc.add_paragraph("Таблица 1.1 – Показатели развития регионов"); p.paragraph_format.first_line_indent = Cm(0)
    table(doc)
    heading(doc, "ГЛАВА 2. ЭМПИРИЧЕСКИЙ АНАЛИЗ")
    for k in range(6):
        para(doc, LOREM * 3 + f"См. также [{(k + 2) % 6 + 1}].")
    heading(doc, "ЗАКЛЮЧЕНИЕ")
    for k in range(3):
        para(doc, LOREM * 2)
    heading(doc, "СПИСОК ЛИТЕРАТУРЫ")
    for i, b in enumerate(BIB_GOOD, 1):
        para(doc, f"{i}. {b}")
    path = os.path.join(out, "reference_dissertation.docx")
    doc.save(path)
    return path


def dissertation(out, png):
    doc = Document()
    base(doc, margins=(20, 10, 20, 20))
    page_number(doc, "bottom", "right")
    # титул: нет «На правах рукописи», старый шифр, нет степени руководителя
    center(doc, "Северный государственный университет")
    center(doc, "Морозов Иван Сергеевич")
    center(doc, "ИНФРАСТРУКТУРНЫЕ ФАКТОРЫ ЭКОНОМИЧЕСКОГО РОСТА РЕГИОНОВ СЕВЕРА", bold=True)
    center(doc, "08.00.05 – Экономика и управление народным хозяйством")
    center(doc, "Диссертация на соискание ученой степени кандидата экономических наук")
    right(doc, "Научный руководитель: Кузнецов Олег Иванович")
    center(doc, "Архангельск – 2021")
    heading(doc, "СОДЕРЖАНИЕ")
    for t in ("ВВЕДЕНИЕ\t3", "ГЛАВА 1. ТЕОРЕТИЧЕСКИЕ ОСНОВЫ\t8", "ЗАКЛЮЧЕНИЕ\t20", "СПИСОК ЛИТЕРАТУРЫ\t22"):
        doc.add_paragraph(t)
    heading(doc, "ВВЕДЕНИЕ")
    for a, b in INTRO_FULL:
        if a.startswith(("Степень разработанности", "Степень достоверности")):
            continue  # пропущены обязательные элементы
        para(doc, a + b)
        if a.startswith("Положения"):
            for pt in POINTS:
                para(doc, pt)
    heading(doc, "Глава 1. Теоретические основы исследования.", new_page=False)
    heading(doc, "1.1 Понятие регионального роста.", level=2, new_page=False)
    para(doc, LOREM * 3 + "Это подтверждается исследованиями [1, с. 15]. Как отмечает автор, \"инфраструктура - ключевой фактор\" [3].", font="Arial")
    para(doc, LOREM * 3 + "Интервал  здесь двойной , и есть пробел перед запятой [2].", size=12)
    para(doc, LOREM * 3 + "Межстрочный интервал одинарный [12].", ls=1.0)
    para(doc, LOREM * 3 + "Отступ первой строки другой (рис. 1.1).", indent=1.0, italic_part="Отступ первой строки")
    image(doc, png)
    center(doc, "Рис. 1.1. Динамика валового регионального продукта.")
    image(doc, png)
    center(doc, "Рис. 1.3. Структура инвестиций")
    table(doc)  # таблица без названия
    heading(doc, "1.3 Инфраструктура региона", level=2, new_page=False)
    for k in range(3):
        para(doc, LOREM * 3 + f"Данные приведены в работе [{k + 4}].")
    heading(doc, "Глава 2. Эмпирический анализ", new_page=False)
    for k in range(3):
        para(doc, LOREM * 3 + "Подробнее в СЗФО и в ДФО, а также в АЗРФ; СЗФО и ДФО, АЗРФ, АЗРФ рассмотрены ниже. СЗФО.")
    heading(doc, "ЗАКЛЮЧЕНИЕ")
    para(doc, LOREM * 2)
    heading(doc, "СПИСОК ЛИТЕРАТУРЫ")
    bib = [
        "Петров П.П. Инфраструктура и рост // Регион: экономика и социология. - 2022. - № 2. - С. 12-30.",
        "Белов А.В. Региональная экономика: учебник. - М.: Наука, 2020. - 312 с.",
        "Иванов И. И. Факторы роста регионов / И. И. Иванов // Вопросы экономики. – 2021. – № 5.",
        "Росстат. Регионы России [Электронный ресурс]. https://rosstat.gov.ru/folder/210",
        "Barro R.J. Economic growth in a cross section of countries // The Quarterly Journal of Economics. - 1991. - Vol. 106, № 2. - P. 407-443.",
        "Гранберг А.Г. Основы региональной экономики. - М.: ГУ ВШЭ, 2019. - 495 с.",
        "Смирнов В. В. Северные территории : монография / В. В. Смирнов. – Москва : Наука. – 200 с.",
    ]
    for i, b in enumerate(bib, 1):
        para(doc, f"{i}. {b}")
    path = os.path.join(out, "dissertation.docx")
    doc.save(path)
    return path


def autoreferat(out):
    doc = Document()
    base(doc, margins=(20, 20, 20, 20), size=12)
    page_number(doc, "top", "center")
    right(doc, "На правах рукописи")
    center(doc, "Морозов Иван Сергеевич")
    center(doc, "ИНФРАСТРУКТУРНЫЕ ФАКТОРЫ РОСТА ЭКОНОМИКИ РЕГИОНОВ СЕВЕРА", bold=True)
    center(doc, "Специальность 5.2.3. Региональная и отраслевая экономика")
    center(doc, "АВТОРЕФЕРАТ диссертации на соискание ученой степени кандидата экономических наук")
    center(doc, "Архангельск – 2025")
    page_break(doc)
    para(doc, "Работа выполнена в ФГБОУ ВО «Северный государственный университет».", indent=0)
    para(doc, "Научный руководитель: доктор экономических наук, профессор Кузнецов Олег Иванович", indent=0)
    para(doc, "Ведущая организация: ФГБУН Институт экономических проблем", indent=0)
    para(doc, "Защита состоится «__» ______ 2025 г. на заседании диссертационного совета 24.2.000.00.", indent=0)
    para(doc, "С диссертацией можно ознакомиться в библиотеке университета.", indent=0)
    para(doc, "Автореферат разослан «__» ______ 2025 г.", indent=0)
    para(doc, "Ученый секретарь диссертационного совета", indent=0)
    heading(doc, "ОБЩАЯ ХАРАКТЕРИСТИКА РАБОТЫ")
    for a, b in INTRO_FULL:
        txt = a + b
        if a.startswith("Публикации"):
            txt = "Публикации. По теме диссертации опубликовано 5 работ, в том числе 1 в рецензируемых изданиях, рекомендованных ВАК."
        para(doc, txt)
        if a.startswith("Положения"):
            for pt in POINTS[:2]:
                para(doc, pt)
    heading(doc, "ОСНОВНОЕ СОДЕРЖАНИЕ РАБОТЫ")
    for k in range(5):
        para(doc, LOREM * 4)
    heading(doc, "ЗАКЛЮЧЕНИЕ")
    para(doc, LOREM * 2)
    heading(doc, "СПИСОК РАБОТ, ОПУБЛИКОВАННЫХ АВТОРОМ ПО ТЕМЕ ДИССЕРТАЦИИ")
    para(doc, "Публикации в рецензируемых научных изданиях, рекомендованных ВАК", indent=0)
    para(doc, "1. Морозов И.С. Инфраструктура северных регионов // Регион: экономика и социология. - 2023. - № 1. - С. 50-62.")
    para(doc, "Другие публикации", indent=0)
    para(doc, "2. Морозов, И. С. Транспортная доступность Арктики / И. С. Морозов // Сборник трудов конференции. – Архангельск, 2022. – С. 10–14.")
    path = os.path.join(out, "autoreferat.docx")
    doc.save(path)
    return path


def publications(out):
    doc = Document()
    base(doc, margins=(25, 10, 20, 20), size=12)
    center(doc, "СПИСОК НАУЧНЫХ ТРУДОВ", bold=True)
    center(doc, "Морозова Ивана Сергеевича")
    t = doc.add_table(rows=1, cols=5)
    t.style = "Table Grid"
    for i, h in enumerate(["№ п/п", "Наименование работы, ее вид", "Форма работы", "Выходные данные", "Объем, п. л."]):
        t.cell(0, i).text = h
    rows = [
        ("1", "Инфраструктура северных регионов (статья)", "печ.", "Регион: экономика и социология. – 2023. – № 1. – С. 50–62. (ВАК, К1)", "0,8"),
        ("2", "Транспортная доступность Арктики (статья)", "печ.", "Сборник трудов конференции. – Архангельск, 2022. – С. 10-14.", "0,3"),
        ("3", "Инвестиции в инфраструктуру (статья)", "печ.", "Север и рынок. – 2024. – № 2. – С. 33–41. (ВАК, К2)", "0,6"),
    ]
    for r in rows:
        cells = t.add_row().cells
        for i, v in enumerate(r):
            cells[i].text = v
    para(doc, "Соискатель ____________ И. С. Морозов", indent=0)
    path = os.path.join(out, "publications.docx")
    doc.save(path)
    return path


def main(out):
    os.makedirs(out, exist_ok=True)
    png = os.path.join(out, "_img.png")
    make_png(png)
    ref = reference(out, png)
    dissertation(out, png)
    autoreferat(out)
    publications(out)
    with open(os.path.join(out, "requirements.txt"), "w", encoding="utf-8") as f:
        f.write("Требования к оформлению (выдержка из методических указаний совета):\n"
                "- шрифт Times New Roman, 14 пт, интервал 1,5;\n- поля: левое 30 мм, правое 15 мм, верхнее и нижнее 20 мм;\n"
                "- список литературы в алфавитном порядке, оформление по ГОСТ Р 7.0.100-2018.\n")
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if exe:
        subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", out, ref], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    os.remove(png)
    print("\n".join(sorted(os.listdir(out))))


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "samples")
