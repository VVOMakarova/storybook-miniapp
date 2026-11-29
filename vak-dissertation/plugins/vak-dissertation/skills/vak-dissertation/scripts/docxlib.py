"""Утилиты разбора .docx: эффективное форматирование с учётом стилей и
классификация абзацев (титульный лист, оглавление, заголовки, подписи,
список литературы и т. д.).

Используется всеми остальными скриптами скилла.
"""
import re
from collections import Counter

from docx import Document
from docx.oxml.ns import qn

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"

TWIP_PER_CM = 566.929
SYMBOL_FONTS = {"symbol", "wingdings", "cambria math", "mt extra", "webdings"}

# ---------------------------------------------------------------- заголовки
KNOWN_L1 = [
    ("toc", r"(ОГЛАВЛЕНИЕ|СОДЕРЖАНИЕ)"),
    ("intro", r"ВВЕДЕНИЕ"),
    ("conclusion", r"(ЗАКЛЮЧЕНИЕ|ВЫВОДЫ|ОСНОВНЫЕ ВЫВОДЫ|ЗАКЛЮЧЕНИЕ И ВЫВОДЫ)"),
    ("abbrev", r"(СПИСОК (ПРИНЯТЫХ )?(СОКРАЩЕНИЙ|УСЛОВНЫХ ОБОЗНАЧЕНИЙ)( И (УСЛОВНЫХ ОБОЗНАЧЕНИЙ|СОКРАЩЕНИЙ))?|ПЕРЕЧЕНЬ (УСЛОВНЫХ )?(СОКРАЩЕНИЙ|ОБОЗНАЧЕНИЙ).*)"),
    ("glossary", r"(СЛОВАРЬ ТЕРМИНОВ|ГЛОССАРИЙ|ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ)"),
    ("bibliography", r"(СПИСОК (ИСПОЛЬЗОВАННОЙ |ЦИТИРУЕМОЙ )?ЛИТЕРАТУРЫ.*|СПИСОК (ИСПОЛЬЗОВАННЫХ )?ИСТОЧНИКОВ.*|БИБЛИОГРАФИЧЕСКИЙ СПИСОК|БИБЛИОГРАФИЯ)"),
    ("illustrations", r"(СПИСОК ИЛЛЮСТРАТИВНОГО МАТЕРИАЛА|СПИСОК (РИСУНКОВ|ТАБЛИЦ|ИЛЛЮСТРАЦИЙ).*)"),
    ("appendix", r"ПРИЛОЖЕНИ[ЕЯ]( .*)?"),
    # автореферат
    ("general", r"ОБЩАЯ ХАРАКТЕРИСТИКА (РАБОТЫ|ДИССЕРТАЦИИ|ИССЛЕДОВАНИЯ)"),
    ("main_content", r"(ОСНОВНОЕ СОДЕРЖАНИЕ (РАБОТЫ|ДИССЕРТАЦИИ)|СОДЕРЖАНИЕ РАБОТЫ|КРАТКОЕ СОДЕРЖАНИЕ РАБОТЫ)"),
    ("author_pubs", r"((СПИСОК|ПЕРЕЧЕНЬ) (РАБОТ|ПУБЛИКАЦИЙ|НАУЧНЫХ ТРУДОВ|ОПУБЛИКОВАННЫХ РАБОТ).*|ПУБЛИКАЦИИ ПО ТЕМЕ ДИССЕРТАЦИИ.*|ОСНОВНЫЕ ПУБЛИКАЦИИ.*)"),
]
KNOWN_L1_RE = [(k, re.compile(r"^" + rx + r"$")) for k, rx in KNOWN_L1]
CHAPTER_RE = re.compile(r"^(ГЛАВА|Глава|ЧАСТЬ|Часть)\s+(\d+|[IVXLC]+)\b\.?\s*")
NUMHEAD_RE = re.compile(r"^(\d{1,2}(?:\.\d{1,2}){0,3})\.?\s+\S")
FIG_CAP_RE = re.compile(r"^\s*(Рисунок|Рис\.?|Figure|Fig\.)\s*([А-ЯA-Z]\.?)?\s*(\d+(?:[.\-]\d+)*)", re.I)
TAB_CAP_RE = re.compile(r"^\s*(Таблица|Табл\.?|Table)\s*([А-ЯA-Z]\.?)?\s*(\d+(?:[.\-]\d+)*)", re.I)
PAGE_TAIL_RE = re.compile(r"[\t .…·_]*\d{1,3}\s*$")


def norm_heading(text):
    t = re.sub(r"\s+", " ", text.replace("\xa0", " ")).strip().upper()
    t = t.rstrip(".:")
    return t


def known_l1(text):
    t = norm_heading(text)
    if len(t) > 160:
        return None
    for cand in (t, re.sub(r"^\d+\.?\s+", "", t)):
        for key, rx in KNOWN_L1_RE:
            if rx.match(cand):
                return key
    return None


# ---------------------------------------------------------------- текст
def para_text(p_el):
    """Текст абзаца (включая гиперссылки), табуляции -> '\t'."""
    out = []
    for el in p_el.iter(qn("w:t"), qn("w:tab"), qn("w:br")):
        tag = el.tag
        if tag == qn("w:t"):
            out.append(el.text or "")
        elif tag == qn("w:tab"):
            # w:tab внутри w:tabs (pPr) — это позиция табуляции, не символ
            if el.getparent() is not None and el.getparent().tag == qn("w:tabs"):
                continue
            out.append("\t")
        elif tag == qn("w:br"):
            if el.get(qn("w:type")) not in ("page", "column"):
                out.append("\n")
    return "".join(out)


def has_page_break(p_el):
    for br in p_el.iter(qn("w:br")):
        if br.get(qn("w:type")) == "page":
            return True
    ppr = p_el.find(qn("w:pPr"))
    if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
        return True
    return False


def page_break_at_start(p_el):
    """Разрыв страницы стоит в самом начале абзаца (до текста)."""
    for el in p_el.iter(qn("w:t"), qn("w:br")):
        if el.tag == qn("w:br") and el.get(qn("w:type")) == "page":
            return True
        if el.tag == qn("w:t") and (el.text or "").strip():
            return False
    return False


def has_drawing(p_el):
    for tag in ("w:drawing", "w:pict", "w:object"):
        if p_el.find(".//" + qn(tag)) is not None:
            return True
    return False


def has_math(p_el):
    return p_el.find(".//{%s}oMath" % M_NS) is not None


def has_fields(p_el):
    return p_el.find(".//" + qn("w:fldChar")) is not None or p_el.find(".//" + qn("w:fldSimple")) is not None


def field_instructions(p_el):
    instr = [el.text or "" for el in p_el.iter(qn("w:instrText"))]
    instr += [el.get(qn("w:instr")) or "" for el in p_el.iter(qn("w:fldSimple"))]
    return " ".join(instr)


# ---------------------------------------------------------------- стили
class StyleResolver:
    """Определяет действующие значения свойств с учётом наследования
    (прямое форматирование -> стиль -> базовые стили -> docDefaults)."""

    def __init__(self, doc):
        self.doc = doc
        styles_el = doc.styles.element
        self.styles_by_id = {}
        for st in styles_el.findall(qn("w:style")):
            self.styles_by_id[st.get(qn("w:styleId"))] = st
        self.default_para_style = None
        self.default_char_style = None
        for st in styles_el.findall(qn("w:style")):
            if st.get(qn("w:default")) in ("1", "true"):
                if st.get(qn("w:type")) == "paragraph":
                    self.default_para_style = st
                elif st.get(qn("w:type")) == "character":
                    self.default_char_style = st
        dd = styles_el.find(qn("w:docDefaults"))
        self.dd_ppr = None
        self.dd_rpr = None
        if dd is not None:
            x = dd.find(qn("w:pPrDefault"))
            if x is not None:
                self.dd_ppr = x.find(qn("w:pPr"))
            x = dd.find(qn("w:rPrDefault"))
            if x is not None:
                self.dd_rpr = x.find(qn("w:rPr"))
        self.theme = self._theme_fonts()
        self._chain_cache = {}

    def _theme_fonts(self):
        res = {"minor": None, "major": None}
        try:
            for rel in self.doc.part.rels.values():
                if rel.reltype.endswith("/theme"):
                    from lxml import etree
                    root = etree.fromstring(rel.target_part.blob)
                    a = "http://schemas.openxmlformats.org/drawingml/2006/main"
                    for kind in ("minor", "major"):
                        el = root.find(".//{%s}%sFont/{%s}latin" % (a, kind, a))
                        if el is not None:
                            res[kind] = el.get("typeface")
        except Exception:
            pass
        return res

    def style_chain(self, style_id, kind="paragraph"):
        key = (style_id, kind)
        if key in self._chain_cache:
            return self._chain_cache[key]
        chain = []
        st = self.styles_by_id.get(style_id) if style_id else None
        if st is None:
            st = self.default_para_style if kind == "paragraph" else None
        seen = set()
        while st is not None and id(st) not in seen:
            seen.add(id(st))
            chain.append(st)
            based = st.find(qn("w:basedOn"))
            st = self.styles_by_id.get(based.get(qn("w:val"))) if based is not None else None
        self._chain_cache[key] = chain
        return chain

    @staticmethod
    def _pstyle_id(p_el):
        ppr = p_el.find(qn("w:pPr"))
        if ppr is not None:
            ps = ppr.find(qn("w:pStyle"))
            if ps is not None:
                return ps.get(qn("w:val"))
        return None

    def style_name(self, p_el):
        chain = self.style_chain(self._pstyle_id(p_el))
        if chain:
            n = chain[0].find(qn("w:name"))
            return n.get(qn("w:val")) if n is not None else ""
        return ""

    def ppr_chain(self, p_el):
        chain = []
        ppr = p_el.find(qn("w:pPr"))
        if ppr is not None:
            chain.append(ppr)
        for st in self.style_chain(self._pstyle_id(p_el)):
            x = st.find(qn("w:pPr"))
            if x is not None:
                chain.append(x)
        if self.dd_ppr is not None:
            chain.append(self.dd_ppr)
        return chain

    def rpr_chain(self, r_el, p_el):
        chain = []
        rpr = r_el.find(qn("w:rPr"))
        if rpr is not None:
            chain.append(rpr)
            rs = rpr.find(qn("w:rStyle"))
            if rs is not None:
                for st in self.style_chain(rs.get(qn("w:val")), "character"):
                    x = st.find(qn("w:rPr"))
                    if x is not None:
                        chain.append(x)
        for st in self.style_chain(self._pstyle_id(p_el)):
            x = st.find(qn("w:rPr"))
            if x is not None:
                chain.append(x)
        if self.dd_rpr is not None:
            chain.append(self.dd_rpr)
        return chain

    # ---- абзац
    def p_attr(self, p_el, tag, attr):
        for ppr in self.ppr_chain(p_el):
            el = ppr.find(qn(tag))
            if el is not None and el.get(qn(attr)) is not None:
                return el.get(qn(attr)), el
        return None, None

    def p_flag(self, p_el, tag):
        for ppr in self.ppr_chain(p_el):
            el = ppr.find(qn(tag))
            if el is not None:
                v = el.get(qn("w:val"))
                return v not in ("0", "false", "off")
        return False

    def alignment(self, p_el):
        v, _ = self.p_attr(p_el, "w:jc", "w:val")
        v = v or "left"
        return {"both": "justify", "distribute": "justify", "start": "left", "end": "right"}.get(v, v)

    def line_spacing(self, p_el):
        """(значение, правило): правило auto -> множитель, exact/atLeast -> пт."""
        v, el = self.p_attr(p_el, "w:spacing", "w:line")
        if v is None:
            return 1.0, "auto"
        rule = el.get(qn("w:lineRule")) or "auto"
        v = int(v)
        if rule == "auto":
            return round(v / 240.0, 2), "auto"
        return round(v / 20.0, 1), rule

    def spacing_pt(self, p_el, which):
        v, _ = self.p_attr(p_el, "w:spacing", "w:" + which)
        return round(int(v) / 20.0, 1) if v is not None else 0.0

    def first_line_cm(self, p_el):
        for ppr in self.ppr_chain(p_el):
            ind = ppr.find(qn("w:ind"))
            if ind is None:
                continue
            fl = ind.get(qn("w:firstLine"))
            hg = ind.get(qn("w:hanging"))
            if hg is not None:
                return round(-int(hg) / TWIP_PER_CM, 2)
            if fl is not None:
                return round(int(fl) / TWIP_PER_CM, 2)
        return 0.0

    def left_indent_cm(self, p_el):
        for ppr in self.ppr_chain(p_el):
            ind = ppr.find(qn("w:ind"))
            if ind is None:
                continue
            v = ind.get(qn("w:left")) or ind.get(qn("w:start"))
            if v is not None:
                return round(int(v) / TWIP_PER_CM, 2)
        return 0.0

    def outline_level(self, p_el):
        v, _ = self.p_attr(p_el, "w:outlineLvl", "w:val")
        return int(v) if v is not None else None

    def is_list(self, p_el):
        for ppr in self.ppr_chain(p_el):
            np_ = ppr.find(qn("w:numPr"))
            if np_ is not None:
                nid = np_.find(qn("w:numId"))
                return not (nid is not None and nid.get(qn("w:val")) == "0")
        return False

    def page_break_before(self, p_el):
        return self.p_flag(p_el, "w:pageBreakBefore")

    # ---- символы
    def r_font(self, r_el, p_el, cyr=True):
        attrs = ("w:hAnsi", "w:hAnsiTheme") if cyr else ("w:ascii", "w:asciiTheme")
        for rpr in self.rpr_chain(r_el, p_el):
            rf = rpr.find(qn("w:rFonts"))
            if rf is None:
                continue
            v = rf.get(qn(attrs[0]))
            if v:
                return v
            th = rf.get(qn(attrs[1]))
            if th:
                return self.theme.get("major" if th.startswith("major") else "minor") or th
        return self.theme.get("minor") or "Times New Roman"

    def r_size(self, r_el, p_el):
        for rpr in self.rpr_chain(r_el, p_el):
            sz = rpr.find(qn("w:sz"))
            if sz is not None and sz.get(qn("w:val")):
                return int(sz.get(qn("w:val"))) / 2.0
        return 10.0

    def r_flag(self, r_el, p_el, tag):
        for rpr in self.rpr_chain(r_el, p_el):
            el = rpr.find(qn(tag))
            if el is not None:
                return el.get(qn("w:val")) not in ("0", "false", "off")
        return False

    def runs(self, p_el):
        """Все текстовые прогоны абзаца (включая гиперссылки), без формул."""
        res = []
        for r in p_el.iter(qn("w:r")):
            txt = "".join(t.text or "" for t in r.findall(qn("w:t")))
            res.append((r, txt))
        return res

    def dominant_run_props(self, p_el):
        """Преобладающие (по числу символов) шрифт и кегль абзаца + список
        отклоняющихся шрифтов."""
        fonts = Counter()
        sizes = Counter()
        for r, txt in self.runs(p_el):
            n = len(txt.strip())
            if n == 0:
                continue
            cyr = bool(re.search(r"[^\x00-\x7f]", txt))
            f = self.r_font(r, p_el, cyr)
            if f.lower() in SYMBOL_FONTS:
                continue
            fonts[f] += n
            sizes[self.r_size(r, p_el)] += n
        if not fonts:
            return None, None, fonts, sizes
        return fonts.most_common(1)[0][0], sizes.most_common(1)[0][0], fonts, sizes

    def all_bold(self, p_el):
        any_text = False
        for r, txt in self.runs(p_el):
            if txt.strip():
                any_text = True
                if not self.r_flag(r, p_el, "w:b"):
                    return False
        return any_text

    def caps(self, p_el):
        for r, txt in self.runs(p_el):
            if txt.strip():
                return self.r_flag(r, p_el, "w:caps")
        return False


# ---------------------------------------------------------------- классификация
class Para:
    __slots__ = ("idx", "el", "text", "kind", "level", "region", "section", "section_title",
                 "style", "is_list", "page_break", "heading_text", "in_table")

    def __init__(self, idx, el):
        self.idx = idx
        self.el = el
        self.text = ""
        self.kind = "body"
        self.level = None
        self.region = "main"
        self.section = None
        self.section_title = ""
        self.style = ""
        self.is_list = False
        self.page_break = False
        self.heading_text = None
        self.in_table = False

    def snippet(self, n=70):
        t = re.sub(r"\s+", " ", self.text).strip()
        return t if len(t) <= n else t[:n].rstrip() + "…"

    def loc(self):
        sec = self.section_title or {"front": "титульная часть", "toc": "оглавление"}.get(self.region, "")
        s = f"абз. {self.idx + 1}"
        if sec:
            s = f"{sec[:60]}, " + s
        return s


class DocModel:
    """Модель документа: абзацы верхнего уровня с классификацией, таблицы."""

    def __init__(self, path, doc_type="dissertation"):
        self.path = path
        self.doc_type = doc_type
        self.doc = Document(path)
        self.res = StyleResolver(self.doc)
        self.paras = []
        self.tables = []  # (индекс предшествующего абзаца, w:tbl)
        self.body_items = []  # ('p', Para) | ('t', tbl_el)
        self._build()

    # --- построение
    def _build(self):
        body = self.doc.element.body
        idx = 0
        last_p = -1
        for child in body.iterchildren():
            if child.tag == qn("w:p"):
                p = Para(idx, child)
                p.text = para_text(child)
                self.paras.append(p)
                self.body_items.append(("p", p))
                last_p = idx
                idx += 1
            elif child.tag == qn("w:tbl"):
                self.tables.append((last_p, child))
                self.body_items.append(("t", child))
        self._classify()

    def _heading_level(self, p):
        r = self.res
        el = p.el
        t = p.text.strip()
        if not t or len(t) > 250:
            return None
        sname = r.style_name(el).lower()
        m = re.match(r"^(heading|заголовок)\s*(\d)", sname)
        if m:
            return int(m.group(2))
        if sname in ("title",):
            return None
        if sname.startswith(("toc", "оглавление")):
            return None
        ol = r.outline_level(el)
        if ol is not None and ol < 9:
            return ol + 1
        if known_l1(t):
            return 1
        if CHAPTER_RE.match(t) and len(t) < 250:
            return 1
        m = NUMHEAD_RE.match(t)
        if m and len(t) < 200 and not t.rstrip().endswith((";", ",", ":")):
            bold = r.all_bold(el)
            center = r.alignment(el) == "center"
            if bold or center:
                return m.group(1).count(".") + 1
        return None

    def _classify(self):
        r = self.res
        paras = self.paras
        # 1. первичная разметка
        for p in paras:
            el = p.el
            p.style = r.style_name(el)
            p.is_list = r.is_list(el)
            p.page_break = has_page_break(el)
            t = p.text.strip()
            sl = p.style.lower()
            if sl.startswith(("toc", "оглавление")) or re.match(r"^(toc|оглавление)\s*\d", sl):
                p.kind = "toc_entry"
                continue
            if not t:
                if has_drawing(el):
                    p.kind = "image"
                elif has_math(el):
                    p.kind = "formula"
                else:
                    p.kind = "empty"
                continue
            if has_drawing(el) and len(t) < 15:
                p.kind = "image"
                continue
            lvl = self._heading_level(p)
            if lvl:
                p.kind = "heading"
                p.level = lvl
                continue
            if FIG_CAP_RE.match(t) and len(t) < 400:
                p.kind = "caption_fig"
                continue
            if TAB_CAP_RE.match(t) and len(t) < 400:
                p.kind = "caption_tab"
                continue
            if has_math(el):
                non_math = re.sub(r"[\s(),.;\d]", "", t)
                if len(non_math) < 3:
                    p.kind = "formula"
                    continue
            p.kind = "list" if p.is_list else "body"

        # 2. титульная часть: до первого заголовка 1-го уровня или оглавления
        first_l1 = None
        for p in paras:
            if p.kind == "heading" and p.level == 1:
                first_l1 = p.idx
                break
            if p.kind == "toc_entry":
                first_l1 = p.idx
                break
        if first_l1 is None:
            first_l1 = 0
        # если до него сработали ложные «заголовки» на титуле — они титульные
        region = "front"
        section = None
        section_title = ""
        toc_mode = False
        for p in paras:
            if p.idx < first_l1:
                p.region = "front"
                if p.kind == "heading":
                    p.kind = "front_text"
                elif p.kind not in ("empty", "image"):
                    p.kind = "front_text"
                continue
            t = p.text.strip()
            if p.kind == "heading" and p.level == 1:
                key = known_l1(t)
                if key == "toc":
                    toc_mode = True
                    region = "toc"
                    section = "toc"
                    section_title = norm_heading(t)
                    p.region = "toc"
                    p.section = section
                    p.section_title = section_title
                    continue
                if toc_mode and PAGE_TAIL_RE.search(t) and re.search(r"\d\s*$", t):
                    p.kind = "toc_entry"
                    p.level = None
                    p.region = "toc"
                    continue
                toc_mode = False
                region = "main"
                if key:
                    section = key
                elif CHAPTER_RE.match(t) or NUMHEAD_RE.match(t):
                    section = "chapter"
                else:
                    section = section if section in ("appendix",) else "chapter"
                section_title = re.sub(r"\s+", " ", t)[:80]
                p.region = region
                p.section = section
                p.section_title = section_title
                continue
            if toc_mode:
                p.region = "toc"
                p.section = "toc"
                p.section_title = section_title
                if p.kind not in ("empty",):
                    p.kind = "toc_entry"
                continue
            p.region = region
            p.section = section
            if p.kind == "heading":
                # подзаголовок: используем его как «место» для последующих абзацев
                section_title = re.sub(r"\s+", " ", t)[:80]
            p.section_title = section_title
            if section == "bibliography" and p.kind in ("body", "list"):
                p.kind = "bib_entry"
            if section == "author_pubs" and p.kind in ("body", "list"):
                p.kind = "pub_entry"
            if section == "abbrev" and p.kind in ("body", "list"):
                p.kind = "abbrev_entry"

    # --- выборки
    def by_kind(self, *kinds):
        return [p for p in self.paras if p.kind in kinds]

    def section_paras(self, key):
        return [p for p in self.paras if p.section == key]

    def headings(self, level=None):
        return [p for p in self.paras if p.kind == "heading" and (level is None or p.level == level)]

    def front(self):
        return [p for p in self.paras if p.region == "front"]

    def front_pages(self):
        """Титульная часть, разбитая на страницы по разрывам."""
        pages = [[]]
        for p in self.front():
            if page_break_at_start(p.el) or self.res.page_break_before(p.el):
                if pages[-1]:
                    pages.append([])
            pages[-1].append(p)
            if p.page_break and not page_break_at_start(p.el):
                pages.append([])
        return [pg for pg in pages if any(x.text.strip() for x in pg)]

    def front_lines(self, page=None):
        """Строки титульной части (включая таблицы-вёрстку титула).
        page: None — вся титульная часть, 0 — первая страница, 1 — вторая и далее."""
        lines = []
        cur_page = 0
        started = False
        seen_text = False
        for kind, item in self.body_items:
            if kind == "p":
                if item.region != "front":
                    if started or item.idx > 0:
                        break
                    continue
                started = True
                t = re.sub(r"\s+", " ", item.text).strip()
                if (page_break_at_start(item.el) or self.res.page_break_before(item.el)) and seen_text:
                    cur_page += 1
                    seen_text = False
                seen_text = seen_text or bool(t)
                if t and (page is None or (page == 0 and cur_page == 0) or (page == 1 and cur_page >= 1)):
                    lines.extend(x for x in (re.sub(r"[ \t\xa0]+", " ", y).strip() for y in item.text.split("\n")) if x)
                if item.page_break and not page_break_at_start(item.el):
                    cur_page += 1
                    seen_text = False
            else:
                if not started and self.paras and self.paras[0].region != "front":
                    break
                for tp in item.iter(qn("w:p")):
                    raw = para_text(tp)
                    t = re.sub(r"\s+", " ", raw).strip()
                    if t and (page is None or (page == 0 and cur_page == 0) or (page == 1 and cur_page >= 1)):
                        lines.extend(x for x in (re.sub(r"[ \t\xa0]+", " ", y).strip() for y in raw.split("\n")) if x)
                    seen_text = seen_text or bool(t)
                    if has_page_break(tp):
                        cur_page += 1
                        seen_text = False
        return lines

    def main_text(self, sections=None):
        out = []
        for p in self.paras:
            if p.region != "main":
                continue
            if sections and p.section not in sections:
                continue
            out.append(p.text)
        return "\n".join(out)

    def full_text(self):
        parts = [p.text for p in self.paras]
        for _, tbl in self.tables:
            for tp in tbl.iter(qn("w:p")):
                parts.append(para_text(tp))
        return "\n".join(parts)

    def table_paragraph_elements(self):
        res = []
        for _, tbl in self.tables:
            res.extend(tbl.iter(qn("w:p")))
        return res

    def uses_reference_manager(self):
        instr = " ".join(field_instructions(p.el) for p in self.paras)
        return bool(re.search(r"ADDIN\s+(ZOTERO|EN\.CITE|Mendeley|CSL_CITATION|CITAVI)", instr, re.I))


def detect_doc_type(model):
    """Грубое определение типа документа по титулу/структуре."""
    txt = " ".join(p.text for p in model.paras[:80]).lower()
    if "автореферат" in txt:
        return "autoreferat"
    if re.search(r"список\s+(научных\s+)?(трудов|публикаций|работ)", txt) and len(model.paras) < 400 and not model.section_paras("intro"):
        return "publications"
    return "dissertation"
