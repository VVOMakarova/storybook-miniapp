"""Исправление нарушений (этап «ДАЛЕЕ»).

Исходные файлы не меняются: результат сохраняется в новый файл.
Порядок: 1) правки текста от Claude (edits.json) по исходной нумерации
абзацев; 2) детерминированные исправления оформления по профилю.
"""
import copy
import difflib
import re
from collections import Counter

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, Cm
from docx.text.paragraph import Paragraph

import biblio
from docxlib import (DocModel, FIG_CAP_RE, TAB_CAP_RE, known_l1, norm_heading, page_break_at_start,
                     field_instructions, SYMBOL_FONTS)

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
ALIGN = {"justify": WD_ALIGN_PARAGRAPH.JUSTIFY, "left": WD_ALIGN_PARAGRAPH.LEFT,
         "center": WD_ALIGN_PARAGRAPH.CENTER, "right": WD_ALIGN_PARAGRAPH.RIGHT}


# ------------------------------------------------------------------ текст
def _ts(p_el):
    return list(p_el.iter(qn("w:t")))


def t_text(p_el):
    return "".join(t.text or "" for t in _ts(p_el))


def _set_t(t, txt):
    t.text = txt
    if txt[:1].isspace() or txt[-1:].isspace():
        t.set(XML_SPACE, "preserve")


def replace_spans(p_el, spans):
    """spans: [(start, end, new_text)] в координатах t_text(p_el)."""
    n = 0
    for start, end, new in sorted(spans, key=lambda s: (s[0], s[1]), reverse=True):
        ts = _ts(p_el)
        if not ts:
            return n
        offs = []
        pos = 0
        for t in ts:
            ln = len(t.text or "")
            offs.append((pos, pos + ln))
            pos += ln
        first = None
        for i, (a, b) in enumerate(offs):
            if a <= start < b or (start == end and a <= start <= b) or (start == pos and i == len(ts) - 1 and start == b):
                first = i
                break
        if first is None:
            continue
        for i, (a, b) in enumerate(offs):
            if i != first and (b <= start or a >= end):
                continue
            txt = ts[i].text or ""
            ls = max(start, a) - a
            le = max(ls, min(end, b) - a)
            txt = txt[:ls] + (new if i == first else "") + txt[le:]
            _set_t(ts[i], txt)
        n += 1
    return n


def rewrite_text(p_el, new_text):
    """Заменяет текст абзаца на new_text минимальными правками (форматирование
    неизменённых фрагментов сохраняется)."""
    old = t_text(p_el)
    if old == new_text:
        return False
    if not _ts(p_el):
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        _set_t(t, new_text)
        r.append(t)
        p_el.append(r)
        return True
    sm = difflib.SequenceMatcher(None, old, new_text, autojunk=False)
    spans = [(i1, i2, new_text[j1:j2]) for op, i1, i2, j1, j2 in sm.get_opcodes() if op != "equal"]
    replace_spans(p_el, spans)
    if t_text(p_el) != new_text:  # страховка: собрать в первый прогон
        ts = _ts(p_el)
        _set_t(ts[0], new_text)
        for t in ts[1:]:
            _set_t(t, "")
    return True


def regex_sub(p_el, pattern, repl, flags=0):
    txt = t_text(p_el)
    spans = []
    for m in re.finditer(pattern, txt, flags):
        new = m.expand(repl) if isinstance(repl, str) else repl(m)
        if new != m.group(0):
            spans.append((m.start(), m.end(), new))
    if spans:
        replace_spans(p_el, spans)
    return len(spans)


# ------------------------------------------------------------------ правки от Claude
def apply_edits(model, edits, log):
    """edits: [{op, para, expect, text, like, align, find, scope}] — индексы по исходному документу."""
    paras = model.paras
    done = 0
    skipped = []

    def expect_ok(e, p):
        exp = (e.get("expect") or "").strip()
        if not exp:
            return True
        a = re.sub(r"\s+", " ", p.text).strip()
        b = re.sub(r"\s+", " ", exp).strip()[:60]
        if a.startswith(b) or b in a:
            return True
        return difflib.SequenceMatcher(None, a[:len(b)], b).ratio() > 0.85

    # глобальные замены
    for e in [e for e in edits if e.get("op") == "replace_text"]:
        find, new = e.get("find"), e.get("text", "")
        if not find:
            continue
        cnt = 0
        scope_front = e.get("scope") == "front"
        els = [p.el for p in paras if (not scope_front or p.region == "front")]
        els += list(model.table_paragraph_elements())
        for el in els:
            cnt += regex_sub(el, re.escape(find), new.replace("\\", "\\\\"))
        if cnt:
            done += 1
            log.append({"category": "Правка текста", "detail": f"«{find[:60]}» → «{new[:60]}» ({cnt})"})
        else:
            skipped.append(f"не найден фрагмент «{find[:60]}»")
    # адресные правки — с конца, чтобы не сбить индексы
    addressed = [e for e in edits if e.get("op", "replace") in ("replace", "insert_before", "insert_after", "delete")]
    addressed.sort(key=lambda e: e.get("para", -1), reverse=True)
    for e in addressed:
        op = e.get("op", "replace")
        i = e.get("para")
        if i is None or not (0 <= i < len(paras)):
            skipped.append(f"{op}: нет абзаца {i}")
            continue
        p = paras[i]
        if op in ("replace", "delete") and not expect_ok(e, p):
            skipped.append(f"{op} абз. {i + 1}: текст не совпал с ожидаемым («{(e.get('expect') or '')[:40]}»)")
            continue
        if op == "replace":
            if rewrite_text(p.el, e.get("text", "")):
                done += 1
                log.append({"category": e.get("category", "Правка текста"), "detail": f"абз. {i + 1}: «{p.snippet(50)}» → «{e.get('text', '')[:70]}»"})
        elif op == "delete":
            p.el.getparent().remove(p.el)
            done += 1
            log.append({"category": e.get("category", "Удаление"), "detail": f"удалён абз. {i + 1}: «{p.snippet(50)}»"})
        else:
            like = paras[e.get("like", i)].el if 0 <= e.get("like", i) < len(paras) else p.el
            new_el = copy.deepcopy(like)
            for child in list(new_el):
                if child.tag != qn("w:pPr"):
                    new_el.remove(child)
            ppr = new_el.find(qn("w:pPr"))
            if ppr is not None:
                for x in ppr.findall(qn("w:sectPr")):
                    ppr.remove(x)
            first_run = like.find(qn("w:r"))
            r = copy.deepcopy(first_run) if first_run is not None else OxmlElement("w:r")
            for child in list(r):
                if child.tag != qn("w:rPr"):
                    r.remove(child)
            t = OxmlElement("w:t")
            _set_t(t, e.get("text", ""))
            r.append(t)
            new_el.append(r)
            if op == "insert_before":
                p.el.addprevious(new_el)
            else:
                p.el.addnext(new_el)
            if e.get("align") in ALIGN:
                Paragraph(new_el, None).paragraph_format.alignment = ALIGN[e["align"]]
            done += 1
            log.append({"category": e.get("category", "Вставка"), "detail": f"добавлено {'перед' if op == 'insert_before' else 'после'} абз. {i + 1}: «{e.get('text', '')[:70]}»"})
    return done, skipped


# ------------------------------------------------------------------ оформление
def _target_size(model, prof):
    want = prof.get("body.font_size_pt")
    if not isinstance(want, list):
        return want
    sizes = Counter()
    for p in model.by_kind("body"):
        _, s, _, _ = model.res.dominant_run_props(p.el)
        if s:
            sizes[s] += 1
    for s, _ in sizes.most_common():
        if s in want:
            return s
    return want[0]


def _set_run_font(r_el, name=None, size=None):
    rpr = r_el.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        r_el.insert(0, rpr)
    if name:
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rpr.insert(0, rf)
        for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rf.set(qn(a), name)
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
            if rf.get(qn(a)) is not None:
                del rf.attrib[qn(a)]
    if size:
        for tag in ("w:sz", "w:szCs"):
            el = rpr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rpr.append(el)
            el.set(qn("w:val"), str(int(round(size * 2))))
    # порядок дочерних элементов rPr важен для Word: rFonts — первым
    rf = rpr.find(qn("w:rFonts"))
    if rf is not None and rpr.index(rf) != 0:
        rpr.remove(rf)
        rpr.insert(0, rf)
    rs = rpr.find(qn("w:rStyle"))
    if rs is not None and rpr.index(rs) != 0:
        rpr.remove(rs)
        rpr.insert(0, rs)
    _sort_rpr(rpr)


RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss",
             "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs",
             "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"]


def _sort_rpr(rpr):
    children = list(rpr)
    def key(el):
        name = el.tag.split("}")[-1]
        return RPR_ORDER.index(name) if name in RPR_ORDER else len(RPR_ORDER)
    children_sorted = sorted(children, key=key)
    if children_sorted != children:
        for c in children:
            rpr.remove(c)
        for c in children_sorted:
            rpr.append(c)


def fix_runs_font(model, p_el, name, size, allowed_sizes=None, strict_size=False):
    n = 0
    r = model.res
    for run, txt in r.runs(p_el):
        if not txt.strip():
            continue
        cyr = bool(re.search(r"[^\x00-\x7f]", txt))
        cur = r.r_font(run, p_el, cyr)
        if cur.lower() in SYMBOL_FONTS:
            continue
        cur_size = r.r_size(run, p_el)
        need_name = name and cur.lower() != name.lower()
        need_size = size and abs(cur_size - size) > 0.01 and (allowed_sizes is None or not any(abs(cur_size - a) < 0.01 for a in allowed_sizes) or strict_size)
        if need_name or need_size:
            _set_run_font(run, name if need_name else None, size if need_size else None)
            n += 1
    return n


def needs_new_page(model, p):
    r = model.res
    if r.page_break_before(p.el) or page_break_at_start(p.el):
        return False
    j = p.idx - 1
    while j >= 0 and not model.paras[j].text.strip():
        if model.paras[j].page_break:
            return False
        j -= 1
    if j >= 0 and model.paras[j].page_break:
        return False
    return True


def fix_formatting(model, prof, log, doc_type):
    r = model.res
    font = prof.first("body.font_name")
    size = _target_size(model, prof)
    ls = prof.first("body.line_spacing")
    indent = prof.first("body.first_line_indent_cm")
    align = prof.first("body.alignment")
    sb, sa = prof.first("body.space_before_pt"), prof.first("body.space_after_pt")
    want_sizes = prof.get("body.font_size_pt")
    allowed = want_sizes if isinstance(want_sizes, list) else None
    # при допустимом диапазоне кеглей приводим к единому (преобладающему) — смешение кеглей тоже нарушение
    strict = False
    if allowed:
        sizes_used = Counter()
        for p in model.by_kind("body"):
            _, s_, _, _ = r.dominant_run_props(p.el)
            if s_:
                sizes_used[s_] += 1
        strict = len([x for x in sizes_used if any(abs(x - a) < 0.01 for a in allowed)]) > 1
    cnt = Counter()
    for p in model.paras:
        if p.region != "main":
            continue
        pf = Paragraph(p.el, None).paragraph_format
        if p.kind in ("body", "list", "bib_entry", "pub_entry", "abbrev_entry"):
            if fix_runs_font(model, p.el, font, size, allowed, strict):
                cnt["шрифт/кегль"] += 1
            v, rule = r.line_spacing(p.el)
            if isinstance(ls, (int, float)) and (rule != "auto" or not prof.ok("body.line_spacing", v)):
                pf.line_spacing_rule = None
                pf.line_spacing = ls
                cnt["межстрочный интервал"] += 1
            if p.kind == "body":
                if sb is not None and not prof.ok("body.space_before_pt", r.spacing_pt(p.el, "before")):
                    pf.space_before = Pt(sb)
                    cnt["интервал перед"] += 1
                if sa is not None and not prof.ok("body.space_after_pt", r.spacing_pt(p.el, "after")):
                    pf.space_after = Pt(sa)
                    cnt["интервал после"] += 1
                if len(p.text.strip()) >= 80:
                    if indent is not None and not prof.ok("body.first_line_indent_cm", r.first_line_cm(p.el)):
                        pf.first_line_indent = Cm(indent)
                        cnt["абзацный отступ"] += 1
                    if align in ALIGN and not prof.ok("body.alignment", r.alignment(p.el)):
                        pf.alignment = ALIGN[align]
                        cnt["выравнивание"] += 1
        elif p.kind == "heading":
            if fix_runs_font(model, p.el, font, None):
                cnt["шрифт заголовков"] += 1
    for tp in model.table_paragraph_elements():
        if fix_runs_font(model, tp, font, None):
            cnt["шрифт в таблицах"] += 1
    for k, v in cnt.items():
        log.append({"category": "Основной текст", "detail": f"{k}: исправлено в {v} абзацах"})


def fix_headings(model, prof, log):
    r = model.res
    cnt = Counter()
    heads = [p for p in model.paras if p.kind == "heading" and p.region in ("main", "toc")]
    for p in heads:
        t = t_text(p.el)
        if prof.get("headings.trailing_period") is False and re.search(r"[^.]\.\s*$", t) and p.region == "main":
            regex_sub(p.el, r"\.(\s*)$", r"\1")
            cnt["убрана точка в конце"] += 1
    l1 = [p for p in heads if p.level == 1]
    for k, p in enumerate(l1):
        pf = Paragraph(p.el, None).paragraph_format
        if prof.get("headings.level1_case") == "upper" and p.region == "main":
            t = t_text(p.el)
            if t != t.upper() and not r.caps(p.el):
                rewrite_text(p.el, t.upper())
                cnt["заголовок прописными"] += 1
        al = prof.get("headings.level1_alignment")
        if al in ALIGN and r.alignment(p.el) != al:
            pf.alignment = ALIGN[al]
            if al == "center":
                pf.first_line_indent = Cm(0)
            cnt["выравнивание заголовка"] += 1
        if prof.get("headings.chapter_new_page") and k > 0 and needs_new_page(model, p):
            pf.page_break_before = True
            cnt["с новой страницы"] += 1
    # переименование заголовков списка литературы и оглавления
    for key, pkey in (("bibliography", "bibliography.heading"), ("toc", "structure.toc_title")):
        for p in l1:
            if known_l1(p.text) == key and not prof.ok(pkey, norm_heading(p.text)):
                rewrite_text(p.el, prof.first(pkey))
                cnt[f"переименован заголовок «{prof.first(pkey)}»"] += 1
    for k, v in cnt.items():
        log.append({"category": "Заголовки", "detail": f"{k}: {v}"})


def fix_captions(model, prof, log):
    r = model.res
    cnt = Counter()
    for kind, rx in (("figure", FIG_CAP_RE), ("table", TAB_CAP_RE)):
        want_label = prof.get(f"captions.{kind}_label")
        want_sep = prof.get(f"captions.{kind}_separator")
        want_al = prof.get(f"captions.{kind}_alignment")
        for p in model.by_kind("caption_fig" if kind == "figure" else "caption_tab"):
            if p.region != "main":
                continue
            t = t_text(p.el)
            m = rx.match(t)
            if not m:
                continue
            spans = []
            if want_label and m.group(1).lower() != want_label.lower():
                spans.append((m.start(1), m.end(1), want_label))
                cnt["слово в подписи"] += 1
            # пробел между словом и номером
            gap_start = m.end(1)
            gap_end = m.start(2) if m.group(2) else m.start(3)
            if t[gap_start:gap_end] != " ":
                spans.append((gap_start, gap_end, " "))
            rest = t[m.end():]
            sm = re.match(r"^\s*([–—\-.:])?\s*", rest)
            if want_sep and rest.strip():
                cur = sm.group(0)
                new = f" {want_sep} "
                if cur != new:
                    spans.append((m.end(), m.end() + len(cur), new))
                    cnt["разделитель в подписи"] += 1
            if spans:
                replace_spans(p.el, spans)
            t2 = t_text(p.el)
            if re.search(r"[^.]\.\s*$", t2):
                regex_sub(p.el, r"\.(\s*)$", r"\1")
                cnt["точка в конце подписи"] += 1
            if want_al in ALIGN and r.alignment(p.el) != want_al:
                pf = Paragraph(p.el, None).paragraph_format
                pf.alignment = ALIGN[want_al]
                pf.first_line_indent = Cm(0)
                cnt["выравнивание подписи"] += 1
    for k, v in cnt.items():
        log.append({"category": "Подписи рисунков и таблиц", "detail": f"{k}: {v}"})


def fix_typography(model, log):
    cnt = Counter()
    for p in model.paras:
        if p.region != "main" or p.kind not in ("body", "list", "bib_entry", "pub_entry", "caption_fig", "caption_tab", "abbrev_entry"):
            continue
        el = p.el
        cnt["двойные пробелы"] += regex_sub(el, r"(?<=\S) {2,}(?=\S)", " ")
        if p.kind not in ("bib_entry", "pub_entry"):
            cnt["дефис → тире"] += regex_sub(el, r"(?<=\S) [-—] (?=\S)", " – ")
            cnt["пробел перед знаком препинания"] += regex_sub(el, r"(?<=[А-Яа-яЁёA-Za-z\d»)]) +(?=[,.;!?](?:\s|$))", "")
        cnt["кавычки"] += regex_sub(el, r"\"([^\"\n]*?[А-Яа-яЁё][^\"\n]*?)\"", r"«\1»")
        cnt["кавычки"] += regex_sub(el, r"[“„]([^”“\n]*?[А-Яа-яЁё][^”“\n]*?)[”“]", r"«\1»")
    for k, v in cnt.items():
        if v:
            log.append({"category": "Типографика", "detail": f"{k}: {v}"})


def fix_bibliography(model, prof, log, entries_kind=("bib_entry",)):
    cnt = 0
    for p in model.paras:
        if p.kind not in entries_kind:
            continue
        old = t_text(p.el)
        new = biblio.normalize_entry(old, prof)
        if new != old and rewrite_text(p.el, new):
            cnt += 1
    if cnt:
        log.append({"category": "Список литературы", "detail": f"пунктуация и элементы описания нормализованы в {cnt} записях"})


def sort_bibliography(model, prof, log, warnings):
    if prof.get("bibliography.order") != "alphabetical":
        return
    entries = [p for p in model.paras if p.kind == "bib_entry" and p.text.strip()]
    if len(entries) < 2:
        return
    texts = [t_text(p.el) for p in entries]
    if not biblio.is_sorted_alpha(texts):
        return
    if model.uses_reference_manager():
        warnings.append("Список литературы не отсортирован автоматически: ссылки вставлены менеджером библиографии (Zotero/Mendeley/EndNote). Отсортируйте средствами менеджера.")
        return
    # записи должны идти подряд (допускаются пустые абзацы между ними)
    first, last = entries[0].idx, entries[-1].idx
    between = [p for p in model.paras[first:last + 1] if p.kind != "bib_entry"]
    if any(p.text.strip() for p in between):
        warnings.append("Список литературы разбит подзаголовками — автоматическая сортировка не выполнялась.")
        return
    old_nums = []
    manual = sum(1 for t in texts if biblio.LEADING_NUM_RE.match(t)) > len(texts) / 2
    for i, t in enumerate(texts):
        m = biblio.LEADING_NUM_RE.match(t)
        old_nums.append(int(m.group(1)) if manual and m else i + 1)
    order = sorted(range(len(entries)), key=lambda i: biblio.sort_key(texts[i]))
    mapping = {old_nums[i]: new_pos + 1 for new_pos, i in enumerate(order)}
    anchor = entries[0].el.getprevious()
    parent = entries[0].el.getparent()
    els = [p.el for p in entries]
    for el in els:
        parent.remove(el)
    insert_at = parent.index(anchor) + 1 if anchor is not None else 0
    for k, i in enumerate(order):
        parent.insert(insert_at + k, els[i])
        if manual:
            regex_sub(els[i], r"^\s*\d{1,4}(?=[.)])", str(k + 1))
    # перенумерация ссылок в тексте
    changed = 0
    targets = [p.el for p in model.paras if p.region == "main" and p.kind not in ("bib_entry",)] + list(model.table_paragraph_elements())
    for el in targets:
        txt = t_text(el)
        spans = []
        for m in biblio.CITE_RE.finditer(txt):
            new_inner = biblio.remap_citation_text(m.group(1), mapping)
            if new_inner is not None and new_inner != m.group(1):
                spans.append((m.start(1), m.end(1), new_inner))
        if spans:
            replace_spans(el, spans)
            changed += len(spans)
    log.append({"category": "Список литературы", "detail": f"список отсортирован по алфавиту ({len(entries)} записей); перенумеровано ссылок в тексте: {changed}"})
    fn_note = False
    for rel in model.doc.part.rels.values():
        if rel.reltype.endswith("/footnotes") and b"[" in rel.target_part.blob:
            fn_note = True
    if fn_note:
        warnings.append("После сортировки списка проверьте ссылки в сносках — они не перенумеровывались автоматически.")


def fix_page_setup(model, prof, log):
    cnt = 0
    W, H = prof.first("page.width_mm"), prof.first("page.height_mm")
    for s in model.doc.sections:
        if s.page_width is None:
            continue
        land = s.page_width > s.page_height
        if land:
            if abs(s.page_width.mm - H) > 2 or abs(s.page_height.mm - W) > 2:
                s.page_width, s.page_height = Mm(H), Mm(W)
                cnt += 1
            continue
        changed = False
        if abs(s.page_width.mm - W) > 2 or abs(s.page_height.mm - H) > 2:
            s.page_width, s.page_height = Mm(W), Mm(H)
            changed = True
        for attr, key in (("left_margin", "page.margin_left_mm"), ("right_margin", "page.margin_right_mm"),
                          ("top_margin", "page.margin_top_mm"), ("bottom_margin", "page.margin_bottom_mm")):
            want = prof.first(key)
            cur = getattr(s, attr)
            if want is not None and (cur is None or not prof.ok(key, cur.mm)):
                setattr(s, attr, Mm(want))
                changed = True
        cnt += changed
    if cnt:
        log.append({"category": "Параметры страницы", "detail": f"формат и поля исправлены в {cnt} разделах"})


def _page_field_runs(font, size):
    runs = []
    for kind, val in (("begin", None), ("instr", " PAGE "), ("separate", None), ("text", "1"), ("end", None)):
        r = OxmlElement("w:r")
        rpr = OxmlElement("w:rPr")
        rf = OxmlElement("w:rFonts")
        for a in ("w:ascii", "w:hAnsi", "w:cs"):
            rf.set(qn(a), font)
        rpr.append(rf)
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(int(size * 2)))
        rpr.append(sz)
        r.append(rpr)
        if kind in ("begin", "separate", "end"):
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), kind)
            r.append(fc)
        elif kind == "instr":
            it = OxmlElement("w:instrText")
            it.set(XML_SPACE, "preserve")
            it.text = val
            r.append(it)
        else:
            t = OxmlElement("w:t")
            t.text = val
            r.append(t)
        runs.append(r)
    return runs


def fix_page_numbers(model, prof, log):
    from checks import _page_fields
    doc = model.doc
    fields = _page_fields(model)
    want_pos = prof.first("page_numbers.position") or "top"
    want_al = prof.first("page_numbers.alignment") or "center"
    font = prof.first("body.font_name") or "Times New Roman"
    size = _target_size(model, prof) or 14
    actions = []
    wrong_pos = [f for f in fields if f["kind"] in ("default", "even") and f["where"] != want_pos]
    if not fields or (wrong_pos and len(wrong_pos) == len([f for f in fields if f["kind"] in ("default", "even")])):
        # удалить существующие поля из «неправильных» колонтитулов
        for f in fields:
            sec = doc.sections[f["section"]]
            part = {("top", "default"): sec.header, ("top", "first"): sec.first_page_header, ("top", "even"): sec.even_page_header,
                    ("bottom", "default"): sec.footer, ("bottom", "first"): sec.first_page_footer, ("bottom", "even"): sec.even_page_footer}[(f["where"], f["kind"])]
            for p in part.paragraphs:
                if re.search(r"\bPAGE\b", field_instructions(p._p)):
                    for child in list(p._p):
                        if child.tag != qn("w:pPr"):
                            p._p.remove(child)
        sec0 = doc.sections[0]
        part = sec0.header if want_pos == "top" else sec0.footer
        part.is_linked_to_previous = False
        p = part.paragraphs[0] if part.paragraphs else part.add_paragraph()
        for child in list(p._p):
            if child.tag != qn("w:pPr"):
                p._p.remove(child)
        for r in _page_field_runs(font, size):
            p._p.append(r)
        p.paragraph_format.alignment = ALIGN.get(want_al, WD_ALIGN_PARAGRAPH.CENTER)
        p.paragraph_format.first_line_indent = Cm(0)
        for sec in doc.sections[1:]:
            hp = sec.header if want_pos == "top" else sec.footer
            if not hp.is_linked_to_previous:
                has = any(re.search(r"\bPAGE\b", field_instructions(x._p)) for x in hp.paragraphs)
                if not has:
                    hp.is_linked_to_previous = True
        actions.append("добавлен номер страницы " + ("вверху" if want_pos == "top" else "внизу") + f" ({'по центру' if want_al == 'center' else want_al})")
    else:
        for f in fields:
            if f["kind"] in ("default", "even") and f["alignment"] not in (want_al, "center/tab"):
                sec = doc.sections[f["section"]]
                part = {("top", "default"): sec.header, ("top", "even"): sec.even_page_header,
                        ("bottom", "default"): sec.footer, ("bottom", "even"): sec.even_page_footer}[(f["where"], f["kind"])]
                for p in part.paragraphs:
                    if re.search(r"\bPAGE\b", field_instructions(p._p)):
                        p.paragraph_format.alignment = ALIGN.get(want_al)
                        actions.append("исправлено выравнивание номера страницы")
    if prof.get("page_numbers.title_hidden") and not doc.sections[0].different_first_page_header_footer:
        doc.sections[0].different_first_page_header_footer = True
        actions.append("номер страницы скрыт на титульном листе (особый колонтитул первой страницы)")
    for i, sec in enumerate(doc.sections[1:], start=1):
        pg = sec._sectPr.find(qn("w:pgNumType"))
        if pg is not None and pg.get(qn("w:start")) is not None:
            del pg.attrib[qn("w:start")]
            actions.append(f"убран перезапуск нумерации в разделе {i + 1}")
    for a in dict.fromkeys(actions):
        log.append({"category": "Нумерация страниц", "detail": a})


SETTINGS_AFTER_UPDATE = ["hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars", "rsids", "mathPr", "attachedSchema",
                         "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures", "forceUpgrade",
                         "captions", "readModeInkLockDown", "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags",
                         "decimalSymbol", "listSeparator"]


def set_update_fields(doc):
    """Word предложит обновить поля (оглавление, номера) при открытии."""
    st = doc.settings.element
    if st.find(qn("w:updateFields")) is not None:
        return
    el = OxmlElement("w:updateFields")
    el.set(qn("w:val"), "true")
    for name in SETTINGS_AFTER_UPDATE:
        nxt = st.find(qn("w:" + name))
        if nxt is not None:
            nxt.addprevious(el)
            return
    st.append(el)


# ------------------------------------------------------------------ сценарий
def fix_document(src, dst, doc_type, prof, edits=None, tmp_path=None):
    log, warnings = [], []
    model = DocModel(src, doc_type)
    if edits:
        done, skipped = apply_edits(model, edits, log)
        warnings += [f"Правка пропущена: {s}" for s in skipped]
        tmp = tmp_path or dst
        model.doc.save(tmp)
        model = DocModel(tmp, doc_type)
    if doc_type in ("dissertation", "autoreferat"):
        fix_bibliography(model, prof, log, ("bib_entry", "pub_entry"))
        if doc_type == "dissertation":
            sort_bibliography(model, prof, log, warnings)
        fix_typography(model, log)
        fix_captions(model, prof, log)
        fix_headings(model, prof, log)
        fix_formatting(model, prof, log, doc_type)
        fix_page_numbers(model, prof, log)
    else:
        for p in model.paras:
            if biblio.YEAR_RE.search(p.text) and len(p.text) > 40:
                old = t_text(p.el)
                new = biblio.normalize_entry(old, prof)
                if new != old:
                    rewrite_text(p.el, new)
        for tp in model.table_paragraph_elements():
            old = t_text(tp)
            if biblio.YEAR_RE.search(old) and len(old) > 40:
                new = biblio.normalize_entry(old, prof)
                # в таблице нет заголовка записи с фамилией — запятую не добавляем
                new = re.sub(r"^([А-ЯЁA-Z][а-яёa-z'’\-]+), ([А-ЯЁA-Z]\.)", r"\1, \2", new)
                if new != old:
                    rewrite_text(tp, new)
        log.append({"category": "Список публикаций", "detail": "пунктуация описаний нормализована"})
    if doc_type != "publications":
        fix_page_setup(model, prof, log)
    set_update_fields(model.doc)
    model.doc.save(dst)
    return log, warnings
