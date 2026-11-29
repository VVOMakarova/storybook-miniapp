"""Снятие параметров оформления с эталонного документа (защищённой
диссертации или автореферата) в формате DOCX или PDF.

Результат — плоский словарь {ключ профиля: значение} + служебные поля
(_source, _kind, _title_lines, _bib_samples, ...). Его потребляет
build_profile.py.
"""
import json
import re
import statistics
import sys
from collections import Counter

import biblio
from docxlib import DocModel, known_l1, FIG_CAP_RE, TAB_CAP_RE, CHAPTER_RE

PT_TO_MM = 25.4 / 72.0


def _round_to(x, step):
    return round(round(x / step) * step, 2)


def _mode(values):
    values = [v for v in values if v is not None]
    if not values:
        return None
    return Counter(values).most_common(1)[0][0]


def _caption_info(texts, kind):
    """Метка, тип нумерации и разделитель по подписям рисунков/таблиц."""
    rx = FIG_CAP_RE if kind == "fig" else TAB_CAP_RE
    labels, numbering, seps, layouts = [], [], [], []
    for t in texts:
        m = rx.match(t)
        if not m:
            continue
        lab = m.group(1)
        if kind == "fig":
            labels.append("Рисунок" if lab.lower().startswith("рисунок") else ("Рис." if lab.lower().startswith("рис") else lab))
        else:
            labels.append("Таблица" if lab.lower().startswith("таблица") else ("Табл." if lab.lower().startswith("табл") else lab))
        num = m.group(3)
        numbering.append("chapter" if re.search(r"[.\-]", num) else "through")
        rest = t[m.end():]
        sm = re.match(r"^\s*([–—\-.:])\s*", rest)
        if sm:
            seps.append({"—": "–", "-": "-"}.get(sm.group(1), sm.group(1)))
            layouts.append("same_line")
        elif not rest.strip():
            seps.append("none")
            layouts.append("next_line")
        else:
            seps.append("space")
            layouts.append("same_line")
    pre = "captions.figure_" if kind == "fig" else "captions.table_"
    res = {}
    if labels:
        res[pre + "label"] = _mode(labels)
        res[pre + "numbering"] = _mode(numbering)
        res[pre + "separator"] = _mode(seps)
        if kind == "tab":
            res["captions.table_title_layout"] = _mode(layouts)
    return res


def _bib_info(entries):
    res = {}
    if not entries:
        return res
    style, dd, d = biblio.separator_style(entries)
    res["bibliography.separator_style"] = style
    abbr = sum(1 for e in entries if re.search(r"(^|[\s–\-])(М\.|СПб\.)\s*:", e))
    full = sum(1 for e in entries if re.search(r"(Москва|Санкт-Петербург)\s*:", e))
    if abbr or full:
        res["bibliography.city_style"] = "abbrev" if abbr > full else "full"
    old = sum(1 for e in entries if re.search(r"Электронный\s+ресурс", e, re.I))
    new = sum(1 for e in entries if re.search(r"Текст\s*:\s*электронный", e, re.I))
    if old or new:
        res["bibliography.electronic_marker"] = "[Электронный ресурс]" if old > new else "Текст : электронный"
    res["bibliography.content_type_area"] = any(re.search(r"Текст\s*:\s*(непосредственный|электронный)", e, re.I) for e in entries)
    unsorted = biblio.is_sorted_alpha(entries)
    res["bibliography.order"] = "alphabetical" if len(unsorted) <= max(1, len(entries) // 20) else "citation_or_other"
    return res


# ------------------------------------------------------------------ DOCX
def inspect_docx(path):
    m = DocModel(path)
    r = m.res
    out = {"_source": path, "_kind": "docx"}
    sec = m.doc.sections[0] if m.doc.sections else None
    if sec is not None:
        out["page.width_mm"] = round(sec.page_width.mm) if sec.page_width else None
        out["page.height_mm"] = round(sec.page_height.mm) if sec.page_height else None
        # берём самую частую секцию с книжной ориентацией
        margins = Counter()
        for s in m.doc.sections:
            if s.page_width and s.page_height and s.page_width < s.page_height:
                margins[(round(s.left_margin.mm), round(s.right_margin.mm), round(s.top_margin.mm), round(s.bottom_margin.mm))] += 1
        if margins:
            l, rr, t, b = margins.most_common(1)[0][0]
            out.update({"page.margin_left_mm": l, "page.margin_right_mm": rr, "page.margin_top_mm": t, "page.margin_bottom_mm": b})
    body = [p for p in m.by_kind("body") if len(p.text.strip()) >= 80]
    fonts, sizes, ls, ind, al, sb, sa = Counter(), Counter(), Counter(), Counter(), Counter(), Counter(), Counter()
    for p in body:
        f, s, _, _ = r.dominant_run_props(p.el)
        if f:
            fonts[f] += 1
            sizes[s] += 1
        v, rule = r.line_spacing(p.el)
        ls[(v, rule)] += 1
        ind[_round_to(r.first_line_cm(p.el), 0.05)] += 1
        al[r.alignment(p.el)] += 1
        sb[r.spacing_pt(p.el, "before")] += 1
        sa[r.spacing_pt(p.el, "after")] += 1
    if body:
        out["body.font_name"] = fonts.most_common(1)[0][0] if fonts else None
        out["body.font_size_pt"] = sizes.most_common(1)[0][0] if sizes else None
        (v, rule) = ls.most_common(1)[0][0]
        out["body.line_spacing"] = v if rule == "auto" else f"{v}pt"
        out["body.first_line_indent_cm"] = ind.most_common(1)[0][0]
        out["body.alignment"] = al.most_common(1)[0][0]
        out["body.space_before_pt"] = sb.most_common(1)[0][0]
        out["body.space_after_pt"] = sa.most_common(1)[0][0]
    # нумерация страниц
    pos = _docx_page_number_position(m)
    out.update(pos)
    # заголовки
    l1 = [p for p in m.headings(1) if p.region == "main"]
    if l1:
        out["headings.level1_case"] = "upper" if sum(1 for p in l1 if p.text.strip().isupper() or r.caps(p.el)) >= len(l1) / 2 else "as_is"
        out["headings.level1_alignment"] = _mode([r.alignment(p.el) for p in l1])
        newpage = 0
        for p in l1:
            prev = m.paras[p.idx - 1] if p.idx > 0 else None
            if r.page_break_before(p.el) or (prev is not None and prev.page_break) or _starts_with_break(p):
                newpage += 1
        out["headings.chapter_new_page"] = newpage >= len(l1) / 2
        chapters = [p for p in l1 if p.section == "chapter"]
        if chapters:
            out["headings.chapter_prefix"] = "ГЛАВА" if sum(1 for p in chapters if CHAPTER_RE.match(p.text.strip())) >= len(chapters) / 2 else "none"
        out["headings.trailing_period"] = sum(1 for p in m.headings() if p.text.strip().endswith(".")) > len(m.headings()) / 2
    toc = [p for p in m.paras if p.section == "toc" and p.kind == "heading"]
    if toc:
        out["structure.toc_title"] = re.sub(r"\s+", " ", toc[0].text.strip().upper())
    bibh = [p for p in m.paras if p.section == "bibliography" and p.kind == "heading" and p.level == 1]
    if bibh:
        out["bibliography.heading"] = re.sub(r"\s+", " ", bibh[0].text.strip())
    out.update(_caption_info([p.text for p in m.by_kind("caption_fig")], "fig"))
    out.update(_caption_info([p.text for p in m.by_kind("caption_tab")], "tab"))
    caps_fig = m.by_kind("caption_fig")
    if caps_fig:
        out["captions.figure_alignment"] = _mode([r.alignment(p.el) for p in caps_fig])
    caps_tab = m.by_kind("caption_tab")
    if caps_tab:
        out["captions.table_alignment"] = _mode([r.alignment(p.el) for p in caps_tab])
    entries = [p.text for p in m.by_kind("bib_entry")]
    out.update(_bib_info(entries))
    out["_bib_samples"] = entries[:12]
    out["_bib_count"] = len(entries)
    txt = m.main_text()
    cites = biblio.find_citations(txt)
    out["citations.style"] = "brackets" if len(cites) >= 5 else ("footnotes" if m.doc.part.package and _has_footnotes(m) else "unknown")
    out["citations.with_pages"] = sum(1 for c in cites if any(loc for _, _, loc in c[2])) > len(cites) * 0.1 if cites else False
    out["_structure"] = [re.sub(r"\s+", " ", p.text.strip())[:80] for p in l1]
    out["_title_lines"] = [re.sub(r"\s+", " ", p.text.strip()) for p in m.front() if p.text.strip()][:40]
    return out


def _starts_with_break(p):
    from docxlib import page_break_at_start
    return page_break_at_start(p.el)


def _has_footnotes(m):
    try:
        for rel in m.doc.part.rels.values():
            if rel.reltype.endswith("/footnotes"):
                return rel.target_part.blob.count(b"<w:footnote ") > 3
    except Exception:
        pass
    return False


def _docx_page_number_position(m):
    from docx.oxml.ns import qn
    for sec in m.doc.sections:
        for where, parts in (("top", (sec.header, sec.first_page_header)), ("bottom", (sec.footer, sec.first_page_footer))):
            for part in parts:
                try:
                    if part.is_linked_to_previous and sec is not m.doc.sections[0]:
                        continue
                    for p in part.paragraphs:
                        instr = " ".join((x.text or "") for x in p._p.iter(qn("w:instrText")))
                        instr += " ".join((x.get(qn("w:instr")) or "") for x in p._p.iter(qn("w:fldSimple")))
                        if re.search(r"\bPAGE\b", instr):
                            al = m.res.alignment(p._p)
                            if al == "left":
                                # выравнивание табуляцией по центру встречается часто
                                al = "center" if "\t" in "".join(t.text or "" for t in p._p.iter(qn("w:t"))) else al
                            return {"page_numbers.position": where, "page_numbers.alignment": al}
                except Exception:
                    continue
    return {}


# ------------------------------------------------------------------ PDF
def inspect_pdf(path, max_pages=60):
    import pdfplumber

    out = {"_source": path, "_kind": "pdf"}
    with pdfplumber.open(path) as pdf:
        n = len(pdf.pages)
        out["_pages"] = n
        if n == 0:
            return out
        p0 = pdf.pages[0]
        out["page.width_mm"] = round(float(p0.width) * PT_TO_MM)
        out["page.height_mm"] = round(float(p0.height) * PT_TO_MM)
        title_text = p0.extract_text() or ""
        out["_title_lines"] = [re.sub(r"\s+", " ", x).strip() for x in title_text.splitlines() if x.strip()][:40]

        page_texts = []
        lefts, rights, tops, bottoms = [], [], [], []
        fonts, sizes, gaps, indents = Counter(), Counter(), [], Counter()
        pn_pos = Counter()
        justified, ragged = 0, 0
        new_page_headings, headings_total = 0, 0
        level1_alignment = Counter()
        sample_idx = list(range(1, n))
        if len(sample_idx) > max_pages:
            step = len(sample_idx) / max_pages
            sample_idx = [sample_idx[int(i * step)] for i in range(max_pages)]
        for i in range(n):
            page = pdf.pages[i]
            txt = page.extract_text() or ""
            page_texts.append(txt)
            if i not in sample_idx:
                continue
            W, H = float(page.width), float(page.height)
            words = page.extract_words(extra_attrs=["fontname", "size"], keep_blank_chars=False, use_text_flow=True)
            if not words:
                continue
            lines = {}
            for w in words:
                key = round(float(w["top"]) / 2)
                lines.setdefault(key, []).append(w)
            line_objs = []
            for key in sorted(lines):
                ws = sorted(lines[key], key=lambda w: w["x0"])
                text = " ".join(w["text"] for w in ws)
                line_objs.append({
                    "text": text, "x0": min(w["x0"] for w in ws), "x1": max(w["x1"] for w in ws),
                    "top": min(w["top"] for w in ws), "bottom": max(w["bottom"] for w in ws),
                    "size": _mode([round(float(w["size"]) * 2) / 2 for w in ws]),
                    "font": _mode([re.sub(r"^[A-Z]{6}\+", "", w["fontname"]) for w in ws]),
                })
            # номер страницы — короткая строка из цифр у верхнего/нижнего края
            body_lines = []
            for lo in line_objs:
                if re.fullmatch(r"\d{1,3}", lo["text"].strip()) and (lo["top"] < H * 0.12 or lo["bottom"] > H * 0.88):
                    xc = (lo["x0"] + lo["x1"]) / 2
                    horiz = "center" if abs(xc - W / 2) < W * 0.1 else ("right" if xc > W / 2 else "left")
                    pn_pos[("top" if lo["top"] < H / 2 else "bottom", horiz)] += 1
                else:
                    body_lines.append(lo)
            if not body_lines:
                continue
            for lo in body_lines:
                n_chars = len(lo["text"])
                fonts[_font_family(lo["font"])] += n_chars
                if lo["size"]:
                    sizes[lo["size"]] += n_chars
            lefts.append(min(lo["x0"] for lo in body_lines))
            rights.append(W - max(lo["x1"] for lo in body_lines))
            tops.append(min(lo["top"] for lo in body_lines))
            bottoms.append(H - max(lo["bottom"] for lo in body_lines))
            main_size = sizes.most_common(1)[0][0] if sizes else None
            left_edge = min(lo["x0"] for lo in body_lines)
            right_edge = max(lo["x1"] for lo in body_lines)
            for a, b in zip(body_lines, body_lines[1:]):
                if a["size"] == main_size and b["size"] == main_size:
                    g = b["top"] - a["top"]
                    if 0 < g < main_size * 3:
                        gaps.append(g)
            for lo in body_lines:
                if len(lo["text"]) > 40:
                    if right_edge - lo["x1"] < 3:
                        justified += 1
                    else:
                        ragged += 1
                off = lo["x0"] - left_edge
                if 15 < off < 60 and len(lo["text"]) > 30:
                    indents[_round_to(off * PT_TO_MM / 10, 0.05)] += 1
            first = body_lines[0]["text"].strip()
            if known_l1(first) or CHAPTER_RE.match(first):
                new_page_headings += 1
                xc = (body_lines[0]["x0"] + body_lines[0]["x1"]) / 2
                level1_alignment["center" if abs(xc - (left_edge + right_edge) / 2) < 20 else "left"] += 1
        # агрегаты
        if lefts:
            out["page.margin_left_mm"] = _round_to(statistics.median(lefts) * PT_TO_MM, 5)
            out["page.margin_right_mm"] = _round_to(statistics.median(rights) * PT_TO_MM, 5)
            # верх/низ по тексту завышены на высоту строки — округляем
            out["page.margin_top_mm"] = _round_to(statistics.median(tops) * PT_TO_MM - 2, 5)
            # неполные страницы (концы глав) завышают нижнее поле — берём «полные» страницы
            bsorted = sorted(bottoms)
            out["page.margin_bottom_mm"] = _round_to(bsorted[max(0, len(bsorted) // 10)] * PT_TO_MM - 2, 5)
        if fonts:
            out["body.font_name"] = fonts.most_common(1)[0][0]
        if sizes:
            sz = sizes.most_common(1)[0][0]
            out["body.font_size_pt"] = sz
            if gaps:
                g = statistics.median(gaps)
                # одинарный интервал Word ≈ 1,15 кегля для Times New Roman
                out["body.line_spacing"] = _round_to(g / (1.15 * sz), 0.5)
        if indents:
            out["body.first_line_indent_cm"] = indents.most_common(1)[0][0]
        if justified + ragged:
            out["body.alignment"] = "justify" if justified > ragged * 0.6 else "left"
        if pn_pos:
            (v, h) = pn_pos.most_common(1)[0][0]
            out["page_numbers.position"] = v
            out["page_numbers.alignment"] = h
        if level1_alignment:
            out["headings.level1_alignment"] = level1_alignment.most_common(1)[0][0]
        full = "\n".join(page_texts)
        heads = [ln.strip() for ln in full.splitlines() if known_l1(ln.strip()) or CHAPTER_RE.match(ln.strip())]
        out["_structure"] = heads[:40]
        total_l1 = len([h for h in heads if not h.upper().startswith(("ОГЛАВЛЕНИЕ", "СОДЕРЖАНИЕ"))])
        if total_l1:
            # в PDF заголовок, стоящий первой строкой страницы, — признак «с новой страницы»
            out["headings.chapter_new_page"] = new_page_headings >= total_l1 / 4
        lines_all = [ln.strip() for ln in full.splitlines()]
        out.update(_caption_info([ln for ln in lines_all if FIG_CAP_RE.match(ln)], "fig"))
        out.update(_caption_info([ln for ln in lines_all if TAB_CAP_RE.match(ln)], "tab"))
        chapters = [h for h in heads if CHAPTER_RE.match(h)]
        out["headings.chapter_prefix"] = "ГЛАВА" if chapters else "none"
        for h in heads:
            if known_l1(h) == "toc":
                out["structure.toc_title"] = h.upper()
                break
        # список литературы
        entries = _pdf_bib_entries(full)
        if entries:
            out.update(_bib_info(entries))
        out["_bib_samples"] = entries[:12]
        out["_bib_count"] = len(entries)
        cites = biblio.find_citations(full)
        out["citations.style"] = "brackets" if len(cites) >= 5 else "unknown"
        out["citations.with_pages"] = (sum(1 for c in cites if any(loc for _, _, loc in c[2])) > len(cites) * 0.1) if cites else False
        bh = [h for h in heads if known_l1(h) == "bibliography"]
        if bh:
            out["bibliography.heading"] = bh[-1]
    return out


def _font_family(name):
    n = (name or "").replace("-", "").replace(",", " ").lower()
    if "times" in n:
        return "Times New Roman"
    if "arial" in n:
        return "Arial"
    if "calibri" in n:
        return "Calibri"
    if "liberationserif" in n:
        return "Times New Roman"
    if "cambria" in n:
        return "Cambria"
    if "georgia" in n:
        return "Georgia"
    return name


def _pdf_bib_entries(full):
    lines = full.splitlines()
    start = None
    for i, ln in enumerate(lines):
        if known_l1(ln.strip()) == "bibliography":
            start = i  # берём последнее вхождение (первое — в оглавлении)
    if start is None:
        return []
    entries, cur = [], ""
    for ln in lines[start + 1:]:
        s = ln.strip()
        if not s:
            continue
        if known_l1(s) in ("appendix", "illustrations"):
            break
        if re.fullmatch(r"\d{1,3}", s):
            continue
        if re.match(r"^\d{1,4}\.\s", s):
            if cur:
                entries.append(cur)
            cur = s
        else:
            cur = (cur + " " + s).strip() if cur else s
    if cur:
        entries.append(cur)
    entries = [re.sub(r"-\s(?=[а-яё])", "", e) for e in entries]  # переносы
    return [e for e in entries if len(e) > 25][:400]


def inspect_any(path):
    p = path.lower()
    if p.endswith(".pdf"):
        return inspect_pdf(path)
    if p.endswith(".docx"):
        return inspect_docx(path)
    raise SystemExit(f"Неподдерживаемый формат эталона: {path} (нужен .docx или .pdf; .doc сначала конвертируйте)")


if __name__ == "__main__":
    res = inspect_any(sys.argv[1])
    print(json.dumps(res, ensure_ascii=False, indent=2))
