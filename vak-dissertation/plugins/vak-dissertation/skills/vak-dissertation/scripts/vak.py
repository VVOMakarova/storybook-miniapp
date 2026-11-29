#!/usr/bin/env python3
"""Командная строка скилла «Оформление диссертации по требованиям ВАК».

  vak.py init     WORK                     — создать рабочую папку и session.json
  vak.py inspect  FILE                     — снять параметры с эталона (DOCX/PDF)
  vak.py profile  WORK                     — построить профиль требований совета
  vak.py check    WORK [--no-pages]        — проверить документы, отчёт о нарушениях
  vak.py extract  FILE [--region R] [--grep REGEX] [--limit N]
                                           — показать абзацы с номерами (для правок)
  vak.py fix      WORK                     — исправить, перепроверить, отчёт об исправлениях

Все пути в session.json — абсолютные или относительно WORK.
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

SESSION_TEMPLATE = {
    "degree": "candidate",
    "university": "",
    "council_code": "",
    "council_url": "",
    "specialty_code": "",
    "specialty_name": "",
    "science_branch": "",
    "field_group": "",
    "files": {"dissertation": "", "autoreferat": "", "publications": ""},
    "references": [],
    "requirements": [],
    "out_dir": "",
    "notes": "",
}


def _load(path, default=None):
    if not os.path.exists(path):
        return default
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def _dump(obj, path):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


def _abs(work, p):
    if not p:
        return p
    return p if os.path.isabs(p) else os.path.normpath(os.path.join(work, p))


def _ensure_docx(path, work):
    """.doc/.rtf/.odt → .docx через LibreOffice."""
    low = path.lower()
    if low.endswith(".docx"):
        return path
    if low.endswith((".doc", ".rtf", ".odt")):
        from pages import soffice
        exe = soffice()
        if not exe:
            raise SystemExit(f"Нужен .docx: {path} (LibreOffice для конвертации не найден)")
        out = os.path.join(work, "_converted")
        os.makedirs(out, exist_ok=True)
        subprocess.run([exe, "--headless", "--convert-to", "docx", "--outdir", out, path], check=True,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
        res = os.path.join(out, os.path.splitext(os.path.basename(path))[0] + ".docx")
        if os.path.exists(res):
            return res
    raise SystemExit(f"Неподдерживаемый формат: {path}. Нужен Word (.docx).")


def _out_dir(work, session):
    d = _abs(work, session.get("out_dir")) if session.get("out_dir") else os.path.join(work, "out")
    os.makedirs(d, exist_ok=True)
    return d


def cmd_init(a):
    os.makedirs(a.work, exist_ok=True)
    sp = os.path.join(a.work, "session.json")
    if not os.path.exists(sp):
        _dump(SESSION_TEMPLATE, sp)
    print(sp)


def cmd_inspect(a):
    from inspect_ref import inspect_any
    print(json.dumps(inspect_any(a.file), ensure_ascii=False, indent=2))


def cmd_profile(a):
    from inspect_ref import inspect_any
    import vakprofile
    work = a.work
    session = _load(os.path.join(work, "session.json"), {})
    refs = []
    os.makedirs(os.path.join(work, "refs"), exist_ok=True)
    for item in session.get("references", []):
        path = _abs(work, item["path"] if isinstance(item, dict) else item)
        kind = item.get("kind", "dissertation") if isinstance(item, dict) else "dissertation"
        try:
            if path.lower().endswith((".doc", ".rtf", ".odt")):
                path = _ensure_docx(path, work)
            r = inspect_any(path)
        except Exception as e:  # эталон не должен ронять весь процесс
            print(f"! Не удалось разобрать эталон {path}: {e}", file=sys.stderr)
            continue
        r["_ref_kind"] = kind
        _dump(r, os.path.join(work, "refs", os.path.basename(path) + ".json"))
        refs.append(r)
    overrides = _load(os.path.join(work, "overrides.json"), {}) or {}
    data = vakprofile.build(refs, dict(overrides), session)
    _dump(data, os.path.join(work, "profile.json"))
    n_d = sum(1 for r in refs if r.get("_ref_kind") == "dissertation")
    print(f"Профиль: {os.path.join(work, 'profile.json')}  (эталонов: диссертаций {n_d}, авторефератов {len(refs) - n_d}; требований совета: {len([k for k in overrides if not k.startswith('_')])})")
    for k in ("page.margin_left_mm", "page.margin_right_mm", "page.margin_top_mm", "page.margin_bottom_mm", "body.font_name",
              "body.font_size_pt", "body.line_spacing", "body.first_line_indent_cm", "page_numbers.position", "page_numbers.alignment",
              "headings.chapter_new_page", "captions.figure_label", "bibliography.order"):
        print(f"  {vakprofile.LABELS.get(k, k)}: {vakprofile.human(data['values'].get(k))}  [{data['sources'].get(k, '')}]")
    for c in data["conflicts"]:
        print("  ⚠ " + c)


def _run_checks(work, session, prof, files, pages=True):
    from docxlib import DocModel
    from checks import run_document, cross_check, Findings
    models, infos, findings = {}, {}, []
    for dtype in ("dissertation", "autoreferat", "publications"):
        path = files.get(dtype)
        if not path:
            continue
        m = DocModel(path, dtype)
        models[dtype] = m
        F, info = run_document(m, dtype, prof.for_doc(dtype), session)
        infos[dtype] = info
        if pages and dtype != "publications":
            from pages import PageMap, annotate
            annotate(F.items, PageMap(m, work))
        findings += F.items
    X = Findings("cross")
    cross_check(models, infos, prof, X, session)
    findings += X.items
    return findings, models, infos


def _apply_adjust(work, findings):
    """WORK/adjust.json: [{"match": {"doc": .., "category": .., "found": "подстрока"}, "action": "drop" | "set", "set": {...}, "reason": ".."}]"""
    rules = _load(os.path.join(work, "adjust.json"), []) or []
    out = []
    for f in findings:
        keep = True
        for r in rules:
            m = r.get("match", {})
            if all((str(v).lower() in str(f.get(k, "")).lower()) if k == "found" else f.get(k) == v for k, v in m.items()):
                if r.get("action") == "drop":
                    keep = False
                elif r.get("action") == "set":
                    f.update(r.get("set", {}))
        if keep:
            out.append(f)
    return out


def _files(work, session):
    files = {}
    for k, v in (session.get("files") or {}).items():
        if v:
            p = _abs(work, v)
            if not os.path.exists(p):
                raise SystemExit(f"Файл не найден: {p}")
            files[k] = _ensure_docx(p, work)
    if not files:
        raise SystemExit("В session.json не указаны файлы для проверки (files.dissertation / autoreferat / publications).")
    return files


def _summary(findings, title):
    from checks import CRIT, MAJOR, REC, MANUAL, DOC_NAMES
    from collections import Counter
    print(title)
    for d in ("dissertation", "autoreferat", "publications", "cross"):
        c = Counter(f["severity"] for f in findings if f["doc"] == d)
        if c:
            auto = sum(1 for f in findings if f["doc"] == d and f["fix"] in ("auto", "llm"))
            print(f"  {DOC_NAMES[d]}: критично {c[CRIT]}, существенно {c[MAJOR]}, рекомендаций {c[REC]}, проверить вручную {c[MANUAL]}; исправимо на этапе ДАЛЕЕ: {auto}")
    crit = [f for f in findings if f["severity"] == CRIT]
    if crit:
        print("  Критичные:")
        for f in crit[:15]:
            print(f"   - [{DOC_NAMES[f['doc']]}] {f['category']}: {f['found']}")


def cmd_check(a):
    from vakprofile import Profile
    from report import build_check_report
    work = a.work
    session = _load(os.path.join(work, "session.json"), {})
    pp = os.path.join(work, "profile.json")
    if not os.path.exists(pp):
        cmd_profile(a)
    prof_data = _load(pp)
    prof = Profile(prof_data)
    files = _files(work, session)
    findings, _, infos = _run_checks(work, session, prof, files, pages=not a.no_pages)
    extra = _load(os.path.join(work, "manual_findings.json"), []) or []
    for f in extra:
        f.setdefault("examples", [])
        f.setdefault("fix", "manual")
        f.setdefault("how", "")
        f.setdefault("rule", "")
        f.setdefault("expected", "")
        f.setdefault("count", None)
        f.setdefault("where", "")
    findings += extra
    findings = _apply_adjust(work, findings)
    _dump(findings, os.path.join(work, "findings.json"))
    _dump({k: {kk: vv for kk, vv in (v or {}).items() if kk != "lines"} for k, v in infos.items()}, os.path.join(work, "title_info.json"))
    out = _out_dir(work, session)
    rp = os.path.join(out, "Отчет_о_нарушениях.docx")
    build_check_report(rp, session, prof_data, findings, files)
    _summary(findings, f"Отчёт: {rp}")
    print(f"Находки (JSON): {os.path.join(work, 'findings.json')}")


def cmd_extract(a):
    from docxlib import DocModel, detect_doc_type
    m = DocModel(a.file)
    dtype = a.type or detect_doc_type(m)
    region = a.region
    shown = 0
    for p in m.paras:
        if region == "front" and p.region != "front":
            continue
        if region == "headings" and p.kind != "heading":
            continue
        if region not in (None, "all", "front", "headings") and p.section != region:
            continue
        if not p.text.strip() and not a.empty:
            continue
        if a.grep and not re.search(a.grep, p.text, re.I):
            continue
        lvl = f"H{p.level}" if p.kind == "heading" else p.kind
        print(f"[{p.idx}] ({lvl}) {p.text.strip()[: a.width]}")
        shown += 1
        if a.limit and shown >= a.limit:
            break
    if region == "front":
        lines = m.front_lines()
        print("--- строки титульной части (включая таблицы):")
        for ln in lines:
            print("   " + ln)
    print(f"# тип: {dtype}; абзацев: {len(m.paras)}; таблиц: {len(m.tables)}", file=sys.stderr)


def cmd_fix(a):
    from vakprofile import Profile
    from fixes import fix_document
    from report import build_fix_report
    work = a.work
    session = _load(os.path.join(work, "session.json"), {})
    prof_data = _load(os.path.join(work, "profile.json"))
    if prof_data is None:
        raise SystemExit("Нет profile.json — сначала выполните этап START (profile + check).")
    prof = Profile(prof_data)
    before = _load(os.path.join(work, "findings.json"), []) or []
    edits = _load(os.path.join(work, "edits.json"), {}) or {}
    files = _files(work, session)
    out = _out_dir(work, session)
    outputs, logs, warnings = {}, {}, []
    for dtype, src in files.items():
        base = os.path.splitext(os.path.basename(src))[0]
        dst = os.path.join(out, f"{base}_исправлено.docx")
        tmp = os.path.join(work, f"_tmp_{dtype}.docx")
        log, warn = fix_document(src, dst, dtype, prof.for_doc(dtype), edits.get(dtype), tmp)
        outputs[dtype] = dst
        logs[dtype] = log
        warnings += [f"{dtype}: {w}" for w in warn]
        if os.path.exists(tmp):
            os.remove(tmp)
    after, _, _ = _run_checks(work, session, prof, outputs, pages=not a.no_pages)
    after = _apply_adjust(work, after)
    # находки, добавленные Claude вручную, переносим как «осталось» (если не исправлены правками)
    _dump(after, os.path.join(work, "findings_after.json"))
    _dump({"logs": logs, "warnings": warnings, "outputs": outputs}, os.path.join(work, "changes.json"))
    rp = os.path.join(out, "Отчет_об_исправлениях.docx")
    build_fix_report(rp, session, logs, warnings, before, after, outputs, sum(len(v) for v in edits.values()) if isinstance(edits, dict) else 0)
    print(f"Отчёт об исправлениях: {rp}")
    for d, p in outputs.items():
        print(f"  {d}: {p}")
    for w in warnings:
        print("  ⚠ " + w)
    _summary(after, "После исправления:")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("init"); s.add_argument("work"); s.set_defaults(fn=cmd_init)
    s = sub.add_parser("inspect"); s.add_argument("file"); s.set_defaults(fn=cmd_inspect)
    s = sub.add_parser("profile"); s.add_argument("work"); s.set_defaults(fn=cmd_profile)
    s = sub.add_parser("check"); s.add_argument("work"); s.add_argument("--no-pages", action="store_true"); s.set_defaults(fn=cmd_check)
    s = sub.add_parser("extract"); s.add_argument("file"); s.add_argument("--region", default="all",
        help="all | front | headings | toc | intro | chapter | conclusion | bibliography | appendix | general | main_content | author_pubs | abbrev")
    s.add_argument("--type"); s.add_argument("--grep"); s.add_argument("--limit", type=int, default=0)
    s.add_argument("--width", type=int, default=400); s.add_argument("--empty", action="store_true"); s.set_defaults(fn=cmd_extract)
    s = sub.add_parser("fix"); s.add_argument("work"); s.add_argument("--no-pages", action="store_true"); s.set_defaults(fn=cmd_fix)
    a = ap.parse_args()
    a.fn(a)


if __name__ == "__main__":
    main()
