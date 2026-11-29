"""Приблизительные номера страниц для находок: документ конвертируется в PDF
через LibreOffice, абзацы ищутся в тексте страниц. Если LibreOffice нет —
находки остаются с привязкой «раздел, абзац»."""
import os
import re
import shutil
import subprocess


def _norm(s):
    s = s.replace("\xad", "").replace("\xa0", " ")
    s = re.sub(r"-\s*\n\s*", "", s)
    return re.sub(r"[^\wа-яё]", "", s.lower().replace("ё", "е"))


def soffice():
    return shutil.which("soffice") or shutil.which("libreoffice")


def to_pdf(docx_path, out_dir):
    exe = soffice()
    if not exe:
        return None
    os.makedirs(out_dir, exist_ok=True)
    try:
        subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", out_dir, docx_path],
                       check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
    except Exception:
        return None
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")
    return pdf if os.path.exists(pdf) else None


def page_texts(pdf_path):
    try:
        import pdfplumber
        with pdfplumber.open(pdf_path) as pdf:
            return [_norm(p.extract_text() or "") for p in pdf.pages]
    except Exception:
        try:
            from pypdf import PdfReader
            return [_norm(p.extract_text() or "") for p in PdfReader(pdf_path).pages]
        except Exception:
            return []


class PageMap:
    def __init__(self, model, work_dir):
        self.pages = []
        self.model = model
        pdf = to_pdf(model.path, os.path.join(work_dir, "_pdf"))
        if pdf:
            self.pages = page_texts(pdf)
        self.cache = {}

    def page_of(self, para_idx):
        if not self.pages:
            return None
        if para_idx in self.cache:
            return self.cache[para_idx]
        p = self.model.paras[para_idx]
        key = _norm(p.text)[:40]
        res = None
        if len(key) >= 12:
            hits = [i for i, t in enumerate(self.pages) if key in t]
            if not hits:
                key2 = key[:20]
                hits = [i for i, t in enumerate(self.pages) if key2 in t]
            if hits:
                # ближайшая к ожидаемой (по доле абзацев) странице
                exp = para_idx / max(1, len(self.model.paras)) * len(self.pages)
                res = min(hits, key=lambda i: abs(i - exp)) + 1
        self.cache[para_idx] = res
        return res


def annotate(findings, pmap):
    for f in findings:
        for ex in f.get("examples", []):
            pg = pmap.page_of(ex["para"])
            if pg:
                ex["page"] = pg
                ex["loc"] = f"≈ с. {pg}; " + ex["loc"]
