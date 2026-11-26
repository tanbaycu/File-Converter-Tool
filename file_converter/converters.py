import csv
import html
from html.parser import HTMLParser
import json
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
from typing import Dict, List


class _TextExtractor(HTMLParser):
    """Trình phân tích HTML thuần stdlib trích xuất văn bản sạch, bỏ script/style."""

    def __init__(self):
        super().__init__()
        self._skip = 0
        self._chunks: List[str] = []

    def handle_starttag(self, tag, attrs):
        t = tag.lower()
        if t in {"script", "style"}:
            self._skip += 1
        elif t in {"p", "div", "br", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6"}:
            self._chunks.append("\n")

    def handle_endtag(self, tag):
        if tag.lower() in {"script", "style"} and self._skip > 0:
            self._skip -= 1

    def handle_data(self, data):
        if self._skip == 0 and data:
            self._chunks.append(data)

    def get_text(self) -> str:
        raw = "".join(self._chunks)
        lines = [line.strip() for line in raw.splitlines()]
        return "\n".join(line for line in lines if line)


def _read_text(src: Path) -> str:
    return src.read_text(encoding="utf-8", errors="replace")


def _basic_markdown_to_html(md_text: str) -> str:
    """Fallback nhẹ chuyển Markdown sang HTML khi gói `markdown` chưa được cài."""
    lines = md_text.splitlines()
    out: List[str] = []
    for line in lines:
        stripped = line.strip()
        if stripped.startswith("### "):
            out.append(f"<h3>{html.escape(stripped[4:])}</h3>")
        elif stripped.startswith("## "):
            out.append(f"<h2>{html.escape(stripped[3:])}</h2>")
        elif stripped.startswith("# "):
            out.append(f"<h1>{html.escape(stripped[2:])}</h1>")
        elif stripped.startswith(("- ", "* ")):
            out.append(f"<li>{html.escape(stripped[2:])}</li>")
        elif stripped:
            escaped = html.escape(stripped)
            escaped = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", escaped)
            escaped = re.sub(r"`(.+?)`", r"<code>\1</code>", escaped)
            out.append(f"<p>{escaped}</p>")
    return "\n".join(out)


def txt_to_md(src: Path, dst: Path) -> Path:
    dst.write_text(_read_text(src), encoding="utf-8")
    return dst


def md_to_txt(src: Path, dst: Path) -> Path:
    text = _read_text(src)
    text = re.sub(r"^#{1,6}\s+", "", text, flags=re.MULTILINE)
    text = re.sub(r"[*_`~]{1,3}([^*_`~]+)[*_`~]{1,3}", r"\1", text)
    text = re.sub(r"\[([^\]]+)\]\([^\)]+\)", r"\1", text)
    dst.write_text(text.strip() + "\n", encoding="utf-8")
    return dst


def txt_to_html(src: Path, dst: Path) -> Path:
    paragraphs = [
        f"<p>{html.escape(line)}</p>" for line in _read_text(src).splitlines() if line.strip()
    ]
    body = "\n  ".join(paragraphs)
    doc = f"<!DOCTYPE html>\n<html lang=\"en\">\n<head><meta charset=\"UTF-8\"><title>{html.escape(src.stem)}</title></head>\n<body>\n  {body}\n</body>\n</html>\n"
    dst.write_text(doc, encoding="utf-8")
    return dst


def html_to_txt(src: Path, dst: Path) -> Path:
    parser = _TextExtractor()
    parser.feed(_read_text(src))
    dst.write_text(parser.get_text() + "\n", encoding="utf-8")
    return dst


def md_to_html(src: Path, dst: Path) -> Path:
    md_text = _read_text(src)
    try:
        import markdown  # type: ignore

        body = markdown.markdown(md_text, extensions=["tables", "fenced_code"])
    except ImportError:
        body = _basic_markdown_to_html(md_text)

    doc = f"<!DOCTYPE html>\n<html lang=\"en\">\n<head><meta charset=\"UTF-8\"><title>{html.escape(src.stem)}</title></head>\n<body>\n{body}\n</body>\n</html>\n"
    dst.write_text(doc, encoding="utf-8")
    return dst


def html_to_md(src: Path, dst: Path) -> Path:
    raw_html = _read_text(src)
    try:
        import html2text  # type: ignore

        md_out = html2text.html2text(raw_html)
    except ImportError:
        parser = _TextExtractor()
        parser.feed(raw_html)
        md_out = parser.get_text() + "\n"
    dst.write_text(md_out, encoding="utf-8")
    return dst


def csv_to_json(src: Path, dst: Path) -> Path:
    with open(src, "r", encoding="utf-8", newline="") as f:
        rows = list(csv.DictReader(f))
    dst.write_text(json.dumps(rows, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return dst


def json_to_csv(src: Path, dst: Path) -> Path:
    data = json.loads(_read_text(src))
    if not isinstance(data, list) or not data:
        raise ValueError("JSON input must be a non-empty array of objects.")
    fieldnames = list(dict.fromkeys(k for row in data if isinstance(row, dict) for k in row.keys()))
    with open(dst, "w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for row in data:
            if isinstance(row, dict):
                writer.writerow(row)
    return dst


def csv_to_md(src: Path, dst: Path) -> Path:
    with open(src, "r", encoding="utf-8", newline="") as f:
        rows = list(csv.reader(f))
    if not rows:
        dst.write_text("", encoding="utf-8")
        return dst
    header = rows[0]
    lines = [
        "| " + " | ".join(header) + " |",
        "| " + " | ".join(["---"] * len(header)) + " |",
    ]
    for row in rows[1:]:
        padded = row + [""] * max(0, len(header) - len(row))
        lines.append("| " + " | ".join(padded[: len(header)]) + " |")
    dst.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return dst


def csv_to_html(src: Path, dst: Path) -> Path:
    with open(src, "r", encoding="utf-8", newline="") as f:
        rows = list(csv.reader(f))
    parts = ["<table>"]
    if rows:
        parts.append("  <thead><tr>" + "".join(f"<th>{html.escape(c)}</th>" for c in rows[0]) + "</tr></thead>")
        parts.append("  <tbody>")
        for row in rows[1:]:
            parts.append("    <tr>" + "".join(f"<td>{html.escape(c)}</td>" for c in row) + "</tr>")
        parts.append("  </tbody>")
    parts.append("</table>")
    doc = f"<!DOCTYPE html>\n<html lang=\"en\">\n<head><meta charset=\"UTF-8\"><title>{html.escape(src.stem)}</title></head>\n<body>\n" + "\n".join(parts) + "\n</body>\n</html>\n"
    dst.write_text(doc, encoding="utf-8")
    return dst


# --- Optional rich-document converters (lazy import so stdlib features work everywhere) ---


def txt_to_docx(src: Path, dst: Path) -> Path:
    from docx import Document

    doc = Document()
    for line in _read_text(src).splitlines():
        doc.add_paragraph(line)
    doc.save(str(dst))
    return dst


def docx_to_txt(src: Path, dst: Path) -> Path:
    from docx import Document

    doc = Document(str(src))
    lines = [p.text for p in doc.paragraphs if p.text.strip()]
    dst.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return dst


def txt_to_pdf(src: Path, dst: Path) -> Path:
    from reportlab.lib.pagesizes import letter
    from reportlab.pdfgen import canvas

    c = canvas.Canvas(str(dst), pagesize=letter)
    _, height = letter
    y = height - 50
    for line in _read_text(src).splitlines():
        if y < 50:
            c.showPage()
            y = height - 50
        c.drawString(45, y, line[:100])
        y -= 15
    c.save()
    return dst


def pdf_to_txt(src: Path, dst: Path) -> Path:
    from pypdf import PdfReader

    reader = PdfReader(str(src))
    pages_text = [(page.extract_text() or "").strip() for page in reader.pages]
    dst.write_text("\n\n".join(p for p in pages_text if p) + "\n", encoding="utf-8")
    return dst


def pdf_to_html(src: Path, dst: Path) -> Path:
    from pypdf import PdfReader

    reader = PdfReader(str(src))
    sections: List[str] = []
    for idx, page in enumerate(reader.pages, start=1):
        txt = (page.extract_text() or "").strip()
        sections.append(f"<section><h2>Page {idx}</h2><pre>{html.escape(txt)}</pre></section>")
    doc = "<!DOCTYPE html>\n<html><head><meta charset=\"UTF-8\"></head><body>\n" + "\n".join(sections) + "\n</body></html>\n"
    dst.write_text(doc, encoding="utf-8")
    return dst


def pdf_to_docx(src: Path, dst: Path) -> Path:
    libreoffice = shutil.which("soffice") or shutil.which("libreoffice")
    if libreoffice:
        with tempfile.TemporaryDirectory() as tmp:
            proc = subprocess.run(
                [libreoffice, "--headless", "--convert-to", "docx", str(src), "--outdir", tmp],
                capture_output=True,
                text=True,
                timeout=120,
            )
            candidate = Path(tmp) / f"{src.stem}.docx"
            if proc.returncode == 0 and candidate.exists():
                shutil.copy2(candidate, dst)
                return dst

    try:
        from pdf2docx import Converter  # type: ignore

        cv = Converter(str(src))
        try:
            cv.convert(str(dst))
        finally:
            cv.close()
        return dst
    except ImportError:
        from docx import Document
        from pypdf import PdfReader

        reader = PdfReader(str(src))
        doc = Document()
        for idx, page in enumerate(reader.pages, start=1):
            doc.add_heading(f"Page {idx}", level=2)
            doc.add_paragraph(page.extract_text() or "")
        doc.save(str(dst))
        return dst


def docx_to_pdf(src: Path, dst: Path) -> Path:
    libreoffice = shutil.which("soffice") or shutil.which("libreoffice")
    if libreoffice:
        with tempfile.TemporaryDirectory() as tmp:
            proc = subprocess.run(
                [libreoffice, "--headless", "--convert-to", "pdf", str(src), "--outdir", tmp],
                capture_output=True,
                text=True,
                timeout=120,
            )
            candidate = Path(tmp) / f"{src.stem}.pdf"
            if proc.returncode == 0 and candidate.exists():
                shutil.copy2(candidate, dst)
                return dst

    from docx import Document
    from reportlab.lib.pagesizes import letter
    from reportlab.pdfgen import canvas

    doc = Document(str(src))
    c = canvas.Canvas(str(dst), pagesize=letter)
    _, height = letter
    y = height - 50
    for para in doc.paragraphs:
        if not para.text.strip():
            continue
        if y < 50:
            c.showPage()
            y = height - 50
        c.drawString(45, y, para.text[:100])
        y -= 15
    c.save()
    return dst


def csv_to_xlsx(src: Path, dst: Path) -> Path:
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    with open(src, "r", encoding="utf-8", newline="") as f:
        for row in csv.reader(f):
            ws.append(row)
    wb.save(str(dst))
    return dst


def xlsx_to_csv(src: Path, dst: Path) -> Path:
    from openpyxl import load_workbook

    wb = load_workbook(str(src), data_only=True)
    ws = wb.active
    with open(dst, "w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        for row in ws.iter_rows(values_only=True):
            writer.writerow(["" if v is None else v for v in row])
    return dst


def xlsx_to_json(src: Path, dst: Path) -> Path:
    from openpyxl import load_workbook

    wb = load_workbook(str(src), data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    records: List[Dict[str, object]] = []
    if rows:
        headers = [str(h) if h is not None else f"col_{i}" for i, h in enumerate(rows[0])]
        for row in rows[1:]:
            records.append(dict(zip(headers, row)))
    dst.write_text(json.dumps(records, indent=2, ensure_ascii=False, default=str) + "\n", encoding="utf-8")
    return dst
