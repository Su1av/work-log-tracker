"""Read questions out of an Excel questionnaire and write answers back / export to Word & PDF."""
from __future__ import annotations

import csv
import io
from datetime import date
from xml.sax.saxutils import escape

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

Q_KEYS = ("question", "requirement", "query", "description", "requirement description", "criteria", "item")
A_KEYS = ("answer", "response", "vendor response", "supplier response", "comments", "reply")


# --------------------------------------------------------------------------- #
# Reading
# --------------------------------------------------------------------------- #


def load_workbook_bytes(name: str, data: bytes):
    """Return an openpyxl workbook for .xlsx/.xlsm/.csv uploads."""
    if name.lower().endswith(".csv"):
        wb = Workbook()
        ws = wb.active
        ws.title = "Questionnaire"
        for row in csv.reader(io.StringIO(data.decode("utf-8", errors="ignore"))):
            ws.append(row)
        return wb
    return load_workbook(io.BytesIO(data), keep_vba=name.lower().endswith(".xlsm"))


def _norm(v):
    return str(v).strip() if v is not None else ""


def sheet_info(ws):
    """Guess header row, question column and answer column. Returns dict."""
    best = {"header_row": 1, "q_col": None, "a_col": None}
    for r in range(1, min(ws.max_row, 20) + 1):
        vals = [_norm(c.value).lower() for c in ws[r]]
        if sum(1 for v in vals if v) < 2:  # title / banner rows have a single cell
            continue
        vals = [v if len(v) <= 40 else "" for v in vals]
        q = next((j + 1 for j, v in enumerate(vals) if v in Q_KEYS or any(k in v for k in Q_KEYS[:3])), None)
        if q:
            a = next((j + 1 for j, v in enumerate(vals) if v in A_KEYS or any(k in v for k in A_KEYS[:3])), None)
            return {"header_row": r, "q_col": q, "a_col": a}
    return best


def headers(ws, header_row: int):
    out = []
    for j in range(1, ws.max_column + 1):
        v = _norm(ws.cell(header_row, j).value)
        out.append(v or f"Column {get_column_letter(j)}")
    return out


def extract_questions(ws, header_row: int, q_col: int, a_col: int | None = None,
                      skip_answered: bool = False, id_col: int | None = None):
    """-> list of {row, id, question}"""
    items = []
    for r in range(header_row + 1, ws.max_row + 1):
        q = _norm(ws.cell(r, q_col).value)
        if len(q) < 4:
            continue
        if skip_answered and a_col and _norm(ws.cell(r, a_col).value):
            continue
        items.append({"row": r, "id": _norm(ws.cell(r, id_col).value) if id_col else "", "question": q})
    return items


# --------------------------------------------------------------------------- #
# Writing back into the customer's own workbook (keeps their formatting)
# --------------------------------------------------------------------------- #

_FILL = {
    "High": PatternFill("solid", fgColor="E2F0D9"),
    "Medium": PatternFill("solid", fgColor="FFF2CC"),
    "Low": PatternFill("solid", fgColor="F8CBAD"),
}


def fill_workbook(wb, sheet_name: str, header_row: int, a_col: int | None, results: list[dict]) -> bytes:
    """results: [{row, answer, confidence, sources}]  ->  xlsx bytes"""
    ws = wb[sheet_name]
    hdr_font = Font(bold=True)
    base_col = ws.max_column
    if a_col is None:
        a_col = base_col + 1
        base_col += 1
        ws.cell(header_row, a_col, "Answer").font = hdr_font
    conf_col, src_col = base_col + 1, base_col + 2
    ws.cell(header_row, conf_col, "Confidence").font = hdr_font
    ws.cell(header_row, src_col, "Sources").font = hdr_font

    wrap = Alignment(wrap_text=True, vertical="top")
    for r in results:
        row = int(r["row"])
        ws.cell(row, a_col, r["answer"]).alignment = wrap
        c = ws.cell(row, conf_col, r["confidence"])
        c.fill = _FILL.get(r["confidence"], _FILL["Medium"])
        c.alignment = wrap
        srcs = r["sources"] if isinstance(r["sources"], str) else "; ".join(r["sources"])
        ws.cell(row, src_col, srcs).alignment = wrap
    ws.column_dimensions[get_column_letter(a_col)].width = 70
    ws.column_dimensions[get_column_letter(conf_col)].width = 12
    ws.column_dimensions[get_column_letter(src_col)].width = 40

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# --------------------------------------------------------------------------- #
# Word / PDF exports
# --------------------------------------------------------------------------- #


def _needs_review(r):
    return r["confidence"] == "Low" or str(r["answer"]).upper().startswith(("INSUFFICIENT", "ERROR"))


def to_docx(results: list[dict], title: str, company: str = "") -> bytes:
    from docx import Document
    from docx.shared import Pt, RGBColor

    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)
    doc.add_heading(title, 0)
    sub = f"Prepared by {company} - " if company else ""
    doc.add_paragraph(f"{sub}{date.today():%d %B %Y}")

    for i, r in enumerate(results, 1):
        qid = f"{r['id']} " if r.get("id") else f"{i}. "
        h = doc.add_paragraph()
        run = h.add_run(f"{qid}{r['question']}")
        run.bold = True
        run.font.size = Pt(12)
        a = doc.add_paragraph(str(r["answer"]))
        if _needs_review(r):
            a.runs[0].font.color.rgb = RGBColor(0xC0, 0x39, 0x2B)
        srcs = r["sources"] if isinstance(r["sources"], str) else "; ".join(r["sources"])
        meta = doc.add_paragraph()
        m = meta.add_run(f"Confidence: {r['confidence']}" + (f"  |  Sources: {srcs}" if srcs else ""))
        m.italic = True
        m.font.size = Pt(8.5)
        m.font.color.rgb = RGBColor(0x7F, 0x7F, 0x7F)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def to_pdf(results: list[dict], title: str, company: str = "") -> bytes:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer

    ss = getSampleStyleSheet()
    q_style = ParagraphStyle("q", parent=ss["Heading4"], spaceBefore=10, spaceAfter=3)
    a_style = ParagraphStyle("a", parent=ss["BodyText"], leading=14)
    m_style = ParagraphStyle("m", parent=ss["BodyText"], fontSize=7.5, textColor=colors.grey, spaceAfter=6)
    warn_style = ParagraphStyle("w", parent=a_style, textColor=colors.HexColor("#C0392B"))

    def p(txt):
        return escape(str(txt)).replace("\n", "<br/>")

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=2 * cm, rightMargin=2 * cm,
                            topMargin=2 * cm, bottomMargin=2 * cm, title=title)
    story = [Paragraph(escape(title), ss["Title"])]
    sub = f"Prepared by {escape(company)} - " if company else ""
    story += [Paragraph(f"{sub}{date.today():%d %B %Y}", ss["Normal"]), Spacer(1, 12)]
    for i, r in enumerate(results, 1):
        qid = f"{r['id']} " if r.get("id") else f"{i}. "
        story.append(Paragraph(p(qid + r["question"]), q_style))
        story.append(Paragraph(p(r["answer"]), warn_style if _needs_review(r) else a_style))
        srcs = r["sources"] if isinstance(r["sources"], str) else "; ".join(r["sources"])
        story.append(Paragraph(p(f"Confidence: {r['confidence']}" + (f"  |  Sources: {srcs}" if srcs else "")), m_style))
    doc.build(story)
    return buf.getvalue()
