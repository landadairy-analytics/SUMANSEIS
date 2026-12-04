"""Δημιουργία Word με σήμανση παλετών: 1 παλέτα = 1 σελίδα, με αυτόματη προσαρμογή μεγέθους."""
import re
from datetime import date, datetime
from io import BytesIO

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

FONT = "Aptos"
PAGE_USABLE_PT = 680          # A4 με περιθώρια 1.27cm, με περιθώριο ασφαλείας
FULL_MODE_MIN_SCALE = 0.8     # κάτω από ~8pt περνάμε σε συμπαγή πίνακα (1 γραμμή/LOT)


def add_months(d: date, months: int) -> date:
    y, m = divmod(d.month - 1 + months, 12)
    y, m = d.year + y, m + 1
    try:
        return date(y, m, d.day)
    except ValueError:          # π.χ. 29/02 -> 28/02
        return date(y, m, 28)


DATE_FMT = "%d.%m.%Y"   # μορφή ημερομηνίας μέσα στο Word (αλλάζει από την εφαρμογή)


def parse_date(text) -> date:
    """Δέχεται 13/11/2026, 13.11.2026, 13-11-2026, 13 11 2026, 13112026, 13/11/26.
    Πάντα ημέρα/μήνας/έτος. Πετάει ValueError αν δεν είναι έγκυρη ημερομηνία."""
    if isinstance(text, (date, datetime)):
        return text.date() if isinstance(text, datetime) else text
    t = str(text).strip()
    if re.fullmatch(r"\d{8}", t):
        t = f"{t[:2]}/{t[2:4]}/{t[4:]}"
    elif re.fullmatch(r"\d{6}", t):
        t = f"{t[:2]}/{t[2:4]}/{t[4:]}"
    t = re.sub(r"[.\-\s]+", "/", t)
    parts = t.split("/")
    if len(parts) != 3 or not all(p.isdigit() for p in parts):
        raise ValueError(t)
    d, m, y = (int(p) for p in parts)
    if y < 100:
        y += 2000
    return date(y, m, d)          # ValueError για π.χ. 31/02/2026


def lot_number(d: date) -> str:
    return d.strftime("%d%m%Y")


def fmt_num(x) -> str:
    return f"{x:g}" if isinstance(x, float) else str(x)


def _run(p, text, size, bold=True):
    r = p.add_run(text)
    r.bold = bold
    r.font.size = Pt(size)
    r.font.name = FONT
    r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    return r


def _para(container, text="", size=10, bold=True, align=None, after=0):
    p = container.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = pf.space_after = Pt(after)
    pf.line_spacing = 1.0
    if align:
        p.alignment = align
    if text:
        _run(p, text, size, bold)
    return p


def _cell(cell, lines, size, align=None):
    """lines: λίστα από strings (κάθε string = νέα γραμμή στο ίδιο κελί)."""
    cell.paragraphs[0]._element.getparent().remove(cell.paragraphs[0]._element)
    for ln in lines or [""]:
        _para(cell, ln, size, True, align)


def _borders(table):
    tblPr = table._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), "000000")
        b.append(e)
    tblPr.append(b)


def _widths(table, widths_cm):
    table.autofit = False
    tblPr = table._tbl.tblPr
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tblPr.append(lay)
    for col, w in zip(table.columns, widths_cm):
        col.width = Cm(w)
    for row in table.rows:
        for c, w in zip(row.cells, widths_cm):
            c.width = Cm(w)


def _estimate_height(n_lots: int, s: float) -> float:
    """Εκτίμηση ύψους σελίδας (pt) για κλίμακα s στη «πλήρη» διάταξη."""
    title = 2 * 36 * s * 1.3 + 30 * s
    total = 30 * s * 1.3 + 30 * s
    lot = 6 * 10 * s * 1.6 + 8 * s + 12 * s   # 6 γραμμές + gap (βαθμονομημένο με δοκιμές)
    return title + total + n_lots * lot


def _pick_scale(n_lots: int):
    s = 1.0
    while s >= FULL_MODE_MIN_SCALE:
        if _estimate_height(n_lots, s) <= PAGE_USABLE_PT:
            return s
        s = round(s - 0.025, 3)
    return None


def _header(doc, pallet_no, customer, scale, title_pt):
    _para(doc, f"PALLET  Νο {pallet_no}", title_pt * scale, True, WD_ALIGN_PARAGRAPH.CENTER, after=4)
    _para(doc, customer, title_pt * scale, True, WD_ALIGN_PARAGRAPH.CENTER, after=int(30 * scale))


def _full_layout(doc, pallet_no, customer, lots, total, s):
    _header(doc, pallet_no, customer, s, 36)
    fs = 10 * s
    for lot in lots:
        t = doc.add_table(rows=3, cols=4)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        _borders(t)
        for i, h in enumerate(["Nr. Crt", "Product", "U.M.", "BLOCK"]):
            _cell(t.rows[0].cells[i], [h], fs, WD_ALIGN_PARAGRAPH.CENTER if i >= 2 else None)
        _cell(t.rows[1].cells[0], ["1."], fs)
        _cell(t.rows[1].cells[1], [
            lot["product"],
            f"Production Date: {lot['prod'].strftime(DATE_FMT)}",
            f"Expiry Date: {lot['exp'].strftime(DATE_FMT)}",
            f"Lot. No. {lot['lot']}",
        ], fs)
        _cell(t.rows[1].cells[2], ["kg"], fs, WD_ALIGN_PARAGRAPH.CENTER)
        _cell(t.rows[1].cells[3], [fmt_num(lot["kg"])], fs, WD_ALIGN_PARAGRAPH.CENTER)
        _cell(t.rows[2].cells[0], [""], fs)
        _cell(t.rows[2].cells[1], [""], fs)
        _cell(t.rows[2].cells[2], ["cartons"], fs, WD_ALIGN_PARAGRAPH.CENTER)
        _cell(t.rows[2].cells[3], [str(lot["cartons"])], fs, WD_ALIGN_PARAGRAPH.CENTER)
        _widths(t, [1.7, 11.0, 2.6, 3.0])
        _para(doc, "", fs, after=int(8 * s))
    _para(doc, "", 10, after=int(20 * s))
    _para(doc, f"TOTAL  NET WEIGHT : {fmt_num(total)} kg", 30 * s, True, WD_ALIGN_PARAGRAPH.CENTER)


def _compact_layout(doc, pallet_no, customer, lots, total):
    """Για πολλά LOT: ένας πίνακας, 1 γραμμή ανά LOT."""
    n = len(lots)
    fs = 9 if n <= 20 else (8 if n <= 26 else 7)
    _header(doc, pallet_no, customer, 0.6, 36)
    cols = ["Nr.", "Product", "Production", "Expiry", "Lot. No.", "kg", "cartons"]
    t = doc.add_table(rows=1 + n, cols=len(cols))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    _borders(t)
    for i, h in enumerate(cols):
        _cell(t.rows[0].cells[i], [h], fs, WD_ALIGN_PARAGRAPH.CENTER)
    for r, lot in enumerate(lots, start=1):
        vals = [f"{r}.", lot["product"], lot["prod"].strftime(DATE_FMT),
                lot["exp"].strftime(DATE_FMT), lot["lot"], fmt_num(lot["kg"]), str(lot["cartons"])]
        for i, v in enumerate(vals):
            _cell(t.rows[r].cells[i], [v], fs, None if i == 1 else WD_ALIGN_PARAGRAPH.CENTER)
    _widths(t, [1.0, 6.0, 2.4, 2.4, 2.6, 1.8, 1.8])
    _para(doc, "", 10, after=8)
    _para(doc, f"TOTAL  NET WEIGHT : {fmt_num(total)} kg", 20, True, WD_ALIGN_PARAGRAPH.CENTER)


def build_docx(customer: str, pallets: list, date_fmt: str = "%d.%m.%Y") -> bytes:
    """
    pallets: [ {"lots": [ {"product": str, "prod": date, "cartons": int, "kg_per_carton": float,
                           "shelf_life_months": int (προαιρετικό, default 12)} ]} ]
    Επιστρέφει τα bytes του .docx
    """
    global DATE_FMT
    DATE_FMT = date_fmt
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(1.27)
    doc.styles["Normal"].font.name = FONT

    for idx, pal in enumerate(pallets, start=1):
        lots = []
        for l in pal["lots"]:
            kg = l["cartons"] * l["kg_per_carton"]
            lots.append({
                "product": l["product"], "prod": l["prod"],
                "exp": add_months(l["prod"], l.get("shelf_life_months", 12)),
                "lot": lot_number(l["prod"]), "cartons": l["cartons"],
                "kg": int(kg) if float(kg).is_integer() else round(kg, 2),
            })
        total = sum(l["kg"] for l in lots)
        n_before = len(doc.element.body) - 1      # χωρίς το sectPr
        s = _pick_scale(len(lots))
        if s is not None:
            _full_layout(doc, idx, customer, lots, total, s)
        else:
            _compact_layout(doc, idx, customer, lots, total)
        if idx > 1:   # νέα σελίδα με το «PALLET Νο X», χωρίς κενή παράγραφο που μπορεί να γεμίσει σελίδα
            from docx.text.paragraph import Paragraph
            Paragraph(doc.element.body[n_before], doc).paragraph_format.page_break_before = True

    # αφαίρεση αρχικής κενής παραγράφου του προεπιλεγμένου εγγράφου
    body = doc.element.body
    first = body[0]
    if first.tag == qn("w:p") and not first.xpath(".//w:t"):
        body.remove(first)

    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()
