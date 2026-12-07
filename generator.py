"""Δημιουργία Word με σήμανση παλετών: 1 παλέτα = 1 σελίδα, με αυτόματη προσαρμογή μεγέθους."""
import re
from datetime import date, datetime
from io import BytesIO

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, Twips

FONT = "Aptos"

# ---- Διάταξη όπως το πρότυπο της MA.GEO: κάθε LOT = ξεχωριστός πίνακας ----
BASE_FS = 12          # γράμματα πίνακα (pt) στο κανονικό μέγεθος
TITLE_PT = 36         # «PALLET No X» και επωνυμία
TOTAL_PT = 30         # «TOTAL NET WEIGHT»
COL_TW = [1523, 5093, 1522, 1957]                 # πλάτη στηλών (twips), άθροισμα 10095
ROW_MIN_TW = [501, 233, 199]                      # ελάχιστα ύψη: επικεφαλίδα / προϊόν / cartons
PAGE_USABLE_PT = 715                              # χρήσιμο ύψος A4 (με περιθώριο ασφαλείας για Word)
MIN_SCALE = 0.35                                  # κάτω από αυτό η παλέτα θα πιάσει 2 σελίδες
LH = 1.22                                         # λόγος ύψους γραμμής / μέγεθος γραμμάτων


def add_months(d: date, months: int) -> date:
    y, m = divmod(d.month - 1 + months, 12)
    y, m = d.year + y, m + 1
    try:
        return date(y, m, d.day)
    except ValueError:          # π.χ. 29/02 -> 28/02
        return date(y, m, 28)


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


DATE_FMT = "%d.%m.%Y"   # μορφή ημερομηνίας μέσα στο Word


def _run(p, text, size, bold=True):
    r = p.add_run(text)
    r.bold = bold
    r.font.size = Pt(size)
    r.font.name = FONT
    r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    return r


def _mark_size(p, size):
    """Μέγεθος του «σημαδιού» παραγράφου: καθορίζει το ύψος μιας κενής παραγράφου."""
    pPr = p._p.get_or_add_pPr()
    rPr = OxmlElement("w:rPr")
    for tag in ("w:sz", "w:szCs"):
        e = OxmlElement(tag)
        e.set(qn("w:val"), str(int(round(size * 2))))
        rPr.append(e)
    pPr.append(rPr)


def _para(container, text="", size=12, bold=True, align=None, after=0):
    p = container.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(after)
    pf.line_spacing = 1.0
    if align is not None:
        p.alignment = align
    _mark_size(p, size)
    if text:
        _run(p, text, size, bold)
    return p


def _cell(cell, lines, size, align=None):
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


def _widths(table, tw_list):
    table.autofit = False
    tblPr = table._tbl.tblPr
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tblPr.append(lay)
    for col, w in zip(table.columns, tw_list):
        col.width = Twips(w)
    for row in table.rows:
        for c, w in zip(row.cells, tw_list):
            c.width = Twips(w)


def _wrap_lines(text: str, fs: float, width_pt: float) -> int:
    """Εκτίμηση πόσες γραμμές πιάνει ένα κείμενο σε κελί (συντηρητική)."""
    import math
    return max(1, math.ceil(len(str(text)) * fs * 0.62 / max(width_pt - 12, 1)))


def _estimate(lots: list, s: float, blanks: int) -> float:
    """Εκτιμώμενο ύψος σελίδας (pt) για κλίμακα s και αριθμό κενών γραμμών στην κορυφή."""
    ts, fs = TITLE_PT * s, BASE_FS * s
    h = (blanks + 3) * ts * LH                                   # κενές + PALLET + επωνυμία + κενή
    for lot in lots:
        h += 5 * s * LH + 12 * s                                 # διάστημα πριν από κάθε πίνακα
        texts = [lot["product"], "Production Date: 00.00.0000", "Expiry Date: 00.00.0000", "Lot. No. 00000000"]
        prod_lines = sum(_wrap_lines(t, fs, COL_TW[1] / 20) for t in texts)
        rows = (max(ROW_MIN_TW[0] / 20 * s, _wrap_lines("Nr. Crt", fs, COL_TW[0] / 20) * fs * LH),
                max(ROW_MIN_TW[1] / 20 * s, prod_lines * fs * LH),
                max(ROW_MIN_TW[2] / 20 * s, _wrap_lines("cartons", fs, COL_TW[2] / 20) * fs * LH))
        h += sum(rows) + 2
    h += (TOTAL_PT * s * LH + 12 * s) + TOTAL_PT * s * LH         # κενή + TOTAL
    return h


def layout_for(lots: list) -> dict:
    """Μεγαλύτερο μέγεθος (έως το κανονικό) που χωράει σε 1 σελίδα, με ξεχωριστό πίνακα ανά LOT."""
    s = 1.0
    while s >= MIN_SCALE - 1e-9:
        if _estimate(lots, s, 0) <= PAGE_USABLE_PT:
            blanks = 0
            while blanks < 3 and _estimate(lots, s, blanks + 1) <= PAGE_USABLE_PT:
                blanks += 1
            return {"scale": round(s, 3), "blanks": blanks, "fits": True, "font_pt": round(BASE_FS * s, 1)}
        s = round(s - 0.025, 3)
    return {"scale": MIN_SCALE, "blanks": 0, "fits": False, "font_pt": round(BASE_FS * MIN_SCALE, 1)}


def _layout(doc, pallet_no, customer, lots, total, lay):
    s, ts, fs = lay["scale"], TITLE_PT * lay["scale"], BASE_FS * lay["scale"]
    C = WD_ALIGN_PARAGRAPH.CENTER
    for _ in range(lay["blanks"]):
        _para(doc, "", ts, True, C)
    _para(doc, f"PALLET     Νο {pallet_no}", ts, True, C)
    _para(doc, customer, ts, True, C)
    _para(doc, "", ts, True, C)
    for lot in lots:
        _para(doc, "", 5 * s, True, None, after=12 * s)           # διάστημα πριν από κάθε πίνακα
        t = doc.add_table(rows=3, cols=4)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        _borders(t)
        for r, tw in zip(t.rows, ROW_MIN_TW):
            r.height = Twips(int(tw * s))
        for i, h in enumerate(["Nr. Crt", "Product", "U.M.", "BLOCK"]):
            _cell(t.rows[0].cells[i], [h], fs, C if i >= 2 else None)
        _cell(t.rows[1].cells[0], ["1."], fs)
        _cell(t.rows[1].cells[1], [
            lot["product"],
            f"Production Date: {lot['prod'].strftime(DATE_FMT)}",
            f"Expiry Date: {lot['exp'].strftime(DATE_FMT)}",
            f"Lot. No. {lot['lot']}",
        ], fs)
        _cell(t.rows[1].cells[2], ["kg"], fs, C)
        _cell(t.rows[1].cells[3], [fmt_num(lot["kg"])], fs, C)
        _cell(t.rows[2].cells[0], [""], fs)
        _cell(t.rows[2].cells[1], [""], fs)
        _cell(t.rows[2].cells[2], ["cartons"], fs, C)
        _cell(t.rows[2].cells[3], [str(lot["cartons"])], fs, C)
        _widths(t, COL_TW)
    _para(doc, "", TOTAL_PT * s, True, C, after=12 * s)
    _para(doc, f"TOTAL  NET WEIGHT : {fmt_num(total)} kg", TOTAL_PT * s, True, C)


def build_docx(customer: str, pallets: list, date_fmt: str = "%d.%m.%Y") -> bytes:
    """
    pallets: [ {"lots": [ {"product": str, "prod": date, "cartons": int, "kg": float,
                           "shelf_life_months": int (προαιρετικό, default 12)} ]} ]
    Επιστρέφει τα bytes του .docx. Κάθε LOT = ξεχωριστός πίνακας, κάθε παλέτα = 1 σελίδα.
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
            kg = float(l["kg"])
            lots.append({
                "product": l["product"], "prod": l["prod"],
                "exp": add_months(l["prod"], l.get("shelf_life_months", 12)),
                "lot": lot_number(l["prod"]), "cartons": l["cartons"],
                "kg": int(kg) if kg.is_integer() else round(kg, 2),
            })
        total = sum(l["kg"] for l in lots)
        n_before = len(doc.element.body) - 1      # χωρίς το sectPr
        _layout(doc, idx, customer, lots, total, layout_for(lots))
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
