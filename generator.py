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
PAGE_USABLE_PT = 670          # χρήσιμο ύψος A4 (με περιθώριο ασφαλείας για Word)
MAX_SCALE = 1.8               # όταν υπάρχουν λίγα LOT, τα γράμματα του πίνακα φτάνουν έως 10pt x 1.8 = 18pt
HEAD_CAP = 1.25               # οι μεγάλοι τίτλοι δεν μεγαλώνουν πάνω από αυτό
FULL_MODE_MIN_SCALE = 0.8     # κάτω από ~8pt περνάμε σε συμπαγή πίνακα (1 γραμμή/LOT)
LINE_SP = 1.15                # διάστιχο μέσα στα κελιά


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


def _para(container, text="", size=10, bold=True, align=None, after=0, line_sp=1.0):
    p = container.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(after)
    pf.line_spacing = line_sp
    if align:
        p.alignment = align
    if text:
        _run(p, text, size, bold)
    return p


def _cell(cell, lines, size, align=None, line_sp=None, gap=0.3):
    """lines: λίστα από strings (κάθε string = νέα γραμμή στο ίδιο κελί), με κενό ανάμεσα στις γραμμές."""
    cell.paragraphs[0]._element.getparent().remove(cell.paragraphs[0]._element)
    last = len(lines or [""]) - 1
    for k, ln in enumerate(lines or [""]):
        _para(cell, ln, size, True, align, after=(gap * size if k < last else 0), line_sp=line_sp or LINE_SP)


def _cell_margins(table, pad_pt):
    """Εσωτερικό περιθώριο πάνω/κάτω σε κάθε κελί (αναπνοή)."""
    tblPr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for edge, val in (("top", pad_pt), ("left", 6), ("bottom", pad_pt), ("right", 6)):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:w"), str(int(val * 20)))
        e.set(qn("w:type"), "dxa")
        mar.append(e)
    tblPr.append(mar)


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


COLS_CM = [2.4, 9.3, 3.4, 3.0]                       # πλάτη στηλών του πίνακα LOT
COLS_PT = [c * 28.35 for c in COLS_CM]


def _wrap_lines(text: str, fs: float, width_pt: float) -> int:
    """Εκτίμηση πόσες γραμμές πιάνει ένα κείμενο σε κελί (συντηρητική)."""
    import math
    return max(1, math.ceil(len(str(text)) * fs * 0.62 / max(width_pt - 12, 1)))


def _full_height(lots: list, s: float) -> float:
    """Εκτίμηση ύψους σελίδας (pt) για κλίμακα s στη «πλήρη» διάταξη (βαθμονομημένη με δοκιμές)."""
    hs = min(s, HEAD_CAP)
    fs = 10 * s
    line = fs * 1.25 * LINE_SP
    h = 160 * hs + 30                                    # τίτλος + σύνολο
    for lot in lots:
        texts = [lot["product"], "Production Date: 00.00.0000", "Expiry Date: 00.00.0000", "Lot. No. 00000000"]
        prod_lines = sum(_wrap_lines(t, fs, COLS_PT[1]) for t in texts)
        head_lines = _wrap_lines("Nr. Crt", fs, COLS_PT[0])
        cart_lines = _wrap_lines("cartons", fs, COLS_PT[2])
        lines = head_lines + prod_lines + cart_lines
        h += lines * line + 3 * 0.3 * fs + 3 * 2 * 0.3 * fs + fs * 1.25 + 0.8 * fs   # + κενά κελιών + padding + κενό μεταξύ πινάκων
    return h


def _pick_scale(lots):
    """Μεγαλύτερη κλίμακα που χωράει σε 1 σελίδα. None => πολλά LOT, πάμε σε συμπαγή πίνακα."""
    if isinstance(lots, int):                            # συμβατότητα: μόνο πλήθος
        lots = [{"product": "GRILL CHEESE 200g"}] * lots
    s = MAX_SCALE
    while s >= FULL_MODE_MIN_SCALE - 1e-9:
        if _full_height(lots, s) <= PAGE_USABLE_PT:
            return round(s, 3)
        s = round(s - 0.025, 3)
    return None


def _header(doc, pallet_no, customer, hs, title_pt=36):
    _para(doc, f"PALLET  Νο {pallet_no}", title_pt * hs, True, WD_ALIGN_PARAGRAPH.CENTER, after=4)
    _para(doc, customer, title_pt * hs, True, WD_ALIGN_PARAGRAPH.CENTER, after=int(30 * hs))


def _full_layout(doc, pallet_no, customer, lots, total, s):
    hs = min(s, HEAD_CAP)
    _header(doc, pallet_no, customer, hs)
    fs = 10 * s
    for lot in lots:
        t = doc.add_table(rows=3, cols=4)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        _borders(t)
        _cell_margins(t, 0.3 * fs)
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
        _widths(t, COLS_CM)
        _para(doc, "", fs, after=0.8 * fs)
    _para(doc, "", 10, after=int(20 * hs))
    _para(doc, f"TOTAL  NET WEIGHT : {fmt_num(total)} kg", 30 * hs, True, WD_ALIGN_PARAGRAPH.CENTER)


CCOLS_CM = [1.2, 4.2, 3.0, 3.0, 2.9, 1.7, 2.4]        # πλάτη στηλών συμπαγούς πίνακα
CCOLS_PT = [c * 28.35 for c in CCOLS_CM]


def _compact_height(lots: list, fs: float) -> float:
    pad = 0.2 * fs
    def row(texts):
        lines = max(_wrap_lines(t, fs, w) for t, w in zip(texts, CCOLS_PT))
        return lines * fs * 1.25 + 2 * pad
    h = 170 + row(["Nr.", "Product", "Production", "Expiry", "Lot. No.", "kg", "cartons"])
    for k, lot in enumerate(lots, start=1):
        h += row([f"{k}.", lot["product"], "00.00.0000", "00.00.0000", "00000000", "0000", "000"])
    return h


def _compact_fs(lots: list) -> float:
    """Μέγεθος γραμμάτων στον συμπαγή πίνακα: το μεγαλύτερο που χωράει σε 1 σελίδα
    και στο οποίο οι στήλες ημερομηνιών/αριθμών δεν σπάνε σε δύο γραμμές."""
    short = [("Nr.", 0), ("Production", 2), ("00.00.0000", 2), ("00.00.0000", 3),
             ("00000000", 4), ("Lot. No.", 4), ("0000", 5), ("cartons", 6)]
    for fs in (11, 10.5, 10, 9.5, 9, 8.5, 8, 7.5, 7, 6.5, 6):
        no_break = all(_wrap_lines(t, fs, CCOLS_PT[c]) == 1 for t, c in short)
        if no_break and _compact_height(lots, fs) <= PAGE_USABLE_PT:
            return fs
    return 6


def _compact_layout(doc, pallet_no, customer, lots, total):
    """Για πολλά LOT: ένας πίνακας, 1 γραμμή ανά LOT."""
    fs = _compact_fs(lots)
    _header(doc, pallet_no, customer, 0.6)
    cols = ["Nr.", "Product", "Production", "Expiry", "Lot. No.", "kg", "cartons"]
    t = doc.add_table(rows=1 + len(lots), cols=len(cols))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    _borders(t)
    _cell_margins(t, 0.2 * fs)
    for i, h in enumerate(cols):
        _cell(t.rows[0].cells[i], [h], fs, WD_ALIGN_PARAGRAPH.CENTER, line_sp=1.0)
    for r, lot in enumerate(lots, start=1):
        vals = [f"{r}.", lot["product"], lot["prod"].strftime(DATE_FMT),
                lot["exp"].strftime(DATE_FMT), lot["lot"], fmt_num(lot["kg"]), str(lot["cartons"])]
        for i, v in enumerate(vals):
            _cell(t.rows[r].cells[i], [v], fs, None if i == 1 else WD_ALIGN_PARAGRAPH.CENTER, line_sp=1.0)
    _widths(t, CCOLS_CM)
    _para(doc, "", 10, after=8)
    _para(doc, f"TOTAL  NET WEIGHT : {fmt_num(total)} kg", 20, True, WD_ALIGN_PARAGRAPH.CENTER)


def use_full_layout(lots: list):
    """Επιστρέφει την κλίμακα της «πλήρους» διάταξης, ή None αν ο συμπαγής πίνακας δίνει μεγαλύτερα γράμματα."""
    s = _pick_scale(lots)
    if s is None or 10 * s < _compact_fs(lots):
        return None
    return s


def build_docx(customer: str, pallets: list, date_fmt: str = "%d.%m.%Y") -> bytes:
    """
    pallets: [ {"lots": [ {"product": str, "prod": date, "cartons": int, "kg": float,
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
            kg = float(l["kg"])
            lots.append({
                "product": l["product"], "prod": l["prod"],
                "exp": add_months(l["prod"], l.get("shelf_life_months", 12)),
                "lot": lot_number(l["prod"]), "cartons": l["cartons"],
                "kg": int(kg) if kg.is_integer() else round(kg, 2),
            })
        total = sum(l["kg"] for l in lots)
        n_before = len(doc.element.body) - 1      # χωρίς το sectPr
        s = use_full_layout(lots)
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
