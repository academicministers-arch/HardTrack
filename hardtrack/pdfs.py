"""HardTrack PDF documents.

  stock_report()  A4 landscape  - full stock report for the whole shop
  stock_card()    A4 portrait   - one item: details, batches received, full movement ledger
  receipt()       roll paper    - customer receipt for 80 mm / 58 mm thermal (mini) printers

These functions only draw. All data is passed in by app.py, so nothing here touches the database.
"""
import io, math
from datetime import datetime, timedelta
from xml.sax.saxutils import escape
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.utils import simpleSplit
from reportlab.pdfgen import canvas
from reportlab.platypus import (BaseDocTemplate, PageTemplate, Frame, Paragraph, Spacer, Table,
                                TableStyle, KeepTogether, CondPageBreak)
from reportlab.graphics.shapes import Drawing, Line, Rect, PolyLine, Polygon, String, Circle
from reportlab.graphics.barcode import code128

CREDIT = "Built and powered by Emtrixz Technology"
INK = colors.HexColor("#1B1612")
BROWN = colors.HexColor("#7A5238")
BROWN2 = colors.HexColor("#B07A50")
LIGHT = colors.HexColor("#F7F2ED")
ZEBRA = colors.HexColor("#FBF9F6")
LINE = colors.HexColor("#D8CCBF")
GREY = colors.HexColor("#6B6158")
OK_FG, OK_BG = colors.HexColor("#176B34"), colors.HexColor("#E2F3E7")
LOW_FG, LOW_BG = colors.HexColor("#8A5A00"), colors.HexColor("#FFF0C9")
OUT_FG, OUT_BG = colors.HexColor("#B42318"), colors.HexColor("#FDE3E0")
STATUS = {"ok": ("OK", OK_FG, OK_BG), "low": ("LOW", LOW_FG, LOW_BG), "out": ("OUT", OUT_FG, OUT_BG)}


# ---------------------------------------------------------------- formatting helpers
def money(v):
    v = float(v or 0)
    return f"{v:,.0f}" if abs(v - round(v)) < 0.005 else f"{v:,.2f}"

def qty(v):
    s = f"{float(v or 0):,.2f}".rstrip("0").rstrip(".")
    return s or "0"

def dfmt(dt, time=False):
    if not dt: return "-"
    return dt.strftime("%d %b %Y, %H:%M") if time else dt.strftime("%d %b %Y")

def stamp(dt):
    """'10 Dec 2026, 07:45 EAT'"""
    z = dt.tzname() if getattr(dt, "tzinfo", None) else ""
    return dt.strftime("%d %b %Y, %H:%M") + (f" {z}" if z else "")

def status_of(p):
    b, r = float(p["stock_balance"] or 0), float(p["reorder_level"] or 0)
    return "out" if b <= 0 else ("low" if b <= r else "ok")

def S(name, **kw):
    base = dict(fontName="Helvetica", fontSize=8, leading=10, textColor=INK)
    base.update(kw)
    return ParagraphStyle(name, **base)

H1 = S("h1", fontName="Helvetica-Bold", fontSize=21, leading=25)
SUB = S("sub", fontSize=9, leading=12, textColor=GREY)
H2 = S("h2", fontName="Helvetica-Bold", fontSize=11, leading=14, textColor=BROWN, spaceBefore=2, spaceAfter=6)
CELL = S("cell", fontSize=7.5, leading=9)
CELLB = S("cellb", fontName="Helvetica-Bold", fontSize=7.5, leading=9)
TH = S("th", fontName="Helvetica-Bold", fontSize=7, leading=8.5, textColor=colors.white)
THR = S("thr", fontName="Helvetica-Bold", fontSize=7, leading=8.5, textColor=colors.white, alignment=2)
NOTE = S("note", fontSize=7, leading=9, textColor=GREY)
KL = S("kl", fontName="Helvetica-Bold", fontSize=6.6, leading=8, textColor=GREY)
KV = S("kv", fontName="Helvetica-Bold", fontSize=12, leading=14.5)

def P(text, style=CELL):
    return Paragraph(escape("" if text is None else str(text)), style)


# ---------------------------------------------------------------- page chrome (header, footer, page x of y)
def _canvas_for(shop_name, title, generated):
    class NumberedCanvas(canvas.Canvas):
        def __init__(self, *a, **k):
            super().__init__(*a, **k)
            self._saved = []
        def showPage(self):
            self._saved.append(dict(self.__dict__))
            self._startPage()
        def save(self):
            total = len(self._saved)
            for state in self._saved:
                self.__dict__.update(state)
                self._chrome(total)
                super().showPage()
            super().save()
        def _chrome(self, total):
            w, h = self._pagesize
            M = 36
            self.saveState()
            self.setFillColor(INK); self.setFont("Helvetica-Bold", 17); self.drawString(M, h - 36, "Hard")
            self.setFillColor(BROWN2); self.drawString(M + self.stringWidth("Hard", "Helvetica-Bold", 17), h - 36, "Track")
            self.setFillColor(GREY); self.setFont("Helvetica", 6); self.drawString(M, h - 46, "TRACK. SELL. GROW.")
            self.setFillColor(INK); self.setFont("Helvetica-Bold", 9.5); self.drawRightString(w - M, h - 31, shop_name[:70])
            self.setFillColor(GREY); self.setFont("Helvetica", 8); self.drawRightString(w - M, h - 43, title)
            self.setStrokeColor(BROWN); self.setLineWidth(1.4); self.line(M, h - 53, w - M, h - 53)
            self.setStrokeColor(LINE); self.setLineWidth(.6); self.line(M, 37, w - M, 37)
            self.setFont("Helvetica", 7); self.setFillColor(GREY)
            self.drawString(M, 26, generated)
            self.drawCentredString(w / 2, 26, CREDIT)
            self.drawRightString(w - M, 26, f"Page {self._pageNumber} of {total}")
            self.restoreState()
    return NumberedCanvas

def _build(title, story, shop, generated, size):
    buf = io.BytesIO()
    w, h = size
    doc = BaseDocTemplate(buf, pagesize=size, leftMargin=36, rightMargin=36, topMargin=68, bottomMargin=48,
                          title=title, author="HardTrack", subject=shop.get("name") or "")
    doc.addPageTemplates([PageTemplate(id="p", frames=[Frame(36, 48, w - 72, h - 68 - 48, id="f", leftPadding=0,
                                                              rightPadding=0, topPadding=0, bottomPadding=0)])])
    doc.build(story, canvasmaker=_canvas_for(shop.get("name") or "", title, generated))
    buf.seek(0)
    return buf


# ---------------------------------------------------------------- reusable blocks
def kpi_row(cards, width):
    """cards: [(label, value, accent_colour_or_None)] -> one row of summary cards."""
    n = len(cards)
    cells = [[Paragraph(escape(l).upper(), KL), Paragraph(escape(str(v)), KV)] for l, v, _ in cards]
    t = Table([cells], colWidths=[width / n] * n)
    cmds = [("BACKGROUND", (0, 0), (-1, -1), LIGHT), ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 9), ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 8), ("BOTTOMPADDING", (0, 0), (-1, -1), 9)]
    for i, (_, _, ac) in enumerate(cards):
        if i: cmds.append(("LINEBEFORE", (i, 0), (i, 0), 6, colors.white))
        cmds.append(("LINEABOVE", (i, 0), (i, 0), 2.4, ac or BROWN2))
    t.setStyle(TableStyle(cmds))
    return t

def info_grid(rows, width):
    """rows: [[(label, value), ...], ...] -> bordered grid of label/value cells."""
    ncol = max(len(r) for r in rows)
    data = []
    for r in rows:
        data.append([[Paragraph(escape(l).upper(), KL), Paragraph(escape(str(v)), S("iv", fontName="Helvetica-Bold", fontSize=9.5, leading=12))]
                     for l, v in r] + [""] * (ncol - len(r)))
    t = Table(data, colWidths=[width / ncol] * ncol)
    t.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), .7, LINE), ("INNERGRID", (0, 0), (-1, -1), .5, LINE),
                           ("VALIGN", (0, 0), (-1, -1), "TOP"), ("TOPPADDING", (0, 0), (-1, -1), 6),
                           ("BOTTOMPADDING", (0, 0), (-1, -1), 7), ("LEFTPADDING", (0, 0), (-1, -1), 8)]))
    return t

def data_table(header, rows, widths, align_right=(), zebra=True, total=None):
    """Brown header, zebra rows, repeating header. header cells are strings; rows are lists of str/Paragraph."""
    head = [Paragraph(escape(h), THR if i in align_right else TH) for i, h in enumerate(header)]
    body = [head] + rows + ([total] if total else [])
    t = Table(body, colWidths=widths, repeatRows=1)
    last = len(rows)
    cmds = [("BACKGROUND", (0, 0), (-1, 0), BROWN), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("FONTNAME", (0, 1), (-1, -1), "Helvetica"), ("FONTSIZE", (0, 1), (-1, -1), 7.5),
            ("TEXTCOLOR", (0, 1), (-1, -1), INK),
            ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("LINEBELOW", (0, 1), (-1, last), .4, LINE), ("BOX", (0, 0), (-1, last), .6, LINE)]
    for c in align_right: cmds.append(("ALIGN", (c, 1), (c, -1), "RIGHT"))
    if zebra and last > 1:
        for r in range(2, last + 1, 2): cmds.append(("BACKGROUND", (0, r), (-1, r), ZEBRA))
    if total:
        cmds += [("BACKGROUND", (0, last + 1), (-1, last + 1), LIGHT), ("LINEABOVE", (0, last + 1), (-1, last + 1), 1.1, INK),
                 ("FONTNAME", (0, last + 1), (-1, last + 1), "Helvetica-Bold")]
    t.setStyle(TableStyle(cmds))
    return t, cmds

def status_cells(cmds, rows_status, col, first_row=1):
    for i, s in enumerate(rows_status):
        r = first_row + i
        _, fg, bg = STATUS[s]
        cmds += [("BACKGROUND", (col, r), (col, r), bg), ("TEXTCOLOR", (col, r), (col, r), fg),
                 ("FONTNAME", (col, r), (col, r), "Helvetica-Bold"), ("ALIGN", (col, r), (col, r), "CENTER")]

def signoff(width):
    gap = 24
    cw = (width - 2 * gap) / 3
    t = Table([["", "", "", "", ""],
               [P("Prepared by (name & signature)", NOTE), "", P("Checked by (name & signature)", NOTE), "", P("Date", NOTE)]],
              colWidths=[cw, gap, cw, gap, cw], rowHeights=[30, 12])
    t.setStyle(TableStyle([("LINEBELOW", (0, 0), (0, 0), .7, INK), ("LINEBELOW", (2, 0), (2, 0), .7, INK),
                           ("LINEBELOW", (4, 0), (4, 0), .7, INK), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                           ("TOPPADDING", (0, 1), (-1, 1), 3)]))
    return KeepTogether([Spacer(1, 22), t])

def _meta_block(pairs, width):
    """Compact 'label: value' block, two columns."""
    half = (len(pairs) + 1) // 2
    cols = [pairs[:half], pairs[half:]]
    def cell(col):
        return Table([[P(k, S("mk", fontName="Helvetica-Bold", fontSize=7.5, textColor=GREY)), P(v, S("mv", fontSize=8.5, leading=11))]
                      for k, v in col] or [[""]], colWidths=[72, width / 2 - 80])
    t = Table([[cell(cols[0]), cell(cols[1])]], colWidths=[width / 2, width / 2])
    t.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0)]))
    return t


# ---------------------------------------------------------------- 1. full stock report (A4 landscape)
def stock_report(shop, products, last_in, now, by):
    """shop: dict(name,address,phone,currency); products: product rows; last_in: {product_id: datetime of last stock-in}."""
    cur = shop.get("currency") or "UGX"
    size = landscape(A4)
    W = size[0] - 72
    rows = sorted(products, key=lambda p: (p["name"] or "").lower())
    cost_val = sum(float(p["stock_balance"]) * float(p["cost_price"]) for p in rows)
    retail_val = sum(float(p["stock_balance"]) * float(p["selling_price"]) for p in rows)
    sts = [status_of(p) for p in rows]
    n_low, n_out = sts.count("low"), sts.count("out")

    story = [Paragraph("Stock Report", H1), Paragraph(f"Full stock position as at {stamp(now)}", SUB), Spacer(1, 8),
             _meta_block([("Shop", shop.get("name") or "-"), ("Address", shop.get("address") or "-"), ("Phone", shop.get("phone") or "-"),
                          ("Report date", stamp(now)), ("Prepared by", by or "-"), ("Currency", cur)], W),
             Spacer(1, 10),
             kpi_row([("Products", f"{len(rows):,}", None), (f"Stock value at cost ({cur})", money(cost_val), None),
                      (f"Retail value ({cur})", money(retail_val), None), (f"Potential profit ({cur})", money(retail_val - cost_val), OK_FG),
                      ("Low stock items", str(n_low), LOW_FG), ("Out of stock items", str(n_out), OUT_FG)], W),
             Spacer(1, 14), Paragraph("Stock register", H2)]

    if not rows:
        story.append(Paragraph("No stock items have been recorded yet.", SUB))
    else:
        header = ["#", "Item", "Brand", "Bar No.", "Batch No.", "Spec / Size", "Unit", "In Stock", "Last In",
                  f"Cost ({cur})", f"Price ({cur})", f"Stock Value ({cur})", "Status"]
        widths = [20, 170, 54, 54, 66, 66, 28, 42, 48, 48, 48, 70, 44]
        body = []
        for i, p in enumerate(rows, 1):
            val = float(p["stock_balance"]) * float(p["cost_price"])
            body.append([str(i), P(p["name"], CELLB), P(p["brand"] or "-"), P(p["bar_number"] or "-"), P(p.get("batch_no") or "-"),
                         P(p["spec"] or "-"), p["unit"] or "", qty(p["stock_balance"]), last_in[p["id"]].strftime("%d %b %y") if last_in.get(p["id"]) else "-",
                         money(p["cost_price"]), money(p["selling_price"]), money(val), STATUS[sts[i - 1]][0]])
        total = ["", P(f"TOTAL  ({len(rows)} products)", CELLB), "", "", "", "", "", "", "", "", "", money(cost_val), ""]
        t, cmds = data_table(header, body, widths, align_right=(7, 8, 9, 10, 11), total=total)
        status_cells(cmds, sts, 12)
        t.setStyle(TableStyle(cmds))
        story += [t, Spacer(1, 4),
                  Paragraph("Stock value = quantity in stock x cost price. Status: LOW when stock is at or below the reorder level, "
                            "OUT when no stock remains. Last In = date stock was last received.", NOTE)]

        # items needing attention
        need = sorted([(s, p) for s, p in zip(sts, rows) if s != "ok"],
                      key=lambda x: (x[0] != "out", float(x[1]["stock_balance"]) - float(x[1]["reorder_level"])))
        if need:
            story += [CondPageBreak(150), Spacer(1, 14), Paragraph("Items to reorder", H2)]
            b2 = [[str(i), P(p["name"], CELLB), P(p["brand"] or "-"), P(p.get("batch_no") or "-"), qty(p["stock_balance"]) + f" {p['unit'] or ''}",
                   qty(p["reorder_level"]), qty(max(float(p["reorder_level"]) - float(p["stock_balance"]), 0)), STATUS[s][0]]
                  for i, (s, p) in enumerate(need, 1)]
            t2, c2 = data_table(["#", "Item", "Brand", "Batch No.", "In Stock", "Reorder Level", "Below Reorder By", "Status"], b2,
                                [20, 230, 90, 80, 70, 76, 86, 48], align_right=(4, 5, 6))
            status_cells(c2, [s for s, _ in need], 7)
            t2.setStyle(TableStyle(c2)); t2.hAlign = "LEFT"
            story.append(t2)

        # stock value by brand
        brands = {}
        for p in rows:
            b = (p["brand"] or "").strip() or "Unbranded"
            d = brands.setdefault(b, [0, 0.0]); d[0] += 1; d[1] += float(p["stock_balance"]) * float(p["cost_price"])
        if len(brands) > 1 and cost_val > 0:
            story += [CondPageBreak(150), Spacer(1, 14), Paragraph("Stock value by brand", H2)]
            b3 = []
            for b, (n, v) in sorted(brands.items(), key=lambda x: -x[1][1]):
                share = v / cost_val
                bar = Drawing(110, 8); bar.add(Rect(0, 0, 110, 8, fillColor=LIGHT, strokeColor=None)); bar.add(Rect(0, 0, 110 * share, 8, fillColor=BROWN2, strokeColor=None))
                b3.append([P(b, CELLB), str(n), money(v), f"{share * 100:.1f}%", bar])
            t3, c3 = data_table(["Brand", "Products", f"Stock Value ({cur})", "Share", ""], b3, [200, 60, 110, 56, 120], align_right=(1, 2, 3))
            t3.hAlign = "LEFT"; story.append(t3)

    story.append(signoff(W))
    return _build("Stock Report", story, shop, f"Generated {stamp(now)} by {by or '-'}", size)


# ---------------------------------------------------------------- 2. individual stock card (A4 portrait)
def _nice(v):
    e = 10 ** math.floor(math.log10(max(v, 1e-9)))
    for m in (1, 2, 2.5, 5, 10):
        if v <= m * e: return m * e
    return 10 * e

def balance_chart(points, reorder, now, width, height=130):
    """Stepped line of stock balance over time. points: [(datetime, balance)] oldest first."""
    d = Drawing(width, height)
    d.add(Rect(0, 0, width, height, fillColor=colors.white, strokeColor=LINE, strokeWidth=.6))
    if not points:
        d.add(String(width / 2, height / 2 - 3, "No stock movements recorded yet", fontName="Helvetica", fontSize=9, fillColor=GREY, textAnchor="middle"))
        return d
    pl, pr, pt, pb = 44, 12, 14, 22
    pw, ph = width - pl - pr, height - pt - pb
    t0 = points[0][0].timestamp(); t1 = max(now.timestamp(), points[-1][0].timestamp())
    if t1 - t0 < 3600: t1 = t0 + 86400
    ymax = _nice(max(max(b for _, b in points), reorder, 1) * 1.08)
    X = lambda t: pl + (t - t0) / (t1 - t0) * pw
    Y = lambda v: pb + v / ymax * ph
    for k in range(0, 3):                                    # horizontal grid + y labels
        v = ymax * k / 2
        d.add(Line(pl, Y(v), pl + pw, Y(v), strokeColor=LINE, strokeWidth=.4))
        d.add(String(pl - 5, Y(v) - 2.5, qty(v), fontName="Helvetica", fontSize=6.5, fillColor=GREY, textAnchor="end"))
    for k in range(0, 5):                                    # x date labels
        t = t0 + (t1 - t0) * k / 4
        d.add(String(X(t), 8, datetime.fromtimestamp(t, now.tzinfo).strftime("%d %b %y"), fontName="Helvetica", fontSize=6.5,
                     fillColor=GREY, textAnchor="start" if k == 0 else ("end" if k == 4 else "middle")))
    flat = []                                                # step line
    prev = None
    for dt, b in points:
        x = X(dt.timestamp())
        if prev is not None: flat += [x, Y(prev)]
        flat += [x, Y(b)]; prev = b
    flat += [X(t1), Y(prev)]
    area = flat + [X(t1), Y(0), flat[0], Y(0)]
    d.add(Polygon(area, fillColor=colors.Color(0.69, 0.48, 0.31, alpha=.2), strokeColor=None))
    if reorder > 0:
        d.add(Line(pl, Y(reorder), pl + pw, Y(reorder), strokeColor=OUT_FG, strokeWidth=.9, strokeDashArray=[3, 2]))
    d.add(PolyLine(flat, strokeColor=BROWN, strokeWidth=1.5, strokeLineJoin=1))
    d.add(Circle(flat[-2], flat[-1], 2.6, fillColor=BROWN, strokeColor=colors.white, strokeWidth=.8))
    d.add(Line(width - 150, height - 8, width - 138, height - 8, strokeColor=BROWN, strokeWidth=1.5))
    d.add(String(width - 134, height - 10.5, "Balance", fontName="Helvetica", fontSize=6.8, fillColor=GREY))
    d.add(Line(width - 90, height - 8, width - 78, height - 8, strokeColor=OUT_FG, strokeWidth=.9, strokeDashArray=[3, 2]))
    d.add(String(width - 74, height - 10.5, "Reorder level", fontName="Helvetica", fontSize=6.8, fillColor=GREY))
    return d

def movement_kind(reason):
    r = (reason or "").strip()
    if r.lower().startswith("sale"): return "Sale", r[4:].strip() or "-"
    if r.lower().startswith("opening"): return "Opening", "Opening stock"
    if r.lower().startswith("restock"):
        src = r[r.find("(") + 1:r.find(")")] if "(" in r else ""
        return "Restock", {"upload": "File upload", "manual": "Manual entry"}.get(src, src.capitalize() or "-")
    return (r or "Adjustment"), "-"

def stock_card(shop, p, movements, batches, totals, now, by, truncated=0):
    """p: product row. movements: ledger rows oldest first. batches: [{batch_no, first, reason, qty}].
    totals: dict(received, sold, sales_count, last_in, last_sale, avg_daily)."""
    cur = shop.get("currency") or "UGX"
    size = A4
    W = size[0] - 72
    bal, reorder = float(p["stock_balance"]), float(p["reorder_level"])
    cost, price = float(p["cost_price"]), float(p["selling_price"])
    st = status_of(p)
    cover = f"{bal / totals['avg_daily']:.1f} days" if totals["avg_daily"] > 0 else "n/a"
    margin = f"{(price - cost) * 100 / price:.1f}%" if price else "-"

    name_style = S("pn", fontName="Helvetica-Bold", fontSize=16, leading=19)
    sub = " | ".join(x for x in [p.get("brand"), p.get("spec")] if x) or " "
    story = [Paragraph("Stock Card", H1), Paragraph(f"Item history and balance as at {stamp(now)}", SUB), Spacer(1, 10)]
    head = Table([[[Paragraph(escape(p["name"]), name_style), Paragraph(escape(sub), SUB)],
                   Paragraph(f'<font color="#{STATUS[st][1].hexval()[2:]}"><b>{ {"ok": "IN STOCK", "low": "LOW STOCK", "out": "OUT OF STOCK"}[st] }</b></font>',
                             S("pst", fontSize=10, leading=12, alignment=2))]], colWidths=[W - 130, 130])
    head.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), STATUS[st][2]), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                              ("LEFTPADDING", (0, 0), (-1, -1), 10), ("RIGHTPADDING", (0, 0), (-1, -1), 10),
                              ("TOPPADDING", (0, 0), (-1, -1), 9), ("BOTTOMPADDING", (0, 0), (-1, -1), 9),
                              ("LINEBEFORE", (0, 0), (0, 0), 4, STATUS[st][1])]))
    story += [head, Spacer(1, 8),
              info_grid([[("Bar number", p["bar_number"] or "-"), ("Current batch", p.get("batch_no") or "-"), ("Unit", p["unit"] or "-"), ("Reorder level", qty(reorder))],
                         [(f"Cost price ({cur})", money(cost)), (f"Selling price ({cur})", money(price)), ("Unit margin", margin), ("Shop", shop.get("name") or "-")],
                         [("Last received", dfmt(totals["last_in"])), ("Last sold", dfmt(totals["last_sale"])),
                          ("Avg sold per day (30d)", qty(totals["avg_daily"])), ("Days of cover", cover)]], W),
              Spacer(1, 10),
              kpi_row([("Total received", f"{qty(totals['received'])} {p['unit'] or ''}", None), ("Total sold", f"{qty(totals['sold'])} {p['unit'] or ''}", None),
                       ("Balance on hand", f"{qty(bal)} {p['unit'] or ''}", STATUS[st][1]), (f"Stock value ({cur})", money(bal * cost), None)], W),
              Spacer(1, 14), Paragraph("Stock balance over time", H2), balance_chart([(m["created_at"], float(m["balance_after"])) for m in movements], reorder, now, W)]

    story += [CondPageBreak(120), Spacer(1, 14), Paragraph("Batches received", H2)]
    if batches:
        bb = [[P(b["batch_no"] or "-", CELLB), dfmt(b["first"]), movement_kind(b["reason"])[0], qty(b["qty"]) + f" {p['unit'] or ''}"] for b in batches]
        tb, _ = data_table(["Batch No.", "Date received", "Source", "Quantity received"], bb, [150, 120, 120, 133], align_right=(3,))
        story += [tb, Spacer(1, 3), Paragraph("Each batch shows stock received. Sales are deducted from the total balance, not from a specific batch.", NOTE)]
    else:
        story.append(Paragraph("No stock has been received yet.", SUB))

    story += [CondPageBreak(160), Spacer(1, 14), Paragraph("Movement ledger", H2)]
    if movements:
        rows, kinds = [], []
        for m in movements:
            kind, ref = movement_kind(m["reason"]); ch = float(m["change"])
            kinds.append(ch)
            rows.append([dfmt(m["created_at"], True), kind, P(ref), P(m.get("batch_no") or "-"),
                         ("+" + qty(ch)) if ch > 0 else "", ("-" + qty(-ch)) if ch < 0 else "", qty(m["balance_after"])])
        tl, cl = data_table(["Date & time", "Type", "Reference", "Batch No.", "In", "Out", "Balance"], rows,
                            [92, 58, 100, 95, 55, 55, 68], align_right=(4, 5, 6))
        for i, ch in enumerate(kinds, 1):
            if ch > 0: cl += [("TEXTCOLOR", (4, i), (4, i), OK_FG), ("FONTNAME", (4, i), (4, i), "Helvetica-Bold")]
            if ch < 0: cl += [("TEXTCOLOR", (5, i), (5, i), OUT_FG), ("FONTNAME", (5, i), (5, i), "Helvetica-Bold")]
        cl.append(("FONTNAME", (6, 1), (6, -1), "Helvetica-Bold"))
        tl.setStyle(TableStyle(cl)); story.append(tl)
        if truncated: story += [Spacer(1, 3), Paragraph(f"Showing the latest {len(movements)} movements; {truncated} earlier movements are not listed.", NOTE)]
    else:
        story.append(Paragraph("No stock movements recorded yet.", SUB))
    story.append(signoff(W))
    return _build(f"Stock Card - {p['name']}", story, shop, f"Generated {stamp(now)} by {by or '-'}", size)


# ---------------------------------------------------------------- 3. customer receipt (thermal roll: 80 mm or 58 mm)
def receipt(shop, sale, items, width_mm=80):
    """Black-on-white, sized to the paper roll, height fitted to the content so nothing is wasted or cut."""
    narrow = width_mm <= 60
    W = width_mm * mm
    M = (3.2 if narrow else 4) * mm
    CW = W - 2 * M
    fs = 7.3 if narrow else 8.6
    FONT, BOLD = "Helvetica", "Helvetica-Bold"
    cur = shop.get("currency") or "UGX"
    when = sale["created_at"]
    total = float(sale["total"])
    paid_raw = sale.get("amount_paid")
    paid = float(paid_raw) if paid_raw is not None else None
    method = sale.get("payment_method") or ""      # blank for sales made before payments were recorded
    receipt_no = str(sale.get("receipt_no") or "")

    def render(c, H):
        y = H - 4.5 * mm
        def put(s, size=fs, bold=False, align="left", gap=0):
            nonlocal y
            f = BOLD if bold else FONT
            for ln in (simpleSplit(str(s), f, size, CW) or [""]):
                y -= size * 1.34
                c.setFont(f, size)
                if align == "center": c.drawCentredString(W / 2, y, ln)
                elif align == "right": c.drawRightString(W - M, y, ln)
                else: c.drawString(M, y, ln)
            y -= gap
        def pair(l, r, size=fs, bold=False):
            nonlocal y
            f = BOLD if bold else FONT
            while size > 6 and c.stringWidth(l, f, size) + c.stringWidth(r, f, size) + 6 > CW: size -= .4   # shrink to fit narrow rolls
            y -= size * 1.34
            c.setFont(f, size); c.drawString(M, y, l); c.drawRightString(W - M, y, r)
        def rule(dash=True, w=.7, gap=2.6):
            nonlocal y
            y -= gap + 1.8
            c.setLineWidth(w); c.setDash([1.7, 1.7] if dash else [], 0)
            c.line(M, y, W - M, y); c.setDash([], 0)
            y -= gap
        c.setFillColor(colors.black); c.setStrokeColor(colors.black)

        put((shop.get("name") or "").upper(), fs + (3 if narrow else 4), True, "center", 1)
        if shop.get("address"): put(shop["address"], fs - .4, False, "center")
        if shop.get("phone"): put(f"Tel: {shop['phone']}", fs - .4, False, "center")
        rule(False, 1.2, 3.5)
        put("SALES RECEIPT", fs + 1.6, True, "center", 1)
        pair("Receipt No:", receipt_no, bold=True)
        pair("Date:", when.strftime("%d %b %Y"))
        pair("Time:", when.strftime("%H:%M"))
        put(f"Customer: {sale.get('customer') or 'Walk-in'}")
        if sale.get("served_by"): put(f"Served by: {sale['served_by']}")
        rule()
        pair("ITEM", f"AMOUNT ({cur})", fs - .8, True)
        rule(False, .5, 1.8)
        n_qty = 0.0
        for it in items:
            q_, pr_ = float(it["qty"]), float(it["price"]); n_qty += q_
            put(it["name"], fs, True)
            pair(f"  {qty(q_)} x {money(pr_)}", money(q_ * pr_))
            y -= 1.6
        rule()
        pair("Items / Qty", f"{len(items)} / {qty(n_qty)}")
        y -= 1
        pair("TOTAL", f"{cur} {money(total)}", fs + 3.6, True)
        y -= 2
        if method: pair("Payment", method)
        if paid is not None and method == "Cash":
            pair("Amount received", money(paid))
            pair("Change", money(max(paid - total, 0)), bold=True)
        rule()
        # PAID box
        y -= 3
        bw, bh = 24 * mm, 7.2 * mm
        c.setLineWidth(1.3); c.roundRect((W - bw) / 2, y - bh, bw, bh, 2, stroke=1, fill=0)
        c.setFont(BOLD, fs + 4); c.drawCentredString(W / 2, y - bh + 2.1 * mm, "PAID")
        y -= bh + 6
        # barcode of the receipt number
        if receipt_no:
            dot = .125 * mm
            for k in (3, 2, 1):
                bc = code128.Code128(receipt_no, barHeight=9 * mm, barWidth=k * dot, humanReadable=False)
                if bc.width <= CW or k == 1: break
            bc.drawOn(c, (W - bc.width) / 2, y - bc.height)
            y -= bc.height + 2
            put(receipt_no, fs - .6, False, "center", 3)
        put("Thank you for shopping with us!", fs + .4, True, "center", 1)
        put("Please keep this receipt for your records.", fs - .8, False, "center", 2)
        put(CREDIT, fs - 1.2, False, "center")
        return y - 9 * mm          # blank paper so the tear-off / auto-cut clears the last line

    probe = canvas.Canvas(io.BytesIO(), pagesize=(W, 6000))
    used = 6000 - render(probe, 6000)
    H = max(used, 95 * mm)
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(W, H))
    c.setTitle(f"Receipt {receipt_no}"); c.setAuthor("HardTrack")
    render(c, H)
    c.showPage(); c.save()
    buf.seek(0)
    return buf