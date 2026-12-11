"""HardTrack PDF documents.

  stock_report()  A4 landscape  - full stock report for the whole shop
  stock_card()    A4 portrait   - one item: details, batches received, full movement ledger
  receipt()       roll paper    - customer receipt for 80 mm / 58 mm thermal (mini) printers
  return_receipt(), payment_receipt()  roll paper - refund slip and payment-on-account slip
  customer_statement()  A4      - what a customer owes: credit sales, payments and returns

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
    r = (reason or "").strip(); low = r.lower()
    if low.startswith("sale"): return "Sale", r[4:].strip() or "-"
    if low.startswith("return"): return "Return", r[6:].strip() or "Customer return"
    if low.startswith("adjustment"):
        why = r.split(":", 1)[1].strip() if ":" in r else ""
        return "Adjust", why or "Stock adjustment"
    if low.startswith("opening"): return "Opening", "Opening stock"
    if low.startswith("restock"):
        src = r[r.find("(") + 1:r.find(")")] if "(" in r else ""
        return "Restock", {"upload": "File upload", "manual": "Manual entry"}.get(src, src.capitalize() or "-")
    return (r or "Adjust"), "-"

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
                          ("Avg sold per day (30d)", qty(totals["avg_daily"])), ("Days of cover", cover)],
                         [("Adjustments (net)", ("+" if totals.get("adjusted", 0) > 0 else "") + qty(totals.get("adjusted", 0))), ("Returned by customers", qty(totals.get("returned", 0))),
                          ("Sales made", str(totals.get("sales_n", 0))), ("Movements recorded", str(totals.get("moves", len(movements))))]], W),
              Spacer(1, 10),
              kpi_row([("Total received", f"{qty(totals['received'])} {p['unit'] or ''}", None), ("Total sold (net of returns)", f"{qty(totals['sold'])} {p['unit'] or ''}", None),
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


# ---------------------------------------------------------------- thermal roll engine (80 mm / 58 mm)
class Roll:
    """Draws on a roll. Used twice: once to measure the height, once to draw, so no paper is wasted or cut."""
    def __init__(self, c, W, H, narrow):
        self.c, self.W, self.y, self.narrow = c, W, H - 4.5 * mm, narrow
        self.M = (3.2 if narrow else 4) * mm; self.CW = W - 2 * self.M
        self.fs = 7.3 if narrow else 8.6
        c.setFillColor(colors.black); c.setStrokeColor(colors.black)
    def put(self, s, size=None, bold=False, align="left", gap=0):
        size = size or self.fs; f = "Helvetica-Bold" if bold else "Helvetica"
        for ln in (simpleSplit(str(s), f, size, self.CW) or [""]):
            self.y -= size * 1.34; self.c.setFont(f, size)
            if align == "center": self.c.drawCentredString(self.W / 2, self.y, ln)
            elif align == "right": self.c.drawRightString(self.W - self.M, self.y, ln)
            else: self.c.drawString(self.M, self.y, ln)
        self.y -= gap
    def pair(self, l, r, size=None, bold=False):
        size = size or self.fs; f = "Helvetica-Bold" if bold else "Helvetica"
        while size > 6 and self.c.stringWidth(l, f, size) + self.c.stringWidth(r, f, size) + 6 > self.CW: size -= .4
        self.y -= size * 1.34; self.c.setFont(f, size)
        self.c.drawString(self.M, self.y, l); self.c.drawRightString(self.W - self.M, self.y, r)
    def rule(self, dash=True, w=.7, gap=2.6):
        self.y -= gap + 1.8; self.c.setLineWidth(w); self.c.setDash([1.7, 1.7] if dash else [], 0)
        self.c.line(self.M, self.y, self.W - self.M, self.y); self.c.setDash([], 0); self.y -= gap
    def header(self, shop, title):
        fs = self.fs
        self.put((shop.get("name") or "").upper(), fs + (3 if self.narrow else 4), True, "center", 1)
        if shop.get("address"): self.put(shop["address"], fs - .4, False, "center")
        if shop.get("phone"): self.put(f"Tel: {shop['phone']}", fs - .4, False, "center")
        if shop.get("tin"): self.put(f"TIN: {shop['tin']}", fs - .4, False, "center")
        self.rule(False, 1.2, 3.5); self.put(title, fs + 1.6, True, "center", 1)
    def box(self, text, wide=24):
        self.y -= 3; bw, bh = max(wide * mm, self.c.stringWidth(text, "Helvetica-Bold", self.fs + 4) + 10), 7.2 * mm
        self.c.setLineWidth(1.3); self.c.roundRect((self.W - bw) / 2, self.y - bh, bw, bh, 2, stroke=1, fill=0)
        self.c.setFont("Helvetica-Bold", self.fs + 4); self.c.drawCentredString(self.W / 2, self.y - bh + 2.1 * mm, text); self.y -= bh + 6
    def barcode(self, code):
        if not code: return
        dot = .125 * mm
        for k in (3, 2, 1):
            bc = code128.Code128(code, barHeight=9 * mm, barWidth=k * dot, humanReadable=False)
            if bc.width <= self.CW or k == 1: break
        bc.drawOn(self.c, (self.W - bc.width) / 2, self.y - bc.height); self.y -= bc.height + 2
        self.put(code, self.fs - .6, False, "center", 3)
    def footer(self, line1, line2=""):
        fs = self.fs
        self.put(line1, fs + .4, True, "center", 1)
        if line2: self.put(line2, fs - .8, False, "center", 2)
        self.put(CREDIT, fs - 1.2, False, "center")
        return self.y - 9 * mm        # blank paper so the tear-off / auto-cut clears the last line

def _roll(width_mm, title, draw):
    narrow = width_mm <= 60; W = width_mm * mm
    def render(c, H): return draw(Roll(c, W, H, narrow))
    probe = canvas.Canvas(io.BytesIO(), pagesize=(W, 6000))
    H = max(6000 - render(probe, 6000), 95 * mm)
    buf = io.BytesIO(); c = canvas.Canvas(buf, pagesize=(W, H))
    c.setTitle(title); c.setAuthor("HardTrack"); render(c, H); c.showPage(); c.save(); buf.seek(0)
    return buf

def _tax_label(sale, cur):
    name = sale.get("tax_name") or "VAT"; r = float(sale.get("tax_rate") or 0)
    return f"{name} {qty(r)}%" + (" (incl.)" if sale.get("tax_inclusive", True) else "")

# ---------------------------------------------------------------- 3. customer receipt
def receipt(shop, sale, items, width_mm=80):
    cur = shop.get("currency") or "UGX"
    total = float(sale["total"]); sub = float(sale.get("subtotal") if sale.get("subtotal") is not None else total)
    disc, tax = float(sale.get("discount") or 0), float(sale.get("tax") or 0)
    paid = float(sale["amount_paid"]) if sale.get("amount_paid") is not None else None
    method = sale.get("payment_method") or ""; no = str(sale.get("receipt_no") or ""); when = sale["created_at"]
    sale = dict(sale, tax_name=shop.get("tax_name"))
    def draw(R):
        fs = R.fs
        R.header(shop, "SALES RECEIPT")
        R.pair("Receipt No:", no, bold=True); R.pair("Date:", when.strftime("%d %b %Y")); R.pair("Time:", when.strftime("%H:%M"))
        R.put(f"Customer: {sale.get('customer') or 'Walk-in'}")
        if sale.get("served_by"): R.put(f"Served by: {sale['served_by']}")
        R.rule(); R.pair("ITEM", f"AMOUNT ({cur})", fs - .8, True); R.rule(False, .5, 1.8)
        n_qty = 0.0
        for it in items:
            q_, pr_ = float(it["qty"]), float(it["price"]); n_qty += q_
            R.put(it["name"], fs, True); R.pair(f"  {qty(q_)} x {money(pr_)}", money(q_ * pr_)); R.y -= 1.6
        R.rule(); R.pair("Items / Qty", f"{len(items)} / {qty(n_qty)}"); R.y -= 1
        if disc > 0 or tax > 0:
            R.pair("Subtotal", money(sub))
            if disc > 0: R.pair("Discount", "-" + money(disc))
            if tax > 0: R.pair(_tax_label(sale, cur), money(tax))
            R.rule(gap=1.5)
        R.pair("TOTAL", f"{cur} {money(total)}", fs + 3.6, True); R.y -= 2
        if method: R.pair("Payment", method)
        if method == "Cash" and paid is not None:
            R.pair("Amount received", money(paid)); R.pair("Change", money(max(paid - total, 0)), bold=True)
        if method == "Credit":
            if paid: R.pair("Paid now", money(paid))
            R.pair("BALANCE DUE", f"{cur} {money(sale.get('balance_due', total - (paid or 0)))}", bold=True)
            if sale.get("account_balance") is not None: R.pair("Total owed on account", f"{cur} {money(sale['account_balance'])}")
        R.rule()
        R.box("ON CREDIT" if method == "Credit" else "PAID", 30 if method == "Credit" else 24)
        R.barcode(no)
        return R.footer("Thank you for shopping with us!", "Please keep this receipt for your records." if method != "Credit" else "Please pay your balance on or before the agreed date.")
    return _roll(width_mm, f"Receipt {no}", draw)

def return_receipt(shop, r, items, width_mm=80):
    cur = shop.get("currency") or "UGX"; no = r.get("return_no") or ""
    def draw(R):
        fs = R.fs
        R.header(shop, "REFUND RECEIPT")
        R.pair("Refund No:", no, bold=True); R.pair("Original sale:", r.get("sale_receipt") or "-")
        R.pair("Date:", r["created_at"].strftime("%d %b %Y")); R.pair("Time:", r["created_at"].strftime("%H:%M"))
        R.put(f"Customer: {r.get('customer') or 'Walk-in'}")
        if r.get("processed_by"): R.put(f"Handled by: {r['processed_by']}")
        R.rule(); R.pair("RETURNED ITEM", f"REFUND ({cur})", fs - .8, True); R.rule(False, .5, 1.8)
        for it in items:
            R.put(it["name"], fs, True); R.pair(f"  {qty(it['qty'])} returned", money(it["line_refund"])); R.y -= 1.6
        R.rule()
        if r.get("tax_refunded"): R.pair("Includes tax refunded", money(r["tax_refunded"]))
        R.pair("TOTAL REFUND", f"{cur} {money(r['refund_total'])}", fs + 3, True); R.y -= 2
        m = r.get("refund_method") or ""
        R.pair("Refund method", "Credited to account" if m == "Account" else m)
        if m == "Account" and r.get("account_balance") is not None: R.pair("Account balance now", f"{cur} {money(r['account_balance'])}")
        if r.get("reason"): R.put(f"Reason: {r['reason']}")
        R.rule(); R.box("REFUNDED", 30); R.barcode(no)
        return R.footer("Thank you.", "Keep this slip as proof of your refund.")
    return _roll(width_mm, f"Refund {no}", draw)

def payment_receipt(shop, p, width_mm=80):
    cur = shop.get("currency") or "UGX"; no = p.get("pay_no") or ""
    def draw(R):
        fs = R.fs
        R.header(shop, "PAYMENT RECEIPT")
        R.pair("Receipt No:", no, bold=True); R.pair("Date:", p["created_at"].strftime("%d %b %Y")); R.pair("Time:", p["created_at"].strftime("%H:%M"))
        R.put(f"Customer: {p['customer']}")
        if p.get("received_by"): R.put(f"Received by: {p['received_by']}")
        R.rule(); R.pair("Owed before", money(p["balance_before"]))
        R.pair("AMOUNT PAID", f"{cur} {money(p['amount'])}", fs + 3, True); R.y -= 2
        R.pair("Method", p.get("method") or "-")
        R.pair("BALANCE NOW", f"{cur} {money(p['balance_after'])}", bold=True)
        if p.get("note"): R.put(f"Note: {p['note']}")
        R.rule(); R.box("RECEIVED", 30); R.barcode(no)
        return R.footer("Thank you for your payment!", "Keep this receipt as proof of payment.")
    return _roll(width_mm, f"Payment {no}", draw)

# ---------------------------------------------------------------- 4. customer statement (A4)
def customer_statement(shop, c, ledger, balance, now, by):
    cur = shop.get("currency") or "UGX"; W = A4[0] - 72
    story = [Paragraph("Customer Statement", H1), Paragraph(f"Account position as at {stamp(now)}", SUB), Spacer(1, 8),
             _meta_block([("Customer", c["name"]), ("Phone", c.get("phone") or "-"), ("Address", c.get("address") or "-"),
                          ("Shop", shop.get("name") or "-"), ("Prepared by", by or "-"), ("Currency", cur)], W), Spacer(1, 10),
             kpi_row([(f"Amount owed ({cur})", money(max(balance, 0)), OUT_FG if balance > 0 else OK_FG),
                      ("Credit sales", str(sum(1 for x in ledger if x["kind"] == "Credit sale")), None),
                      (f"Paid so far ({cur})", money(sum(x["credit"] for x in ledger if x["kind"] == "Payment")), OK_FG)], W),
             Spacer(1, 14), Paragraph("Account activity", H2)]
    if ledger:
        rows = [[dfmt(x["date"], True), x["kind"], P(x["ref"] or "-"), money(x["debit"]) if x["debit"] else "", money(x["credit"]) if x["credit"] else "", money(x["balance"])] for x in ledger]
        t, cl = data_table(["Date & time", "Type", "Reference", f"Charged ({cur})", f"Paid / credited ({cur})", f"Balance ({cur})"], rows,
                           [95, 70, 90, 80, 100, 88], align_right=(3, 4, 5))
        cl.append(("FONTNAME", (5, 1), (5, -1), "Helvetica-Bold")); t.setStyle(TableStyle(cl)); story.append(t)
    else:
        story.append(Paragraph("No credit activity yet.", SUB))
    story += [Spacer(1, 10), Paragraph("Please settle any balance shown above. Thank you for your business.", NOTE), signoff(W)]
    return _build(f"Statement - {c['name']}", story, shop, f"Generated {stamp(now)} by {by or '-'}", A4)