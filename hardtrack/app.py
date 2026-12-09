import os, io, csv, re
from functools import wraps
import psycopg2, psycopg2.extras, psycopg2.errors
from flask import Flask, g, request, session, redirect, url_for, render_template, flash, jsonify, send_file, Response
from werkzeug.security import generate_password_hash, check_password_hash
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from openpyxl import load_workbook
from dotenv import load_dotenv
load_dotenv()
app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dev-change-me")
CREDIT = "Built and powered by Emtrixz Technology"
BROWN = colors.HexColor("#7A5238"); DARK = colors.HexColor("#0D0A08")
COLS = ["name", "brand", "bar_number", "spec", "unit", "cost_price", "selling_price", "stock_balance", "reorder_level"]

class DbConfigError(Exception):
    """DATABASE_URL is missing or is not a real Postgres connection string."""

def _dsn():
    url = os.environ.get("DATABASE_URL", "").strip().strip('"').strip("'")
    if not re.match(r"^postgres(ql)?://", url):
        raise DbConfigError("DATABASE_URL is missing or invalid. In Render open your service, go to Environment, "
                            "and set DATABASE_URL to your full Postgres connection string "
                            "(it must start with postgresql://).")
    if "sslmode=" not in url and not re.search(r"@(localhost|127\.0\.0\.1)[:/]", url):
        url += ("&" if "?" in url else "?") + "sslmode=require"
    return url

_schema_ready = False
def _ensure_schema(conn):
    """Create tables on first connection (safe to run many times, safe with 2 gunicorn workers)."""
    global _schema_ready
    if _schema_ready: return
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "schema.sql")
    with open(path, encoding="utf-8") as fh: ddl = fh.read()
    cur = conn.cursor()
    cur.execute("select pg_advisory_lock(7272001)")
    try:
        cur.execute(ddl); conn.commit()
    except Exception:
        conn.rollback(); raise
    finally:
        try: cur.execute("select pg_advisory_unlock(7272001)"); conn.commit()
        except Exception: pass
    _schema_ready = True

def db():
    if "db" not in g:
        conn = psycopg2.connect(_dsn(), cursor_factory=psycopg2.extras.RealDictCursor, connect_timeout=10)
        try: _ensure_schema(conn)
        except Exception: conn.close(); raise
        g.db = conn
    return g.db
@app.teardown_appcontext
def _close(e):
    c = g.pop("db", None)
    if c: c.close()
@app.errorhandler(DbConfigError)
def _cfg_err(e):
    app.logger.error("Config error: %s", e)
    return f"<h2>HardTrack setup problem</h2><p>{e}</p>", 503
@app.errorhandler(psycopg2.OperationalError)
def _db_err(e):
    app.logger.error("Database connection failed: %s", e)
    return ("<h2>HardTrack cannot reach its database</h2><p>Check that DATABASE_URL on Render is correct "
            "(for Supabase use the Session pooler connection string, with your password URL-encoded). "
            "See the Render logs for details.</p>"), 503
@app.route("/favicon.ico")
def favicon(): return "", 204
def q(sql, a=(), one=False):
    cur = db().cursor(); cur.execute(sql, a)
    return (cur.fetchone() if one else cur.fetchall()) if cur.description else None
def login_required(f):
    @wraps(f)
    def w(*a, **k):
        if "shop_id" not in session: return redirect(url_for("login"))
        return f(*a, **k)
    return w
@app.context_processor
def ctx(): return dict(CREDIT=CREDIT, cur=session.get("currency", "UGX"), shop_name=session.get("shop_name"))
def sid(): return session["shop_id"]
def num(v, d=0):
    try: return float(str(v).replace(",", "").strip())
    except: return d

# ---------- auth ----------
@app.route("/signup", methods=["GET", "POST"])
def signup():
    if request.method == "POST":
        f = request.form
        login_id = f.get("login_id", "").strip().lower()
        shop, owner, pw = f.get("shop", "").strip(), f.get("owner", "").strip(), f.get("password", "")
        if not (login_id and shop and owner and pw):
            flash("Please fill in all required fields."); return render_template("auth.html", mode="signup")
        if len(pw) < 6:
            flash("Password must be at least 6 characters."); return render_template("auth.html", mode="signup")
        try:
            if q("select 1 from users where login_id=%s", (login_id,), True):
                flash("That email or phone is already registered."); return render_template("auth.html", mode="signup")
            s = q("insert into shops(name,address,phone,currency) values(%s,%s,%s,%s) returning id",
                  (shop, f.get("address", "").strip(), f.get("phone", "").strip(), f.get("currency", "").strip().upper() or "UGX"), True)
            q("insert into users(shop_id,owner_name,login_id,password_hash) values(%s,%s,%s,%s)",
              (s["id"], owner, login_id, generate_password_hash(pw)))
            db().commit()
        except psycopg2.errors.UniqueViolation:
            db().rollback(); flash("That email or phone is already registered."); return render_template("auth.html", mode="signup")
        flash("Account created. Log in to continue."); return redirect(url_for("login"))
    return render_template("auth.html", mode="signup")
@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        u = q("select u.*,s.name sn,s.currency from users u join shops s on s.id=u.shop_id where login_id=%s",
              (request.form["login_id"].strip().lower(),), True)
        if u and check_password_hash(u["password_hash"], request.form["password"]):
            session.update(shop_id=u["shop_id"], user_id=u["id"], shop_name=u["sn"], currency=u["currency"])
            return redirect(url_for("dashboard"))
        flash("Wrong login ID or password.")
    return render_template("auth.html", mode="login")
@app.route("/logout")
def logout(): session.clear(); return redirect(url_for("login"))

# ---------- dashboard ----------
@app.route("/")
@login_required
def dashboard():
    k = q("""select count(*) n, coalesce(sum(stock_balance*cost_price),0) val,
             count(*) filter (where stock_balance<=reorder_level and stock_balance>0) low,
             count(*) filter (where stock_balance<=0) out from products where shop_id=%s""", (sid(),), True)
    today = q("select coalesce(sum(total),0) t, count(*) c from sales where shop_id=%s and created_at::date=current_date", (sid(),), True)
    alerts = q("select * from products where shop_id=%s and stock_balance<=reorder_level order by stock_balance limit 8", (sid(),))
    return render_template("dashboard.html", k=k, today=today, alerts=alerts)

# ---------- inventory ----------
def move(pid, change, bal, reason):
    q("insert into stock_movements(shop_id,product_id,change,balance_after,reason) values(%s,%s,%s,%s,%s)", (sid(), pid, change, bal, reason))
def ingest(rows):
    add = rest = 0; errs = []
    for i, r in enumerate(rows, 2):
        r = {str(k).strip().lower(): ("" if v is None else str(v).strip()) for k, v in r.items() if k}
        if not r.get("name"): errs.append(f"Row {i}: missing name"); continue
        qty = num(r.get("stock_balance"))
        if qty < 0: errs.append(f"Row {i}: negative stock"); continue
        ex = q("select id,stock_balance from products where shop_id=%s and lower(name)=lower(%s) and bar_number=%s",
               (sid(), r["name"], r.get("bar_number", "")), True)
        if ex:
            nb = float(ex["stock_balance"]) + qty
            q("update products set stock_balance=%s,cost_price=%s,selling_price=%s where id=%s", (nb, num(r.get("cost_price")), num(r.get("selling_price")), ex["id"]))
            move(ex["id"], qty, nb, "Restock (upload)"); rest += 1
        else:
            p = q("""insert into products(shop_id,name,brand,bar_number,spec,unit,cost_price,selling_price,stock_balance,reorder_level)
                     values(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) returning id""",
                  (sid(), r["name"], r.get("brand", ""), r.get("bar_number", ""), r.get("spec", ""), r.get("unit") or "pcs",
                   num(r.get("cost_price")), num(r.get("selling_price")), qty, num(r.get("reorder_level"), 5)), True)
            move(p["id"], qty, qty, "Opening stock"); add += 1
    db().commit(); return add, rest, errs
@app.route("/inventory", methods=["GET", "POST"])
@login_required
def inventory():
    if request.method == "POST":
        a, r, e = ingest([request.form.to_dict()]); flash("Item saved." if not e else e[0])
        return redirect(url_for("inventory"))
    items = q("select * from products where shop_id=%s order by name", (sid(),))
    return render_template("inventory.html", items=items)
@app.route("/inventory/upload", methods=["POST"])
@login_required
def upload():
    f = request.files.get("file")
    if not f or not f.filename: flash("Choose a .csv or .xlsx file."); return redirect(url_for("inventory"))
    n = f.filename.lower()
    try:
        if n.endswith(".csv"): rows = list(csv.DictReader(io.StringIO(f.read().decode("utf-8-sig"))))
        elif n.endswith(".xlsx"):
            ws = load_workbook(f, read_only=True, data_only=True).active; it = ws.iter_rows(values_only=True)
            h = [str(c or "").strip().lower() for c in next(it)]; rows = [dict(zip(h, r)) for r in it if any(r)]
        else: flash("Only .csv and .xlsx files are supported."); return redirect(url_for("inventory"))
    except Exception as ex:
        flash(f"Could not read file: {ex}"); return redirect(url_for("inventory"))
    a, r, e = ingest(rows)
    flash(f"{a} added, {r} restocked, {len(e)} skipped." + (" " + "; ".join(e[:5]) if e else ""))
    return redirect(url_for("inventory"))
@app.route("/inventory/template")
@login_required
def template_csv():
    s = ",".join(COLS) + "\nPPR Pipe,Crown,BAR-001,20mm x 6m,pcs,12000,18000,50,10\nPaint Emulsion,Sadolin,BT-204,20L,liters,85000,120000,12,3\n"
    return Response(s, mimetype="text/csv", headers={"Content-Disposition": "attachment; filename=hardtrack_template.csv"})

# ---------- PDFs ----------
def build_pdf(title, flow, shop=None):
    buf = io.BytesIO(); st = getSampleStyleSheet()
    def deco(c, d):
        c.saveState(); c.setFillColor(DARK); c.rect(0, A4[1] - 60, A4[0], 60, fill=1, stroke=0)
        c.setFillColor(colors.white); c.setFont("Helvetica-Bold", 20); c.drawString(36, A4[1] - 38, "Hard")
        c.setFillColor(colors.HexColor("#B07A50")); c.drawString(36 + c.stringWidth("Hard", "Helvetica-Bold", 20), A4[1] - 38, "Track")
        c.setFillColor(colors.white); c.setFont("Helvetica", 9); c.drawRightString(A4[0] - 36, A4[1] - 30, shop or session.get("shop_name", ""))
        c.drawRightString(A4[0] - 36, A4[1] - 44, CREDIT); c.setFillColor(colors.grey); c.setFont("Helvetica", 8)
        c.drawCentredString(A4[0] / 2, 20, f"{CREDIT}  |  Page {d.page}"); c.restoreState()
    doc = SimpleDocTemplate(buf, pagesize=A4, topMargin=80, bottomMargin=44, leftMargin=36, rightMargin=36)
    doc.build([Paragraph(title, st["Title"])] + flow, onFirstPage=deco, onLaterPages=deco); buf.seek(0); return buf
def tbl(data, widths=None):
    t = Table(data, colWidths=widths, repeatRows=1)
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), BROWN), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white), ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), .3, colors.HexColor("#CDBFB4")), ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#FAF8F5")])]))
    return t
def receipt_pdf(sale, items):
    shop = q("select * from shops where id=%s", (sid(),), True); st = getSampleStyleSheet(); c = shop["currency"]
    fl = [Paragraph(f"{shop['name']}<br/>{shop['address'] or ''} | Tel: {shop['phone'] or ''}", st["Normal"]), Spacer(1, 8),
          Paragraph(f"Receipt {sale['receipt_no']} | {sale['created_at']:%Y-%m-%d %H:%M} | Customer: {sale['customer'] or 'Walk-in'}", st["Normal"]), Spacer(1, 10),
          tbl([["Item", "Qty", f"Price ({c})", f"Total ({c})"]] + [[i["name"], f"{i['qty']:g}", f"{i['price']:,.0f}", f"{i['qty'] * i['price']:,.0f}"] for i in items], [260, 50, 100, 100]),
          Spacer(1, 10), Paragraph(f"<b>TOTAL: {c} {sale['total']:,.0f}</b>", st["Heading3"]), Paragraph("Thank you for shopping with us.", st["Normal"])]
    return build_pdf("Sales Receipt", fl, shop["name"])
@app.route("/inventory/export.pdf")
@login_required
def export_all():
    it = q("select * from products where shop_id=%s order by name", (sid(),)); c = session["currency"]
    rows = [["Item", "Brand", "Bar#", "Spec", "Unit", "Cost", "Price", "Stock", "Value"]] + [[p["name"], p["brand"], p["bar_number"], p["spec"], p["unit"],
            f"{p['cost_price']:,.0f}", f"{p['selling_price']:,.0f}", f"{p['stock_balance']:g}", f"{p['stock_balance'] * p['cost_price']:,.0f}"] for p in it]
    tot = sum(p["stock_balance"] * p["cost_price"] for p in it)
    buf = build_pdf("Stock Valuation Report", [tbl(rows), Spacer(1, 10), Paragraph(f"<b>Total stock value: {c} {tot:,.0f}</b>", getSampleStyleSheet()["Heading3"])])
    return send_file(buf, mimetype="application/pdf", as_attachment=True, download_name="hardtrack_all_stock.pdf")
@app.route("/inventory/<int:pid>/pdf")
@login_required
def export_one(pid):
    p = q("select * from products where id=%s and shop_id=%s", (pid, sid()), True)
    if not p: return "Not found", 404
    mv = q("select * from stock_movements where product_id=%s order by created_at desc limit 100", (pid,)); st = getSampleStyleSheet()
    fl = [Paragraph(f"<b>{p['name']}</b> - {p['brand']}<br/>Bar#: {p['bar_number']} | Spec: {p['spec']} | Unit: {p['unit']}<br/>Cost: {p['cost_price']:,.0f} | Price: {p['selling_price']:,.0f} | "
          f"Balance: {p['stock_balance']:g} | Reorder: {p['reorder_level']:g}", st["Normal"]), Spacer(1, 12),
          tbl([["Date", "Change", "Balance", "Reason"]] + [[f"{m['created_at']:%Y-%m-%d %H:%M}", f"{m['change']:+g}", f"{m['balance_after']:g}", m["reason"]] for m in mv])]
    return send_file(build_pdf("Stock Card", fl), mimetype="application/pdf", as_attachment=True, download_name=f"stock_{pid}.pdf")

# ---------- POS ----------
@app.route("/pos")
@login_required
def pos():
    return render_template("pos.html", items=[{k: (float(v) if hasattr(v, "as_tuple") else v) for k, v in p.items() if k != "created_at"}
                                              for p in q("select * from products where shop_id=%s and stock_balance>0 order by name", (sid(),))])
def upload_pdf(buf, name):
    try:
        from supabase import create_client
        c = create_client(os.environ["SUPABASE_URL"], os.environ["SUPABASE_SERVICE_KEY"])
        c.storage.from_("hardtrack-receipts").upload(name, buf.getvalue(), {"content-type": "application/pdf", "upsert": "true"})
        return c.storage.from_("hardtrack-receipts").get_public_url(name)
    except Exception as e:
        app.logger.error("Supabase upload failed: %s", e); return None
@app.route("/pos/checkout", methods=["POST"])
@login_required
def checkout():
    d = request.get_json(force=True); lines = d.get("items") or []
    if not lines: return jsonify(error="Cart is empty"), 400
    try:
        total = 0; rec = []
        for l in lines:
            p = q("select * from products where id=%s and shop_id=%s for update", (int(l["id"]), sid()), True); n = num(l["qty"])
            if not p or n <= 0: raise ValueError("Invalid item")
            if n > p["stock_balance"]: raise ValueError(f"Only {p['stock_balance']:g} {p['unit']} of {p['name']} in stock")
            rec.append((p, n)); total += n * float(p["selling_price"])
        s = q("insert into sales(shop_id,customer,total) values(%s,%s,%s) returning id,created_at", (sid(), d.get("customer", "").strip(), total), True)
        no = f"HT-{s['id']:06d}"; q("update sales set receipt_no=%s where id=%s", (no, s["id"]))
        for p, n in rec:
            nb = float(p["stock_balance"]) - n
            q("update products set stock_balance=%s where id=%s", (nb, p["id"]))
            q("insert into sale_items(sale_id,product_id,name,qty,price) values(%s,%s,%s,%s,%s)", (s["id"], p["id"], f"{p['name']} {p['spec']}".strip(), n, p["selling_price"]))
            move(p["id"], -n, nb, f"Sale {no}")
        sale = dict(id=s["id"], receipt_no=no, customer=d.get("customer", ""), total=total, created_at=s["created_at"])
        its = q("select * from sale_items where sale_id=%s", (s["id"],))
        for i in its: i["qty"] = float(i["qty"]); i["price"] = float(i["price"])
        buf = receipt_pdf(sale, its); url = upload_pdf(buf, f"{sid()}/{no}.pdf")
        if url: q("update sales set pdf_url=%s where id=%s", (url, s["id"]))
        db().commit()
        return jsonify(url=url or url_for("receipt_pdf_route", sid_=s["id"]), receipt=no)
    except ValueError as e:
        db().rollback(); return jsonify(error=str(e)), 400
    except Exception as e:
        db().rollback(); app.logger.exception(e); return jsonify(error="Checkout failed. Try again."), 500
@app.route("/receipts")
@login_required
def receipts():
    return render_template("receipts.html", rows=q("select * from sales where shop_id=%s order by created_at desc limit 200", (sid(),)))
@app.route("/receipts/<int:sid_>/pdf")
@login_required
def receipt_pdf_route(sid_):
    s = q("select * from sales where id=%s and shop_id=%s", (sid_, sid()), True)
    if not s: return "Not found", 404
    if s["pdf_url"]: return redirect(s["pdf_url"])
    its = q("select * from sale_items where sale_id=%s", (sid_,))
    for i in its: i["qty"] = float(i["qty"]); i["price"] = float(i["price"])
    s["total"] = float(s["total"])
    return send_file(receipt_pdf(s, its), mimetype="application/pdf", download_name=f"{s['receipt_no']}.pdf")

# ---------- analytics ----------
@app.route("/analytics")
@login_required
def analytics():
    return render_template("analytics.html", items=q("select id,name,brand,spec from products where shop_id=%s order by name", (sid(),)))
@app.route("/api/analytics/<int:pid>")
@login_required
def api_analytics(pid):
    p = q("select name,stock_balance,unit from products where id=%s and shop_id=%s", (pid, sid()), True)
    if not p: return jsonify(error="Not found"), 404
    j = "from sale_items i join sales s on s.id=i.sale_id where i.product_id=%s and s.shop_id=%s"
    daily = q(f"select s.created_at::date d, sum(i.qty) u {j} and s.created_at>now()-interval '30 days' group by 1 order by 1", (pid, sid()))
    weekly = q(f"select date_trunc('week',s.created_at)::date d, sum(i.qty) u {j} and s.created_at>now()-interval '12 weeks' group by 1 order by 1", (pid, sid()))
    hist = q("select created_at::date d,(array_agg(balance_after order by created_at desc))[1] b from stock_movements where product_id=%s group by 1 order by 1 limit 60", (pid,))
    f = lambda r, k: [float(x[k]) for x in r]
    return jsonify(name=p["name"], balance=float(p["stock_balance"]), unit=p["unit"],
                   daily=dict(labels=[str(x["d"]) for x in daily], data=f(daily, "u")), weekly=dict(labels=[str(x["d"]) for x in weekly], data=f(weekly, "u")),
                   history=dict(labels=[str(x["d"]) for x in hist], data=f(hist, "b")))
if __name__ == "__main__": app.run(debug=True)
