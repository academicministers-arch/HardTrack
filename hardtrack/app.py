import os, io, csv, re, secrets
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, ROUND_HALF_UP
from zoneinfo import ZoneInfo
from functools import wraps
import psycopg2, psycopg2.extras, psycopg2.errors
from flask import Flask, g, request, session, redirect, url_for, render_template, flash, jsonify, send_file, Response
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import load_workbook
from dotenv import load_dotenv
import pdfs
load_dotenv()
app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dev-change-me")
app.permanent_session_lifetime = timedelta(days=30)          # "Remember me" keeps the login for 30 days
app.config.update(SESSION_COOKIE_SAMESITE="Lax", SESSION_COOKIE_SECURE=bool(os.environ.get("RENDER")))
CREDIT = "Built and powered by Emtrixz Technology"
TZ = ZoneInfo(os.environ.get("SHOP_TZ", "Africa/Kampala"))  # receipts and reports show local shop time, not UTC
def local(dt):
    """Convert a database timestamp to shop-local time."""
    return dt.astimezone(TZ) if getattr(dt, "tzinfo", None) else dt
COLS = ["name", "brand", "bar_number", "batch_no", "spec", "unit", "cost_price", "selling_price", "stock_balance", "reorder_level"]
PAY_METHODS = ("Cash", "Mobile Money", "Card", "Bank Transfer")
REFUND_METHODS = PAY_METHODS + ("Account",)                  # "Account" = reduce what the customer owes
ADJ_REASONS = ["Damaged goods", "Lost or stolen", "Used in the shop", "Returned to supplier", "Stock count (recount)", "Correction of a mistake", "Found / extra stock", "Other"]
ZERO_DEC = {"UGX", "RWF", "TZS", "BIF", "XAF", "XOF", "JPY", "KRW", "VND"}   # currencies with no cents

# customer balance = unpaid part of credit sales - payments received - refunds credited to the account
BAL = """(coalesce((select sum(greatest(s.total-coalesce(s.amount_paid,s.total),0)) from sales s where s.customer_id=c.id),0)
        - coalesce((select sum(p.amount) from customer_payments p where p.customer_id=c.id),0)
        - coalesce((select sum(r.refund_total) from returns r where r.customer_id=c.id and r.refund_method='Account'),0))"""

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
    try:
        cur.execute("select pg_advisory_xact_lock(7272001)")  # released automatically at commit/rollback
        cur.execute(ddl); conn.commit()
    except Exception:
        conn.rollback(); raise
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
def sid(): return session["shop_id"]
def num(v, d=0):
    try: return float(str(v).replace(",", "").strip())
    except: return d

# ---------- access control: owner vs cashier ----------
def current_user():
    if "user" not in g:
        g.user = q("select id,shop_id,owner_name,role,active from users where id=%s", (session.get("user_id"),), True) if session.get("user_id") else None
    return g.user
def home_endpoint(): return "dashboard" if session.get("role", "owner") == "owner" else "pos"
def login_required(f):
    @wraps(f)
    def w(*a, **k):
        if "shop_id" not in session: return redirect(url_for("login"))
        u = current_user()                       # checked on every request so a switched-off account is locked out at once
        if not u or not u["active"] or u["shop_id"] != session["shop_id"]:
            session.clear(); flash("Please log in again."); return redirect(url_for("login"))
        session["role"] = u["role"] or "owner"
        return f(*a, **k)
    return w
def owner_required(f):
    @wraps(f)
    def inner(*a, **k):
        if session.get("role") != "owner":
            flash("That page is only for the shop owner."); return redirect(url_for("pos"))
        return f(*a, **k)
    return login_required(inner)

@app.template_filter("local")
def _local_filter(dt): return local(dt).strftime("%Y-%m-%d %H:%M") if dt else ""
@app.template_filter("money")
def _money_filter(v):
    v = float(v or 0)
    return f"{v:,.0f}" if abs(v - round(v)) < 0.005 else f"{v:,.2f}"
@app.context_processor
def ctx():
    return dict(CREDIT=CREDIT, cur=session.get("currency", "UGX"), shop_name=session.get("shop_name"), now_year=datetime.now(TZ).year,
                is_owner=session.get("role", "owner") == "owner")

# ---------- money: rounding, discount, tax ----------
def rnd(x, cur="UGX"):
    places = 0 if cur in ZERO_DEC else 2
    return float(Decimal(str(x)).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP))
def calc_totals(subtotal, dtype, dval, rate, inclusive, cur):
    """subtotal -> discount -> tax -> total. Prices already include tax when inclusive, otherwise tax is added on top."""
    subtotal = rnd(subtotal, cur)
    dval = max(num(dval), 0)
    disc = rnd(subtotal * min(dval, 100) / 100, cur) if dtype == "percent" else rnd(min(dval, subtotal), cur)
    net = rnd(subtotal - disc, cur); r = (rate or 0) / 100
    if r > 0 and inclusive: tax, total = rnd(net - net / (1 + r), cur), net
    elif r > 0:             tax = rnd(net * r, cur); total = rnd(net + tax, cur)
    else:                   tax, total = 0.0, net
    return dict(subtotal=subtotal, discount=disc, tax=tax, total=total)
def customer_balance(cid):
    r = q(f"select {BAL} b from customers c where c.id=%s", (cid,), True)
    return float(r["b"]) if r else 0.0

# ---------- auth ----------
RC_ALPHABET = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"        # no 0/O/1/I so a code is easy to read out and copy by hand
_DUMMY_HASH = generate_password_hash("not-a-real-code")  # lets unknown accounts take as long to check as real ones
def new_recovery_code():
    raw = "".join(secrets.choice(RC_ALPHABET) for _ in range(12))   # 60 bits of randomness
    return raw, f"HT-{raw[:4]}-{raw[4:8]}-{raw[8:]}"
def norm_code(s):
    s = re.sub(r"[^A-Z0-9]", "", (s or "").upper())
    return s[2:] if s.startswith("HT") and len(s) == 14 else s
def start_recovery_display(code, kind, login_id=""):
    session["new_rc"] = code; session["rc_next"] = kind; session["rc_for"] = login_id
    return redirect(url_for("recovery_code"))

@app.route("/signup", methods=["GET", "POST"])
def signup():
    if "shop_id" in session: return redirect(url_for(home_endpoint()))
    if request.method == "POST":
        f = request.form
        login_id = f.get("login_id", "").strip().lower()
        shop, owner, pw, pw2 = f.get("shop", "").strip(), f.get("owner", "").strip(), f.get("password", ""), f.get("confirm", "")
        def bad(msg): flash(msg); return render_template("auth.html", mode="signup", form=f)
        if not (login_id and shop and owner and pw): return bad("Please fill in all required fields.")
        if len(pw) < 6: return bad("Password must be at least 6 characters.")
        if pw != pw2: return bad("The two passwords do not match.")
        raw, shown = new_recovery_code()
        try:
            if q("select 1 from users where login_id=%s", (login_id,), True): return bad("That email or phone is already registered.")
            s = q("insert into shops(name,address,phone,currency) values(%s,%s,%s,%s) returning id",
                  (shop, f.get("address", "").strip(), f.get("phone", "").strip(), f.get("currency", "").strip().upper() or "UGX"), True)
            q("insert into users(shop_id,owner_name,login_id,password_hash,recovery_hash,role) values(%s,%s,%s,%s,%s,'owner')",
              (s["id"], owner, login_id, generate_password_hash(pw), generate_password_hash(raw)))   # only a hash of the code is stored
            db().commit()
        except psycopg2.errors.UniqueViolation:
            db().rollback(); return bad("That email or phone is already registered.")
        return start_recovery_display(shown, "signup", login_id)
    return render_template("auth.html", mode="signup", form={})
@app.route("/login", methods=["GET", "POST"])
def login():
    if "shop_id" in session: return redirect(url_for(home_endpoint()))
    if request.method == "POST":
        u = q("select u.*,s.name sn,s.currency from users u join shops s on s.id=u.shop_id where login_id=%s",
              (request.form.get("login_id", "").strip().lower(),), True)
        if u and check_password_hash(u["password_hash"], request.form.get("password", "")):
            if u["active"] is False:
                flash("This account has been switched off. Please ask the shop owner."); return render_template("auth.html", mode="login", form=request.form)
            role = u["role"] or "owner"
            session.clear(); session.permanent = bool(request.form.get("remember"))
            session.update(shop_id=u["shop_id"], user_id=u["id"], shop_name=u["sn"], currency=u["currency"], role=role,
                           rc=bool(u["recovery_hash"]) or role != "owner")
            return redirect(url_for(home_endpoint()))
        flash("Wrong login ID or password.")
    return render_template("auth.html", mode="login", form=request.form)
@app.route("/logout")
def logout(): session.clear(); return redirect(url_for("login"))

@app.route("/forgot", methods=["GET", "POST"])
def forgot():
    if request.method == "POST":
        f = request.form
        login_id, code = f.get("login_id", "").strip().lower(), norm_code(f.get("code"))
        pw, pw2 = f.get("password", ""), f.get("confirm", "")
        def bad(msg): flash(msg); return render_template("auth.html", mode="forgot", form=f)
        if not (login_id and code and pw): return bad("Please fill in every field.")
        if len(pw) < 6: return bad("Password must be at least 6 characters.")
        if pw != pw2: return bad("The two passwords do not match.")
        u = q("select id,recovery_hash,recovery_fails,recovery_locked_until from users where login_id=%s", (login_id,), True)
        if u and u["recovery_locked_until"] and u["recovery_locked_until"] > datetime.now(timezone.utc):
            mins = int((u["recovery_locked_until"] - datetime.now(timezone.utc)).total_seconds() // 60) + 1
            return bad(f"Too many wrong attempts. Please try again in {mins} minute{'s' if mins != 1 else ''}.")
        ok = bool(u and u["recovery_hash"] and len(code) == 12 and check_password_hash(u["recovery_hash"], code))
        if not u or not u["recovery_hash"]: check_password_hash(_DUMMY_HASH, code)
        if not ok:
            if u:                                        # 5 wrong tries locks recovery for 15 minutes
                fails = (u["recovery_fails"] or 0) + 1
                if fails >= 5: q("update users set recovery_fails=0, recovery_locked_until=now()+interval '15 minutes' where id=%s", (u["id"],))
                else: q("update users set recovery_fails=%s where id=%s", (fails, u["id"]))
                db().commit()
            return bad("That login ID and recovery code do not match.")
        raw, shown = new_recovery_code()                 # the code is single use: issue a fresh one
        q("update users set password_hash=%s, recovery_hash=%s, recovery_fails=0, recovery_locked_until=null where id=%s",
          (generate_password_hash(pw), generate_password_hash(raw), u["id"]))
        db().commit()
        return start_recovery_display(shown, "reset", login_id)
    return render_template("auth.html", mode="forgot", form={})

@app.route("/recovery-code", methods=["GET", "POST"])
def recovery_code():
    code = session.get("new_rc")
    if not code: return redirect(url_for(home_endpoint()) if "shop_id" in session else url_for("login"))
    kind = session.get("rc_next", "signup")
    if request.method == "POST":                          # "I have saved it": the code is wiped from the session and cannot be shown again
        for k in ("new_rc", "rc_next", "rc_for"): session.pop(k, None)
        flash({"signup": "Account created. Log in to continue.", "reset": "Password updated. Log in with your new password.",
               "security": "Your new recovery code is now active."}.get(kind, "Done."))
        return redirect(url_for(home_endpoint()) if "shop_id" in session else url_for("login"))
    return render_template("recovery.html", code=code, kind=kind, login_id=session.get("rc_for", ""))

@app.route("/security", methods=["GET", "POST"])
@login_required
def security():
    u = q("select password_hash,recovery_hash from users where id=%s", (session["user_id"],), True)
    owner = session.get("role") == "owner"
    if request.method == "POST":
        f = request.form
        if not check_password_hash(u["password_hash"], f.get("password", "")):
            flash("Your current password is not correct.")
        elif f.get("action") == "password":
            new, new2 = f.get("new_password", ""), f.get("confirm", "")
            if len(new) < 6: flash("The new password must be at least 6 characters.")
            elif new != new2: flash("The two new passwords do not match.")
            else:
                q("update users set password_hash=%s where id=%s", (generate_password_hash(new), session["user_id"])); db().commit()
                flash("Your password has been changed.")
        elif owner:
            raw, shown = new_recovery_code()
            q("update users set recovery_hash=%s, recovery_fails=0, recovery_locked_until=null where id=%s", (generate_password_hash(raw), session["user_id"]))
            db().commit(); session["rc"] = True
            return start_recovery_display(shown, "security", "")
    return render_template("security.html", has_code=bool(u["recovery_hash"]))

@app.route("/")
def home():
    if "shop_id" in session: return redirect(url_for(home_endpoint()))
    return render_template("landing.html", contact=os.environ.get("CONTACT_EMAIL", "").strip())

# ---------- dashboard ----------
@app.route("/dashboard")
@owner_required
def dashboard():
    tz = TZ.key
    k = q("""select count(*) n, coalesce(sum(stock_balance*cost_price),0) val,
             count(*) filter (where stock_balance<=reorder_level and stock_balance>0) low,
             count(*) filter (where stock_balance<=0) out from products where shop_id=%s and not archived""", (sid(),), True)
    t = q("""select coalesce(sum(total),0) t, count(*) c from sales where shop_id=%s
             and (created_at at time zone %s)::date=(now() at time zone %s)::date""", (sid(), tz, tz), True)
    rt = q("""select coalesce(sum(refund_total),0) v from returns where shop_id=%s
              and (created_at at time zone %s)::date=(now() at time zone %s)::date""", (sid(), tz, tz), True)
    today = dict(t=float(t["t"]) - float(rt["v"]), c=t["c"])
    alerts = q("select * from products where shop_id=%s and not archived and stock_balance<=reorder_level order by stock_balance limit 8", (sid(),))
    m = q("""select coalesce(sum(total) filter (where date_trunc('month',created_at at time zone %s)=date_trunc('month',now() at time zone %s)),0) cur,
             coalesce(sum(total) filter (where date_trunc('month',created_at at time zone %s)=date_trunc('month',now() at time zone %s)-interval '1 month'),0) prev
             from sales where shop_id=%s""", (tz, tz, tz, tz, sid()), True)
    rm = q("""select coalesce(sum(refund_total) filter (where date_trunc('month',created_at at time zone %s)=date_trunc('month',now() at time zone %s)),0) cur,
              coalesce(sum(refund_total) filter (where date_trunc('month',created_at at time zone %s)=date_trunc('month',now() at time zone %s)-interval '1 month'),0) prev
              from returns where shop_id=%s""", (tz, tz, tz, tz, sid()), True)
    mo = dict(cur=float(m["cur"]) - float(rm["cur"]), prev=float(m["prev"]) - float(rm["prev"]))      # sales net of refunds
    owed = q(f"select coalesce(sum(b),0) v, count(*) filter (where b>0) n from (select {BAL} b from customers c where c.shop_id=%s) x where b>0", (sid(),), True)
    return render_template("dashboard.html", k=k, today=today, alerts=alerts, mo=mo, owed=owed)

def _months(n):
    """Last n (year, month) pairs, oldest first, ending with the current month."""
    t = date.today(); y, m = t.year, t.month; out = []
    for _ in range(n):
        out.append((y, m)); m -= 1
        if m == 0: y, m = y - 1, 12
    return out[::-1]
def _brand(col="brand"): return f"coalesce(nullif(trim({col}),''),'Unbranded')"
@app.route("/api/dashboard")
@owner_required
def api_dashboard():
    n = request.args.get("months", 6, type=int); n = n if n in (6, 12) else 6
    ms = _months(n); keys = [f"{y}-{m:02d}" for y, m in ms]
    labels = [date(y, m, 1).strftime("%b %y" if n == 12 else "%b") for y, m in ms]
    rows = q("""select to_char(s.created_at,'YYYY-MM') k, i.name n, sum(i.qty*i.price) rev, sum(i.qty*coalesce(p.cost_price,0)) cogs
                from sale_items i join sales s on s.id=i.sale_id left join products p on p.id=i.product_id
                where s.shop_id=%s and s.created_at>=%s group by 1,2""", (sid(), date(ms[0][0], ms[0][1], 1)))
    rev = {k: 0.0 for k in keys}; cogs = dict(rev); by = {}
    for r in rows:
        if r["k"] not in rev: continue
        v = float(r["rev"]); rev[r["k"]] += v; cogs[r["k"]] += float(r["cogs"])
        by.setdefault(r["n"], {k: 0.0 for k in keys})[r["k"]] += v
    top = sorted(by, key=lambda x: -sum(by[x].values()))[:5]
    stack = [dict(label=x, data=[round(by[x][k]) for k in keys]) for x in top]
    other = [round(sum(by[x][k] for x in by if x not in top)) for k in keys]
    if any(other): stack.append(dict(label="Other", data=other))
    bv = q(f"""select {_brand()} b, sum(stock_balance*cost_price) v from products where shop_id=%s and not archived
               group by 1 having sum(stock_balance*cost_price)>0 order by 2 desc""", (sid(),))
    bl = [x["b"] for x in bv[:7]]; bd = [round(float(x["v"])) for x in bv[:7]]
    if len(bv) > 7: bl.append("Other"); bd.append(round(sum(float(x["v"]) for x in bv[7:])))
    st = q(f"""select {_brand()} b,
               count(*) filter (where stock_balance>0 and stock_balance>reorder_level) healthy,
               count(*) filter (where stock_balance>0 and stock_balance<=reorder_level) low,
               count(*) filter (where stock_balance<=0) outs
               from products where shop_id=%s and not archived group by 1 order by count(*) desc, 1 limit 8""", (sid(),))
    t = q("""select count(*) n, count(*) filter (where stock_balance>0 and stock_balance>reorder_level) h,
             count(*) filter (where stock_balance>0 and stock_balance<=reorder_level) l,
             count(*) filter (where stock_balance<=0) o from products where shop_id=%s and not archived""", (sid(),), True)
    pc = lambda x: round(x * 100 / t["n"], 1) if t["n"] else 0
    tr, tc = sum(rev.values()), sum(cogs.values())
    return jsonify(months=labels, revenue=[round(rev[k]) for k in keys], cogs=[round(cogs[k]) for k in keys],
                   brands=dict(labels=bl, data=bd), stack=stack,
                   status=dict(labels=[x["b"] for x in st], healthy=[x["healthy"] for x in st], low=[x["low"] for x in st], out=[x["outs"] for x in st]),
                   gauges=dict(healthy=pc(t["h"]), low=pc(t["l"]), out=pc(t["o"]), margin=round((tr - tc) * 100 / tr, 1) if tr else 0))

# ---------- inventory ----------
def move(pid, change, bal, reason, batch=""):
    q("insert into stock_movements(shop_id,product_id,change,balance_after,reason,batch_no) values(%s,%s,%s,%s,%s,%s)", (sid(), pid, change, bal, reason, batch))
def ingest(rows, src="upload"):
    add = rest = 0; errs = []
    for i, r in enumerate(rows, 2):
        r = {str(k).strip().lower(): ("" if v is None else str(v).strip()) for k, v in r.items() if k}
        if not r.get("name"): errs.append(f"Row {i}: missing name"); continue
        qty = num(r.get("stock_balance"))
        if qty < 0: errs.append(f"Row {i}: negative stock"); continue
        batch = r.get("batch_no", "").strip()
        ex = q("select id,stock_balance from products where shop_id=%s and not archived and lower(name)=lower(%s) and bar_number=%s",
               (sid(), r["name"], r.get("bar_number", "")), True)
        if ex:
            nb = float(ex["stock_balance"]) + qty
            batch = batch or f"B{date.today():%y%m%d}-{ex['id']}"  # auto batch id when none is supplied
            q("update products set stock_balance=%s,cost_price=%s,selling_price=%s,batch_no=%s where id=%s", (nb, num(r.get("cost_price")), num(r.get("selling_price")), batch, ex["id"]))
            move(ex["id"], qty, nb, f"Restock ({src})", batch); rest += 1
        else:
            p = q("""insert into products(shop_id,name,brand,bar_number,batch_no,spec,unit,cost_price,selling_price,stock_balance,reorder_level)
                     values(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) returning id""",
                  (sid(), r["name"], r.get("brand", ""), r.get("bar_number", ""), batch, r.get("spec", ""), r.get("unit") or "pcs",
                   num(r.get("cost_price")), num(r.get("selling_price")), qty, num(r.get("reorder_level"), 5)), True)
            if not batch:
                batch = f"B{date.today():%y%m%d}-{p['id']}"; q("update products set batch_no=%s where id=%s", (batch, p["id"]))
            move(p["id"], qty, qty, "Opening stock", batch); add += 1
    db().commit(); return add, rest, errs
@app.route("/inventory", methods=["GET", "POST"])
@owner_required
def inventory():
    if request.method == "POST":
        a, r, e = ingest([request.form.to_dict()], "manual"); flash("Item saved." if not e else e[0])
        return redirect(url_for("inventory"))
    arch = request.args.get("show") == "archived"
    items = q("select * from products where shop_id=%s and archived=%s order by name", (sid(), arch))
    n_arch = q("select count(*) n from products where shop_id=%s and archived", (sid(),), True)["n"]
    return render_template("inventory.html", items=items, arch=arch, n_arch=n_arch)
@app.route("/inventory/upload", methods=["POST"])
@owner_required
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
@owner_required
def template_csv():
    s = ",".join(COLS) + "\nPPR Pipe,Crown,BAR-001,BATCH-2412A,20mm x 6m,pcs,12000,18000,50,10\nPaint Emulsion,Sadolin,BT-204,BATCH-2412B,20L,liters,85000,120000,12,3\n"
    return Response(s, mimetype="text/csv", headers={"Content-Disposition": "attachment; filename=hardtrack_template.csv"})

# --- fixing mistakes: edit details, adjust stock (damage / theft / recount), archive ---
def get_product(pid): return q("select * from products where id=%s and shop_id=%s", (pid, sid()), True)
@app.route("/inventory/<int:pid>")
@owner_required
def item(pid):
    p = get_product(pid)
    if not p: return "Not found", 404
    mv = q("select * from stock_movements where product_id=%s and shop_id=%s order by created_at desc, id desc limit 15", (pid, sid()))
    return render_template("inventory_item.html", p=p, mv=mv, reasons=ADJ_REASONS)
@app.route("/inventory/<int:pid>/edit", methods=["POST"])
@owner_required
def item_edit(pid):
    p = get_product(pid)
    if not p: return "Not found", 404
    f = request.form; name = f.get("name", "").strip()
    if not name: flash("The item needs a name."); return redirect(url_for("item", pid=pid))
    cost, price = num(f.get("cost_price")), num(f.get("selling_price"))
    if cost < 0 or price < 0: flash("Prices cannot be negative."); return redirect(url_for("item", pid=pid))
    q("""update products set name=%s,brand=%s,bar_number=%s,spec=%s,unit=%s,cost_price=%s,selling_price=%s,reorder_level=%s where id=%s""",
      (name, f.get("brand", "").strip(), f.get("bar_number", "").strip(), f.get("spec", "").strip(), f.get("unit", "").strip() or "pcs", cost, price,
       max(num(f.get("reorder_level"), 5), 0), pid))
    db().commit(); flash("Item details updated.")
    return redirect(url_for("item", pid=pid))
@app.route("/inventory/<int:pid>/adjust", methods=["POST"])
@owner_required
def item_adjust(pid):
    p = get_product(pid)
    if not p: return "Not found", 404
    f = request.form; mode = f.get("mode"); amount = num(f.get("qty"), -1)
    reason = f.get("reason") if f.get("reason") in ADJ_REASONS else "Other"
    bal = float(p["stock_balance"])
    def back(msg): flash(msg); return redirect(url_for("item", pid=pid))
    if amount < 0 or mode not in ("set", "remove", "add"): return back("Enter a quantity of zero or more.")
    if mode == "set": change = amount - bal                           # recount: type what you counted on the shelf
    elif mode == "remove":
        if amount <= 0: return back("Enter how much to remove.")
        if amount > bal + 1e-9: return back(f"You only have {bal:g} {p['unit']} in stock, so you cannot remove {amount:g}.")
        change = -amount
    else:
        if amount <= 0: return back("Enter how much to add.")
        change = amount
    if abs(change) < 1e-9: return back("That is the same as the current stock, so nothing was changed.")
    new_bal = bal + change; note = f.get("note", "").strip()[:120]
    batch = f.get("batch_no", "").strip() if change > 0 else ""
    q("update products set stock_balance=%s" + (",batch_no=%s" if batch else "") + " where id=%s", ((new_bal, batch, pid) if batch else (new_bal, pid)))
    move(pid, change, new_bal, f"Adjustment: {reason}" + (f" - {note}" if note else ""), batch)
    db().commit()
    return back(f"Stock updated: {bal:g} to {new_bal:g} {p['unit']} ({'+' if change > 0 else ''}{change:g}).")
@app.route("/inventory/<int:pid>/archive", methods=["POST"])
@owner_required
def item_archive(pid):
    p = get_product(pid)
    if not p: return "Not found", 404
    q("update products set archived=true where id=%s", (pid,)); db().commit()
    flash(f"{p['name']} was removed from your active items. Its sales and stock history are kept, and you can restore it any time.")
    return redirect(url_for("inventory"))
@app.route("/inventory/<int:pid>/restore", methods=["POST"])
@owner_required
def item_restore(pid):
    p = get_product(pid)
    if not p: return "Not found", 404
    q("update products set archived=false where id=%s", (pid,)); db().commit(); flash(f"{p['name']} is active again.")
    return redirect(url_for("item", pid=pid))

# ---------- PDFs ----------
def shop_row(): return q("select * from shops where id=%s", (sid(),), True)
def me():
    u = current_user()
    return (u or {}).get("owner_name") or ""
def receipt_pdf(sale, items, width_mm=80):
    return pdfs.receipt(shop_row(), sale, items, width_mm)
def fl(v, d=0.0): return float(v) if v is not None else d
def sale_pdf_data(s):
    """Database sale row -> plain numbers for the receipt (older sales have no discount/tax columns)."""
    total = fl(s["total"]); paid = fl(s.get("amount_paid"), None) if s.get("amount_paid") is not None else None
    d = dict(s); d.update(total=total, subtotal=fl(s.get("subtotal"), total), discount=fl(s.get("discount")), tax=fl(s.get("tax")), tax_rate=fl(s.get("tax_rate")),
                          tax_inclusive=s.get("tax_inclusive") is not False, created_at=local(s["created_at"]), amount_paid=paid,
                          balance_due=max(total - (paid if paid is not None else total), 0))
    if s.get("customer_id"): d["account_balance"] = customer_balance(s["customer_id"])
    return d
@app.route("/inventory/export.pdf")
@owner_required
def export_all():
    items = q("select * from products where shop_id=%s and not archived order by lower(name)", (sid(),))
    last_in = {r["product_id"]: local(r["d"]) for r in q(
        "select product_id, max(created_at) d from stock_movements where shop_id=%s and (reason like 'Opening%%' or reason like 'Restock%%') group by 1", (sid(),))}
    buf = pdfs.stock_report(shop_row(), items, last_in, local(datetime.now(TZ)), me())
    return send_file(buf, mimetype="application/pdf", download_name=f"HardTrack_Stock_Report_{date.today():%Y-%m-%d}.pdf")
@app.route("/inventory/<int:pid>/pdf")
@owner_required
def export_one(pid):
    p = get_product(pid)
    if not p: return "Not found", 404
    LIMIT = 400
    mv = q("""select * from (select * from stock_movements where product_id=%s and shop_id=%s order by created_at desc, id desc limit %s) x
              order by created_at, id""", (pid, sid(), LIMIT))
    n_all = q("select count(*) n from stock_movements where product_id=%s and shop_id=%s", (pid, sid()), True)["n"]
    for m in mv: m["created_at"] = local(m["created_at"])
    tot = q("""select coalesce(sum(change) filter (where reason like 'Opening%%' or reason like 'Restock%%'),0) rec,
               coalesce(-sum(change) filter (where reason like 'Sale%%'),0) sold,
               coalesce(sum(change) filter (where reason like 'Return%%'),0) returned,
               coalesce(sum(change) filter (where reason like 'Adjust%%'),0) adjusted,
               count(*) filter (where reason like 'Sale%%') sales_n,
               max(created_at) filter (where reason like 'Opening%%' or reason like 'Restock%%') last_in,
               max(created_at) filter (where reason like 'Sale%%') last_sale,
               coalesce(-sum(change) filter (where reason like 'Sale%%' and created_at>now()-interval '30 days'),0) sold30
               from stock_movements where product_id=%s and shop_id=%s""", (pid, sid()), True)
    bt = q("""select batch_no, min(created_at) first, (array_agg(reason order by created_at))[1] reason, sum(change) qty
              from stock_movements where product_id=%s and shop_id=%s and change>0 and (reason like 'Opening%%' or reason like 'Restock%%')
              group by batch_no order by min(created_at)""", (pid, sid()))
    for b in bt: b["first"] = local(b["first"])
    totals = dict(received=float(tot["rec"]), sold=float(tot["sold"]) - float(tot["returned"]), returned=float(tot["returned"]), adjusted=float(tot["adjusted"]),
                  sales_n=tot["sales_n"], moves=n_all, last_in=local(tot["last_in"]) if tot["last_in"] else None,
                  last_sale=local(tot["last_sale"]) if tot["last_sale"] else None, avg_daily=float(tot["sold30"]) / 30)
    buf = pdfs.stock_card(shop_row(), p, mv, bt, totals, local(datetime.now(TZ)), me(), max(n_all - len(mv), 0))
    safe = re.sub(r"[^A-Za-z0-9._-]+", "_", p["name"]).strip("_")[:40] or f"item_{pid}"
    return send_file(buf, mimetype="application/pdf", download_name=f"HardTrack_Stock_Card_{safe}.pdf")

# ---------- POS ----------
@app.route("/pos")
@login_required
def pos():
    shop = shop_row()
    items = [dict(id=p["id"], name=p["name"], brand=p["brand"], spec=p["spec"], bar_number=p["bar_number"], unit=p["unit"],
                  selling_price=float(p["selling_price"]), stock_balance=float(p["stock_balance"]))      # cost price is never sent to the browser
             for p in q("select * from products where shop_id=%s and not archived and stock_balance>0 order by name", (sid(),))]
    custs = [dict(id=c["id"], name=c["name"], phone=c["phone"], balance=float(c["b"])) for c in
             q(f"select c.id,c.name,c.phone,{BAL} b from customers c where c.shop_id=%s order by lower(c.name)", (sid(),))]
    return render_template("pos.html", items=items, customers=custs,
                           tax=dict(rate=fl(shop["tax_rate"]), name=shop["tax_name"] or "VAT", inclusive=shop["tax_inclusive"] is not False, zero=session.get("currency", "UGX") in ZERO_DEC))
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
        shop = shop_row(); cur = shop["currency"] or "UGX"
        rate, inclusive = fl(shop["tax_rate"]), shop["tax_inclusive"] is not False
        sub = 0; rec = []
        for l in lines:
            p = q("select * from products where id=%s and shop_id=%s and not archived for update", (int(l["id"]), sid()), True); n = num(l["qty"])
            if not p or n <= 0: raise ValueError("Invalid item")
            if n > p["stock_balance"]: raise ValueError(f"Only {p['stock_balance']:g} {p['unit']} of {p['name']} in stock")
            rec.append((p, n)); sub += n * float(p["selling_price"])
        T = calc_totals(sub, d.get("discount_type"), d.get("discount"), rate, inclusive, cur); total = T["total"]
        if total <= 0 and sub > 0: raise ValueError("The discount cannot be the whole amount. Lower the discount.")
        method = d.get("method") if d.get("method") in PAY_METHODS + ("Credit",) else "Cash"
        raw = str(d.get("paid", "")).strip()
        name = str(d.get("customer", "")).strip()[:120]; cust = None
        if d.get("customer_id"): cust = q("select * from customers where id=%s and shop_id=%s", (int(d["customer_id"]), sid()), True)
        elif name: cust = q("select * from customers where shop_id=%s and lower(name)=lower(%s) order by id limit 1", (sid(), name), True)
        if method == "Cash":
            paid = num(raw) if raw else total                    # only cash needs an amount received / change
            if paid + 0.005 < total: raise ValueError("Amount received is less than the total.")
        elif method == "Credit":
            paid = max(num(raw), 0)                              # optional deposit paid now; the rest goes on the customer's account
            if paid >= total: raise ValueError("The deposit covers the whole total. Choose Cash or another payment method instead.")
            if not cust:
                if not name: raise ValueError("Choose or type the customer for a credit sale.")
                cust = q("insert into customers(shop_id,name,phone) values(%s,%s,%s) returning *", (sid(), name, str(d.get("phone", "")).strip()[:40]), True)
        else: paid = total
        served = me()
        s = q("""insert into sales(shop_id,customer,customer_id,total,subtotal,discount,tax,tax_rate,tax_inclusive,payment_method,amount_paid,served_by)
                 values(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) returning id,created_at""",
              (sid(), cust["name"] if cust else name, cust["id"] if cust else None, total, T["subtotal"], T["discount"], T["tax"], rate, inclusive, method, paid, served), True)
        no = f"HT-{s['id']:06d}"; q("update sales set receipt_no=%s where id=%s", (no, s["id"]))
        for p, n in rec:
            nb = float(p["stock_balance"]) - n
            q("update products set stock_balance=%s where id=%s", (nb, p["id"]))
            q("insert into sale_items(sale_id,product_id,name,qty,price) values(%s,%s,%s,%s,%s)", (s["id"], p["id"], f"{p['name']} {p['spec']}".strip(), n, p["selling_price"]))
            move(p["id"], -n, nb, f"Sale {no}")
        row = q("select * from sales where id=%s", (s["id"],), True)
        its = q("select * from sale_items where sale_id=%s order by id", (s["id"],))
        for i in its: i["qty"] = float(i["qty"]); i["price"] = float(i["price"])
        sale = sale_pdf_data(row)
        buf = pdfs.receipt(dict(shop), sale, its, 80); url = upload_pdf(buf, f"{sid()}/{no}.pdf")
        if url: q("update sales set pdf_url=%s where id=%s", (url, s["id"]))
        db().commit()
        return jsonify(url=url_for("receipt_pdf_route", sid_=s["id"]), receipt=no, change=round(max(paid - total, 0), 2), total=total)
    except ValueError as e:
        db().rollback(); return jsonify(error=str(e)), 400
    except Exception as e:
        db().rollback(); app.logger.exception(e); return jsonify(error="Checkout failed. Try again."), 500
@app.route("/receipts")
@login_required
def receipts():
    rows = q("""select s.*, (select count(*) from returns r where r.sale_id=s.id) nret,
                coalesce((select sum(r.refund_total) from returns r where r.sale_id=s.id),0) refunded
                from sales s where s.shop_id=%s order by s.created_at desc limit 200""", (sid(),))
    return render_template("receipts.html", rows=rows)
@app.route("/receipts/<int:sid_>/pdf")
@login_required
def receipt_pdf_route(sid_):
    s = q("select * from sales where id=%s and shop_id=%s", (sid_, sid()), True)
    if not s: return "Not found", 404
    w = request.args.get("w", 80, type=int); w = w if w in (58, 80) else 80     # paper roll width in mm
    its = q("select * from sale_items where sale_id=%s order by id", (sid_,))
    for i in its: i["qty"] = float(i["qty"]); i["price"] = float(i["price"])
    return send_file(receipt_pdf(sale_pdf_data(s), its, w), mimetype="application/pdf", download_name=f"{s['receipt_no']}_{w}mm.pdf")

# ---------- returns & refunds ----------
@app.route("/receipts/<int:sale_id>/return", methods=["GET", "POST"])
@owner_required
def return_sale(sale_id):
    s = q("select * from sales where id=%s and shop_id=%s", (sale_id, sid()), True)
    if not s: return "Not found", 404
    cur = session.get("currency", "UGX")
    items = q("""select i.*, coalesce((select sum(ri.qty) from return_items ri where ri.sale_item_id=i.id),0) returned
                 from sale_items i where i.sale_id=%s order by i.id""", (sale_id,))
    total, sub = fl(s["total"]), fl(s.get("subtotal"), fl(s["total"]))
    ratio = total / sub if sub else 1.0                     # share of each price actually paid after discount (and tax when added on top)
    for i in items:
        i["avail"] = float(i["qty"]) - float(i["returned"]); i["unit_refund"] = rnd(float(i["price"]) * ratio, cur)
    paid_amt = min(fl(s.get("amount_paid"), total), total)
    cash_out = fl(q("select coalesce(sum(refund_total),0) v from returns where sale_id=%s and refund_method<>'Account'", (sale_id,), True)["v"])
    if request.method == "POST":
        f = request.form; chosen = []
        def bad(msg): flash(msg); return redirect(url_for("return_sale", sale_id=sale_id))
        for i in items:
            n = num(f.get(f"qty_{i['id']}"))
            if n <= 0: continue
            if n > i["avail"] + 1e-9: return bad(f"You can only return {i['avail']:g} of {i['name']}.")
            chosen.append((i, n, rnd(float(i["price"]) * n * ratio, cur), bool(f.get(f"restock_{i['id']}"))))
        if not chosen: return bad("Enter the quantity to return for at least one item.")
        method = f.get("method") if f.get("method") in REFUND_METHODS else "Cash"
        refund = rnd(sum(c[2] for c in chosen), cur)
        if method == "Account":
            if not s["customer_id"]: return bad("Only a sale made to a registered customer can be credited to an account.")
        elif cash_out + refund > paid_amt + 0.005:
            return bad("That is more than the customer actually paid. For the part still owed, choose 'Reduce what the customer owes'.")
        tax_ref = rnd(refund * fl(s.get("tax")) / total, cur) if total else 0.0
        r = q("""insert into returns(shop_id,sale_id,customer_id,refund_total,tax_refunded,refund_method,reason,processed_by)
                 values(%s,%s,%s,%s,%s,%s,%s,%s) returning id""", (sid(), sale_id, s["customer_id"], refund, tax_ref, method, f.get("reason", "").strip()[:200], me()), True)
        no = f"RT-{r['id']:06d}"; q("update returns set return_no=%s where id=%s", (no, r["id"]))
        for i, n, line, restock in chosen:
            q("insert into return_items(return_id,sale_item_id,product_id,name,qty,line_refund,restock) values(%s,%s,%s,%s,%s,%s,%s)",
              (r["id"], i["id"], i["product_id"], i["name"], n, line, restock))
            if restock and i["product_id"]:
                p = q("select stock_balance from products where id=%s and shop_id=%s for update", (i["product_id"], sid()), True)
                if p:
                    nb = float(p["stock_balance"]) + n
                    q("update products set stock_balance=%s where id=%s", (nb, i["product_id"])); move(i["product_id"], n, nb, f"Return {no}")
        db().commit(); flash(f"Return {no} saved. Refund: {cur} {refund:,.0f}.")
        return redirect(url_for("return_pdf", rid=r["id"], w=80))
    prev = q("select * from returns where sale_id=%s order by created_at", (sale_id,))
    return render_template("return_form.html", s=s, items=items, prev=prev, paid=paid_amt, cash_out=cash_out)
@app.route("/returns/<int:rid>/pdf")
@login_required
def return_pdf(rid):
    r = q("select * from returns where id=%s and shop_id=%s", (rid, sid()), True)
    if not r: return "Not found", 404
    w = request.args.get("w", 80, type=int); w = w if w in (58, 80) else 80
    sale = q("select receipt_no,customer from sales where id=%s", (r["sale_id"],), True)
    its = q("select * from return_items where return_id=%s order by id", (rid,))
    r = dict(r); r.update(created_at=local(r["created_at"]), refund_total=float(r["refund_total"]), tax_refunded=float(r["tax_refunded"] or 0),
                          sale_receipt=sale["receipt_no"], customer=sale["customer"])
    if r["customer_id"] and r["refund_method"] == "Account": r["account_balance"] = customer_balance(r["customer_id"])
    for i in its: i["qty"] = float(i["qty"]); i["line_refund"] = float(i["line_refund"])
    return send_file(pdfs.return_receipt(shop_row(), r, its, w), mimetype="application/pdf", download_name=f"{r['return_no']}_{w}mm.pdf")

# ---------- customers & credit ----------
def ledger_for(cid):
    rows = []
    for s in q("select id,receipt_no,created_at,total,coalesce(amount_paid,total) paid from sales where customer_id=%s and shop_id=%s", (cid, sid())):
        due = max(float(s["total"]) - float(s["paid"]), 0)
        if due > 0: rows.append(dict(date=local(s["created_at"]), kind="Credit sale", ref=s["receipt_no"], debit=due, credit=0.0, sale_id=s["id"]))
    for p in q("select id,pay_no,created_at,amount,method from customer_payments where customer_id=%s and shop_id=%s", (cid, sid())):
        rows.append(dict(date=local(p["created_at"]), kind="Payment", ref=p["pay_no"], debit=0.0, credit=float(p["amount"]), pay_id=p["id"], note=p["method"]))
    for r in q("select id,return_no,created_at,refund_total from returns where customer_id=%s and shop_id=%s and refund_method='Account'", (cid, sid())):
        rows.append(dict(date=local(r["created_at"]), kind="Return credit", ref=r["return_no"], debit=0.0, credit=float(r["refund_total"]), ret_id=r["id"]))
    rows.sort(key=lambda x: x["date"]); bal = 0.0
    for x in rows: bal += x["debit"] - x["credit"]; x["balance"] = bal
    return rows
@app.route("/customers", methods=["GET", "POST"])
@login_required
def customers():
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        if not name: flash("Enter the customer's name.")
        else:
            c = q("insert into customers(shop_id,name,phone,address) values(%s,%s,%s,%s) returning id",
                  (sid(), name[:120], request.form.get("phone", "").strip()[:40], request.form.get("address", "").strip()[:160]), True)
            db().commit(); flash(f"{name} was added."); return redirect(url_for("customer", cid=c["id"]))
    term = request.args.get("q", "").strip()
    rows = q(f"""select c.*, {BAL} balance from customers c where c.shop_id=%s and (%s='' or c.name ilike %s or c.phone ilike %s)
                 order by (case when {BAL}>0 then 0 else 1 end), lower(c.name) limit 500""", (sid(), term, f"%{term}%", f"%{term}%"))
    owed = sum(float(r["balance"]) for r in rows if float(r["balance"]) > 0)
    return render_template("customers.html", rows=rows, term=term, owed=owed)
@app.route("/customers/<int:cid>", methods=["GET", "POST"])
@login_required
def customer(cid):
    c = q("select * from customers where id=%s and shop_id=%s", (cid, sid()), True)
    if not c: return "Not found", 404
    if request.method == "POST":                              # edit details: owner only
        if session.get("role") != "owner": flash("Only the owner can change customer details."); return redirect(url_for("customer", cid=cid))
        q("update customers set name=%s,phone=%s,address=%s where id=%s", (request.form.get("name", c["name"]).strip()[:120] or c["name"],
          request.form.get("phone", "").strip()[:40], request.form.get("address", "").strip()[:160], cid)); db().commit(); flash("Customer updated.")
        return redirect(url_for("customer", cid=cid))
    led = ledger_for(cid)
    return render_template("customer.html", c=c, led=led, balance=customer_balance(cid), methods=PAY_METHODS)
@app.route("/customers/<int:cid>/payment", methods=["POST"])
@login_required
def customer_payment(cid):
    c = q("select * from customers where id=%s and shop_id=%s", (cid, sid()), True)
    if not c: return "Not found", 404
    amt = num(request.form.get("amount")); method = request.form.get("method") if request.form.get("method") in PAY_METHODS else "Cash"
    bal = customer_balance(cid)
    def back(msg): flash(msg); return redirect(url_for("customer", cid=cid))
    if amt <= 0: return back("Enter the amount the customer paid.")
    if bal <= 0: return back("This customer does not owe anything.")
    if amt > bal + 0.005: return back(f"That is more than the {bal:,.0f} the customer owes. Enter {bal:,.0f} or less.")
    p = q("""insert into customer_payments(shop_id,customer_id,amount,method,note,balance_after,received_by) values(%s,%s,%s,%s,%s,%s,%s) returning id""",
          (sid(), cid, amt, method, request.form.get("note", "").strip()[:120], bal - amt, me()), True)
    q("update customer_payments set pay_no=%s where id=%s", (f"PM-{p['id']:06d}", p["id"])); db().commit()
    flash(f"Payment of {amt:,.0f} recorded.")
    return redirect(url_for("payment_pdf", pid=p["id"], w=80))
@app.route("/payments/<int:pid>/pdf")
@login_required
def payment_pdf(pid):
    p = q("select p.*, c.name customer, c.phone from customer_payments p join customers c on c.id=p.customer_id where p.id=%s and p.shop_id=%s", (pid, sid()), True)
    if not p: return "Not found", 404
    w = request.args.get("w", 80, type=int); w = w if w in (58, 80) else 80
    p = dict(p); p.update(created_at=local(p["created_at"]), amount=float(p["amount"]), balance_after=float(p["balance_after"] or 0))
    p["balance_before"] = p["balance_after"] + p["amount"]
    return send_file(pdfs.payment_receipt(shop_row(), p, w), mimetype="application/pdf", download_name=f"{p['pay_no']}_{w}mm.pdf")
@app.route("/customers/<int:cid>/statement.pdf")
@login_required
def customer_statement(cid):
    c = q("select * from customers where id=%s and shop_id=%s", (cid, sid()), True)
    if not c: return "Not found", 404
    safe = re.sub(r"[^A-Za-z0-9._-]+", "_", c["name"]).strip("_")[:40] or f"customer_{cid}"
    buf = pdfs.customer_statement(shop_row(), c, ledger_for(cid), customer_balance(cid), local(datetime.now(TZ)), me())
    return send_file(buf, mimetype="application/pdf", download_name=f"HardTrack_Statement_{safe}.pdf")

# ---------- staff & settings (owner) ----------
@app.route("/staff", methods=["GET", "POST"])
@owner_required
def staff():
    if request.method == "POST":
        f = request.form; name, login_id, pw = f.get("name", "").strip(), f.get("login_id", "").strip().lower(), f.get("password", "")
        role = "owner" if f.get("role") == "owner" else "cashier"
        if not (name and login_id and pw): flash("Fill in the name, login ID and password.")
        elif len(pw) < 6: flash("The password must be at least 6 characters.")
        elif q("select 1 from users where login_id=%s", (login_id,), True): flash("That login ID is already used by someone else.")
        else:
            q("insert into users(shop_id,owner_name,login_id,password_hash,role,active) values(%s,%s,%s,%s,%s,true)", (sid(), name[:80], login_id, generate_password_hash(pw), role))
            db().commit(); flash(f"{name} can now log in as a {role}.")
        return redirect(url_for("staff"))
    rows = q("select id,owner_name,login_id,role,active from users where shop_id=%s order by (role='owner') desc, lower(owner_name)", (sid(),))
    return render_template("staff.html", rows=rows)
@app.route("/staff/<int:uid>/toggle", methods=["POST"])
@owner_required
def staff_toggle(uid):
    u = q("select * from users where id=%s and shop_id=%s", (uid, sid()), True)
    if not u: return "Not found", 404
    if uid == session["user_id"]: flash("You cannot switch off your own account."); return redirect(url_for("staff"))
    q("update users set active=%s where id=%s", (not u["active"], uid)); db().commit()
    flash(f"{u['owner_name']} is now {'switched off and cannot log in' if u['active'] else 'active again'}.")
    return redirect(url_for("staff"))
@app.route("/staff/<int:uid>/password", methods=["POST"])
@owner_required
def staff_password(uid):
    u = q("select * from users where id=%s and shop_id=%s", (uid, sid()), True)
    if not u: return "Not found", 404
    pw = request.form.get("password", "")
    if len(pw) < 6: flash("The new password must be at least 6 characters.")
    else:
        q("update users set password_hash=%s where id=%s", (generate_password_hash(pw), uid)); db().commit(); flash(f"{u['owner_name']}'s password was changed.")
    return redirect(url_for("staff"))
@app.route("/settings", methods=["GET", "POST"])
@owner_required
def settings():
    if request.method == "POST":
        f = request.form; name = f.get("name", "").strip()
        if not name: flash("The shop needs a name."); return redirect(url_for("settings"))
        rate = min(max(num(f.get("tax_rate")), 0), 100); cur = f.get("currency", "").strip().upper()[:5] or "UGX"
        q("""update shops set name=%s,address=%s,phone=%s,currency=%s,tin=%s,tax_name=%s,tax_rate=%s,tax_inclusive=%s where id=%s""",
          (name[:120], f.get("address", "").strip()[:160], f.get("phone", "").strip()[:40], cur, f.get("tin", "").strip()[:40],
           f.get("tax_name", "").strip()[:20] or "VAT", rate, f.get("tax_mode") != "exclusive", sid()))
        db().commit(); session["shop_name"], session["currency"] = name[:120], cur; flash("Settings saved.")
        return redirect(url_for("settings"))
    return render_template("settings.html", s=shop_row())

# ---------- analytics ----------
@app.route("/analytics")
@owner_required
def analytics():
    items = q("select id,name,brand,spec from products where shop_id=%s and not archived order by name", (sid(),))
    top = q("""select i.product_id from sale_items i join sales s on s.id=i.sale_id where s.shop_id=%s and i.product_id is not null
               and s.created_at>now()-interval '30 days' group by 1 order by sum(i.qty) desc limit 1""", (sid(),), True)
    return render_template("analytics.html", items=items, top=top["product_id"] if top else None)
@app.route("/api/analytics/<int:pid>")
@owner_required
def api_analytics(pid):
    p = q("select name,brand,spec,stock_balance,unit,reorder_level,cost_price,selling_price from products where id=%s and shop_id=%s", (pid, sid()), True)
    if not p: return jsonify(error="Not found"), 404
    today = date.today()
    days = [today - timedelta(days=n) for n in range(29, -1, -1)]
    dm = {r["d"]: (float(r["u"]), float(r["r"])) for r in q(
        """select s.created_at::date d, sum(i.qty) u, sum(i.qty*i.price) r from sale_items i join sales s on s.id=i.sale_id
           where i.product_id=%s and s.shop_id=%s and s.created_at>=%s group by 1""", (pid, sid(), days[0]))}
    du = [dm.get(d, (0.0, 0.0))[0] for d in days]; dr = [dm.get(d, (0.0, 0.0))[1] for d in days]
    avg7 = [round(sum(du[max(0, i - 6):i + 1]) / len(du[max(0, i - 6):i + 1]), 2) for i in range(len(du))]
    monday = today - timedelta(days=today.weekday())
    weeks = [monday - timedelta(weeks=n) for n in range(11, -1, -1)]
    wm = {r["w"]: float(r["u"]) for r in q(
        """select date_trunc('week',s.created_at)::date w, sum(i.qty) u from sale_items i join sales s on s.id=i.sale_id
           where i.product_id=%s and s.shop_id=%s and s.created_at>=%s group by 1""", (pid, sid(), weeks[0]))}
    hist = q("""select * from (select created_at::date d,(array_agg(balance_after order by created_at desc))[1] b
                from stock_movements where product_id=%s group by 1 order by 1 desc limit 60) x order by d""", (pid,))
    mix = q("""select case when reason like 'Sale%%' then 'Sales' when reason like 'Restock%%' then 'Restock'
               when reason like 'Opening%%' then 'Opening stock' when reason like 'Return%%' then 'Customer returns'
               when reason like 'Adjust%%' then 'Adjustments' else 'Other' end r, sum(abs(change)) u
               from stock_movements where product_id=%s group by 1 order by 2 desc""", (pid,))
    bal = float(p["stock_balance"]); sold = sum(du); price = float(p["selling_price"]); cost = float(p["cost_price"])
    avg = sold / 30
    return jsonify(name=p["name"], balance=bal, unit=p["unit"], reorder=float(p["reorder_level"]),
                   kpi=dict(sold30=sold, rev30=sum(dr), avg_day=round(avg, 2), cover=round(bal / avg, 1) if avg > 0 else None,
                            margin=round((price - cost) * 100 / price, 1) if price else 0),
                   daily=dict(labels=[d.strftime("%d %b") for d in days], units=du, revenue=dr, avg7=avg7),
                   weekly=dict(labels=[w.strftime("%d %b") for w in weeks], data=[wm.get(w, 0.0) for w in weeks]),
                   history=dict(labels=[x["d"].strftime("%d %b") for x in hist], data=[float(x["b"]) for x in hist]),
                   mix=dict(labels=[x["r"] for x in mix], data=[float(x["u"]) for x in mix]))
if __name__ == "__main__": app.run(debug=True)