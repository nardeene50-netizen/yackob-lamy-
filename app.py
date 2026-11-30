import os, json, uuid, sqlite3, datetime, time
from functools import wraps
from flask import (Flask, g, request, redirect, url_for, render_template, flash,
                   send_from_directory, abort, session)
from werkzeug.security import generate_password_hash, check_password_hash
from dotenv import load_dotenv

load_dotenv()
import analyzer  # بعد load_dotenv

BASE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.environ.get("DATA_DIR") or os.path.join(BASE, "data")
UPLOADS = os.path.join(DATA_DIR, "uploads")
DB_PATH = os.path.join(DATA_DIR, "system.db")
os.makedirs(UPLOADS, exist_ok=True)
ALLOWED = {"xlsx", "xlsm", "docx", "pdf"}
APP_TITLE = "ENG / Yacoub Lamy"


def load_secret():
    if os.environ.get("SECRET_KEY"):
        return os.environ["SECRET_KEY"]
    p = os.path.join(DATA_DIR, "secret.key")
    if not os.path.exists(p):
        with open(p, "w") as f:
            f.write(uuid.uuid4().hex + uuid.uuid4().hex)
    return open(p).read().strip()


app = Flask(__name__)
app.secret_key = load_secret()
app.config.update(MAX_CONTENT_LENGTH=60 * 1024 * 1024, SESSION_COOKIE_HTTPONLY=True,
                  SESSION_COOKIE_SAMESITE="Lax",
                  SESSION_COOKIE_SECURE=os.environ.get("SESSION_COOKIE_SECURE") == "1")

SCHEMA = """
CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY, username TEXT UNIQUE, password_hash TEXT);
CREATE TABLE IF NOT EXISTS projects(id INTEGER PRIMARY KEY, name TEXT, location TEXT, created_at TEXT,
  final_total REAL, data TEXT DEFAULT '{}');
CREATE TABLE IF NOT EXISTS files(id INTEGER PRIMARY KEY, project_id INTEGER, original_name TEXT, stored_name TEXT);
"""


def init_db():
    con = sqlite3.connect(DB_PATH)
    con.executescript(SCHEMA)
    user, pw = os.environ.get("ADMIN_USER"), os.environ.get("ADMIN_PASSWORD")
    if not user or not pw:
        raise RuntimeError("ضع ADMIN_USER و ADMIN_PASSWORD في ملف .env")
    con.execute("DELETE FROM users WHERE username != ?", (user,))
    con.execute("INSERT INTO users(username,password_hash) VALUES(?,?) "
                "ON CONFLICT(username) DO UPDATE SET password_hash=excluded.password_hash",
                (user, generate_password_hash(pw)))
    con.commit(); con.close()


init_db()


def db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
    return g.db


@app.teardown_appcontext
def close_db(_):
    d = g.pop("db", None)
    if d:
        d.close()


@app.template_filter("money")
def money(v):
    try:
        return f"{float(v):,.2f}"
    except (TypeError, ValueError):
        return "-"


@app.context_processor
def inject():
    return {"APP_TITLE": APP_TITLE, "CURRENCY": analyzer.CURRENCY}


def login_required(fn):
    @wraps(fn)
    def w(*a, **k):
        if not session.get("user"):
            return redirect(url_for("login"))
        return fn(*a, **k)
    return w


# ---------- تسجيل الدخول ----------
ATTEMPTS = {}


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        ip = request.headers.get("X-Forwarded-For", request.remote_addr)
        cnt, t0 = ATTEMPTS.get(ip, (0, time.time()))
        if time.time() - t0 > 600:
            cnt, t0 = 0, time.time()
        if cnt >= 8:
            flash("محاولات كتير، جرب بعد 10 دقايق")
            return render_template("login.html")
        u = db().execute("SELECT * FROM users WHERE username=?", (request.form.get("username", "").strip(),)).fetchone()
        if u and check_password_hash(u["password_hash"], request.form.get("password", "")):
            session.clear(); session["user"] = u["username"]
            ATTEMPTS.pop(ip, None)
            return redirect(url_for("dashboard"))
        ATTEMPTS[ip] = (cnt + 1, t0)
        flash("اسم المستخدم أو الباسورد غلط")
    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


# ---------- مساعدات ----------
def get_project(pid):
    row = db().execute("SELECT * FROM projects WHERE id=?", (pid,)).fetchone()
    if not row:
        abort(404)
    return row, json.loads(row["data"] or "{}")


def save_data(pid, data, final_total=None):
    if final_total is None:
        db().execute("UPDATE projects SET data=? WHERE id=?", (json.dumps(data, ensure_ascii=False), pid))
    else:
        db().execute("UPDATE projects SET data=?, final_total=? WHERE id=?",
                     (json.dumps(data, ensure_ascii=False), final_total, pid))
    db().commit()


def project_files(pid):
    return db().execute("SELECT * FROM files WHERE project_id=?", (pid,)).fetchall()


def save_uploads(pid, files):
    n = 0
    for f in files:
        if not f or not f.filename:
            continue
        ext = f.filename.rsplit(".", 1)[-1].lower() if "." in f.filename else ""
        if ext not in ALLOWED:
            flash(f"نوع الملف غير مدعوم: {f.filename} (المسموح: xlsx, docx, pdf)")
            continue
        stored = f"{uuid.uuid4().hex}.{ext}"
        f.save(os.path.join(UPLOADS, stored))
        db().execute("INSERT INTO files(project_id,original_name,stored_name) VALUES(?,?,?)", (pid, f.filename, stored))
        n += 1
    db().commit()
    return n


def compute_totals(items, profit_pct, vat_pct):
    sub = sum((it.get("quantity") or 0) * (it.get("unit_price") or 0) for it in items)
    profit = sub * profit_pct / 100
    after = sub + profit
    vat = after * vat_pct / 100
    return {"subtotal": sub, "profit_pct": profit_pct, "profit": profit, "after_profit": after,
            "vat_pct": vat_pct, "vat": vat, "final": after + vat}


# ---------- الصفحات ----------
@app.route("/")
@login_required
def dashboard():
    projects = db().execute("SELECT * FROM projects ORDER BY id DESC").fetchall()
    return render_template("dashboard.html", projects=projects)


@app.route("/project/new", methods=["POST"])
@login_required
def new_project():
    name = request.form.get("name", "").strip()
    if not name:
        flash("اكتب اسم المشروع")
        return redirect(url_for("dashboard"))
    cur = db().execute("INSERT INTO projects(name,location,created_at) VALUES(?,?,?)",
                       (name, request.form.get("location", "").strip(), datetime.datetime.now().strftime("%Y-%m-%d %H:%M")))
    db().commit()
    pid = cur.lastrowid
    save_uploads(pid, request.files.getlist("files"))
    return redirect(url_for("project", pid=pid))


@app.route("/project/<int:pid>")
@login_required
def project(pid):
    row, data = get_project(pid)
    return render_template("project.html", p=row, d=data, files=project_files(pid))


@app.route("/project/<int:pid>/upload", methods=["POST"])
@login_required
def upload(pid):
    get_project(pid)
    flash(f"تم رفع {save_uploads(pid, request.files.getlist('files'))} ملف")
    return redirect(url_for("project", pid=pid))


@app.route("/project/<int:pid>/analyze", methods=["POST"])
@login_required
def analyze(pid):
    _, data = get_project(pid)
    files = [(r["original_name"], os.path.join(UPLOADS, r["stored_name"])) for r in project_files(pid)]
    if not files:
        flash("ارفع ملفات الأول")
        return redirect(url_for("project", pid=pid))
    try:
        res = analyzer.analyze(files)
    except Exception as e:
        flash(f"حصل خطأ أثناء التحليل: {e}")
        return redirect(url_for("project", pid=pid))
    items = []
    for it in res.get("items", []):
        items.append({"code": it.get("code", ""), "description": it.get("description", ""), "unit": it.get("unit", ""),
                      "quantity": analyzer.to_num(it.get("quantity")) or 0,
                      "file_price": analyzer.to_num(it.get("file_price")), "unit_price": None, "note": ""})
    data.update({"analysis": {"summary": res.get("summary", ""), "issues": res.get("issues", [])},
                 "items": items, "materials": []})
    data.pop("totals", None)
    save_data(pid, data)
    flash("تم تحليل الملفات واستخراج البنود")
    return redirect(url_for("project", pid=pid))


@app.route("/project/<int:pid>/price", methods=["POST"])
@login_required
def price(pid):
    _, data = get_project(pid)
    if not data.get("items"):
        flash("حلل الملفات الأول")
        return redirect(url_for("project", pid=pid))
    try:
        items, mats = analyzer.price_items(data["items"])
    except Exception as e:
        flash(f"حصل خطأ أثناء جلب الأسعار: {e}")
        return redirect(url_for("project", pid=pid))
    data.update({"items": items, "materials": mats,
                 "priced_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M")})
    save_data(pid, data)
    flash("تم جلب أسعار اليوم، راجعها وعدّلها لو حابب ثم احسب الإجمالي")
    return redirect(url_for("project", pid=pid))


@app.route("/project/<int:pid>/calc", methods=["POST"])
@login_required
def calc(pid):
    _, data = get_project(pid)
    items = data.get("items", [])
    for i, it in enumerate(items):
        q = analyzer.to_num(request.form.get(f"qty_{i}"))
        if q is not None:
            it["quantity"] = q
        it["unit_price"] = analyzer.to_num(request.form.get(f"price_{i}"))
    profit = analyzer.to_num(request.form.get("profit_pct")) or 0
    vat = analyzer.to_num(request.form.get("vat_pct")) or 0
    data["items"] = items
    data["totals"] = compute_totals(items, profit, vat)
    save_data(pid, data, data["totals"]["final"])
    flash("تم حساب السعر النهائي وحفظه في المشروع")
    return redirect(url_for("project", pid=pid) + "#totals")


@app.route("/project/<int:pid>/delete", methods=["POST"])
@login_required
def delete(pid):
    get_project(pid)
    for r in project_files(pid):
        try:
            os.remove(os.path.join(UPLOADS, r["stored_name"]))
        except OSError:
            pass
    db().execute("DELETE FROM files WHERE project_id=?", (pid,))
    db().execute("DELETE FROM projects WHERE id=?", (pid,))
    db().commit()
    flash("تم حذف المشروع")
    return redirect(url_for("dashboard"))


@app.route("/file/<int:fid>")
@login_required
def download(fid):
    r = db().execute("SELECT * FROM files WHERE id=?", (fid,)).fetchone()
    if not r:
        abort(404)
    return send_from_directory(UPLOADS, r["stored_name"], as_attachment=True, download_name=r["original_name"])


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
