import os
import json
import uuid
import sqlite3
import datetime
import math
from functools import wraps

from flask import (
    Flask, g, request, redirect, url_for, render_template, flash,
    send_from_directory, abort, session
)
from flask_wtf.csrf import CSRFProtect
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from dotenv import load_dotenv

load_dotenv()
import analyzer

BASE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.environ.get("DATA_DIR") or os.path.join(BASE, "data")
UPLOADS = os.path.join(DATA_DIR, "uploads")
DB_PATH = os.path.join(DATA_DIR, "system.db")
os.makedirs(UPLOADS, exist_ok=True)

ALLOWED = {"xlsx", "xlsm", "docx", "pdf"}
MAX_FILE_SIZE = 25 * 1024 * 1024
APP_TITLE = "ENG / Yacoub Lamy"


def get_secret():
    secret = os.environ.get("SECRET_KEY")
    if not secret or len(secret) < 32:
        raise RuntimeError("ضع SECRET_KEY عشوائيًا بطول 32 حرفًا على الأقل في إعدادات البيئة")
    return secret


app = Flask(__name__)
app.config.update(
    SECRET_KEY=get_secret(),
    MAX_CONTENT_LENGTH=60 * 1024 * 1024,
    MAX_FILE_SIZE=MAX_FILE_SIZE,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.environ.get("SESSION_COOKIE_SECURE", "0") == "1",
)
csrf = CSRFProtect(app)

SCHEMA = """
CREATE TABLE IF NOT EXISTS users(
 id INTEGER PRIMARY KEY, username TEXT UNIQUE, password_hash TEXT
);
CREATE TABLE IF NOT EXISTS projects(
 id INTEGER PRIMARY KEY, name TEXT, location TEXT, created_at TEXT,
 final_total REAL, data TEXT DEFAULT '{}'
);
CREATE TABLE IF NOT EXISTS files(
 id INTEGER PRIMARY KEY, project_id INTEGER, original_name TEXT, stored_name TEXT,
 FOREIGN KEY(project_id) REFERENCES projects(id) ON DELETE CASCADE
);
"""


def init_db():
    user = os.environ.get("ADMIN_USER", "").strip()
    password = os.environ.get("ADMIN_PASSWORD", "")
    if not user or len(password) < 12:
        raise RuntimeError("ضع ADMIN_USER و ADMIN_PASSWORD (12 حرفًا على الأقل) في ملف .env")
    con = sqlite3.connect(DB_PATH)
    con.execute("PRAGMA foreign_keys=ON")
    con.executescript(SCHEMA)
    con.execute(
        "INSERT INTO users(username,password_hash) VALUES(?,?) "
        "ON CONFLICT(username) DO UPDATE SET password_hash=excluded.password_hash",
        (user, generate_password_hash(password)),
    )
    con.commit()
    con.close()


init_db()


def db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA foreign_keys=ON")
    return g.db


@app.teardown_appcontext
def close_db(_error):
    connection = g.pop("db", None)
    if connection is not None:
        connection.close()


@app.template_filter("money")
def money(value):
    try:
        return f"{float(value):,.2f}"
    except (TypeError, ValueError):
        return "-"


@app.context_processor
def inject_globals():
    return {"APP_TITLE": APP_TITLE, "CURRENCY": analyzer.CURRENCY}


def login_required(func):
    @wraps(func)
    def wrapper(*args, **kwargs):
        if not session.get("user"):
            return redirect(url_for("login"))
        return func(*args, **kwargs)
    return wrapper


ATTEMPTS = {}


@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("user"):
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        # لا نثق في X-Forwarded-For إلا إذا كان التطبيق خلف proxy مضبوط.
        ip = request.remote_addr or "unknown"
        count, started = ATTEMPTS.get(ip, (0, datetime.datetime.now().timestamp()))
        now = datetime.datetime.now().timestamp()
        if now - started > 600:
            count, started = 0, now
        if count >= 8:
            flash("محاولات كثيرة. حاول بعد 10 دقائق.")
            return render_template("login.html"), 429
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        user = db().execute(
            "SELECT * FROM users WHERE username=?", (username,)
        ).fetchone()
        if user and check_password_hash(user["password_hash"], password):
            session.clear()
            session["user"] = user["username"]
            session.permanent = True
            ATTEMPTS.pop(ip, None)
            return redirect(url_for("dashboard"))
        ATTEMPTS[ip] = (count + 1, started)
        flash("اسم المستخدم أو كلمة المرور غير صحيحة")
    return render_template("login.html")


@app.post("/logout")
@login_required
def logout():
    session.clear()
    return redirect(url_for("login"))


def get_project(pid):
    row = db().execute("SELECT * FROM projects WHERE id=?", (pid,)).fetchone()
    if row is None:
        abort(404)
    try:
        data = json.loads(row["data"] or "{}")
    except json.JSONDecodeError:
        abort(500, description="بيانات المشروع المخزنة تالفة")
    return row, data


def save_data(pid, data, final_total="KEEP"):
    encoded = json.dumps(data, ensure_ascii=False)
    if final_total == "KEEP":
        db().execute("UPDATE projects SET data=? WHERE id=?", (encoded, pid))
    else:
        db().execute(
            "UPDATE projects SET data=?, final_total=? WHERE id=?",
            (encoded, final_total, pid),
        )
    db().commit()


def project_files(pid):
    return db().execute(
        "SELECT * FROM files WHERE project_id=? ORDER BY id", (pid,)
    ).fetchall()


def valid_file_signature(path, ext):
    with open(path, "rb") as stream:
        head = stream.read(8)
    if ext == "pdf":
        return head.startswith(b"%PDF-")
    if ext in {"xlsx", "xlsm", "docx"}:
        return head.startswith(b"PK")
    return False


def save_uploads(pid, uploaded_files):
    saved = 0
    for uploaded in uploaded_files:
        if not uploaded or not uploaded.filename:
            continue
        original = secure_filename(uploaded.filename)
        ext = original.rsplit(".", 1)[-1].lower() if "." in original else ""
        if ext not in ALLOWED:
            flash(f"تم تجاهل ملف غير مدعوم: {uploaded.filename}")
            continue
        stored = f"{uuid.uuid4().hex}.{ext}"
        path = os.path.join(UPLOADS, stored)
        uploaded.save(path)
        if os.path.getsize(path) > MAX_FILE_SIZE or not valid_file_signature(path, ext):
            os.remove(path)
            flash(f"الملف غير صالح أو أكبر من 25 ميجابايت: {uploaded.filename}")
            continue
        db().execute(
            "INSERT INTO files(project_id,original_name,stored_name) VALUES(?,?,?)",
            (pid, uploaded.filename[:255], stored),
        )
        saved += 1
    db().commit()
    return saved


def compute_totals(items, profit_pct, vat_pct):
    subtotal = sum(float(it["quantity"]) * float(it["unit_price"]) for it in items)
    profit = subtotal * profit_pct / 100
    after_profit = subtotal + profit
    vat = after_profit * vat_pct / 100
    return {
        "subtotal": subtotal, "profit_pct": profit_pct, "profit": profit,
        "after_profit": after_profit, "vat_pct": vat_pct, "vat": vat,
        "final": after_profit + vat,
    }


def parse_required_number(value, label, minimum=0):
    number = analyzer.to_num(value)
    if number is None or not math.isfinite(number) or number < minimum:
        raise ValueError(f"قيمة {label} غير صحيحة")
    return number


@app.get("/")
@login_required
def dashboard():
    projects = db().execute("SELECT * FROM projects ORDER BY id DESC").fetchall()
    return render_template("dashboard.html", projects=projects)


@app.post("/project/new")
@login_required
def new_project():
    name = request.form.get("name", "").strip()
    if not name:
        flash("اكتب اسم المشروع")
        return redirect(url_for("dashboard"))
    cur = db().execute(
        "INSERT INTO projects(name,location,created_at) VALUES(?,?,?)",
        (
            name[:200], request.form.get("location", "").strip()[:200],
            datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        ),
    )
    db().commit()
    pid = cur.lastrowid
    save_uploads(pid, request.files.getlist("files"))
    return redirect(url_for("project", pid=pid))


@app.get("/project/<int:pid>")
@login_required
def project(pid):
    row, data = get_project(pid)
    return render_template("project.html", p=row, d=data, files=project_files(pid))


@app.post("/project/<int:pid>/upload")
@login_required
def upload(pid):
    get_project(pid)
    count = save_uploads(pid, request.files.getlist("files"))
    flash(f"تم رفع {count} ملف")
    return redirect(url_for("project", pid=pid))


@app.post("/project/<int:pid>/analyze")
@login_required
def analyze(pid):
    _, data = get_project(pid)
    records = project_files(pid)
    paths = []
    for record in records:
        path = os.path.join(UPLOADS, record["stored_name"])
        if os.path.isfile(path):
            paths.append((record["original_name"], path))
    if not paths:
        flash("ارفع ملفات صالحة أولًا")
        return redirect(url_for("project", pid=pid))
    try:
        result = analyzer.analyze(paths)
        items = []
        for item in result.get("items", []):
            quantity = analyzer.to_num(item.get("quantity"))
            file_price = analyzer.to_num(item.get("file_price"))
            items.append({
                "code": str(item.get("code") or ""),
                "description": str(item.get("description") or ""),
                "unit": str(item.get("unit") or ""),
                "quantity": quantity if quantity is not None and quantity >= 0 else 0,
                "file_price": file_price,
                "unit_price": None,
                "note": "",
            })
        data.update({
            "analysis": {
                "summary": str(result.get("summary") or ""),
                "issues": result.get("issues") if isinstance(result.get("issues"), list) else [],
            },
            "items": items,
            "materials": [],
        })
        data.pop("totals", None)
        data.pop("priced_at", None)
        save_data(pid, data, None)
        flash("تم تحليل الملفات واستخراج البنود. راجع النتائج قبل اعتمادها.")
    except Exception as error:
        app.logger.exception("Analysis failed for project %s", pid)
        flash(f"تعذر التحليل: {error}")
    return redirect(url_for("project", pid=pid))


@app.post("/project/<int:pid>/price")
@login_required
def price(pid):
    _, data = get_project(pid)
    if not data.get("items"):
        flash("حلل الملفات أولًا")
        return redirect(url_for("project", pid=pid))
    try:
        items, materials = analyzer.price_items(data["items"])
        data.update({
            "items": items, "materials": materials,
            "priced_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        })
        data.pop("totals", None)
        save_data(pid, data, None)
        flash("تم جلب الأسعار. راجعها وعدّلها قبل الحساب.")
    except Exception as error:
        app.logger.exception("Pricing failed for project %s", pid)
        flash(f"تعذر جلب الأسعار: {error}")
    return redirect(url_for("project", pid=pid))


@app.post("/project/<int:pid>/calc")
@login_required
def calc(pid):
    _, data = get_project(pid)
    items = data.get("items", [])
    if not items:
        flash("لا توجد بنود لحسابها")
        return redirect(url_for("project", pid=pid))
    try:
        updated = []
        for index, item in enumerate(items):
            quantity = parse_required_number(
                request.form.get(f"qty_{index}"), f"كمية البند {index + 1}"
            )
            price_value = parse_required_number(
                request.form.get(f"price_{index}"), f"سعر البند {index + 1}"
            )
            item["quantity"] = quantity
            item["unit_price"] = price_value
            updated.append(item)
        profit = parse_required_number(request.form.get("profit_pct", "0"), "الربح")
        vat = parse_required_number(request.form.get("vat_pct", "0"), "الضريبة")
        if profit > 1000 or vat > 100:
            raise ValueError("نسبة الربح يجب ألا تتجاوز 1000% والضريبة 100%")
        data["items"] = updated
        data["totals"] = compute_totals(updated, profit, vat)
        save_data(pid, data, data["totals"]["final"])
        flash("تم حساب السعر النهائي وحفظه")
    except (ValueError, TypeError) as error:
        flash(str(error))
    return redirect(url_for("project", pid=pid) + "#totals")


@app.post("/project/<int:pid>/delete")
@login_required
def delete(pid):
    get_project(pid)
    for record in project_files(pid):
        try:
            os.remove(os.path.join(UPLOADS, record["stored_name"]))
        except OSError:
            app.logger.warning("Could not remove uploaded file %s", record["stored_name"])
    db().execute("DELETE FROM files WHERE project_id=?", (pid,))
    db().execute("DELETE FROM projects WHERE id=?", (pid,))
    db().commit()
    flash("تم حذف المشروع")
    return redirect(url_for("dashboard"))


@app.get("/file/<int:fid>")
@login_required
def download(fid):
    record = db().execute("SELECT * FROM files WHERE id=?", (fid,)).fetchone()
    if record is None:
        abort(404)
    return send_from_directory(
        UPLOADS, record["stored_name"], as_attachment=True,
        download_name=record["original_name"],
    )


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
