# -*- coding: utf-8 -*-
"""
कार्य-प्रगति वृत्त — बहु-फॉर्म Flask बैकएंड
==========================================
- /                    → मुख्य पेज (सभी फॉर्मों के कार्ड)
- /form                → पुराना लिंक → /f/progress पर भेजता है (पीछे-संगतता)
- /f/<survey>          → सार्वजनिक हिंदी फॉर्म (शेयर लिंक, कोई ईमेल/लॉगिन नहीं)
- /submit/<survey>     → उत्तर सहेजना (POST; माह भी)
- /dhanyavaad/<survey> → धन्यवाद पृष्ठ
- /admin?survey=&month=→ एडमिन डैशबोर्ड (टैब + माह-फ़िल्टर + ट्रैकर + Excel)
- /admin/export        → Excel (.xlsx) — चुने फॉर्म/माह का, हमेशा ताज़ा
- /admin/clear         → केवल चुने फॉर्म का डेटा साफ़
- /admin/api/data      → 10 सेकंड ऑटो-रिफ्रेश JSON (?survey=&month=)
डेटाबेस में माइग्रेशन अपने-आप: survey / report_month कॉलम जुड़ जाते हैं,
पुराने उत्तर survey='progress' मानकर सुरक्षित रहते हैं (माह: "सभी माह" में दिखते हैं)।
"""
import io
import os
import re
import json
import time
import hashlib
import sqlite3
import hmac
import secrets
from datetime import datetime, date, timedelta

from flask import (
    Flask, request, render_template, redirect, url_for,
    session, jsonify, send_file, flash, abort
)
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# PDF निर्यात (वैकल्पिक — fpdf2 + uharfbuzz requirements.txt में हैं)
try:
    from fpdf import FPDF
    from fpdf.fonts import FontFace
except ImportError:                      # लाइब्रेरी न हो तो बाकी ऐप चलता रहे
    FPDF = None

from survey_config import (
    SURVEYS, MONTHS, CURRENT_MONTH, ADMIN_PASSWORD, SITE_TITLE,
    ORG_NAME, ORG_TAGLINE, ORG_SUB, KUMBH_MAPPING, KUMBH_PAD,
    KUMBH_MASK_MOBILE
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "data", "responses.db")
FONTS_DIR = os.path.join(BASE_DIR, "static", "fonts")
LOGO_EXISTS = os.path.exists(os.path.join(BASE_DIR, "static", "logo.png"))
DEFAULT_SURVEY = "progress"

app = Flask(__name__)


def _load_secret_key():
    env = os.environ.get("SECRET_KEY")
    if env:
        return env
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    path = os.path.join(os.path.dirname(DB_PATH), "secret_key.txt")
    try:
        with open(path) as fh:
            k = fh.read().strip()
            if k:
                return k
    except FileNotFoundError:
        pass
    k = secrets.token_hex(32)
    with open(path, "w") as fh:
        fh.write(k)
    return k


app.secret_key = _load_secret_key()


# ---------------------------------------------------------------- सर्वे सहायक
def get_survey(key):
    cfg = SURVEYS.get(key)
    if not cfg:
        abort(404)
    return cfg


def flat_fields(cfg):
    """सर्वे के सभी फ़ील्ड सपाट सूची में (प्रांत-ड्रॉपडाउन पहले)"""
    out = []
    if cfg.get("prov_dropdown"):
        # "prov" खंडों में नहीं, फॉर्म के ऊपर ड्रॉपडाउन से चुना जाता है —
        # पर सहेजना/Excel/ट्रैकर पहले जैसा ही (पहला कॉलम)
        out.append({
            "id": "prov", "label": "प्रांत का नाम", "short": "प्रांत",
            "type": "select", "grp": "", "item_label": "प्रारंभिक जानकारी",
            "required": True, "full": True,
            "options": cfg.get("expected_provinces") or [],
            "show_if": None, "show_if_value": None,
            "auto_sum": None, "readonly": False,
        })
    for sec in cfg.get("sections", []):
        for item in sec.get("items", []):
            for f in item.get("fields", []):
                out.append({
                    "id": f["id"],
                    "label": f.get("label", ""),
                    "short": f.get("short", ""),
                    "type": f.get("type", "text"),
                    "grp": item.get("grp", ""),
                    "item_label": item.get("label", ""),
                    "required": bool(f.get("required", True)),
                    "full": bool(f.get("full", False)),
                    "options": f.get("options") or [],
                    "show_if": f.get("show_if"),
                    "show_if_value": f.get("show_if_value"),
                    "auto_sum": f.get("auto_sum"),
                    "readonly": bool(f.get("readonly")),
                })
    return out


FLATS = {k: flat_fields(v) for k, v in SURVEYS.items()}


def col_header(f):
    return f"{f['grp']} — {f['label']}" if f["grp"] else f["label"]


def org_ctx():
    return {"org_name": ORG_NAME, "org_tagline": ORG_TAGLINE,
            "org_sub": ORG_SUB, "logo": LOGO_EXISTS, "site": SITE_TITLE}


# ---------------------------------------------------------------- डेटाबेस
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()


def get_db():
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def _pg():
    import psycopg2
    return psycopg2.connect(DATABASE_URL, sslmode="require")


def db_init():
    """तालिका बनाओ + पुरानी तालिका में survey/report_month कॉलम जोड़ो (माइग्रेशन)"""
    create_sqlite = """
        CREATE TABLE IF NOT EXISTS responses (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            created_at TEXT NOT NULL,
            survey TEXT NOT NULL DEFAULT 'progress',
            report_month TEXT,
            data TEXT NOT NULL
        )"""
    create_pg = create_sqlite.replace(
        "INTEGER PRIMARY KEY AUTOINCREMENT", "SERIAL PRIMARY KEY")

    if DATABASE_URL:
        conn = _pg()
        try:
            with conn:
                with conn.cursor() as c:
                    c.execute(create_pg)
                    # माइग्रेशन — पुरानी तालिका में कॉलम न हों तो जोड़ें
                    c.execute("ALTER TABLE responses ADD COLUMN IF NOT EXISTS survey TEXT NOT NULL DEFAULT 'progress'")
                    c.execute("ALTER TABLE responses ADD COLUMN IF NOT EXISTS report_month TEXT")
        finally:
            conn.close()
    else:
        with get_db() as db:
            db.execute(create_sqlite)
            cols = {r["name"] for r in db.execute("PRAGMA table_info(responses)")}
            if "survey" not in cols:
                db.execute("ALTER TABLE responses ADD COLUMN survey TEXT NOT NULL DEFAULT 'progress'")
            if "report_month" not in cols:
                db.execute("ALTER TABLE responses ADD COLUMN report_month TEXT")


def db_insert(created_at, survey, report_month, data_json):
    if DATABASE_URL:
        conn = _pg()
        try:
            with conn:
                with conn.cursor() as c:
                    c.execute(
                        "INSERT INTO responses (created_at, survey, report_month, data) VALUES (%s, %s, %s, %s)",
                        (created_at, survey, report_month, data_json))
        finally:
            conn.close()
    else:
        with get_db() as db:
            db.execute(
                "INSERT INTO responses (created_at, survey, report_month, data) VALUES (?, ?, ?, ?)",
                (created_at, survey, report_month, data_json))


def db_rows(survey=None, month=None):
    """फ़िल्टर किए उत्तर — नए पहले। month=None/'all' → सभी माह"""
    sql = "SELECT id, created_at, survey, report_month, data FROM responses"
    cond, args = [], []
    if survey:
        cond.append("survey = %s" if DATABASE_URL else "survey = ?")
        args.append(survey)
    if month and month != "all":
        cond.append("report_month = %s" if DATABASE_URL else "report_month = ?")
        args.append(month)
    if cond:
        sql += " WHERE " + " AND ".join(cond)
    sql += " ORDER BY id DESC"

    if DATABASE_URL:
        conn = _pg()
        try:
            with conn.cursor() as c:
                c.execute(sql, args)
                cols = [d[0] for d in c.description]
                return [dict(zip(cols, row)) for row in c.fetchall()]
        finally:
            conn.close()
    else:
        with get_db() as db:
            return [dict(r) for r in db.execute(sql, args).fetchall()]


def db_clear(survey):
    """केवल उसी फॉर्म का डेटा साफ़"""
    if DATABASE_URL:
        conn = _pg()
        try:
            with conn:
                with conn.cursor() as c:
                    c.execute("DELETE FROM responses WHERE survey = %s", (survey,))
        finally:
            conn.close()
    else:
        with get_db() as db:
            db.execute("DELETE FROM responses WHERE survey = ?", (survey,))


def db_delete(rid):
    """एक ही उत्तर (पंक्ति) हटाओ — डुप्लीकेट/गलत एंट्री के लिए"""
    if DATABASE_URL:
        conn = _pg()
        try:
            with conn:
                with conn.cursor() as c:
                    c.execute("DELETE FROM responses WHERE id = %s", (rid,))
        finally:
            conn.close()
    else:
        with get_db() as db:
            db.execute("DELETE FROM responses WHERE id = ?", (rid,))


db_init()


def parse_data(row):
    return json.loads(row["data"])


# ---------------------------------------------------------------- सार्वजनिक पेज
@app.route("/")
def index():
    return render_template("landing.html", surveys=SURVEYS, **org_ctx())


# पुराने लिंक (पीछे-संगतता): /form → पहला फॉर्म
@app.route("/form")
def form_compat():
    return redirect(url_for("form_page", survey=DEFAULT_SURVEY))


@app.route("/f/<survey>")
def form_page(survey):
    cfg = get_survey(survey)
    others = [(k, v["title"]) for k, v in SURVEYS.items() if k != survey]
    extra = {}
    if survey == "kumbh":
        # कैस्केडिंग ड्रॉपडाउन के लिए मैपिंग पेज में ही जुड़ जाती है
        extra = {"mapping_json": json.dumps(KUMBH_MAPPING, ensure_ascii=False),
                 "pad_options": KUMBH_PAD}
    return render_template(
        cfg.get("custom_template", "form.html"),
        survey_key=survey, cfg=cfg, title=cfg["title"], desc=cfg["desc"],
        instruction=cfg["instruction"], sections=cfg["sections"],
        month_field=cfg.get("month_field", False), months=MONTHS,
        current_month=CURRENT_MONTH,
        prov_dropdown=cfg.get("prov_dropdown", False),
        provinces=cfg.get("expected_provinces") or [],
        others=others, **extra, **org_ctx(),
    )


@app.route("/submit/<survey>", methods=["POST"])
def submit(survey):
    cfg = get_survey(survey)
    # हनीपॉट — स्पैम बॉट यहाँ लिखते हैं
    if request.form.get("website"):
        return redirect(url_for("thank_you", survey=survey))

    flat = FLATS[survey]
    payload = {f["id"]: (request.form.get(f["id"]) or "").strip() for f in flat}

    # ऑटो-सम ("योग" फ़ील्ड): खाली हो तो सर्वर ही जोड़ दे (JS न चले तो भी सही)
    for f in flat:
        if f.get("auto_sum") and not payload[f["id"]]:
            tot, have = 0.0, False
            for src in f["auto_sum"]:
                v = to_num(payload.get(src))
                if v is not None:
                    tot += v
                    have = True
            if have:
                payload[f["id"]] = str(int(tot)) if float(tot).is_integer() else str(tot)

    # रिपोर्टिंग माह (यदि सक्षम)
    report_month = None
    if cfg.get("month_field"):
        report_month = (request.form.get("__month") or "").strip()
        if report_month not in MONTHS:
            flash("कृपया रिपोर्टिंग माह चुनें।", "error")
            return redirect(url_for("form_page", survey=survey))

    # प्रांत ड्रॉपडाउन (यदि सक्षम) — सूची के बाहर कुछ न आए
    if cfg.get("prov_dropdown"):
        plist = cfg.get("expected_provinces") or []
        if payload.get("prov", "") not in plist:
            flash("कृपया सूची से अपना प्रांत चुनें।", "error")
            return redirect(url_for("form_page", survey=survey))

    ok = True
    for f in flat:
        if not f["required"] or payload[f["id"]]:
            continue
        # सशर्त फ़ील्ड: शर्त पूरी होने पर ही ज़रूरी
        if f.get("show_if") and payload.get(f["show_if"]) != f.get("show_if_value"):
            continue
        ok = False

    if not ok:
        flash("कृपया सभी ज़रूरी (*) प्रश्न भरें।", "error")
        return redirect(url_for("form_page", survey=survey))

    # ---------- कुंभ पंजीकरण की विशेष जाँच ----------
    if survey == "kumbh":
        sb, jl, ac = payload.get("sambhag", ""), payload.get("jila", ""), payload.get("acharya", "")
        if sb not in KUMBH_MAPPING \
                or jl not in KUMBH_MAPPING.get(sb, {}) \
                or ac not in KUMBH_MAPPING.get(sb, {}).get(jl, []):
            flash("कृपया संभाग, जिला एवं आचार्य सूची से ही चुनें।", "error")
            return redirect(url_for("form_page", survey=survey))
        if payload.get("pad") not in KUMBH_PAD:
            flash("कृपया पद सूची से चुनें।", "error")
            return redirect(url_for("form_page", survey=survey))
        digits = "".join(ch for ch in payload.get("mobile", "") if ch.isdigit())
        if len(digits) != 10:
            flash("मोबाइल नंबर ठीक 10 अंकों का लिखें।", "error")
            return redirect(url_for("form_page", survey=survey))
        payload["mobile"] = digits

    db_insert(datetime.now().isoformat(timespec="seconds"),
              survey, report_month, json.dumps(payload, ensure_ascii=False))
    return redirect(url_for("thank_you", survey=survey))


# पुराना /submit (पुराने कैश किए पेज भेजें तो भी सुरक्षित)
@app.route("/submit", methods=["POST"])
def submit_compat():
    return submit(DEFAULT_SURVEY)


@app.route("/dhanyavaad/<survey>")
def thank_you(survey):
    cfg = get_survey(survey)
    return render_template("thank_you.html", msg=cfg["thank_you"],
                           survey_key=survey, **org_ctx())


@app.route("/dhanyavaad")
def thank_you_compat():
    return redirect(url_for("thank_you", survey=DEFAULT_SURVEY))


# ---------------------------------------------------------------- एडमिन प्रमाणीकरण
def make_admin_key(hours=24):
    ts = int(time.time()) + hours * 3600
    body = f"admin:{ts}".encode()
    sig = hmac.new(app.secret_key.encode(), body, hashlib.sha256).hexdigest()[:32]
    return body.decode() + "." + sig


def check_admin_key(key):
    if not key or "." not in key:
        return False
    body, sig = key.rsplit(".", 1)
    expected = hmac.new(app.secret_key.encode(), body.encode(), hashlib.sha256).hexdigest()[:32]
    if not hmac.compare_digest(sig, expected):
        return False
    try:
        parts = body.split(":")
        if parts[0] != "admin":
            return False
        if int(parts[1]) < time.time():
            return False
    except Exception:
        return False
    return True


def is_admin():
    if session.get("admin"):
        return True
    k = request.args.get("key") or request.headers.get("X-Admin-Key")
    return bool(k) and check_admin_key(k)


@app.route("/admin/login", methods=["POST"])
def admin_login():
    pw = request.form.get("password", "")
    expected = os.environ.get("ADMIN_PASSWORD", ADMIN_PASSWORD)
    if hmac.compare_digest(pw, expected):
        session["admin"] = True
        return redirect(url_for("admin", key=make_admin_key()))
    flash("गलत पासवर्ड!", "error")
    return redirect(url_for("admin"))


@app.route("/admin/logout", methods=["POST"])
def admin_logout():
    session.pop("admin", None)
    return redirect(url_for("admin"))


@app.route("/admin/clear", methods=["POST"])
def admin_clear():
    if not is_admin():
        abort(403)
    survey = request.form.get("survey", DEFAULT_SURVEY)
    get_survey(survey)  # अमान्य हो तो 404
    db_clear(survey)
    return redirect(url_for("admin", survey=survey,
                            key=request.form.get("key") or None))


@app.route("/admin/delete/<int:rid>", methods=["POST"])
def admin_delete(rid):
    """एक पंक्ति हटाओ (डुप्लीकेट/गलत सबमिट) — डैशबोर्ड तालिका के 🗑 बटन से"""
    if not is_admin():
        abort(403)
    db_delete(rid)
    return ("", 204)


# ---------------------------------------------------------------- एडमिन डैशबोर्ड
def _sel_survey_month():
    survey = request.args.get("survey", DEFAULT_SURVEY)
    get_survey(survey)
    cfg = SURVEYS[survey]
    if cfg.get("month_field"):
        month = request.args.get("month") or CURRENT_MONTH
        if month != "all" and month not in MONTHS:
            month = CURRENT_MONTH
    else:
        month = "all"
    return survey, cfg, month


@app.route("/admin")
def admin():
    key = request.args.get("key")
    if key and check_admin_key(key):
        session["admin"] = True
    elif not session.get("admin"):
        return render_template("admin_login.html", **org_ctx())

    survey, cfg, month = _sel_survey_month()

    def q(extra):
        return {**extra, "key": key} if key else extra

    # कुंभ पंजीकरण: सामान्य PDF नहीं — आचार्य-वार डाउनलोड पेज का बटन
    pdf_url = (url_for("kumbh_download") if survey == "kumbh"
               else url_for("admin_pdf", **q({"survey": survey, "month": month})))

    return render_template(
        "admin.html",
        survey_key=survey, cfg=cfg, month=month, months=MONTHS,
        surveys=SURVEYS, url_key=key or "",
        export_url=url_for("admin_export", **q({"survey": survey, "month": month})),
        pdf_url=pdf_url,
        data_url=url_for("admin_api_data", **q({"survey": survey, "month": month})),
        title=cfg["title"], **org_ctx(),
    )


def to_num(v):
    v = (v or "").strip()
    if not v:
        return None
    try:
        f = float(v)
        return int(f) if f.is_integer() else f
    except ValueError:
        return None


def build_summary(survey, cfg, month):
    rows = db_rows(survey=survey, month=month)
    flat = FLATS[survey]

    total = len(rows)
    today_str = date.today().isoformat()
    week_start = (date.today() - timedelta(days=6)).isoformat()
    today_count = sum(1 for r in rows if r["created_at"][:10] == today_str)
    week_count = sum(1 for r in rows if r["created_at"][:10] >= week_start)
    last_time = rows[0]["created_at"] if rows else None

    series = {}
    for i in range(13, -1, -1):
        series[(date.today() - timedelta(days=i)).strftime("%d/%m")] = 0
    for r in rows:
        key = r["created_at"][8:10] + "/" + r["created_at"][5:7]
        if key in series:
            series[key] += 1

    field_sums = {}
    for f in flat:
        if f["type"] == "number":
            vals = [to_num(parse_data(r).get(f["id"])) for r in rows]
            field_sums[f["id"]] = sum(v for v in vals if v is not None)
        else:
            field_sums[f["id"]] = None

    # ---------- उत्तर-सूची ट्रैकर (प्रांत या संभाग — config से) ----------
    track_field = cfg.get("tracker_field", "prov")
    expected = cfg.get("tracker_expected") or cfg.get("expected_provinces") or []

    def _norm(s):
        return (s or "").replace(" ", "").replace("　", "").lower()

    filled, counts = {}, {}
    for r in rows:
        d = parse_data(r)
        val = (d.get(track_field) or "").strip()
        if not val:
            continue
        k = _norm(val)
        counts[k] = counts.get(k, 0) + 1
        if k in filled:
            continue
        filled[k] = {"name": val, "at": r["created_at"], "head": d.get("head", "")}

    tracker = {"expected": expected, "status": [], "extra": []}
    for name in expected:
        st = filled.pop(_norm(name), None)
        tracker["status"].append({
            "name": name, "filled": bool(st),
            "at": st["at"] if st else None, "head": st["head"] if st else None,
            "count": counts.get(_norm(name), 0)})
    tracker["extra"] = [{**filled[k], "count": counts.get(k, 0)} for k in filled]
    tracker["filled"] = sum(1 for s in tracker["status"] if s["filled"])
    tracker["total"] = len(tracker["status"])
    tracker["pending"] = [s["name"] for s in tracker["status"] if not s["filled"]]

    # डैशबोर्ड तालिका की पंक्ति-सीमा (बड़े फॉर्म जैसे कुंभ पंजीकरण के लिए) —
    # आँकड़े/ट्रैकर पूरे डेटा से, तालिका में सिर्फ़ ताज़ा N पंक्तियाँ
    row_limit = cfg.get("dashboard_row_limit")
    shown_rows = rows[:row_limit] if row_limit else rows

    return {
        "total": total, "today": today_count, "week": week_count,
        "last_time": last_time,
        "tracker_label": cfg.get("tracker_label", "प्रांत भर चुके"),
        "rows_capped": bool(row_limit and total > row_limit),
        "row_limit": row_limit,
        "show_month_col": bool(cfg.get("month_field")) and month == "all",
        "series": [{"label": k, "value": v} for k, v in series.items()],
        "fields": [
            {"id": f["id"], "label": f["label"], "short": f.get("short", ""),
             "type": f["type"], "grp": f["grp"], "item_label": f["item_label"],
             "header": col_header(f),
             "show_if": f.get("show_if"), "show_if_value": f.get("show_if_value")}
            for f in flat
        ],
        "field_sums": field_sums,
        "tracker": tracker,
        "rows": [
            {"id": r["id"], "created_at": r["created_at"],
             "report_month": r.get("report_month"), "data": parse_data(r)}
            for r in shown_rows
        ],
        "sections": [
            {"title": sec["title"],
             "items": [{"grp": it.get("grp", ""), "label": it.get("label", "")}
                       for it in sec.get("items", [])]}
            for sec in cfg.get("sections", [])
        ],
    }


@app.route("/admin/api/data")
def admin_api_data():
    if not is_admin():
        return jsonify({"error": "unauthorized"}), 401
    survey, cfg, month = _sel_survey_month()
    return jsonify(build_summary(survey, cfg, month))


# ---------------------------------------------------------------- Excel एक्सपोर्ट
def build_workbook(s, survey, cfg, month):
    wb = Workbook()
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", fgColor="1D4ED8")
    thin = Side(style="thin", color="D1D5DB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    flat = FLATS[survey]
    month_on = bool(cfg.get("month_field"))

    # ---- शीट 1: सारे उत्तर
    ws = wb.active
    ws.title = "उत्तर"
    headers = ["क्रमांक", "जमा करने का समय (IST)"]
    if month_on:
        headers.append("रिपोर्टिंग माह")
    headers += [col_header(f) for f in flat]
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for i, r in enumerate(s["rows"], start=1):
        row_vals = [i, r["created_at"].replace("T", "  ")]
        if month_on:
            row_vals.append(r.get("report_month") or "—")
        for f in flat:
            raw = r["data"].get(f["id"], "")
            if f.get("show_if") and r["data"].get(f["show_if"]) != f.get("show_if_value"):
                row_vals.append("लागू नहीं")
            elif f["type"] == "number":
                n = to_num(raw)
                row_vals.append(n if n is not None else "")
            else:
                row_vals.append(raw)
        ws.append(row_vals)

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(headers)):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    col = 1
    ws.column_dimensions[get_column_letter(col)].width = 8; col += 1
    ws.column_dimensions[get_column_letter(col)].width = 21; col += 1
    if month_on:
        ws.column_dimensions[get_column_letter(col)].width = 14; col += 1
    for f in flat:
        ws.column_dimensions[get_column_letter(col)].width = min(34, 8 + len(f["label"]))
        col += 1
    ws.freeze_panes = "D2" if month_on else "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(ws.max_row, 2)}"

    # ---- शीट 2: सारांश
    ws2 = wb.create_sheet("सारांश")
    title_line = cfg["title"] + (f" — {month}" if month_on and month != "all" else
                                 " — सभी माह" if month_on else "")
    ws2.append([title_line])
    ws2["A1"].font = Font(bold=True, size=14, color="1D4ED8")
    ws2.append(["कुल उत्तर (प्रांत)", s["total"]])
    ws2.append(["आज के उत्तर", s["today"]])
    ws2.append(["पिछले 7 दिन", s["week"]])
    ws2.append(["अंतिम उत्तर", s["last_time"] or "—"])
    t = s["tracker"]
    if t["total"]:
        ws2.append(["प्रांत भर चुके", f"{t['filled']} / {t['total']}"])
        ws2.append(["बाकी प्रांत", ", ".join(t["pending"]) or "—"])
    ws2.append([])

    for sec in s["sections"]:
        items = [it for it in sec["items"] if it["grp"]]
        if not items:
            continue
        ws2.append([sec["title"]])
        ws2.cell(row=ws2.max_row, column=1).font = Font(bold=True, color="1D4ED8")
        for it in items:
            ws2.append([f"{it['grp']} {it['label']}"])
            ws2.cell(row=ws2.max_row, column=1).font = Font(bold=True)
            for f in flat:
                if f["grp"] == it["grp"]:
                    v = s["field_sums"].get(f["id"])
                    txt = str(v) if v is not None else "—"
                    ws2.append(["", f"{f['label']} — {txt}"])
        ws2.append([])

    # प्रांत-वार एक नज़र (यदि कॉन्फ़िग किया हो)
    quick = cfg.get("excel_quick") or []
    if quick:
        pre = cfg.get("excel_quick_pre") or [
            {"id": "prov", "label": "प्रांत"}, {"id": "head", "label": "अध्यक्ष"}]
        ws2.append(["प्रांत-वार (मुख्य आँकड़े)"])
        ws2.cell(row=ws2.max_row, column=1).font = Font(bold=True, color="1D4ED8")
        qhead = [q["label"] for q in pre] + [q["label"] for q in quick]
        ws2.append(qhead)
        for c in range(1, len(qhead) + 1):
            ws2.cell(row=ws2.max_row, column=c).font = Font(bold=True)
        for r in s["rows"]:
            ws2.append([r["data"].get(q["id"], "") for q in pre] +
                       [r["data"].get(q["id"], "") for q in quick])

    ws2.column_dimensions["A"].width = 34
    ws2.column_dimensions["B"].width = 24
    for c in range(3, 12):
        ws2.column_dimensions[get_column_letter(c)].width = 20

    return wb


def _month_slug(m):
    """माह → फ़ाइलनाम के लिए साफ़ रूप (जैसे 2026-08)"""
    if not m or m == "all":
        return "all-months"
    try:
        i = MONTHS.index(m)
        return f"{2026 + (7 + i) // 12}-{(7 + i) % 12 + 1:02d}"
    except ValueError:
        return "month"


@app.route("/admin/export")
def admin_export():
    if not is_admin():
        abort(403)
    survey, cfg, month = _sel_survey_month()
    if survey == "kumbh":
        # संभाग-वार शीटों वाली विशेष workbook (60,000+ पंक्तियों तक — write-only)
        wb = build_kumbh_workbook()
        fname = f"kumbh_panjikaran_{date.today().isoformat()}.xlsx"
    else:
        wb = build_workbook(build_summary(survey, cfg, month), survey, cfg, month)
        fname = f"{survey}_{_month_slug(month)}_{date.today().isoformat()}.xlsx"
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf, as_attachment=True, download_name=fname,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ---------------------------------------------------------------- कुंभ पंजीकरण: Excel (संभाग-वार)
def _sheet_title(name, used):
    """Excel शीट-नाम सुरक्षित: 31 अक्षर तक, \\ / * ? : [ ] नहीं, न दोहराव"""
    t = re.sub(r"[\\/*?:\[\]]", " ", str(name)).strip()[:31] or "शीट"
    base, n = t, 2
    while t in used:
        t = (base[:28] + f"_{n}")
        n += 1
    used.add(t)
    return t


def build_kumbh_workbook():
    """कुंभ पंजीकरण की Excel — शीट 1: सभी पंजीकरण, फिर हर संभाग की अपनी शीट,
    अंत में सारांश (संभाग/जिला/आचार्य-वार गिनती)। write-only = बड़ी फ़ाइल भी हल्की।"""
    flat = FLATS["kumbh"]
    headers = ["क्रमांक", "जमा करने का समय (IST)"] + [col_header(f) for f in flat]
    head_font = Font(bold=True, color="FFFFFF", size=11)
    head_fill = PatternFill("solid", fgColor="C2410C")   # कुंभ-थीम नारंगी

    def sort_key(r):
        d = r["data"]
        return (d.get("sambhag", ""), d.get("jila", ""),
                d.get("acharya", ""), d.get("name", ""))

    rows = [{"id": r["id"], "created_at": r["created_at"],
             "data": parse_data(r)} for r in db_rows(survey="kumbh")]
    rows.sort(key=sort_key)

    wb = Workbook(write_only=True)
    used = set()

    def make_sheet(title, subset):
        ws = wb.create_sheet(_sheet_title(title, used))
        hcells = []
        for h in headers:
            c = WriteOnlyCell(ws, value=h)
            c.font = head_font
            c.fill = head_fill
            hcells.append(c)
        ws.append(hcells)
        for i, r in enumerate(subset, start=1):
            d = r["data"]
            ws.append([i, r["created_at"].replace("T", "  ")] +
                      [(d.get(f["id"], "") or "—").strip() or "—" for f in flat])
        for idx, w in enumerate([8, 21] + [min(30, 10 + len(f["label"]))
                                           for f in flat], start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(len(subset) + 1, 2)}"

    # शीट 1: सभी
    make_sheet("सभी पंजीकरण", rows)

    # फिर संभाग-वार (मैपिंग के क्रम में) + सूची से बाहर आया हो तो "अन्य"
    grouped = {}
    for r in rows:
        grouped.setdefault((r["data"].get("sambhag") or "").strip() or "अन्य", []).append(r)
    ordered = [s for s in KUMBH_MAPPING.keys() if s in grouped]
    ordered += [s for s in grouped if s not in KUMBH_MAPPING]
    for sb in ordered:
        make_sheet(sb, grouped[sb])

    # अंतिम शीट: सारांश (संभाग → जिला → आचार्य → गिनती)
    ws = wb.create_sheet(_sheet_title("सारांश", used))
    agg = {}
    for r in rows:
        d = r["data"]
        key = ((d.get("sambhag") or "—").strip() or "—",
               (d.get("jila") or "—").strip() or "—",
               (d.get("acharya") or "—").strip() or "—")
        agg[key] = agg.get(key, 0) + 1
    sh = []
    for h in ("संभाग", "जिला", "आचार्य", "पंजीकरण संख्या"):
        c = WriteOnlyCell(ws, value=h)
        c.font = head_font
        c.fill = head_fill
        sh.append(c)
    ws.append(sh)
    for key in sorted(agg):
        ws.append([key[0], key[1], key[2], agg[key]])
    t = WriteOnlyCell(ws, value="कुल")
    t.font = Font(bold=True)
    tv = WriteOnlyCell(ws, value=len(rows))
    tv.font = Font(bold=True)
    ws.append([t, "", "", tv])
    for idx, w in enumerate((28, 26, 32, 18), start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    return wb



# ---------------------------------------------------------------- PDF एक्सपोर्ट
PDF_MAX_FIELDS = 8   # एक PDF-table में अधिकतम प्रश्न-कॉलम (क्र.+प्रांत अलग)


def _pdf_tables(survey):
    """[(शीर्षक, [fields])] — एक ही खंड के प्रश्न एक table में;
    PDF_MAX_FIELDS से ज़्यादा हों तो उसी खंड की 2-3 table (compact — कम पेज)।"""
    tables = []
    for sec in SURVEYS[survey].get("sections", []):
        chunk, chunk_grps = [], []

        def flush():
            if not chunk:
                return
            if chunk_grps:
                g1, g2 = chunk_grps[0], chunk_grps[-1]
                rng = g1 if g1 == g2 else f"{g1}–{g2}"
                tables.append((f"{sec['title']}  ({rng})", list(chunk)))
            else:
                tables.append((sec["title"], list(chunk)))

        for item in sec.get("items", []):
            fs = item.get("fields", [])
            if chunk and len(chunk) + len(fs) > PDF_MAX_FIELDS:
                flush()
                chunk, chunk_grps = [], []
            chunk.extend(fs)
            if item.get("grp"):
                chunk_grps.append(item["grp"])
        flush()
    return tables


def build_pdf_bytes(survey, cfg, month):
    """चुने फॉर्म+माह की PDF — खंड-वार compact table (पहला कॉलम: प्रांत),
    हर table की आखिरी पंक्ति में संख्यात्मक कॉलम का कुल।"""
    if FPDF is None:
        raise RuntimeError("fpdf2/uharfbuzz इंस्टॉल नहीं — requirements.txt अपडेट करें")
    reg = os.path.join(FONTS_DIR, "NotoSansDevanagari-Regular.ttf")
    bold = os.path.join(FONTS_DIR, "NotoSansDevanagari-Bold.ttf")
    if not (os.path.exists(reg) and os.path.exists(bold)):
        raise RuntimeError("static/fonts/ में हिंदी फ़ॉन्ट फ़ाइलें नहीं मिलीं")

    s = build_summary(survey, cfg, month)
    month_on = bool(cfg.get("month_field"))
    month_txt = (month if month != "all" else "सभी माह") if month_on else ""

    pdf = FPDF(orientation="L", format="A4")
    pdf.set_auto_page_break(True, margin=10)
    pdf.set_margins(10, 10, 10)
    pdf.add_font("Noto", "", reg)
    pdf.add_font("Noto", "B", bold)
    try:
        pdf.set_text_shaping(True)   # मात्राएँ/संयुक्ताक्षर सही दिखें (uharfbuzz)
    except Exception as e:
        print("PDF shaping unavailable:", e)

    pdf.add_page()
    pdf.set_font("Noto", "B", 15)
    pdf.cell(0, 9, cfg["title"], new_x="LMARGIN", new_y="NEXT", align="C")
    head2 = (f"रिपोर्टिंग माह: {month_txt}   •   " if month_txt else "") + \
            f"कुल उत्तर: {s['total']}   •   निर्यात: {date.today().strftime('%d/%m/%Y')}"
    pdf.set_font("Noto", "", 11)
    pdf.cell(0, 7, head2, new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.ln(3)

    if not s["rows"]:
        pdf.set_font("Noto", "", 12)
        pdf.cell(0, 10, "इस चयन में अभी तक कोई उत्तर नहीं आया।", align="C")
        return bytes(pdf.output())

    usable = pdf.w - pdf.l_margin - pdf.r_margin
    head_style = FontFace(emphasis="BOLD", color=(255, 255, 255), fill_color=(29, 78, 216))

    for title, cols in _pdf_tables(survey):
        # जगह कम हो तो नया पेज (शीर्षक + हेडर अनाथ न रहें)
        if pdf.will_page_break(30):
            pdf.add_page()
        pdf.set_font("Noto", "B", 10)
        pdf.cell(0, 6.5, title, new_x="LMARGIN", new_y="NEXT")

        headers = ["क्र.", "प्रांत"] + [(f.get("short") or f.get("label", "")) for f in cols]
        widths = [9, 30] + [(usable - 39) / max(len(cols), 1)] * len(cols)

        pdf.set_font("Noto", "", 7)
        with pdf.table(col_widths=tuple(widths), text_align="LEFT",
                       line_height=4.0, width=usable,
                       headings_style=head_style, repeat_headings=1) as table:
            hdr = table.row()
            for htxt in headers:
                hdr.cell(htxt)
            for i, r in enumerate(s["rows"], start=1):
                row = table.row()
                row.cell(str(i), align="CENTER")
                row.cell((r["data"].get("prov") or "—").strip() or "—")
                for f in cols:
                    if f.get("show_if") and r["data"].get(f["show_if"]) != f.get("show_if_value"):
                        row.cell("लागू नहीं")
                    elif f.get("type") == "number":
                        n = to_num(r["data"].get(f["id"], ""))
                        row.cell("" if n is None else str(n), align="CENTER")
                    else:
                        row.cell((r["data"].get(f["id"], "") or "—").strip() or "—")

        # ---- आखिरी पंक्ति: कुल (सभी उत्तरों का योग) — संख्यात्मक table में
        if any(f.get("type") == "number" for f in cols):
            totals = []
            for f in cols:
                if f.get("type") == "number":
                    t = sum((to_num(r["data"].get(f["id"], "")) or 0) for r in s["rows"])
                    totals.append(str(int(t)) if float(t).is_integer() else str(round(t, 2)))
                else:
                    totals.append("—")
            pdf.set_font("Noto", "B", 7)
            with pdf.table(col_widths=tuple(widths), text_align="LEFT",
                           line_height=4.2, width=usable,
                           first_row_as_headings=False) as table:
                row = table.row()
                row.cell("कुल", align="CENTER")
                row.cell(f"{len(s['rows'])} उत्तर", align="CENTER")
                for f, t in zip(cols, totals):
                    row.cell(t, align="CENTER" if f.get("type") == "number" else "LEFT")
        pdf.ln(2.5)

    return bytes(pdf.output())


# पुराने PDF लिंक (पीछे-संगतता): /admin/pdf1 → प्रथम भाग, /admin/pdf2 → द्वितीय भाग
@app.route("/admin/pdf1")
def admin_pdf1_compat():
    args = {"survey": "progress"}
    if request.args.get("key"):
        args["key"] = request.args["key"]
    return redirect(url_for("admin_pdf", **args))


@app.route("/admin/pdf2")
def admin_pdf2_compat():
    args = {"survey": "form2"}
    if request.args.get("key"):
        args["key"] = request.args["key"]
    return redirect(url_for("admin_pdf", **args))


@app.route("/admin/pdf")
def admin_pdf():
    """PDF डाउनलोड — चुने फॉर्म + चुने माह की खंड-वार tables"""
    if not is_admin():
        abort(403)
    survey, cfg, month = _sel_survey_month()
    if survey == "kumbh":
        # कुंभ की PDF आचार्य-वार बनती है — सार्वजनिक डाउनलोड पेज पर भेजें
        return redirect(url_for("kumbh_download"))
    try:
        data = build_pdf_bytes(survey, cfg, month)
    except RuntimeError as e:
        return (f"PDF नहीं बन सकी: {e} "
                f"(GitHub पर static/fonts/ की दोनों .ttf फ़ाइलें ज़रूर अपलोड करें)", 500)
    fname = f"{survey}_{_month_slug(month)}_{date.today().isoformat()}.pdf"
    return send_file(io.BytesIO(data), as_attachment=True, download_name=fname,
                     mimetype="application/pdf")


# ---------------------------------------------------------------- कुंभ: आचार्य-वार PDF (सार्वजनिक)
def _mask_mobile(m):
    """सार्वजनिक PDF में मोबाइल छिपाओ: 98••••••21 (config से बंद कर सकते हैं)"""
    m = (m or "").strip()
    if not KUMBH_MASK_MOBILE or len(m) < 6:
        return m or "—"
    return m[:2] + "•" * (len(m) - 4) + m[-2:]


def _kumbh_rows_for(sambhag, jila, acharya):
    out = []
    for r in db_rows(survey="kumbh"):
        d = parse_data(r)
        if (d.get("sambhag"), d.get("jila"), d.get("acharya")) == (sambhag, jila, acharya):
            out.append({"created_at": r["created_at"], "data": d})
    out.sort(key=lambda r: r["data"].get("name", ""))
    return out


@app.route("/kumbh/download")
def kumbh_download():
    """आचार्य स्वयं अपनी पंजीकरण-सूची (PDF) डाउनलोड करें — कैस्केडिंग चयन"""
    cfg = get_survey("kumbh")
    return render_template(
        "kumbh_download.html", cfg=cfg, title=cfg["title"],
        mapping_json=json.dumps(KUMBH_MAPPING, ensure_ascii=False),
        mask_on=KUMBH_MASK_MOBILE, **org_ctx())


@app.route("/kumbh/pdf")
def kumbh_pdf():
    """चुने आचार्य के पंजीकरणों की PDF (क्रमांक/नाम/पद/केन्द्र/स्थान/मोबाइल)"""
    sambhag = (request.args.get("sambhag") or "").strip()
    jila = (request.args.get("jila") or "").strip()
    acharya = (request.args.get("acharya") or "").strip()
    if sambhag not in KUMBH_MAPPING \
            or jila not in KUMBH_MAPPING.get(sambhag, {}) \
            or acharya not in KUMBH_MAPPING.get(sambhag, {}).get(jila, []):
        return ("कृपया डाउनलोड पेज पर सूची से संभाग, जिला एवं आचार्य चुनें।", 400)

    rows = _kumbh_rows_for(sambhag, jila, acharya)

    if FPDF is None:
        return ("PDF लाइब्रेरी उपलब्ध नहीं — requirements.txt अपडेट करें", 500)
    reg = os.path.join(FONTS_DIR, "NotoSansDevanagari-Regular.ttf")
    bold = os.path.join(FONTS_DIR, "NotoSansDevanagari-Bold.ttf")
    if not (os.path.exists(reg) and os.path.exists(bold)):
        return ("static/fonts/ में हिंदी फ़ॉन्ट फ़ाइलें नहीं मिलीं", 500)

    # portrait — एक पेज पर ज़्यादा पंक्तियाँ (लंबी सूचियों में कम पेज)
    pdf = FPDF(orientation="P", format="A4")
    pdf.set_auto_page_break(True, margin=10)
    pdf.set_margins(10, 10, 10)
    pdf.add_font("Noto", "", reg)
    pdf.add_font("Noto", "B", bold)
    try:
        pdf.set_text_shaping(True)
    except Exception as e:
        print("PDF shaping unavailable:", e)

    pdf.add_page()
    pdf.set_font("Noto", "B", 14)
    pdf.cell(0, 8, "कुंभ पंजीकरण फॉर्म - 2027", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.set_font("Noto", "", 10)
    pdf.cell(0, 6.5, f"संभाग: {sambhag}   •   जिला: {jila}", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.cell(0, 6.5, f"आचार्य: {acharya}", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.cell(0, 6.5, f"कुल पंजीकरण: {len(rows)}   •   निर्यात तिथि: {date.today().strftime('%d/%m/%Y')}",
             new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.ln(2.5)

    if not rows:
        pdf.set_font("Noto", "", 12)
        pdf.cell(0, 10, "इस आचार्य के अंतर्गत अभी कोई पंजीकरण दर्ज नहीं हुआ।", align="C")
        return bytes(pdf.output())

    usable = pdf.w - pdf.l_margin - pdf.r_margin
    widths = (10, 48, 24, 48, 32, usable - 162)
    headers = ("क्र.", "प्रतिभागी का नाम", "पद", "प्र०वि० केन्द्र का नाम", "स्थान", "मोबाइल")
    head_style = FontFace(emphasis="BOLD", color=(255, 255, 255), fill_color=(194, 65, 12))

    pdf.set_font("Noto", "", 8)
    with pdf.table(col_widths=widths, text_align="LEFT", line_height=4.6,
                   width=usable, headings_style=head_style, repeat_headings=1) as table:
        hdr = table.row()
        for htxt in headers:
            hdr.cell(htxt)
        for i, r in enumerate(rows, start=1):
            d = r["data"]
            row = table.row()
            row.cell(str(i), align="CENTER")
            row.cell((d.get("name") or "—").strip() or "—")
            row.cell((d.get("pad") or "—").strip() or "—")
            row.cell((d.get("kendra") or "—").strip() or "—")
            row.cell((d.get("sthan") or "—").strip() or "—")
            row.cell(_mask_mobile(d.get("mobile", "")), align="CENTER")

    data = bytes(pdf.output())
    # ASCII फ़ाइलनाम — पुराने फ़ोन/डाउनलोड-मैनेजर भी सही संभाल लें
    fname = f"kumbh_panjikaran_suchi_{date.today().isoformat()}.pdf"
    return send_file(io.BytesIO(data), as_attachment=True,
                     download_name=fname, mimetype="application/pdf")


# ---------------------------------------------------------------- रन
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    app.run(host="0.0.0.0", port=port, debug=False)
