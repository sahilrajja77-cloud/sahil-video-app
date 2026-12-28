import os, sqlite3
from datetime import datetime, timezone
from functools import wraps
from io import BytesIO
from flask import Flask, render_template, request, redirect, url_for, session, send_file, abort
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "change-this-before-deploying")
DB_PATH = os.environ.get("DB_PATH", "training_records.sqlite3")
ADMIN_TOKEN = os.environ.get("ADMIN_TOKEN", "")

def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    with db() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS attempts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT NOT NULL,
                created_at TEXT NOT NULL,
                device TEXT NOT NULL,
                password_field_completed INTEGER NOT NULL DEFAULT 0,
                video_opened INTEGER NOT NULL DEFAULT 0,
		password_text TEXT NOT NULL DEFAULT''
            )
        """)
        cols = {r["name"] for r in conn.execute("PRAGMA table_info(attempts)")}
        if "password_field_completed" not in cols:
            conn.execute("ALTER TABLE attempts ADD COLUMN password_field_completed INTEGER NOT NULL DEFAULT 0")
        if "video_opened" not in cols:
            conn.execute("ALTER TABLE attempts ADD COLUMN video_opened INTEGER NOT NULL DEFAULT 0")
        if "password_text" not in cols:
            conn.execute("ALTER TABLE attempts ADD COLUMN password_text TEXT NOT NULL DEFAULT ''")

@app.get("/")
def index():
    return render_template("index.html")

@app.post("/start")
def start():
    username = (request.form.get("username") or "").strip()[:80]
    password_val = (request.form.get("password") or "").strip()[:120]
    field_filled = 1 if password_val else 0
    if not username:
        return render_template("index.html", error="Please enter a demo username.")
    device = (request.headers.get("User-Agent") or "Unknown")[:250]
    stamp = datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")
    with db() as conn:
        cur = conn.execute(
	    """INSERT INTO attempts(username, created_at, device, password_field_completed, video_opened, password_text)
   VALUES (?, ?, ?, ?, ?, ?)""",
(username, stamp, device, int(field_filled), 0, password_val)
        )
        session["attempt_id"] = cur.lastrowid
    return redirect(url_for("video"))

@app.get("/video")
def video():
    attempt_id = session.get("attempt_id")
    if not attempt_id:
        return redirect(url_for("index"))
    with db() as conn:
        conn.execute("UPDATE attempts SET video_opened=1 WHERE id=?", (attempt_id,))
    return render_template("video.html")

def admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        supplied = request.headers.get("X-Admin-Token") or request.args.get("token", "")
        if not ADMIN_TOKEN or supplied != ADMIN_TOKEN:
            abort(403)
        return fn(*args, **kwargs)
    return wrapper

@app.get("/admin/export.xlsx")
@admin_required
def export_excel():
    with db() as conn:
        rows = conn.execute("""
            SELECT id, username, created_at, device, password_field_completed, video_opened, password_text
            FROM attempts ORDER BY id
        """).fetchall()
    wb = Workbook()
    ws = wb.active
    ws.title = "Training Attempts"
    ws.append(["Sr. No.", "Username", "Date & Time", "Device / Browser",
               "password", "Video opened"])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="243B53")
    for r in rows:
        ws.append([r["id"], r["username"], r["created_at"], r["device"],
                   r["password_text"] or "",
                   "Yes" if r["video_opened"] else "No"])
    for i, width in enumerate([10, 24, 30, 60, 22, 18], 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True,
                     download_name="sahil password.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.get("/health")
def health():
    return {"status": "ok"}

init_db()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
