
import os, json, uuid, io, re, threading
from datetime import datetime, date, timedelta
from urllib.parse import urlencode
from functools import wraps
from dotenv import load_dotenv
from flask import (Flask, render_template, request, redirect,
                   url_for, session, flash, jsonify, send_file)
from werkzeug.security import generate_password_hash, check_password_hash
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openai import OpenAI

import db
import attachments
import import_todos
from import_projects import import_projects as parse_projects_workbook
from import_daily_log import import_daily_logs

load_dotenv()

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "reporthub-secret-2026")
# Sign users out after 30 minutes of inactivity (timer resets on every request)
IDLE_TIMEOUT_MINUTES = 30
app.permanent_session_lifetime = timedelta(minutes=IDLE_TIMEOUT_MINUTES)

db.init_db()

PROJECT_STATUSES = ["Not Started", "In Progress", "Completed"]
CHANGE_TYPES  = ["Behaviour Rule", "Instruction Update", "New Feature",
                 "Knowledge Base", "Greeting Update", "Bug Fix", "Other"]
CHANGE_STATUSES = ["Live", "Pending Review", "Reverted"]
TODO_PRIORITIES = ["Immediate", "High", "Medium", "Low"]

OPENAI_API_KEY = os.environ.get("OPENAI_API_KEY", "")
openai_client = OpenAI(api_key=OPENAI_API_KEY) if OPENAI_API_KEY else None

GENERATE_MODES = {
    "standard":   "Write it the way a real person writes a quick work update: plain, direct, human, professional.",
    "fluency":    "Prioritize smooth, natural sentence flow with sentence structure that varies a little bullet to bullet. Still plain, direct, human, professional.",
    "humanize":   "Make it sound like a real person casually recapping their day to their manager: relaxed but professional, contractions are fine, avoid stiff corporate phrasing entirely.",
    "formal":     "Use a formal, polished register suitable for a status report to senior leadership: full professional vocabulary, no contractions, no casual phrasing.",
    "simple":     "Use short, simple sentences and plain everyday words. Avoid jargon and complex phrasing so it reads instantly.",
    "creative":   "Use varied, engaging phrasing and word choice bullet to bullet while staying accurate and professional, avoid sounding templated or repetitive.",
    "expressive": "Use vivid, energetic language that conveys initiative and impact, favor strong active verbs, while staying accurate, truthful, and professional, avoid sounding flat or robotic.",
    "expand":     "Write it the way a real person writes a work update: plain, direct, human, professional. For each bullet, add 2 to 3 sentences of relevant context, likely impact, or reasonable next steps implied by the note, without inventing facts the note doesn't imply.",
    "shorten":    "Write it the way a real person writes a quick work update: plain, direct, human, professional. Strip every bullet down to the essential fact only, no elaboration beyond what the note already says.",
}

# ── Data helpers ───────────────────────────────────────────────────────────────
load_roster    = db.load_roster
save_roster    = db.save_roster
load_reports   = db.load_reports
save_reports   = db.save_reports
load_projects  = db.load_projects
save_projects  = db.save_projects
load_changes   = db.load_changes
save_changes   = db.save_changes
load_todos     = db.load_todos
save_todos     = db.save_todos

def try_parse_date(value):
    if not value:
        return None
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except (ValueError, TypeError):
        return None

WORK_START_HOUR = 9
WORK_END_HOUR   = 17
WORK_HOURS_PER_DAY = WORK_END_HOUR - WORK_START_HOUR

def parse_duration(raw):
    raw = (raw or "").strip()
    try:
        return float(raw) if raw else None
    except ValueError:
        return None

def try_parse_time(value):
    try:
        return datetime.strptime(value, "%H:%M").time()
    except (ValueError, TypeError):
        return None

def pretty_time(hhmm):
    t = try_parse_time(hhmm) if hhmm else None
    if not t:
        return None
    hour12 = t.hour % 12 or 12
    period = "AM" if t.hour < 12 else "PM"
    return f"{hour12}:{t.minute:02d} {period}"

def add_business_hours(date_str, time_str, duration_hours):
    """Add duration_hours of effort to a start date/time, confined to the
    9am-5pm working window — time that would run past 5pm rolls over to
    9am the next day rather than into the evening."""
    d = try_parse_date(date_str)
    if not d or duration_hours is None:
        return None, None
    t = try_parse_time(time_str) or datetime.strptime(f"{WORK_START_HOUR:02d}:00", "%H:%M").time()

    work_start_min = WORK_START_HOUR * 60
    work_end_min   = WORK_END_HOUR * 60
    cur_min = t.hour * 60 + t.minute
    if cur_min < work_start_min:
        cur_min = work_start_min
    elif cur_min >= work_end_min:
        d += timedelta(days=1)
        cur_min = work_start_min

    remaining = round(duration_hours * 60)
    while remaining > 0:
        left_today = work_end_min - cur_min
        if remaining <= left_today:
            cur_min += remaining
            remaining = 0
        else:
            remaining -= left_today
            d += timedelta(days=1)
            cur_min = work_start_min

    return d.isoformat(), f"{cur_min // 60:02d}:{cur_min % 60:02d}"

def days_between(start_str, end_str):
    a, b = try_parse_date(start_str), try_parse_date(end_str)
    return (b - a).days if a and b else None

def business_hours_between(start_date_str, start_time_str, end_date_str, end_time_str=None):
    """Working hours elapsed between a start date/time and an end date/time,
    confined to the 9am-5pm window each day (weekends count as full days,
    same as add_business_hours). End time defaults to 5pm — completion is
    only tracked by date, not time of day."""
    a, b = try_parse_date(start_date_str), try_parse_date(end_date_str)
    if not a or not b or b < a:
        return None
    work_start_min = WORK_START_HOUR * 60
    work_end_min   = WORK_END_HOUR * 60

    st = try_parse_time(start_time_str) or datetime.strptime(f"{WORK_START_HOUR:02d}:00", "%H:%M").time()
    start_min = min(max(st.hour * 60 + st.minute, work_start_min), work_end_min)
    et = try_parse_time(end_time_str) or datetime.strptime(f"{WORK_END_HOUR:02d}:00", "%H:%M").time()
    end_min = min(max(et.hour * 60 + et.minute, work_start_min), work_end_min)

    if a == b:
        return max(0, end_min - start_min) / 60
    full_days_between = (b - a).days - 1
    total_min = (work_end_min - start_min) + max(0, full_days_between) * WORK_HOURS_PER_DAY * 60 + (end_min - work_start_min)
    return round(total_min / 60, 2)

def project_status_badge(status):
    return {"Completed": "completed", "In Progress": "inprogress",
            "Not Started": "notstarted"}.get(status, "notstarted")

def change_status_badge(status):
    return {"Live": "live", "Pending Review": "pendingreview",
            "Reverted": "reverted"}.get(status, "live")

def priority_badge(priority):
    return {"Immediate": "immediate", "High": "high",
            "Medium": "medium", "Low": "low"}.get(priority, "none")

# A distinct colour per project so each one is easy to tell apart at a glance.
# Curated to be well-separated around the wheel; keyed off the RD-### number so
# a project always keeps the same colour (adding/removing projects never
# reshuffles the others). Falls back to a stable char-sum for non-RD ids.
_PROJECT_PALETTE = [
    "#E11D48", "#F97316", "#F59E0B", "#CA8A04", "#65A30D",
    "#16A34A", "#059669", "#0D9488", "#0891B2", "#0284C7",
    "#2563EB", "#4F46E5", "#7C3AED", "#9333EA", "#C026D3",
    "#DB2777", "#BE123C", "#B45309", "#0E7490", "#475569",
]

def _hsl_to_hex(h, s, l):
    c = (1 - abs(2 * l - 1)) * s
    x = c * (1 - abs((h / 60) % 2 - 1))
    m = l - c / 2
    r, g, b = [(c, x, 0), (x, c, 0), (0, c, x),
               (0, x, c), (x, 0, c), (c, 0, x)][int(h // 60) % 6]
    return "#%02X%02X%02X" % (round((r + m) * 255),
                              round((g + m) * 255), round((b + m) * 255))

def project_color(project_id):
    pid = str(project_id or "")
    m = re.search(r"(\d+)", pid)
    idx = int(m.group(1)) - 1 if m else sum(ord(c) for c in pid)
    if idx < len(_PROJECT_PALETTE):
        return _PROJECT_PALETTE[idx]
    # Beyond the curated palette: generate a fresh, well-spread hue so every
    # project keeps its own distinct colour no matter how many there are.
    hue = (idx * 137.508) % 360          # golden-angle spacing
    return _hsl_to_hex(hue, 0.62, 0.42)

def project_ink(project_id):
    """Readable text colour (dark or white) for text placed on a project's
    colour, chosen by the colour's perceived brightness (YIQ)."""
    h = project_color(project_id).lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    yiq = (r * 299 + g * 587 + b * 114) / 1000
    return "#0F172A" if yiq >= 150 else "#FFFFFF"

def project_tint(project_id, f=0.15):
    """A soft, opaque pastel of the project's colour (mixed with white) — mild
    enough to fill a whole row behind dark text while staying distinct."""
    h = project_color(project_id).lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    r = round(r * f + 255 * (1 - f))
    g = round(g * f + 255 * (1 - f))
    b = round(b * f + 255 * (1 - f))
    return "#%02X%02X%02X" % (r, g, b)

def parse_hours(raw):
    raw = (raw or "").strip()
    try:
        return float(raw) if raw else None
    except ValueError:
        return None

def split_assignees(raw):
    """A to-do's assignee field holds one or more names, comma-separated."""
    return [n.strip() for n in (raw or "").split(",") if n.strip()]

def form_assignees():
    """Join the ticked team members from the to-do form, keeping order and dropping repeats."""
    names = []
    for n in request.form.getlist("assignee"):
        n = n.strip()
        if n and n not in names:
            names.append(n)
    return ", ".join(names)

def today_key():
    return date.today().isoformat()

def pretty_date(key):
    d = datetime.strptime(key, "%Y-%m-%d")
    return d.strftime("%A, %d %B %Y")

def week_dates(monday_str):
    monday = datetime.strptime(monday_str, "%Y-%m-%d").date()
    return [(monday + timedelta(days=i)).isoformat() for i in range(7)]

def get_monday(d=None):
    d = d or date.today()
    return (d - timedelta(days=d.weekday())).isoformat()

def get_recent_reports(name, before_date, limit=None):
    reports = load_reports()
    mine = sorted(
        [r for r in reports
         if r["name"]==name and r["status"]=="submitted" and r["date"] < before_date],
        key=lambda x: x["date"], reverse=True
    )
    return mine if limit is None else mine[:limit]

def secondary_owners_from_form():
    """Secondary owners can be several people, but never the Primary Owner."""
    primary = request.form.get("owner", "").strip().lower()
    seen, out = set(), []
    for n in request.form.getlist("secondary_owner"):
        n = n.strip()
        if n and n.lower() != primary and n.lower() not in seen:
            seen.add(n.lower()); out.append(n)
    return ", ".join(out)

def page_info(total, per_page=15, param="page"):
    """Pagination details for the current request (?page=N), keeping every
    other filter in the address."""
    pages = max(1, -(-total // per_page))
    try:
        page = int(request.args.get(param, 1))
    except (TypeError, ValueError):
        page = 1
    page = min(max(page, 1), pages)
    def url(n):
        args = request.args.to_dict()
        args[param] = n
        return request.path + "?" + urlencode(args)
    shown = sorted({1, pages, page - 1, page, page + 1} & set(range(1, pages + 1)))
    window, prev = [], 0
    for n in shown:
        if n - prev > 1:
            window.append(None)
        window.append(n)
        prev = n
    offset = (page - 1) * per_page
    return {"page": page, "pages": pages, "total": total, "per_page": per_page, "offset": offset,
            "start": offset + 1 if total else 0, "end": min(offset + per_page, total),
            "url": url, "window": window}

def paginate(items, per_page=15, param="page"):
    pg = page_info(len(items), per_page, param)
    return items[pg["offset"]:pg["offset"] + per_page], pg

DISABLED_MSG = "This account has been disabled. Contact an administrator."

def active_roster(roster):
    """People who can still use the system (not disabled)."""
    return [m for m in roster if not m.get("disabled")]

def today_submission_status(roster, reports):
    tk = today_key()
    # Disabled people are not expected to submit, so they never show as pending.
    pending_roster = active_roster(roster)
    submitted_names = {r["name"] for r in reports
                       if r["date"]==tk and r["status"]=="submitted"}
    pending_today   = [m for m in pending_roster if m["name"] not in submitted_names]
    submitted_today = sorted(
        [r for r in reports if r["date"]==tk and r["status"]=="submitted"],
        key=lambda x: [m["name"] for m in roster].index(x["name"])
        if x["name"] in [m["name"] for m in roster] else 999
    )
    return pending_today, submitted_today

# ── Auth ───────────────────────────────────────────────────────────────────────
def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if "user" not in session:
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated

def admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if "user" not in session or session["user"].get("role") != "admin":
            flash("Admin access required.", "error")
            return redirect(url_for("dashboard"))
        return f(*args, **kwargs)
    return decorated

@app.before_request
def block_disabled_users():
    """Disabling takes effect immediately: a signed-in user who has since been
    disabled (or removed) is signed out on their very next request."""
    if "user" not in session or request.endpoint in (None, "static"):
        return
    me = next((m for m in load_roster() if m["id"] == session["user"].get("id")), None)
    if me is None or me.get("disabled"):
        was_disabled = me is not None
        session.clear()
        if was_disabled:
            flash(DISABLED_MSG, "error")
        return redirect(url_for("login"))

# ── Routes ─────────────────────────────────────────────────────────────────────
@app.route("/", methods=["GET", "POST"])
def login():
    if "user" in session:
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        identifier = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        roster = load_roster()
        member = None
        if identifier:
            member = next((m for m in roster if
                            m.get("username", "").lower() == identifier.lower() or
                            (m.get("email") or "").lower() == identifier.lower()), None)
        if not member:
            flash("Invalid username or password.", "error")
        elif not member.get("password_hash"):
            flash("This account hasn't been activated yet. Ask your admin to set a password.", "error")
        elif not check_password_hash(member["password_hash"], password):
            flash("Invalid username or password.", "error")
        elif member.get("disabled"):
            # Only shown once the password is right, so the message can't be used
            # to find out which usernames exist.
            db.log_audit(member["name"], "Blocked sign-in (account disabled)")
            flash(DISABLED_MSG, "error")
        else:
            session["user"] = {k: v for k, v in member.items() if k != "password_hash"}
            db.log_audit(member["name"], "Logged in")
            session.permanent = True
            session["just_logged_in"] = True
            return redirect(url_for("dashboard"))
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/dashboard")
@login_required
def dashboard():
    roster   = load_roster()
    reports  = load_reports()
    projects = load_projects()
    changes  = load_changes()
    project_names = {p["id"]: p["name"] for p in projects}

    total = len(projects)
    completed   = sum(1 for p in projects if p["status"]=="Completed")
    in_progress = sum(1 for p in projects if p["status"]=="In Progress")
    not_started = sum(1 for p in projects if p["status"]=="Not Started")
    avg_percent = round(sum(p["percent_complete"] for p in projects)/total) if total else 0

    today = date.today()
    upcoming = []
    for p in projects:
        d = try_parse_date(p["deadline"])
        if d:
            upcoming.append({**p, "deadline_date": d, "overdue": d < today and p["status"]!="Completed"})
    upcoming.sort(key=lambda p: p["deadline_date"])

    recent_changes = sorted(changes, key=lambda c: c["added_at"], reverse=True)[:15]
    for c in recent_changes:
        c["project_name"] = project_names.get(c["project_id"], "Unknown project")

    pending_today, submitted_today = today_submission_status(roster, reports)
    # Only ask "pick up where you left off?" right after signing in
    just_logged_in = session.pop("just_logged_in", False)

    projects_page, pg = paginate(projects, 10)
    return render_template("dashboard.html",
        just_logged_in=just_logged_in, pg=pg,
        projects=projects_page, total=total, completed=completed, in_progress=in_progress,
        not_started=not_started, avg_percent=avg_percent, upcoming=upcoming,
        recent_changes=recent_changes, pending_today=pending_today,
        submitted_today=submitted_today, project_status_badge=project_status_badge,
        change_status_badge=change_status_badge, today_pretty=pretty_date(today_key()))

@app.route("/today", methods=["GET", "POST"])
@login_required
def today():
    user    = session["user"]
    reports = load_reports()
    tk      = today_key()
    existing = next((r for r in reports if r["name"]==user["name"] and r["date"]==tk), None)
    return render_template("today.html", user=user, existing=existing,
                           today_pretty=pretty_date(tk))

@app.route("/save-report", methods=["POST"])
@login_required
def save_report():
    user     = session["user"]
    reports  = load_reports()
    tk       = today_key()
    raw_work    = request.form.get("raw_work","").strip()
    raw_pending = request.form.get("raw_pending","").strip()
    generated   = request.form.get("generated","").strip()
    status      = request.form.get("status","draft")
    idx = next((i for i,r in enumerate(reports)
                if r["name"]==user["name"] and r["date"]==tk), None)
    entry = {
        "id":           reports[idx]["id"] if idx is not None else str(uuid.uuid4())[:8],
        "name":         user["name"],
        "date":         tk,
        "raw_work":     raw_work,
        "raw_pending":  raw_pending,
        "generated":    generated,
        "status":       status,
        "submitted_at": datetime.now().isoformat() if status=="submitted" else None,
    }
    if idx is not None: reports[idx] = entry
    else:               reports.append(entry)
    save_reports(reports)
    db.log_audit(user["name"], "Submitted daily report" if status=="submitted" else "Saved draft report",
                 f"{tk}")
    flash("Submitted!" if status=="submitted" else "Saved as draft.", "success")
    return redirect(url_for("today"))

@app.route("/generate", methods=["POST"])
@login_required
def generate():
    user        = session["user"]
    raw_work    = request.json.get("raw_work","").strip()
    raw_pending = request.json.get("raw_pending","").strip()
    mode        = request.json.get("mode","standard").strip().lower()
    if mode not in GENERATE_MODES:
        mode = "standard"
    if not raw_work:
        return jsonify({"error": "Add a note on what you worked on first."}), 400
    if not openai_client:
        return jsonify({"error": "API key not configured."}), 500

    past = get_recent_reports(user["name"], today_key())
    past_context = "\n\n".join(
        f"{pretty_date(r['date'])}: {r.get('generated') or r.get('raw_work','')}" for r in past
    ) or "none"

    if mode == "expand":
        length_rule = ('Each bullet starts with "- ", first person, past tense. Use as many bullets as the '
                        "notes actually support, usually 3-6.")
    elif mode == "shorten":
        length_rule = ('Each bullet starts with "- ", first person, past tense, as short as possible while '
                        "still being clear, ideally under 12 words. Combine closely related notes into one "
                        "bullet instead of splitting them.")
    else:
        length_rule = ('Each bullet starts with "- ", is one line, first person, past tense. Use as many '
                        "bullets as the notes actually support, usually 3-6, don't pad with filler.")

    prompt = f"""You are turning a team member's rough end-of-day notes into a daily work update for their manager. {GENERATE_MODES[mode]} No AI phrases like 'I successfully accomplished', 'delved into', 'leveraged', or corporate filler.

Format: a short bullet list. {length_rule}

The notes are often very brief, sometimes just a few words per task, because the person is jotting them down quickly at the end of the day. Turn each note into a fuller, clearer bullet using reasonable professional detail and context, but only elaborate on what's actually implied by the note, never invent tasks, names, or outcomes that aren't there. Use the person's full report history below to understand shorthand references, recurring names, cases, or threads, especially when today's notes are vague, abbreviated, or unclear on their own, do not copy or repeat this history's content into today's bullets.

Full report history from {user['name']}, oldest context, do not repeat or summarize these:
{past_context}

Date: {pretty_date(today_key())}

Notes on what was done today:
{raw_work}

Notes on what's pending:
{raw_pending or 'none'}

If there is anything pending, add it as one extra bullet at the end (e.g. "Still waiting on..." / "Need to follow up on..."). Never use an em dash, use a period, comma, or colon instead. Reply with ONLY the finished bullet list, no preamble, no headers, no quotation marks, no markdown besides the leading "- " on each line."""
    try:
        max_tokens = {"expand": 900, "shorten": 250}.get(mode, 500)
        resp = openai_client.chat.completions.create(
            model="gpt-4o-mini",
            max_tokens=max_tokens,
            messages=[{"role": "user", "content": prompt}],
        )
        text = (resp.choices[0].message.content or "").strip()
        if not text:
            return jsonify({"error": "The model returned an empty response, try again."}), 502
        return jsonify({"text": text})
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/transcribe", methods=["POST"])
@login_required
def transcribe():
    if not openai_client:
        return jsonify({"error": "API key not configured."}), 500
    audio_file = request.files.get("audio")
    if not audio_file or audio_file.filename == "":
        return jsonify({"error": "No audio received."}), 400
    try:
        audio_buf = io.BytesIO(audio_file.read())
        audio_buf.name = "note.webm"
        resp = openai_client.audio.transcriptions.create(
            model="whisper-1",
            file=audio_buf,
        )
        text = (resp.text or "").strip()
        if not text:
            return jsonify({"error": "Couldn't make out any speech, try again."}), 502
        return jsonify({"text": text})
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/reports/<report_id>/edit", methods=["GET", "POST"])
@login_required
def report_edit(report_id):
    user     = session["user"]
    is_admin = user.get("role") == "admin"
    reports  = load_reports()
    idx = next((i for i,r in enumerate(reports) if r["id"]==report_id), None)
    if idx is None:
        flash("Report not found.", "error")
        return redirect(url_for("my_reports"))
    is_own = reports[idx]["name"] == user["name"]
    if not is_own and not is_admin:
        flash("You can only edit your own reports.", "error")
        return redirect(url_for("my_reports"))
    back_endpoint = "my_reports" if is_own else "admin_reports"
    back_args = {} if is_own else {"member": reports[idx]["name"]}
    if request.method == "POST":
        reports[idx].update({
            "raw_work":    request.form.get("raw_work","").strip(),
            "raw_pending": request.form.get("raw_pending","").strip(),
            "generated":   request.form.get("generated","").strip(),
        })
        if not is_own:
            reports[idx]["edited_by"] = user["name"]
            reports[idx]["edited_at"] = datetime.now().isoformat()
        save_reports(reports)
        detail = reports[idx]["date"] if is_own else f"{reports[idx]['name']}'s report, {reports[idx]['date']}"
        db.log_audit(user["name"], "Edited report", detail)
        flash("Report updated.", "success")
        return redirect(url_for(back_endpoint, **back_args))
    return render_template("report_edit.html", report=reports[idx], pretty_date=pretty_date,
                           is_own=is_own, back_endpoint=back_endpoint, back_args=back_args)

@app.route("/team/reports")
@login_required
@admin_required
def admin_reports():
    roster  = load_roster()
    reports = load_reports()
    member  = request.args.get("member", roster[0]["name"] if roster else "")
    mine    = sorted([r for r in reports if r["name"]==member],
                     key=lambda x: x["date"], reverse=True)
    mine, pg = paginate(mine, 10)
    return render_template("admin_reports.html", roster=roster, member=member, pg=pg,
                           reports=mine, pretty_date=pretty_date, today_key=today_key())

@app.route("/team/log-report", methods=["POST"])
@login_required
def log_report():
    user        = session["user"]
    is_admin    = user.get("role") == "admin"
    roster      = load_roster()
    # Only the Team > Reports form sends a "member" field, and only an admin's
    # is honoured. The My Reports form sends none, so anyone (admin included)
    # using it logs under their own name, and no one else can backfill a
    # report as someone else.
    on_behalf   = is_admin and "member" in request.form
    if on_behalf:
        member_name = request.form.get("member", "").strip()
    else:
        # Look the user up again by username so a rename since login still
        # matches the roster.
        me = next((m for m in roster if m.get("username") and
                   m.get("username") == user.get("username")), None)
        member_name = me["name"] if me else user["name"]
    report_date = request.form.get("date", "").strip()
    raw_work    = request.form.get("raw_work", "").strip()
    raw_pending = request.form.get("raw_pending", "").strip()

    back_endpoint = "admin_reports" if on_behalf else "my_reports"
    back_args     = {"member": member_name} if on_behalf else {}

    if not any(m["name"] == member_name for m in roster):
        flash("Member not found.", "error")
        return redirect(url_for(back_endpoint, **back_args))
    if any(m["name"] == member_name and m.get("disabled") for m in roster):
        flash(f"{member_name}'s account is disabled. Re-enable it before logging a report for them.", "error")
        return redirect(url_for(back_endpoint, **back_args))

    parsed = try_parse_date(report_date)
    if not parsed:
        flash("Enter a valid date.", "error")
        return redirect(url_for(back_endpoint, **back_args))
    if parsed > date.today():
        flash("Can't log a report for a future date.", "error")
        return redirect(url_for(back_endpoint, **back_args))
    if not raw_work:
        flash("Add the report text before logging it.", "error")
        return redirect(url_for(back_endpoint, **back_args))

    reports = load_reports()
    existing = next((r for r in reports if r["name"]==member_name and r["date"]==report_date), None)
    if existing:
        whose = f"{member_name} already has" if on_behalf else "You already have"
        flash(f"{whose} a report for {pretty_date(report_date)}. Edit it instead.", "error")
        return redirect(url_for("report_edit", report_id=existing["id"]))

    now = datetime.now().isoformat()
    reports.append({
        "id":           str(uuid.uuid4())[:8],
        "name":         member_name,
        "date":         report_date,
        "raw_work":     raw_work,
        "raw_pending":  raw_pending,
        "generated":    "",
        "status":       "submitted",
        "submitted_at": now,
        "logged_by":    user["name"],
        "logged_at":    now,
    })
    save_reports(reports)
    if on_behalf:
        db.log_audit(user["name"], "Logged past report", f"for {member_name}, {report_date}")
        flash(f"Logged {pretty_date(report_date)}'s report for {member_name}.", "success")
    else:
        db.log_audit(user["name"], "Logged past report", report_date)
        flash(f"Logged {pretty_date(report_date)}'s report.", "success")
    return redirect(url_for(back_endpoint, **back_args))

@app.route("/my-reports")
@login_required
def my_reports():
    user    = session["user"]
    reports = load_reports()
    mine    = sorted([r for r in reports if r["name"]==user["name"]],
                     key=lambda x: x["date"], reverse=True)
    submitted_count = sum(1 for r in mine if r["status"] == "submitted")
    mine, pg = paginate(mine, 10)
    return render_template("my_reports.html", user=user, reports=mine, pg=pg, submitted_count=submitted_count,
                           pretty_date=pretty_date, today_key=today_key())

@app.route("/download-my-reports")
@login_required
def download_my_reports():
    user    = session["user"]
    reports = load_reports()
    mine    = sorted([r for r in reports
                      if r["name"]==user["name"] and r["status"]=="submitted"],
                     key=lambda x: x["date"])
    wb = Workbook()
    ws = wb.active
    ws.title = "My Reports"
    ws.append(["Date","Report","Status"])
    for r in mine:
        ws.append([pretty_date(r["date"]), r.get("generated") or r.get("raw_work",""), r["status"]])
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 80
    ws.column_dimensions["C"].width = 12
    buf = io.BytesIO()
    wb.save(buf); buf.seek(0)
    return send_file(buf, download_name=f"{user['name']}_reports.xlsx", as_attachment=True,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/projects")
@login_required
def projects_list():
    projects = load_projects()
    status_filter = request.args.get("status", "")
    if status_filter:
        projects = [p for p in projects if p["status"]==status_filter]
    in_progress_count = sum(1 for p in projects if p["status"] == "In Progress")
    projects, pg = paginate(projects, 8)
    return render_template("projects.html", projects=projects, pg=pg, in_progress_count=in_progress_count,
                           status_filter=status_filter,
                           statuses=PROJECT_STATUSES, project_status_badge=project_status_badge)

@app.route("/projects/new", methods=["GET", "POST"])
@login_required
@admin_required
def project_new():
    if request.method == "POST":
        projects = load_projects()
        project_id = request.form.get("id", "").strip()
        if not project_id:
            flash("Project ID is required.", "error")
            return redirect(url_for("project_new"))
        if any(p["id"]==project_id for p in projects):
            flash(f"Project ID {project_id} already exists.", "error")
            return redirect(url_for("project_new"))
        now = datetime.now().isoformat()
        projects.append({
            "id": project_id,
            "name": request.form.get("name","").strip(),
            "description": request.form.get("description","").strip(),
            "owner": request.form.get("owner","").strip(),
            "secondary_owner": secondary_owners_from_form(),
            "progress_summary": request.form.get("progress_summary","").strip(),
            "status": request.form.get("status","Not Started"),
            "percent_complete": int(request.form.get("percent_complete") or 0),
            "start_date": request.form.get("start_date","").strip(),
            "deadline": request.form.get("deadline","").strip(),
            "risks": request.form.get("risks","").strip(),
            "next_action": request.form.get("next_action","").strip(),
            "kpi": request.form.get("kpi","").strip(),
            "created_at": now,
            "updated_at": now,
        })
        save_projects(projects)
        db.log_audit(session["user"]["name"], "Added project", f"{project_id} ({projects[-1]['name']})")
        flash(f"Project {project_id} added.", "success")
        return redirect(url_for("projects_list"))
    return render_template("project_form.html", project=None, statuses=PROJECT_STATUSES,
                           owner_names=[m["name"] for m in active_roster(load_roster())])

@app.route("/projects/<project_id>")
@login_required
def project_detail(project_id):
    projects = load_projects()
    project = next((p for p in projects if p["id"]==project_id), None)
    if not project:
        flash("Project not found.", "error")
        return redirect(url_for("projects_list"))
    changes = sorted(
        [c for c in load_changes() if c["project_id"]==project_id],
        key=lambda c: c["added_at"], reverse=True
    )
    flowcharts = with_type_labels(db.list_attachments("flowchart", project_id))
    return render_template("project_detail.html", project=project, changes=changes,
                           flowcharts=flowcharts, values=session.pop("attach_values", None),
                           project_status_badge=project_status_badge,
                           change_status_badge=change_status_badge)

@app.route("/projects/<project_id>/edit", methods=["GET", "POST"])
@login_required
@admin_required
def project_edit(project_id):
    projects = load_projects()
    idx = next((i for i,p in enumerate(projects) if p["id"]==project_id), None)
    if idx is None:
        flash("Project not found.", "error")
        return redirect(url_for("projects_list"))
    if request.method == "POST":
        new_id = request.form.get("id","").strip()
        if not new_id:
            flash("Project ID is required.", "error")
            return redirect(url_for("project_edit", project_id=project_id))
        if new_id != project_id and any(p["id"]==new_id for p in projects):
            flash(f"Project ID {new_id} already exists.", "error")
            return redirect(url_for("project_edit", project_id=project_id))
        p = projects[idx]
        p.update({
            "id": new_id,
            "name": request.form.get("name","").strip(),
            "description": request.form.get("description","").strip(),
            "owner": request.form.get("owner","").strip(),
            "secondary_owner": secondary_owners_from_form(),
            "progress_summary": request.form.get("progress_summary","").strip(),
            "status": request.form.get("status","Not Started"),
            "percent_complete": int(request.form.get("percent_complete") or 0),
            "start_date": request.form.get("start_date","").strip(),
            "deadline": request.form.get("deadline","").strip(),
            "risks": request.form.get("risks","").strip(),
            "next_action": request.form.get("next_action","").strip(),
            "kpi": request.form.get("kpi","").strip(),
            "updated_at": datetime.now().isoformat(),
        })
        save_projects(projects)

        if new_id != project_id:
            changes = load_changes()
            for c in changes:
                if c["project_id"] == project_id:
                    c["project_id"] = new_id
            save_changes(changes)
            db.move_project_attachments(project_id, new_id)

        detail = f"{project_id} -> {new_id}" if new_id != project_id else new_id
        db.log_audit(session["user"]["name"], "Updated project", f"{detail} ({p['name']})")
        flash(f"Project {new_id} updated.", "success")
        return redirect(url_for("project_detail", project_id=new_id))
    return render_template("project_form.html", project=projects[idx], statuses=PROJECT_STATUSES,
                           owner_names=[m["name"] for m in active_roster(load_roster())])

@app.route("/projects/<project_id>/delete", methods=["POST"])
@login_required
@admin_required
def project_delete(project_id):
    projects = load_projects()
    idx = next((i for i,p in enumerate(projects) if p["id"]==project_id), None)
    if idx is None:
        flash("Project not found.", "error")
        return redirect(url_for("projects_list"))
    name = projects[idx]["name"]
    del projects[idx]
    save_projects(projects)
    db.remove_project_attachments(project_id)

    changes = load_changes()
    remaining = [c for c in changes if c["project_id"] != project_id]
    removed = len(changes) - len(remaining)
    if removed:
        save_changes(remaining)

    detail = f"{project_id} ({name})" + (f", with {removed} change(s)" if removed else "")
    db.log_audit(session["user"]["name"], "Deleted project", detail)
    msg = f"Deleted project {name}"
    msg += f" and its {removed} logged change(s)." if removed else "."
    flash(msg, "success")
    return redirect(url_for("projects_list"))

# ── Flowcharts and meeting minutes ─────────────────────────────────────────────
def with_type_labels(items):
    labels = {"application/pdf": "PDF", attachments.DOCX_MIME: "Word"}
    for a in items:
        mime = a.get("mime") or ""
        label = labels.get(mime) or ("Image" if mime.startswith("image/") else "")
        if a.get("audio_filename"):
            label = f"{label} + Voice" if label else "Voice"
        a["type_label"] = label or "Typed"
    return items

def _attachment_back(a):
    if a["kind"] == "flowchart" and a.get("project_id"):
        return url_for("project_detail", project_id=a["project_id"])
    return url_for("minutes_list")

# File types the transcription service accepts, by how we stored the recording
_TRANSCRIBE_EXT = {"audio/webm": "webm", "audio/ogg": "ogg", "audio/wav": "wav",
                   "audio/mp4": "m4a", "audio/mpeg": "mp3"}
_TRANSCRIBE_GIVE_UP = timedelta(minutes=15)

def run_transcription(attachment_id):
    """Turns one saved recording into text and stores the result (or why it failed)."""
    try:
        a = db.get_attachment_audio(attachment_id)
        if not a or not a.get("audio"):
            return
        ext = _TRANSCRIBE_EXT.get(a["audio_mime"])
        if not ext:
            db.finish_transcript(attachment_id, error="AAC recordings can't be transcribed. Upload it as MP3 or M4A instead.")
            return
        if not openai_client:
            db.finish_transcript(attachment_id, error="Transcription isn't set up on this server (no API key).")
            return
        audio = io.BytesIO(a["audio"])
        audio.name = f"recording.{ext}"
        resp = openai_client.audio.transcriptions.create(model="whisper-1", file=audio)
        text = (resp.text or "").strip()
        if text:
            db.finish_transcript(attachment_id, text=text)
        else:
            db.finish_transcript(attachment_id, error="No speech could be made out in this recording.")
    except Exception:
        app.logger.exception("Transcription failed for %s", attachment_id)
        try:
            db.finish_transcript(attachment_id, error="The transcription service returned an error. Try again.")
        except Exception:
            app.logger.exception("Could not record the transcription failure for %s", attachment_id)

def start_transcription(attachment_id):
    """Runs in the background so saving stays quick, even for a long meeting."""
    db.start_transcript(attachment_id, datetime.now().isoformat(timespec="seconds"))
    threading.Thread(target=run_transcription, args=(attachment_id,), daemon=True).start()

def transcript_state(a):
    """(status, error) as shown to the user. A job that never finished (for example
    the server restarted half way) counts as failed so it can be retried."""
    status, error = a.get("transcript_status"), a.get("transcript_error")
    if status == "pending":
        try:
            started = datetime.fromisoformat(a.get("transcript_started") or "")
        except ValueError:
            started = None
        if not started or datetime.now() - started > _TRANSCRIBE_GIVE_UP:
            return "failed", "It didn't finish. Try again."
    return status, error

@app.route("/attachments/<attachment_id>/transcribe", methods=["POST"])
@login_required
def attachment_transcribe(attachment_id):
    a = db.get_attachment(attachment_id)
    if not a or not a.get("audio_filename"):
        flash("There is no recording to transcribe.", "error")
        return redirect(url_for("minutes_list"))
    user = session["user"]
    status, _ = transcript_state(a)
    if status == "done" and user.get("role") != "admin" and user["name"] != a["uploaded_by"]:
        flash("Only the person who uploaded it or an admin can transcribe it again.", "error")
    elif status != "pending":
        start_transcription(attachment_id)
        db.log_audit(user["name"], "Started transcription", a["title"])
    return redirect(url_for("attachment_view", attachment_id=attachment_id))

@app.route("/attachments/<attachment_id>/transcript")
@login_required
def attachment_transcript(attachment_id):
    a = db.get_attachment(attachment_id)
    if not a:
        return jsonify({"status": "gone"}), 404
    return jsonify({"status": transcript_state(a)[0]})

@app.route("/minutes")
@login_required
def minutes_list():
    projects = load_projects()
    pg = page_info(db.count_attachments("minutes"), 10)
    items = with_type_labels(db.list_attachments("minutes", limit=pg["per_page"], offset=pg["offset"]))
    return render_template("minutes.html", items=items, pg=pg, projects=projects,
                           project_names={p["id"]: p["name"] for p in projects},
                           values=session.pop("attach_values", None))

@app.route("/attachments/upload", methods=["POST"])
@login_required
def attachment_upload():
    kind       = request.form.get("kind", "")
    project_id = request.form.get("project_id", "").strip()
    title      = request.form.get("title", "").strip()[:200]
    typed      = request.form.get("typed_text", "").strip()
    meeting    = request.form.get("meeting_date", "").strip()
    upload     = request.files.get("file")
    voice      = request.files.get("audio") if kind == "minutes" else None
    if kind not in ("flowchart", "minutes"):
        flash("Unknown upload type.", "error")
        return redirect(url_for("dashboard"))
    # Minutes may cover several projects; a flowchart belongs to exactly one
    project_ids = []
    if kind == "minutes":
        project_ids = list(dict.fromkeys(i for i in request.form.getlist("project_ids") if i))
        project_id = ""
    known = {p["id"] for p in load_projects()} if (project_id or project_ids) else set()
    if any(i not in known for i in project_ids + ([project_id] if project_id else [])):
        flash("Project not found.", "error")
        return redirect(url_for("projects_list"))
    if kind == "flowchart" and not project_id:
        flash("A flowchart has to belong to a project.", "error")
        return redirect(url_for("projects_list"))
    back = (url_for("project_detail", project_id=project_id) if kind == "flowchart"
            else url_for("minutes_list"))

    filename, mime, content, problem = None, None, None, None
    if upload and upload.filename:
        content = upload.read(attachments.MAX_UPLOAD_BYTES + 1)
        filename = os.path.basename(upload.filename.replace("\\", "/"))[-200:]
        mime, problem = attachments.check_upload(filename, content)
    audio_name, audio_mime, audio = None, None, None
    if not problem and voice and voice.filename:
        audio = voice.read(attachments.MAX_AUDIO_BYTES + 1)
        audio_name = os.path.basename(voice.filename.replace("\\", "/"))[-200:]
        audio_mime, problem = attachments.check_audio(audio_name, audio)
    if not problem and not title:
        problem = "Give it a title."
    if not problem and not content and not typed and not audio:
        problem = ("Choose a file, add a voice recording or type the content." if kind == "minutes"
                   else "Choose a file or type the content.")
    if not problem and meeting and not try_parse_date(meeting):
        problem = "Enter a valid meeting date."
    if problem:
        flash(problem, "error")
        # Typed text is also kept as a draft in the browser; only small values go in the cookie
        session["attach_values"] = {"title": title, "meeting_date": meeting, "project_ids": project_ids}
        return redirect(back)

    new_id = uuid.uuid4().hex[:12]
    db.add_attachment({
        "id": new_id, "kind": kind, "project_id": project_id or None,
        "title": title, "meeting_date": meeting if kind == "minutes" else None,
        "typed_text": typed or None, "filename": filename, "mime": mime, "content": content,
        "audio_filename": audio_name, "audio_mime": audio_mime, "audio": audio,
        "uploaded_by": session["user"]["name"],
        "uploaded_at": datetime.now().isoformat(timespec="seconds"),
    }, project_ids)
    what = "meeting minutes" if kind == "minutes" else "flowchart"
    db.log_audit(session["user"]["name"], f"Uploaded {what}",
                 title + (f" ({', '.join(project_ids or [project_id])})" if project_ids or project_id else ""))
    msg = f"Saved {what}: {title}"
    if audio:
        try:
            start_transcription(new_id)
            msg += ". The recording is being transcribed; open Preview to read it."
        except Exception:
            app.logger.exception("Could not start transcription for %s", new_id)
    flash(msg, "success")
    return redirect(back + ("?saved=" + kind))

@app.route("/attachments/<attachment_id>")
@login_required
def attachment_view(attachment_id):
    a = db.get_attachment(attachment_id)
    if not a:
        flash("That upload no longer exists.", "error")
        return redirect(url_for("minutes_list"))
    docx_html = None
    if a.get("mime") == attachments.DOCX_MIME:
        try:
            docx_html = attachments.docx_to_html(db.get_attachment(attachment_id, with_content=True)["content"])
        except Exception:
            app.logger.exception("Word preview failed for %s", attachment_id)
    names = {p["id"]: p["name"] for p in load_projects()}
    project_name = ", ".join(names.get(i, i) for i in a["project_ids"])
    t_status, t_error = transcript_state(a)
    return render_template("attachment_view.html", a=a, docx_html=docx_html,
                           t_status=t_status, t_error=t_error,
                           project_name=project_name, back_url=_attachment_back(a))

@app.route("/attachments/<attachment_id>/file")
@login_required
def attachment_file(attachment_id):
    a = db.get_attachment(attachment_id, with_content=True)
    if not a or not a.get("content"):
        return "File not found.", 404
    # Word files always download; PDFs and images may show inside the page
    download = bool(request.args.get("download")) or a["mime"] == attachments.DOCX_MIME
    resp = send_file(io.BytesIO(a["content"]), mimetype=a["mime"],
                     as_attachment=download, download_name=a["filename"])
    resp.headers["X-Content-Type-Options"] = "nosniff"
    resp.headers["Cache-Control"] = "private, no-store"
    return resp

@app.route("/attachments/<attachment_id>/audio")
@login_required
def attachment_audio(attachment_id):
    a = db.get_attachment_audio(attachment_id)
    if not a or not a.get("audio"):
        return "Recording not found.", 404
    # send_file answers "range" requests, which some browsers need to play and seek audio
    resp = send_file(io.BytesIO(a["audio"]), mimetype=a["audio_mime"], conditional=True,
                     as_attachment=bool(request.args.get("download")), download_name=a["audio_filename"])
    resp.headers["X-Content-Type-Options"] = "nosniff"
    resp.headers["Cache-Control"] = "private, no-store"
    return resp

@app.route("/attachments/<attachment_id>/delete", methods=["POST"])
@login_required
def attachment_delete(attachment_id):
    a = db.get_attachment(attachment_id)
    if not a:
        flash("That upload no longer exists.", "error")
        return redirect(url_for("minutes_list"))
    user = session["user"]
    if user.get("role") != "admin" and user["name"] != a["uploaded_by"]:
        flash("Only the person who uploaded it or an admin can delete it.", "error")
        return redirect(_attachment_back(a))
    db.delete_attachment(attachment_id)
    db.log_audit(user["name"], "Deleted upload", f"{a['title']} (uploaded by {a['uploaded_by']})")
    flash("Deleted.", "success")
    return redirect(_attachment_back(a))

@app.route("/keep-alive", methods=["POST"])
@login_required
def keep_alive():
    """Called while someone is actively typing, so a long entry isn't lost to the
    30-minute sign-out."""
    return "", 204

@app.route("/changes")
@login_required
def changes_list():
    changes  = load_changes()
    projects = load_projects()
    project_names = {p["id"]: p["name"] for p in projects}
    project_filter = request.args.get("project", "")
    type_filter    = request.args.get("change_type", "")
    if project_filter:
        changes = [c for c in changes if c["project_id"]==project_filter]
    if type_filter:
        changes = [c for c in changes if c["change_type"]==type_filter]
    changes = sorted(changes, key=lambda c: c["added_at"], reverse=True)
    for c in changes:
        c["project_name"] = project_names.get(c["project_id"], "Unknown project")
    changes, pg = paginate(changes, 12)
    return render_template("changes.html", changes=changes, pg=pg, projects=projects,
                           change_types=CHANGE_TYPES, project_filter=project_filter,
                           type_filter=type_filter, change_status_badge=change_status_badge)

@app.route("/changes/new", methods=["GET", "POST"])
@login_required
def change_new():
    projects = load_projects()
    if request.method == "POST":
        user = session["user"]
        changes = load_changes()
        now = datetime.now().isoformat()
        changes.append({
            "id": str(uuid.uuid4())[:8],
            "project_id": request.form.get("project_id",""),
            "change_type": request.form.get("change_type", CHANGE_TYPES[0]),
            "summary": request.form.get("summary","").strip(),
            "description": request.form.get("description","").strip(),
            "status": request.form.get("status", CHANGE_STATUSES[0]),
            "added_by": user["name"],
            "added_at": now,
            "edited_by": None,
            "edited_at": None,
        })
        save_changes(changes)
        db.log_audit(user["name"], "Logged a change", f"{changes[-1]['project_id']}: {changes[-1]['summary']}")
        flash("Change logged.", "success")
        return redirect(url_for("changes_list"))
    return render_template("change_form.html", change=None, projects=projects,
                           change_types=CHANGE_TYPES, change_statuses=CHANGE_STATUSES,
                           preselect_project=request.args.get("project", ""))

@app.route("/changes/<change_id>/edit", methods=["GET", "POST"])
@login_required
def change_edit(change_id):
    changes = load_changes()
    projects = load_projects()
    idx = next((i for i,c in enumerate(changes) if c["id"]==change_id), None)
    if idx is None:
        flash("Change not found.", "error")
        return redirect(url_for("changes_list"))
    if request.method == "POST":
        user = session["user"]
        c = changes[idx]
        c.update({
            "project_id": request.form.get("project_id",""),
            "change_type": request.form.get("change_type", CHANGE_TYPES[0]),
            "summary": request.form.get("summary","").strip(),
            "description": request.form.get("description","").strip(),
            "status": request.form.get("status", CHANGE_STATUSES[0]),
            "edited_by": user["name"],
            "edited_at": datetime.now().isoformat(),
        })
        save_changes(changes)
        db.log_audit(user["name"], "Updated a change", f"{c['project_id']}: {c['summary']}")
        flash("Change updated.", "success")
        return redirect(url_for("changes_list"))
    return render_template("change_form.html", change=changes[idx], projects=projects,
                           change_types=CHANGE_TYPES, change_statuses=CHANGE_STATUSES)

@app.route("/todos")
@login_required
def todos_list():
    all_todos = load_todos()
    projects = load_projects()
    project_names = {p["id"]: p["name"] for p in projects}
    project_filter = request.args.get("project", "")
    status_filter  = request.args.get("status", "")
    tk = today_key()

    scoped = [t for t in all_todos if not project_filter or t["project_id"]==project_filter]
    stats = {
        "total": len(scoped),
        "Not Started": sum(1 for t in scoped if t["status"]=="Not Started"),
        "In Progress": sum(1 for t in scoped if t["status"]=="In Progress"),
        "Completed":   sum(1 for t in scoped if t["status"]=="Completed"),
    }

    todos = [t for t in scoped if not status_filter or t["status"]==status_filter]
    for t in todos:
        t["project_name"] = project_names.get(t["project_id"], "Unknown project")
        t["expected_end_date"], t["expected_end_time"] = add_business_hours(
            t.get("start_date"), t.get("start_time"), t.get("duration_hours"))
        t["actual_duration_hours"] = business_hours_between(
            t.get("start_date"), t.get("start_time"), t.get("completed_date"), t.get("completed_time"))
        t["overdue"] = bool(t["expected_end_date"]) and t["expected_end_date"] < tk and t["status"] != "Completed"
    todos.sort(key=lambda t: (t["status"]=="Completed", t["expected_end_date"] or "9999-99-99"))

    project_counts = {}
    for t in all_todos:
        project_counts[t["project_id"]] = project_counts.get(t["project_id"], 0) + 1

    disabled_names = {m["name"] for m in load_roster() if m.get("disabled")}
    todos, pg = paginate(todos, 20)
    return render_template("todos.html", todos=todos, pg=pg, projects=projects, disabled_names=disabled_names,
                           project_filter=project_filter, status_filter=status_filter,
                           project_filter_name=project_names.get(project_filter, ""),
                           project_counts=project_counts, stats=stats,
                           project_status_badge=project_status_badge,
                           priority_badge=priority_badge, pretty_time=pretty_time,
                           statuses=PROJECT_STATUSES, priorities=TODO_PRIORITIES)

@app.route("/todos/<todo_id>/status", methods=["POST"])
@login_required
def todo_status(todo_id):
    todos = load_todos()
    idx = next((i for i,t in enumerate(todos) if t["id"]==todo_id), None)
    if idx is None:
        flash("To-do not found.", "error")
        return redirect(url_for("todos_list"))
    user = session["user"]
    t = todos[idx]
    status = request.form.get("status", t["status"])
    completed_date = t.get("completed_date","")
    completed_time = t.get("completed_time","")
    if status == "Completed" and not completed_date:
        completed_date = today_key()
        completed_time = datetime.now().strftime("%H:%M")
    elif status != "Completed":
        completed_date = ""
        completed_time = ""
    t.update({
        "status": status,
        "completed_date": completed_date,
        "completed_time": completed_time,
        "edited_by": user["name"],
        "edited_at": datetime.now().isoformat(),
    })
    save_todos(todos)
    db.log_audit(user["name"], "Changed to-do status", f"{t['project_id']}: {t['task']} -> {status}")
    return redirect(url_for("todos_list", project=request.form.get("project_filter",""),
                            status=request.form.get("status_filter","")))

@app.route("/todos/<todo_id>/priority", methods=["POST"])
@login_required
def todo_priority(todo_id):
    todos = load_todos()
    idx = next((i for i,t in enumerate(todos) if t["id"]==todo_id), None)
    if idx is None:
        flash("To-do not found.", "error")
        return redirect(url_for("todos_list"))
    user = session["user"]
    t = todos[idx]
    priority = request.form.get("priority", t["priority"])
    t.update({
        "priority": priority,
        "edited_by": user["name"],
        "edited_at": datetime.now().isoformat(),
    })
    save_todos(todos)
    db.log_audit(user["name"], "Changed to-do priority", f"{t['project_id']}: {t['task']} -> {priority}")
    return redirect(url_for("todos_list", project=request.form.get("project_filter",""),
                            status=request.form.get("status_filter","")))

@app.route("/todos/<todo_id>/completed", methods=["POST"])
@login_required
def todo_completed(todo_id):
    todos = load_todos()
    idx = next((i for i,t in enumerate(todos) if t["id"]==todo_id), None)
    if idx is None:
        flash("To-do not found.", "error")
        return redirect(url_for("todos_list"))
    user = session["user"]
    t = todos[idx]
    completed_date = request.form.get("completed_date","").strip()
    completed_time = request.form.get("completed_time","").strip()
    t.update({
        "completed_date": completed_date,
        "completed_time": completed_time,
        "status": "Completed" if completed_date else t["status"],
        "edited_by": user["name"],
        "edited_at": datetime.now().isoformat(),
    })
    save_todos(todos)
    db.log_audit(user["name"], "Logged to-do completion time", f"{t['project_id']}: {t['task']}")
    return redirect(url_for("todos_list", project=request.form.get("project_filter",""),
                            status=request.form.get("status_filter","")))

@app.route("/todos/<todo_id>/notes", methods=["POST"])
@login_required
def todo_notes(todo_id):
    todos = load_todos()
    idx = next((i for i,t in enumerate(todos) if t["id"]==todo_id), None)
    if idx is None:
        flash("To-do not found.", "error")
        return redirect(url_for("todos_list"))
    user = session["user"]
    t = todos[idx]
    t.update({
        "notes": request.form.get("notes","").strip(),
        "edited_by": user["name"],
        "edited_at": datetime.now().isoformat(),
    })
    save_todos(todos)
    db.log_audit(user["name"], "Updated a to-do's notes", f"{t['project_id']}: {t['task']}")
    return redirect(url_for("todos_list", project=request.form.get("project_filter",""),
                            status=request.form.get("status_filter","")))

@app.route("/todos/<todo_id>/justification", methods=["POST"])
@login_required
def todo_justification(todo_id):
    todos = load_todos()
    idx = next((i for i,t in enumerate(todos) if t["id"]==todo_id), None)
    if idx is None:
        flash("To-do not found.", "error")
        return redirect(url_for("todos_list"))
    user = session["user"]
    t = todos[idx]
    t.update({
        "justification": request.form.get("justification","").strip(),
        "edited_by": user["name"],
        "edited_at": datetime.now().isoformat(),
    })
    save_todos(todos)
    db.log_audit(user["name"], "Updated a to-do's justification", f"{t['project_id']}: {t['task']}")
    return redirect(url_for("todos_list", project=request.form.get("project_filter",""),
                            status=request.form.get("status_filter","")))

@app.route("/todos/new", methods=["GET", "POST"])
@login_required
def todo_new():
    projects = load_projects()
    roster = load_roster()
    if request.method == "POST":
        user = session["user"]
        todos = load_todos()
        now = datetime.now().isoformat()
        status = request.form.get("status", PROJECT_STATUSES[0])
        completed_date = request.form.get("completed_date","").strip()
        completed_time = request.form.get("completed_time","").strip()
        if status == "Completed" and not completed_date:
            completed_date = today_key()
        elif status != "Completed":
            completed_date = ""
            completed_time = ""
        todos.append({
            "id": str(uuid.uuid4())[:8],
            "project_id": request.form.get("project_id",""),
            "task": request.form.get("task","").strip(),
            "assignee": form_assignees(),
            "start_date": request.form.get("start_date","").strip(),
            "start_time": request.form.get("start_time","").strip(),
            "duration_hours": parse_duration(request.form.get("duration_hours")),
            "comment": request.form.get("comment","").strip(),
            "notes": request.form.get("notes","").strip(),
            "status": status,
            "completed_date": completed_date,
            "completed_time": completed_time,
            "priority": request.form.get("priority", TODO_PRIORITIES[0]),
            "user_view": request.form.get("user_view","").strip(),
            "hours_estimate": parse_hours(request.form.get("hours_estimate")),
            "hours_estimate_approved": 1 if request.form.get("hours_estimate_approved") else 0,
            "hours_actual": parse_hours(request.form.get("hours_actual")),
            "justification": request.form.get("justification","").strip(),
            "added_by": user["name"],
            "added_at": now,
            "edited_by": None,
            "edited_at": None,
        })
        save_todos(todos)
        db.log_audit(user["name"], "Added a to-do", f"{todos[-1]['project_id']}: {todos[-1]['task']}")
        flash("To-do added.", "success")
        return redirect(url_for("todos_list", project=request.form.get("project_id","")))
    return render_template("todo_form.html", todo=None, projects=projects, roster=roster,
                           statuses=PROJECT_STATUSES, priorities=TODO_PRIORITIES,
                           preselect_project=request.args.get("project", ""))

@app.route("/todos/import/template")
@login_required
def todo_import_template():
    wb = Workbook()
    ws = wb.active
    ws.title = "To Dos"
    ws.append(import_todos.TEMPLATE_HEADERS)
    ws.append(["2026-10-30", "5:00 PM", "Counsellor, Admin",
               "Describe what was done, in your own words.", "Why it was needed.", "Optional extra note."])
    ws.append(["2026-10-30", "5:00 PM", "All roles", "A second item on the same day.", "", ""])
    for c in ws[1]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDEF", (14, 12, 28, 70, 50, 40)):
        ws.column_dimensions[col].width = w
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="todo_import_template.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/todos/import", methods=["GET", "POST"])
@login_required
def todo_import():
    """Bulk-add To Dos from a JSON file (or the saved import_todos_data.json).
    Step 1 previews what would be added; step 2 (confirm) saves it. Rows are saved
    exactly as the Insert To Do form saves them; existing To Dos are never changed."""
    projects = load_projects()
    roster = load_roster()
    default_project = next((p["id"] for p in projects if p["name"] == import_todos.PROJECT_NAME), "")
    default_person = next((m["name"] for m in roster if m["name"] == import_todos.PERSON), "")
    ctx = dict(projects=projects, roster=roster, project_id=default_project, assignee=default_person,
               preview=None, payload="")
    if request.method == "GET":
        return render_template("todo_import.html", **ctx)

    project_id = request.form.get("project_id", "")
    assignee = request.form.get("assignee", "")
    ctx.update(project_id=project_id, assignee=assignee)
    if project_id not in {p["id"] for p in projects} or assignee not in {m["name"] for m in roster}:
        flash("Pick a project and a team member.", "error")
        return render_template("todo_import.html", **ctx)

    step = request.form.get("step", "preview")
    try:
        if step == "import":
            raw = request.form.get("payload", "")
        else:
            upload = request.files.get("file")
            if upload and upload.filename.lower().endswith((".xlsx", ".xlsm")):
                days = import_todos.days_from_xlsx(upload)
            elif upload and upload.filename:
                days = json.loads(upload.read().decode("utf-8-sig"))
            else:
                with open(import_todos.DATA_FILE, encoding="utf-8") as f:
                    days = json.load(f)
            raw = json.dumps(days, ensure_ascii=False)
        if step == "import":
            days = json.loads(raw)
        import_todos.validate(days)
    except Exception as exc:
        flash(f"Could not read that file: {exc}", "error")
        return render_template("todo_import.html", **ctx)

    rows = import_todos.build_rows(days, project_id, assignee, session["user"]["name"])
    with db._db() as (conn, cur):
        new, skipped = import_todos.import_rows(cur, rows, dry_run=(step != "import"))

    if step == "import":
        db.log_audit(session["user"]["name"], "Imported to-dos", f"{len(new)} added, {len(skipped)} skipped")
        flash(f"Imported {len(new)} to-do(s). {len(skipped)} already existed and were skipped.", "success")
        return redirect(url_for("todos_list", project=project_id))

    new_ids = {r["id"] for r in new}
    ctx.update(payload=raw, preview=dict(rows=rows, new_ids=new_ids, new=len(new), skipped=len(skipped)))
    return render_template("todo_import.html", **ctx)

@app.route("/todos/<todo_id>/edit", methods=["GET", "POST"])
@login_required
def todo_edit(todo_id):
    todos = load_todos()
    projects = load_projects()
    roster = load_roster()
    idx = next((i for i,t in enumerate(todos) if t["id"]==todo_id), None)
    if idx is None:
        flash("To-do not found.", "error")
        return redirect(url_for("todos_list"))
    if request.method == "POST":
        user = session["user"]
        t = todos[idx]
        status = request.form.get("status", PROJECT_STATUSES[0])
        completed_date = request.form.get("completed_date","").strip()
        completed_time = request.form.get("completed_time","").strip()
        if status == "Completed" and not completed_date:
            completed_date = today_key()
        elif status != "Completed":
            completed_date = ""
            completed_time = ""
        t.update({
            "project_id": request.form.get("project_id",""),
            "task": request.form.get("task","").strip(),
            "assignee": form_assignees(),
            "start_date": request.form.get("start_date","").strip(),
            "start_time": request.form.get("start_time","").strip(),
            "duration_hours": parse_duration(request.form.get("duration_hours")),
            "comment": request.form.get("comment","").strip(),
            "notes": request.form.get("notes","").strip(),
            "status": status,
            "completed_date": completed_date,
            "completed_time": completed_time,
            "priority": request.form.get("priority", TODO_PRIORITIES[0]),
            "user_view": request.form.get("user_view","").strip(),
            "hours_estimate": parse_hours(request.form.get("hours_estimate")),
            "hours_estimate_approved": 1 if request.form.get("hours_estimate_approved") else 0,
            "hours_actual": parse_hours(request.form.get("hours_actual")),
            "justification": request.form.get("justification","").strip(),
            "edited_by": user["name"],
            "edited_at": datetime.now().isoformat(),
        })
        save_todos(todos)
        db.log_audit(user["name"], "Updated a to-do", f"{t['project_id']}: {t['task']}")
        flash("To-do updated.", "success")
        return redirect(url_for("todos_list", project=t["project_id"]))
    return render_template("todo_form.html", todo=todos[idx], projects=projects, roster=roster,
                           statuses=PROJECT_STATUSES, priorities=TODO_PRIORITIES)

@app.route("/team")
@login_required
@admin_required
def team():
    roster  = load_roster()
    reports = load_reports()
    tk      = today_key()
    monday  = request.args.get("monday", get_monday())
    monday_date = try_parse_date(monday) or datetime.strptime(get_monday(), "%Y-%m-%d").date()
    prev_monday = (monday_date - timedelta(days=7)).isoformat()
    next_monday = (monday_date + timedelta(days=7)).isoformat()

    week_days = week_dates(monday_date.isoformat())
    week_preview = []
    for day in week_days:
        day_reports = [r for r in reports if r["date"] == day and r["status"] == "submitted"]
        week_preview.append({
            "date": day,
            "names": [r["name"] for r in day_reports],
        })
    week_total = sum(len(d["names"]) for d in week_preview)

    pending_today, submitted_today = today_submission_status(roster, reports)
    # Open to-dos still sitting with disabled people, so an admin can hand them over
    open_by_disabled = {}
    disabled_names = {m["name"] for m in roster if m.get("disabled")}
    for t in load_todos():
        if t["status"] == "Completed":
            continue
        for name in split_assignees(t["assignee"]):
            if name in disabled_names:
                open_by_disabled[name] = open_by_disabled.get(name, 0) + 1
    return render_template("team.html", user=session["user"], roster=roster,
                           open_by_disabled=open_by_disabled,
                           pending_today=pending_today, submitted_today=submitted_today,
                           monday=monday_date.isoformat(), prev_monday=prev_monday, next_monday=next_monday,
                           week_preview=week_preview, week_total=week_total,
                           pretty_date=pretty_date, today_pretty=pretty_date(tk))

@app.route("/audit")
@login_required
@admin_required
def audit_log():
    pg = page_info(db.count_audit_log(), 25)
    entries = db.load_audit_log(limit=pg["per_page"], offset=pg["offset"])
    return render_template("audit_log.html", entries=entries, pg=pg)

@app.route("/download-week")
@login_required
@admin_required
def download_week():
    roster  = load_roster()
    reports = load_reports()
    monday  = request.args.get("monday", get_monday())
    days    = week_dates(monday)
    names   = [m["name"] for m in roster]
    wb  = Workbook()
    hdr = Font(bold=True, color="FFFFFF")
    hf  = PatternFill("solid", fgColor="1C3557")
    bd  = Border(
        left=Side(style="thin",color="CCCCCC"),
        right=Side(style="thin",color="CCCCCC"),
        top=Side(style="thin",color="CCCCCC"),
        bottom=Side(style="thin",color="CCCCCC")
    )
    first = True
    for day in days:
        day_reports = {r["name"]: r for r in reports
                       if r["date"]==day and r["status"]=="submitted"}
        if not day_reports: continue
        ws = wb.active if first else wb.create_sheet()
        ws.title = pretty_date(day)[:28]
        first = False
        ws.column_dimensions["A"].width = 22
        ws.column_dimensions["B"].width = 85
        for col, title in enumerate(["Name","Daily Report"],1):
            c = ws.cell(row=1, column=col, value=title)
            c.font = hdr; c.fill = hf
            c.alignment = Alignment(vertical="center")
            c.border = bd
        ws.row_dimensions[1].height = 22
        row = 2
        for name in names:
            if name not in day_reports: continue
            r = day_reports[name]
            text = r.get("generated") or r.get("raw_work","")
            c1 = ws.cell(row=row, column=1, value=name)
            c2 = ws.cell(row=row, column=2, value=text)
            for c in [c1,c2]:
                c.alignment = Alignment(wrap_text=True, vertical="top")
                c.border = bd
            ws.row_dimensions[row].height = max(40, len(text)//6)
            row += 1
    if first:
        ws = wb.active; ws.title = "No data"
        ws.cell(row=1,column=1,value="No submitted reports for this week.")
    buf = io.BytesIO()
    wb.save(buf); buf.seek(0)
    return send_file(buf, download_name=f"weekly_report_{monday}.xlsx", as_attachment=True,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

def styled_export_sheet(ws, headers, col_widths):
    hdr = Font(bold=True, color="FFFFFF")
    hf  = PatternFill("solid", fgColor="1C3557")
    bd  = Border(
        left=Side(style="thin",color="CCCCCC"),
        right=Side(style="thin",color="CCCCCC"),
        top=Side(style="thin",color="CCCCCC"),
        bottom=Side(style="thin",color="CCCCCC")
    )
    for col, title in enumerate(headers, 1):
        c = ws.cell(row=1, column=col, value=title)
        c.font = hdr; c.fill = hf
        c.alignment = Alignment(vertical="center")
        c.border = bd
        ws.column_dimensions[chr(64+col)].width = col_widths[col-1]
    ws.row_dimensions[1].height = 22
    return bd

@app.route("/download-projects")
@login_required
@admin_required
def download_projects():
    projects = load_projects()
    wb = Workbook()
    ws = wb.active
    ws.title = "Projects"
    headers = ["Project ID","Project Name","Description","Primary Owner","Secondary Owner","What Has Been Done",
               "Status","Percent Complete","Start Date","Deadline","Risks",
               "Next Action","KPI"]
    widths = [12,26,45,18,18,45,14,10,14,14,40,40,30]
    bd = styled_export_sheet(ws, headers, widths)
    row = 2
    for p in projects:
        values = [p["id"], p["name"], p["description"], p["owner"], p.get("secondary_owner",""), p["progress_summary"],
                  p["status"], p["percent_complete"], p["start_date"], p["deadline"],
                  p["risks"], p["next_action"], p["kpi"]]
        for col, val in enumerate(values, 1):
            c = ws.cell(row=row, column=col, value=val)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = bd
        ws.row_dimensions[row].height = 40
        row += 1
    buf = io.BytesIO()
    wb.save(buf); buf.seek(0)
    return send_file(buf, download_name=f"projects_{today_key()}.xlsx", as_attachment=True,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/download-changes")
@login_required
@admin_required
def download_changes():
    changes  = sorted(load_changes(), key=lambda c: c["added_at"], reverse=True)
    projects = load_projects()
    project_names = {p["id"]: p["name"] for p in projects}
    wb = Workbook()
    ws = wb.active
    ws.title = "Changes"
    headers = ["Date","Time","Project","Change Type","Summary","Description",
               "Status","Added By"]
    widths = [14,10,22,18,30,45,14,16]
    bd = styled_export_sheet(ws, headers, widths)
    row = 2
    for c in changes:
        added = datetime.fromisoformat(c["added_at"])
        values = [added.strftime("%d %B %Y"), added.strftime("%H:%M"),
                  project_names.get(c["project_id"], "Unknown project"),
                  c["change_type"], c["summary"], c["description"],
                  c["status"], c["added_by"]]
        for col, val in enumerate(values, 1):
            cell = ws.cell(row=row, column=col, value=val)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = bd
        ws.row_dimensions[row].height = 40
        row += 1
    buf = io.BytesIO()
    wb.save(buf); buf.seek(0)
    return send_file(buf, download_name=f"changes_{today_key()}.xlsx", as_attachment=True,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/download-all")
@login_required
@admin_required
def download_all():
    """Everything in Reportly in one workbook: roster, projects, changes, and
    every daily log ever submitted. This is the up-to-date source of truth —
    unlike the original spreadsheet import, it includes every edit made
    directly in the app since — so it's what you'd hand someone (or re-import
    elsewhere) instead of the old sheet."""
    roster   = load_roster()
    reports  = sorted(load_reports(), key=lambda r: r.get("date") or "")
    projects = load_projects()
    changes  = sorted(load_changes(), key=lambda c: c.get("added_at") or "")
    project_names = {p["id"]: p["name"] for p in projects}

    wb = Workbook()

    ws = wb.active
    ws.title = "Roster"
    bd = styled_export_sheet(ws, ["Name", "Role", "Username", "Status"], [26, 14, 22, 14])
    row = 2
    for m in roster:
        values = [m["name"], m.get("role", ""), m.get("username", ""),
                  "Disabled" if m.get("disabled") else "Active"]
        for col, val in enumerate(values, 1):
            c = ws.cell(row=row, column=col, value=val)
            c.alignment = Alignment(vertical="top")
            c.border = bd
        row += 1

    ws = wb.create_sheet("Projects")
    headers = ["Project ID", "Project Name", "Description", "Primary Owner","Secondary Owner", "What Has Been Done",
               "Status", "Percent Complete", "Start Date", "Deadline", "Risks",
               "Next Action", "KPI", "Created At", "Updated At"]
    widths = [12, 26, 45, 18, 18, 45, 14, 10, 14, 14, 40, 40, 30, 20, 20]
    bd = styled_export_sheet(ws, headers, widths)
    row = 2
    for p in projects:
        values = [p["id"], p["name"], p["description"], p["owner"], p.get("secondary_owner",""), p["progress_summary"],
                  p["status"], p["percent_complete"], p["start_date"], p["deadline"],
                  p["risks"], p["next_action"], p["kpi"], p.get("created_at", ""), p.get("updated_at", "")]
        for col, val in enumerate(values, 1):
            c = ws.cell(row=row, column=col, value=val)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = bd
        ws.row_dimensions[row].height = 40
        row += 1

    ws = wb.create_sheet("Changes")
    headers = ["Date", "Time", "Project", "Change Type", "Summary", "Description",
               "Status", "Added By"]
    widths = [14, 10, 22, 18, 30, 45, 14, 16]
    bd = styled_export_sheet(ws, headers, widths)
    row = 2
    for ch in changes:
        added = datetime.fromisoformat(ch["added_at"])
        values = [added.strftime("%d %B %Y"), added.strftime("%H:%M"),
                  project_names.get(ch["project_id"], "Unknown project"),
                  ch["change_type"], ch["summary"], ch["description"],
                  ch["status"], ch["added_by"]]
        for col, val in enumerate(values, 1):
            c = ws.cell(row=row, column=col, value=val)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = bd
        ws.row_dimensions[row].height = 40
        row += 1

    ws = wb.create_sheet("Daily Logs")
    headers = ["Name", "Date", "Status", "Report", "Pending", "Submitted At"]
    widths = [20, 14, 14, 70, 40, 20]
    bd = styled_export_sheet(ws, headers, widths)
    row = 2
    for r in reports:
        text = r.get("generated") or r.get("raw_work", "")
        values = [r["name"], r["date"], r["status"], text,
                  r.get("raw_pending", ""), r.get("submitted_at") or ""]
        for col, val in enumerate(values, 1):
            c = ws.cell(row=row, column=col, value=val)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = bd
        ws.row_dimensions[row].height = 40
        row += 1

    buf = io.BytesIO()
    wb.save(buf); buf.seek(0)
    return send_file(buf, download_name=f"reportly_full_export_{today_key()}.xlsx", as_attachment=True,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/upload", methods=["POST"])
@login_required
@admin_required
def data_upload():
    """Admin uploads the R&D tracking spreadsheet and it fills in Projects and
    Daily Logs the same way dropping the .xlsx into the project folder used to
    (back when import_projects.py wrote straight to data/projects.json) —
    except everything here upserts (matches by Project ID for projects, by
    (name, date) for daily logs — reports have no ID column in the sheet)
    instead of overwriting, so it's safe to re-run after production already
    has data added through the UI. Roster and Changes aren't touched: nothing
    in this workbook maps onto either of those (checked directly against the
    sheet — see PLAN.md)."""
    file = request.files.get("file")
    if not file or file.filename == "":
        flash("Choose a spreadsheet to upload first.", "error")
        return redirect(url_for("team"))
    try:
        wb = openpyxl.load_workbook(io.BytesIO(file.read()), data_only=True)
    except Exception as e:
        flash(f"Couldn't read that spreadsheet: {e}", "error")
        return redirect(url_for("team"))

    imported = []

    try:
        projects = parse_projects_workbook(wb)
    except ValueError:
        projects = []
    if projects:
        db.upsert_projects(projects)
        imported.append(f"{len(projects)} project(s)")

    roster_names = {m["name"] for m in load_roster()}
    try:
        reports, skipped_names = import_daily_logs(wb, roster_names=roster_names)
    except ValueError:
        reports, skipped_names = [], []
    if reports:
        db.upsert_reports(reports)
        imported.append(f"{len(reports)} daily log entr{'y' if len(reports)==1 else 'ies'}")

    if not imported:
        flash("No recognizable Projects or Daily Log data found in that file.", "error")
        return redirect(url_for("team"))

    msg = "Imported " + " and ".join(imported) + " from the spreadsheet."
    if skipped_names:
        msg += (f" Skipped log entries for name(s) not on the roster: "
                f"{', '.join(skipped_names)} — add them to the roster first if they should be included.")
    db.log_audit(session["user"]["name"], "Imported spreadsheet", ", ".join(imported))
    flash(msg, "success")
    return redirect(url_for("team"))

@app.route("/add-member", methods=["POST"])
@login_required
@admin_required
def add_member():
    name     = request.form.get("name","").strip()
    username = request.form.get("username","").strip()
    password = request.form.get("password","")
    role     = request.form.get("role","member")
    email    = request.form.get("email","").strip().lower() or None
    if not name or not username or not password:
        flash("Name, username and password are all required.", "error")
        return redirect(url_for("team"))
    roster = load_roster()
    if any(m["name"].lower()==name.lower() for m in roster):
        flash(f"{name} is already on the roster.", "error")
        return redirect(url_for("team"))
    if any(m.get("username","").lower()==username.lower() for m in roster):
        flash(f"Username {username} is already taken.", "error")
        return redirect(url_for("team"))
    if email and any((m.get("email") or "").lower()==email for m in roster):
        flash(f"Email {email} is already in use on another account.", "error")
        return redirect(url_for("team"))
    roster.append({
        "id": str(uuid.uuid4())[:8],
        "name": name,
        "username": username.lower(),
        "password_hash": generate_password_hash(password),
        "role": role,
        "email": email,
        "disabled": 0,
    })
    save_roster(roster)
    db.log_audit(session["user"]["name"], "Added team member", f"{name} ({role})")
    flash(f"{name}'s account created.", "success")
    return redirect(url_for("team"))

@app.route("/update-member", methods=["POST"])
@login_required
@admin_required
def update_member():
    member_id    = request.form.get("id")
    new_name     = request.form.get("name","").strip()
    new_username = request.form.get("username","").strip()
    new_password = request.form.get("password","")
    new_role     = request.form.get("role", "member")
    new_email    = request.form.get("email","").strip().lower() or None
    if new_role not in ("member", "admin"):
        new_role = "member"
    if not new_name or not new_username:
        flash("Name and username can't be empty.", "error")
        return redirect(url_for("team"))
    roster = load_roster()
    member = next((m for m in roster if m["id"] == member_id), None)
    if not member:
        flash("Member not found.", "error")
        return redirect(url_for("team"))
    if any(m["id"] != member_id and m["name"].lower() == new_name.lower() for m in roster):
        flash(f"{new_name} is already on the roster.", "error")
        return redirect(url_for("team"))
    if any(m["id"] != member_id and m.get("username","").lower() == new_username.lower() for m in roster):
        flash(f"Username {new_username} is already taken.", "error")
        return redirect(url_for("team"))
    if new_email and any(m["id"] != member_id and (m.get("email") or "").lower() == new_email for m in roster):
        flash(f"Email {new_email} is already in use on another account.", "error")
        return redirect(url_for("team"))
    if member["role"] == "admin" and new_role != "admin":
        admin_count = sum(1 for m in roster if m["role"] == "admin")
        if admin_count <= 1:
            flash("Can't remove the last admin. Promote someone else first.", "error")
            return redirect(url_for("team"))

    old_name = member["name"]
    member["name"] = new_name
    member["username"] = new_username.lower()
    member["role"] = new_role
    member["email"] = new_email
    if new_password:
        member["password_hash"] = generate_password_hash(new_password)
    save_roster(roster)

    if old_name != new_name:
        reports = load_reports()
        for r in reports:
            if r["name"] == old_name:
                r["name"] = new_name
        save_reports(reports)

    if session["user"]["id"] == member_id:
        session["user"]["name"] = new_name
        session["user"]["role"] = new_role

    detail = f"{old_name} -> {new_name}" if old_name != new_name else new_name
    db.log_audit(session["user"]["name"], "Updated team member", detail)
    flash(f"{new_name}'s details updated.", "success")
    return redirect(url_for("team"))

@app.route("/disable-member", methods=["POST"])
@login_required
@admin_required
def disable_member():
    member_id = request.form.get("id")
    reason    = request.form.get("reason", "").strip()
    roster = load_roster()
    member = next((m for m in roster if m["id"] == member_id), None)
    if not member:
        flash("Member not found.", "error")
        return redirect(url_for("team"))
    if not reason:
        flash("Give a reason for disabling the account.", "error")
        return redirect(url_for("team"))
    if member["id"] == session["user"]["id"]:
        flash("You can't disable your own account.", "error")
        return redirect(url_for("team"))
    if member.get("disabled"):
        flash(f"{member['name']} is already disabled.", "error")
        return redirect(url_for("team"))
    if member["role"] == "admin" and not any(
            m["role"] == "admin" and not m.get("disabled") and m["id"] != member_id for m in roster):
        flash("Can't disable the last active admin. Make someone else an admin first.", "error")
        return redirect(url_for("team"))
    member["disabled"]        = 1
    member["disabled_at"]     = datetime.now().isoformat()
    member["disabled_by"]     = session["user"]["name"]
    member["disabled_reason"] = reason
    save_roster(roster)
    open_count = sum(1 for t in load_todos()
                     if member["name"] in split_assignees(t["assignee"]) and t["status"] != "Completed")
    db.log_audit(session["user"]["name"], "Disabled team member", f"{member['name']}. Reason: {reason}")
    msg = f"{member['name']} has been disabled and will be signed out on their next click."
    if open_count:
        msg += f" They still have {open_count} open to-do(s) to hand over."
    flash(msg, "success")
    return redirect(url_for("team"))

@app.route("/enable-member", methods=["POST"])
@login_required
@admin_required
def enable_member():
    member_id = request.form.get("id")
    reason    = request.form.get("reason", "").strip()
    roster = load_roster()
    member = next((m for m in roster if m["id"] == member_id), None)
    if not member or not member.get("disabled"):
        flash("That account isn't disabled.", "error")
        return redirect(url_for("team"))
    if not reason:
        flash("Give a reason for re-enabling the account.", "error")
        return redirect(url_for("team"))
    member["disabled"]        = 0
    member["disabled_at"]     = None
    member["disabled_by"]     = None
    member["disabled_reason"] = None
    save_roster(roster)
    db.log_audit(session["user"]["name"], "Re-enabled team member", f"{member['name']}. Reason: {reason}")
    flash(f"{member['name']} can sign in again.", "success")
    return redirect(url_for("team"))

@app.route("/remove-member", methods=["POST"])
@login_required
@admin_required
def remove_member():
    member_id = request.form.get("id")
    roster = load_roster()
    removed = next((m for m in roster if m["id"] == member_id), None)
    roster = [m for m in roster if m["id"] != member_id]
    save_roster(roster)
    db.log_audit(session["user"]["name"], "Removed team member", removed["name"] if removed else member_id)
    flash("Member removed.", "success")
    return redirect(url_for("team"))

# Custom Jinja2 filters
@app.template_filter('enumerate')
def enumerate_filter(iterable):
    return enumerate(iterable)

@app.context_processor
def inject_user():
    # Christmas hat on the logo, automatically off after 31 Dec 2026
    xmas = date.today() <= date(2026, 12, 31)
    return {"logo_xmas": xmas,
            "current_user": session.get("user"),
            "project_color": project_color, "project_ink": project_ink,
            "project_tint": project_tint, "split_assignees": split_assignees}

if __name__ == "__main__":
    import os
    app.run(debug=True, port=int(os.environ.get("PORT", 5001)))
