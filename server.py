"""Web dashboard and built-in IST scheduler for Render Free Tier.

Run on Render with:
  gunicorn server:app --workers 1 --threads 4 --timeout 180 --bind 0.0.0.0:$PORT

Important: Keep --workers 1 so only one scheduler runs and Playwright never
runs two Chromium browsers simultaneously inside Render's 512 MB free tier.
"""
import asyncio
import atexit
import datetime as dt
import hmac
import os
import re
import secrets
import shutil
import tempfile
import threading
import urllib.parse
from collections import deque
from zoneinfo import ZoneInfo

import openpyxl
import requests
from apscheduler.schedulers.background import BackgroundScheduler
from apscheduler.triggers.cron import CronTrigger
from flask import Flask, jsonify, redirect, render_template_string, request, send_file, session, url_for

import karmik
import run as fleet_run

IST = ZoneInfo("Asia/Kolkata")
DASHBOARD_PASSWORD = os.environ.get("DASHBOARD_PASSWORD", "")
AUTO_SCHEDULE = (os.environ.get("AUTO_SCHEDULE", "true").strip().lower() not in ("0", "false", "no"))

JOB_META = [
    {
        "id": "status_0940",
        "title": "Fleet Status",
        "desc": "Running, Finished, and Remaining vehicles in one Excel report.",
        "schedule_label": "Daily at 09:40 IST",
        "cron": {"hour": 9, "minute": 40},
    },
    {
        "id": "charge_check",
        "title": "Low Charge Alert",
        "desc": "Checks battery charge and emails only if any vehicle is below threshold.",
        "schedule_label": "09:00, 10:00, 11:00, 12:00 IST",
        "cron": {"hour": "9-12", "minute": 0},
    },
    {
        "id": "finished_1200",
        "title": "Finished Vehicles",
        "desc": "All finished vehicles sorted by distance with colour coding.",
        "schedule_label": "Daily at 12:00 IST",
        "cron": {"hour": 12, "minute": 0},
    },
    {
        "id": "pending_1500",
        "title": "Pending Vehicles",
        "desc": "Vehicles still under Covering route status.",
        "schedule_label": "Daily at 15:00 IST",
        "cron": {"hour": 15, "minute": 0},
    },
    {
        "id": "distance_1530",
        "title": "Trips & Distance",
        "desc": "All vehicles sorted by dumpyard trips (most to least), then distance.",
        "schedule_label": "Daily at 15:30 IST",
        "cron": {"hour": 15, "minute": 30},
    },
    {
        "id": "daily_ops_1600",
        "title": "Daily Vehicle Operations",
        "desc": "Fetches from Reports section (4\u20135 PM IST) and sends the colour-coded 21-column Excel with Find Vehicle sheet.",
        "schedule_label": "Auto-checks 16:00\u201317:00 IST (every 10 min until sent)",
        "cron": {"hour": 16, "minute": "0,10,20,30,40,50"},
        "extra_crons": [{"hour": 17, "minute": 0}],
    },
]
KARMIK_JOB = {
    "id": "karmik_checkins",
    "title": "Karmik Guntur Check-ins",
    "desc": "Downloads Guntur check-in exports from Karmik and builds a colour-coded report showing Supervisors first, then Drivers, with totals.",
}
KARMIK_ADD_JOB = {
    "id": "karmik_add_attendance",
    "title": "Karmik Add Attendance",
    "desc": "Adds manual Karmik attendance entries for a single date or From\u2013To date range.",
}
JOB_BY_ID = {j["id"]: j for j in JOB_META}
JOB_BY_ID[KARMIK_JOB["id"]] = KARMIK_JOB
JOB_BY_ID[KARMIK_ADD_JOB["id"]] = KARMIK_ADD_JOB

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY") or secrets.token_hex(32)

_job_lock = threading.Lock()
_state_lock = threading.Lock()
_current_job = None
_history = deque(maxlen=30)
_scheduler = None
_daily_ops_sent_date = None
_latest_files = {}
_latest_karmik = None
_latest_karmik_add = None
_latest_dir = tempfile.mkdtemp(prefix="fleet_latest_")
atexit.register(lambda: shutil.rmtree(_latest_dir, ignore_errors=True))


def _save_karmik_summary(summary):
    global _latest_karmik
    if not summary:
        return
    with _state_lock:
        _latest_karmik = {
            **summary,
            "updated_at": _now_str(),
        }


def _save_karmik_add_result(result):
    global _latest_karmik_add
    if not result:
        return
    with _state_lock:
        _latest_karmik_add = {
            **result,
            "updated_at": _now_str(),
        }


def _save_latest_files(job_id, files_dict):
    if not files_dict:
        return
    stamp = _now_str()
    with _state_lock:
        slot = _latest_files.setdefault(job_id, {})
        for ext, meta in files_dict.items():
            if ext in ("xlsx", "pdf") and os.path.exists(meta["path"]):
                slot[ext] = {"path": meta["path"], "name": meta["name"], "updated_at": stamp}


def _public_latest_files():
    with _state_lock:
        return {
            job_id: {
                ext: {"name": m["name"], "updated_at": m["updated_at"]}
                for ext, m in formats.items()
                if os.path.exists(m["path"])
            }
            for job_id, formats in _latest_files.items()
        }


def _now_str():
    return dt.datetime.now(IST).strftime("%d %b %Y %H:%M:%S IST")


def _record_start(job_id, trigger):
    global _current_job
    with _state_lock:
        _current_job = {
            "job": job_id,
            "title": JOB_BY_ID[job_id]["title"],
            "trigger": trigger,
            "started_at": _now_str(),
        }


def _record_finish(job_id, trigger, started_at, status, message):
    global _current_job
    with _state_lock:
        _current_job = None
        _history.appendleft({
            "job": job_id,
            "title": JOB_BY_ID[job_id]["title"],
            "trigger": trigger,
            "started_at": started_at,
            "finished_at": _now_str(),
            "status": status,
            "message": message,
        })


def _run_job_sync(job_id, trigger="manual", send_mail=True):
    global _daily_ops_sent_date
    today_ist = dt.datetime.now(IST).strftime("%Y-%m-%d")
    if trigger == "auto" and job_id == "daily_ops_1600" and _daily_ops_sent_date == today_ist:
        return True, f"Already sent today ({today_ist})."

    if not _job_lock.acquire(blocking=False):
        return False, "Another report job is already running. Please wait."
    started_at = _now_str()
    _record_start(job_id, trigger)
    # Between 16:00 and 16:50 auto-checks, silently retry if report isn't posted yet;
    # alert on the final 17:00 IST attempt or on manual clicks.
    is_final_auto = (job_id == "daily_ops_1600" and trigger == "auto" and dt.datetime.now(IST).hour >= 17)
    notify_err = True if (job_id != "daily_ops_1600" or trigger != "auto" or is_final_auto) else False
    try:
        res = fleet_run.execute_job(job_id, notify_error=notify_err, keep_dir=_latest_dir, send_mail=send_mail)
        _save_latest_files(job_id, res.get("files"))
        if job_id == "karmik_checkins":
            _save_karmik_summary(res.get("karmik_summary"))
        if job_id == "daily_ops_1600" and send_mail and res["status"] == "ok":
            _daily_ops_sent_date = today_ist
        _record_finish(job_id, trigger, started_at, res["status"], res["message"])
        return True, res["message"]
    except Exception as exc:
        _record_finish(job_id, trigger, started_at, "error", str(exc) or exc.__class__.__name__)
        return False, str(exc)
    finally:
        _job_lock.release()


def _start_job_async(job_id, trigger="manual", send_mail=True):
    global _daily_ops_sent_date
    if not _job_lock.acquire(blocking=False):
        return False, "Another report job is already running. Please wait."
    started_at = _now_str()
    _record_start(job_id, trigger)

    def _worker():
        global _daily_ops_sent_date
        try:
            res = fleet_run.execute_job(job_id, keep_dir=_latest_dir, send_mail=send_mail, notify_error=send_mail)
            _save_latest_files(job_id, res.get("files"))
            if job_id == "karmik_checkins":
                _save_karmik_summary(res.get("karmik_summary"))
            if job_id == "daily_ops_1600" and send_mail and res["status"] == "ok":
                _daily_ops_sent_date = dt.datetime.now(IST).strftime("%Y-%m-%d")
            _record_finish(job_id, trigger, started_at, res["status"], res["message"])
        except Exception as exc:
            _record_finish(job_id, trigger, started_at, "error", str(exc) or exc.__class__.__name__)
        finally:
            _job_lock.release()

    threading.Thread(target=_worker, daemon=True, name=f"job-{job_id}").start()
    action = "Started" if send_mail else "Generating files for"
    return True, f"{action} '{JOB_BY_ID[job_id]['title']}'."


def start_scheduler():
    global _scheduler
    if _scheduler is not None or not AUTO_SCHEDULE:
        return _scheduler
    sched = BackgroundScheduler(timezone=IST)
    for meta in JOB_META:
        sched.add_job(
            func=_run_job_sync,
            trigger=CronTrigger(timezone=IST, **meta["cron"]),
            args=[meta["id"], "auto"],
            id=meta["id"],
            name=meta["title"],
            replace_existing=True,
            coalesce=True,
            max_instances=1,
            misfire_grace_time=300,
        )
        for extra_idx, extra_cron in enumerate(meta.get("extra_crons", []), 1):
            sched.add_job(
                func=_run_job_sync,
                trigger=CronTrigger(timezone=IST, **extra_cron),
                args=[meta["id"], "auto"],
                id=f"{meta['id']}_extra_{extra_idx}",
                name=f"{meta['title']} (final check)",
                replace_existing=True,
                coalesce=True,
                max_instances=1,
                misfire_grace_time=300,
            )
    sched.start()
    atexit.register(lambda: sched.shutdown(wait=False) if sched.running else None)
    _scheduler = sched
    return sched


def _next_runs():
    out = {}
    if _scheduler and _scheduler.running:
        for job in _scheduler.get_jobs():
            nxt = job.next_run_time
            if not nxt:
                continue
            base_id = job.id.split("_extra_")[0]
            prev = out.get(base_id)
            if prev is None or nxt < prev[0]:
                out[base_id] = (nxt, nxt.astimezone(IST).strftime("%d %b %Y %H:%M IST"))
    return {k: v[1] for k, v in out.items()}


def _api_key_valid():
    if not DASHBOARD_PASSWORD:
        return False
    provided = request.headers.get("X-API-Key") or request.args.get("key") or ""
    return bool(provided) and hmac.compare_digest(provided, DASHBOARD_PASSWORD)


def _is_authenticated():
    if not DASHBOARD_PASSWORD:
        return True
    return bool(session.get("authed")) or _api_key_valid()


def _require_auth_json():
    if not _is_authenticated():
        return jsonify({"error": "Unauthorized. Sign in or pass X-API-Key / ?key=."}), 401
    return None


@app.route("/health")
def health():
    return jsonify({
        "status": "ok",
        "scheduler_running": bool(_scheduler and _scheduler.running),
        "auto_schedule": AUTO_SCHEDULE,
        "time_ist": _now_str(),
    })


@app.route("/login", methods=["GET", "POST"])
def login():
    if not DASHBOARD_PASSWORD:
        return redirect(url_for("index"))
    error = None
    if request.method == "POST":
        pwd = request.form.get("password", "")
        if hmac.compare_digest(pwd, DASHBOARD_PASSWORD):
            session["authed"] = True
            return redirect(url_for("index"))
        error = "Incorrect password."
    return render_template_string(LOGIN_HTML, error=error)


def _oauth_redirect_uri():
    explicit = (os.environ.get("GMAIL_REDIRECT_URI") or "").strip()
    if explicit:
        return explicit
    scheme = request.headers.get("X-Forwarded-Proto", request.scheme).split(",")[0].strip()
    if request.host.endswith(".onrender.com"):
        scheme = "https"
    return f"{scheme}://{request.host}/oauth2callback"


@app.route("/auth/google")
def auth_google():
    if DASHBOARD_PASSWORD and not _is_authenticated():
        return redirect(url_for("login"))
    client_id = (os.environ.get("GMAIL_CLIENT_ID") or "").strip()
    client_secret = (os.environ.get("GMAIL_CLIENT_SECRET") or "").strip()
    if not client_id or not client_secret:
        return (
            "<h2>Missing Google OAuth credentials</h2>"
            "<p>Add <code>GMAIL_CLIENT_ID</code> and <code>GMAIL_CLIENT_SECRET</code> in "
            "Render &rarr; Environment first, then open <code>/auth/google</code> again.</p>"
            "<p><a href='/'>&larr; Back to dashboard</a></p>",
            400,
        )
    state = secrets.token_urlsafe(24)
    session["oauth_state"] = state
    redirect_uri = _oauth_redirect_uri()
    params = {
        "client_id": client_id,
        "redirect_uri": redirect_uri,
        "response_type": "code",
        "scope": "https://www.googleapis.com/auth/gmail.send",
        "access_type": "offline",
        "prompt": "consent",
        "state": state,
    }
    return redirect("https://accounts.google.com/o/oauth2/v2/auth?" + urllib.parse.urlencode(params))


@app.route("/oauth2callback")
def oauth2callback():
    if DASHBOARD_PASSWORD and not _is_authenticated():
        return redirect(url_for("login"))
    expected_state = session.pop("oauth_state", "")
    got_state = request.args.get("state", "")
    if not expected_state or not got_state or not hmac.compare_digest(expected_state, got_state):
        return (
            "<h2>Invalid OAuth state</h2>"
            "<p>Please start again from <a href='/auth/google'>/auth/google</a>.</p>",
            400,
        )
    err = request.args.get("error")
    if err:
        return f"<h2>Google OAuth Error</h2><p>{err}</p><p><a href='/'>&larr; Back</a></p>", 400
    code = request.args.get("code", "")
    if not code:
        return "<h2>Missing authorization code</h2><p><a href='/auth/google'>Try again</a></p>", 400

    redirect_uri = _oauth_redirect_uri()
    r = requests.post(
        "https://oauth2.googleapis.com/token",
        data={
            "client_id": os.environ["GMAIL_CLIENT_ID"].strip(),
            "client_secret": os.environ["GMAIL_CLIENT_SECRET"].strip(),
            "code": code,
            "grant_type": "authorization_code",
            "redirect_uri": redirect_uri,
        },
        timeout=30,
    )
    if r.status_code >= 300:
        return (
            f"<h2>Token exchange failed ({r.status_code})</h2>"
            f"<pre>{r.text}</pre><p>Redirect URI used: <code>{redirect_uri}</code></p>",
            400,
        )
    refresh_token = r.json().get("refresh_token")
    if not refresh_token:
        return (
            "<h2>No refresh_token returned</h2>"
            "<p>Make sure you approved consent, then retry <a href='/auth/google'>/auth/google</a>.</p>",
            400,
        )
    # Apply immediately in this running process, and show value to persist in Render Environment
    os.environ["GMAIL_REFRESH_TOKEN"] = refresh_token
    os.environ["EMAIL_PROVIDER"] = "gmail"
    return render_template_string(
        """<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Gmail Connected</title>
<style>
  body { font-family:system-ui,sans-serif; background:#0f172a; color:#e2e8f0; margin:0; padding:24px; }
  .box { max-width:720px; margin:24px auto; background:#1e293b; border:1px solid #334155; border-radius:12px; padding:24px; }
  pre { background:#0f172a; padding:12px; border-radius:8px; overflow-x:auto; color:#86efac; border:1px solid #16a34a; }
  a { color:#7dd3fc; }
</style></head>
<body><div class="box">
  <h2>Gmail API Connected!</h2>
  <p>Gmail sending is <strong>active right now</strong>. To keep it saved across Render restarts, add these two variables in <strong>Render &rarr; Environment</strong>:</p>
  <pre>EMAIL_PROVIDER=gmail
GMAIL_REFRESH_TOKEN={{ token }}</pre>
  <p><a href="/">&larr; Back to Fleet Reports Dashboard</a></p>
</div></body></html>""",
        token=refresh_token,
    )


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login" if DASHBOARD_PASSWORD else "index"))


@app.route("/")
def index():
    if DASHBOARD_PASSWORD and not _is_authenticated():
        return redirect(url_for("login"))
    return render_template_string(
        DASHBOARD_HTML,
        jobs=JOB_META,
        next_runs=_next_runs(),
        auth_enabled=bool(DASHBOARD_PASSWORD),
        auto_schedule=AUTO_SCHEDULE,
        threshold=os.environ.get("CHARGE_THRESHOLD", "35"),
        recipient=os.environ.get("REPORT_TO_EMAIL") or "not configured",
    )


@app.route("/api/status")
def api_status():
    err = _require_auth_json()
    if err:
        return err
    with _state_lock:
        current = dict(_current_job) if _current_job else None
        history = list(_history)
    return jsonify({
        "time_ist": _now_str(),
        "scheduler_running": bool(_scheduler and _scheduler.running),
        "auto_schedule": AUTO_SCHEDULE,
        "current_job": current,
        "next_runs": _next_runs(),
        "latest_files": _public_latest_files(),
        "karmik_meta": {
            "ready": bool(_latest_karmik),
            "updated_at": _latest_karmik["updated_at"] if _latest_karmik else None,
            "date_label": _latest_karmik["date_label"] if _latest_karmik else None,
            "total": _latest_karmik["total"] if _latest_karmik else None,
        },
        "karmik_add_meta": {
            "ready": bool(_latest_karmik_add),
            "updated_at": _latest_karmik_add["updated_at"] if _latest_karmik_add else None,
        },
        "history": history,
    })


@app.route("/api/karmik/latest")
def api_karmik_latest():
    err = _require_auth_json()
    if err:
        return err
    with _state_lock:
        if not _latest_karmik:
            return jsonify({"ready": False})
        return jsonify({"ready": True, **_latest_karmik})


@app.route("/api/karmik/add-attendance/latest")
def api_karmik_add_latest():
    err = _require_auth_json()
    if err:
        return err
    with _state_lock:
        if not _latest_karmik_add:
            return jsonify({"ready": False})
        return jsonify({"ready": True, **_latest_karmik_add})


@app.route("/api/karmik/employees/search", methods=["POST"])
def api_karmik_employees_search():
    err = _require_auth_json()
    if err:
        return err
    body = request.get_json(silent=True) or {}
    query = str(body.get("query") or "").strip()
    if len(query) < 2:
        return jsonify({"error": "Enter at least 2 characters (name, Aadhaar, mobile, or PAN)."}), 400
    if not _job_lock.acquire(blocking=False):
        return jsonify({"error": "Another browser job is currently running. Please wait and retry."}), 409
    try:
        employees = asyncio.run(karmik.search_karmik_employees(query))
        return jsonify({"query": query, "employees": employees})
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception as exc:
        return jsonify({"error": str(exc) or exc.__class__.__name__}), 500
    finally:
        _job_lock.release()


@app.route("/api/karmik/add-attendance", methods=["POST"])
def api_karmik_add_attendance():
    err = _require_auth_json()
    if err:
        return err
    body = request.get_json(silent=True) or {}
    query = str(body.get("query") or "").strip()
    emp_code = str(body.get("emp_code") or "").strip() or None
    check_in_time = str(body.get("check_in_time") or "06:00").strip()
    check_out_time = str(body.get("check_out_time") or "11:30").strip()
    raw_entries = body.get("entries")

    try:
        if not query:
            raise ValueError("Employee name, Aadhaar, mobile, or PAN is required.")
        ci = karmik._validate_hhmm(check_in_time, "Check-in time")
        co = karmik._validate_hhmm(check_out_time, "Check-out time")
        if co <= ci:
            raise ValueError(f"Check-out time ({co}) must be later than Check-in time ({ci}).")
        if raw_entries is not None:
            entries = karmik.normalize_attendance_entries(raw_entries)
            dates = [e["date"] for e in entries]
            reason_summary = (
                entries[0]["reason"]
                if len({e["reason"] for e in entries}) == 1
                else f"{len({e['reason'] for e in entries})} different reasons"
            )
            mode_label = "individual"
        else:
            from_date = str(body.get("from_date") or "").strip()
            to_date = str(body.get("to_date") or "").strip() or from_date
            reason = str(body.get("reason") or "").strip()
            dates = karmik.expand_date_range(from_date, to_date)
            if not reason:
                raise ValueError("Reason is required.")
            entries = None
            reason_summary = reason
            mode_label = "range"
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400

    if not _job_lock.acquire(blocking=False):
        return jsonify({"error": "Another browser job is already running. Please wait."}), 409

    job_id = "karmik_add_attendance"
    started_at = _now_str()
    _record_start(job_id, "manual")

    def _worker():
        try:
            if entries is not None:
                res = asyncio.run(
                    karmik.add_karmik_attendance(
                        query=query,
                        check_in_time=ci,
                        check_out_time=co,
                        emp_code=emp_code,
                        entries=entries,
                    )
                )
            else:
                res = asyncio.run(
                    karmik.add_karmik_attendance(
                        query=query,
                        from_date=dates[0],
                        to_date=dates[-1],
                        check_in_time=ci,
                        check_out_time=co,
                        reason=reason_summary,
                        emp_code=emp_code,
                    )
                )
            _save_karmik_add_result(res)
            status = "ok" if res["failed"] == 0 else "error"
            emp_label = f"{res['employee_name']} ({res['emp_code']})" if res.get("emp_code") else res["employee_name"]
            span_label = (
                f"{res['total']} individual date{'s' if res['total'] != 1 else ''}"
                if res.get("mode") == "individual"
                else f"{res['from_date']} to {res['to_date']}"
            )
            msg = (
                f"{emp_label}: {res['succeeded']}/{res['total']} saved "
                f"({span_label}, {res['check_in_time']}\u2013{res['check_out_time']})."
            )
            _record_finish(job_id, "manual", started_at, status, msg)
        except Exception as exc:
            err_msg = str(exc) or exc.__class__.__name__
            _save_karmik_add_result({
                "employee_name": query,
                "emp_code": emp_code or "",
                "from_date": min(dates),
                "to_date": max(dates),
                "check_in_time": ci,
                "check_out_time": co,
                "reason": reason_summary,
                "mode": mode_label,
                "total": len(dates),
                "succeeded": 0,
                "failed": len(dates),
                "error": err_msg,
                "results": [],
            })
            _record_finish(job_id, "manual", started_at, "error", err_msg)
        finally:
            _job_lock.release()

    threading.Thread(target=_worker, daemon=True, name="job-karmik-add").start()
    if entries is not None:
        label = f"{len(entries)} date{'s' if len(entries) != 1 else ''} with individual reasons"
    else:
        label = f"{dates[0]}" if len(dates) == 1 else f"{dates[0]} to {dates[-1]} ({len(dates)} days)"
    return jsonify({
        "started": True,
        "message": f"Adding attendance for '{query}' on {label}.",
    }), 202


@app.route("/api/trigger/<job_id>", methods=["POST", "GET"])
def api_trigger(job_id):
    if request.method == "GET" and not _api_key_valid():
        if DASHBOARD_PASSWORD:
            return jsonify({"error": "GET trigger requires ?key=DASHBOARD_PASSWORD or X-API-Key header."}), 401
        return jsonify({"error": "Use POST to trigger jobs from the dashboard."}), 405
    err = _require_auth_json()
    if err:
        return err
    if job_id not in JOB_BY_ID:
        return jsonify({"error": f"Unknown job '{job_id}'", "valid_jobs": list(JOB_BY_ID.keys())}), 404
    send_mail = request.args.get("email", "1").strip().lower() not in ("0", "false", "no")
    trigger = "external" if request.method == "GET" else ("download-only" if not send_mail else "manual")
    started, message = _start_job_async(job_id, trigger=trigger, send_mail=send_mail)
    code = 202 if started else 409
    return jsonify({"started": started, "job": job_id, "message": message}), code


@app.route("/api/download/<job_id>/<fmt>")
def api_download(job_id, fmt):
    err = _require_auth_json()
    if err:
        return err
    fmt = fmt.lower()
    if job_id not in JOB_BY_ID or fmt not in ("xlsx", "pdf"):
        return jsonify({"error": "Invalid report or file format."}), 404
    with _state_lock:
        meta = _latest_files.get(job_id, {}).get(fmt)
    if not meta or not os.path.exists(meta["path"]):
        return jsonify({"error": f"No {fmt.upper()} file available yet for '{job_id}'. Click Send Report Now or Generate Only first."}), 404
    mimetype = (
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        if fmt == "xlsx" else "application/pdf"
    )
    return send_file(meta["path"], as_attachment=True, download_name=meta["name"], mimetype=mimetype)


def _norm_veh_token(raw):
    s = str(raw or "").strip().upper()
    m = re.fullmatch(r"(?:HPL\s*[-_]?\s*)?(\d+)(?:\.0+)?", s)
    return f"HPL {int(m.group(1))}" if m else s


def _fmt_lookup_val(val, nfmt=None):
    if val is None or str(val).strip() == "":
        return "-"
    if isinstance(val, (dt.time, dt.datetime)):
        return f"{val.hour}:{val.minute:02d}"
    if isinstance(val, dt.timedelta):
        mins = int(round(val.total_seconds() / 60))
        return f"{mins // 60}h {mins % 60:02d}m"
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if nfmt == "00":
            return f"{int(val):02d}"
        if nfmt == '"HPL "0':
            return f"HPL {int(val)}"
        if nfmt == "0.0":
            return f"{float(val):.1f}"
        if float(val).is_integer():
            return f"{int(round(val)):,}"
        return f"{val:.1f}"
    return str(val)


@app.route("/api/find-vehicle")
def api_find_vehicle():
    err = _require_auth_json()
    if err:
        return err
    q = (request.args.get("q") or "").strip()
    if not q:
        return jsonify({"error": "Enter a vehicle number (e.g. 71 or HPL 71)."}), 400
    target = _norm_veh_token(q)

    # Prefer Daily Vehicle Operations (richest 20-field data), then newest available Excel
    preferred = ["daily_ops_1600", "distance_1530", "status_0940", "finished_1200", "pending_1500"]
    with _state_lock:
        candidates = []
        for jid in preferred:
            m = _latest_files.get(jid, {}).get("xlsx")
            if m and os.path.exists(m["path"]):
                candidates.append((jid, m))

    if not candidates:
        return jsonify({"found": False, "error": "No report generated yet since restart. Click Generate Only or Send Report Now first."}), 404

    for jid, meta in candidates:
        wb = openpyxl.load_workbook(meta["path"], data_only=True)
        ws = wb[wb.sheetnames[0]]
        if jid == "daily_ops_1600":
            headers = [ws.cell(3, c).value for c in range(2, 22)]
            for r in range(4, ws.max_row + 1):
                c_val = ws.cell(r, 3).value
                if c_val is None:
                    break
                if _norm_veh_token(c_val) == target:
                    fields = [
                        {"label": str(headers[i] or ""), "value": _fmt_lookup_val(ws.cell(r, i + 2).value, ws.cell(r, i + 2).number_format)}
                        for i in range(len(headers))
                    ]
                    return jsonify({"found": True, "vehicle": target, "source": JOB_BY_ID[jid]["title"], "updated_at": meta["updated_at"], "fields": fields})
        elif jid == "status_0940":
            headers = ["Ward No.", "Vehicle", "Driver", "Status", "Dist. today (km)", "Dumpyard trips"]
            for r in range(1, ws.max_row + 1):
                v = ws.cell(r, 2).value
                if v and _norm_veh_token(v) == target:
                    fields = [
                        {"label": headers[i], "value": _fmt_lookup_val(ws.cell(r, i + 1).value)}
                        for i in range(len(headers))
                    ]
                    return jsonify({"found": True, "vehicle": target, "source": JOB_BY_ID[jid]["title"], "updated_at": meta["updated_at"], "fields": fields})
        else:
            hdr_row = 1 if jid == "finished_1200" else 3
            max_c = 5 if jid == "finished_1200" else (6 if jid == "pending_1500" else 7)
            veh_c = 2 if jid in ("finished_1200", "pending_1500") else 3
            headers = [ws.cell(hdr_row, c).value for c in range(1, max_c + 1)]
            for r in range(hdr_row + 1, ws.max_row + 1):
                v = ws.cell(r, veh_c).value
                if v and _norm_veh_token(v) == target:
                    fields = [
                        {"label": str(headers[i] or ""), "value": _fmt_lookup_val(ws.cell(r, i + 1).value)}
                        for i in range(len(headers))
                    ]
                    return jsonify({"found": True, "vehicle": target, "source": JOB_BY_ID[jid]["title"], "updated_at": meta["updated_at"], "fields": fields})

    return jsonify({"found": False, "vehicle": target, "error": f"Vehicle '{target}' not found in generated reports."}), 404


LOGIN_HTML = """<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Hasper Work Automation — Sign In</title>
  <style>
    body { margin:0; font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif; background:#0f172a; color:#e2e8f0; display:grid; place-items:center; min-height:100vh; }
    .box { width:100%; max-width:360px; background:#1e293b; border:1px solid #334155; border-radius:12px; padding:28px; box-shadow:0 12px 32px rgba(0,0,0,.35); }
    h1 { margin:0 0 8px; font-size:20px; }
    p { margin:0 0 20px; color:#94a3b8; font-size:14px; }
    input { width:100%; box-sizing:border-box; padding:10px 12px; border-radius:8px; border:1px solid #475569; background:#0f172a; color:#f8fafc; font-size:15px; margin-bottom:14px; }
    button { width:100%; padding:10px; border:0; border-radius:8px; background:#2563eb; color:#fff; font-weight:600; font-size:15px; cursor:pointer; }
    button:hover { background:#1d4ed8; }
    .err { background:#7f1d1d; color:#fecaca; padding:8px 10px; border-radius:6px; font-size:13px; margin-bottom:12px; }
  </style>
</head>
<body>
  <form class="box" method="post">
    <h1>Hasper Work Automation</h1>
    <p>Enter your dashboard password to continue.</p>
    {% if error %}<div class="err">{{ error }}</div>{% endif %}
    <input type="password" name="password" placeholder="Dashboard password" required autofocus>
    <button type="submit">Sign In</button>
  </form>
</body>
</html>"""

DASHBOARD_HTML = """<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Hasper Work Automation</title>
  <style>
    :root { color-scheme: dark; }
    * { box-sizing: border-box; }
    body { margin:0; font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif; background:#0f172a; color:#e2e8f0; }
    .wrap { max-width:980px; margin:0 auto; padding:24px 16px 48px; }
    header { display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:12px; margin-bottom:18px; }
    h1 { margin:0; font-size:24px; }
    .sub { color:#94a3b8; font-size:13px; margin-top:4px; }
    .nav-tabs { display:flex; gap:10px; margin-bottom:20px; background:#1e293b; border:1px solid #334155; padding:6px; border-radius:12px; }
    .nav-tab { flex:1; border:0; border-radius:8px; padding:10px 16px; background:transparent; color:#94a3b8; font-weight:700; font-size:14px; cursor:pointer; transition:all .15s ease; }
    .nav-tab:hover { color:#f8fafc; background:rgba(255,255,255,.04); }
    .nav-tab.active { background:#2563eb; color:#fff; box-shadow:0 2px 8px rgba(37,99,235,.35); }
    .tab-pane { display:none; }
    .tab-pane.active { display:block; }
    .karmik-hero { background:#1e293b; border:1px solid #334155; border-radius:12px; padding:20px; margin-bottom:18px; }
    .karmik-hero h2 { margin:0 0 6px; font-size:18px; }
    .karmik-hero p { margin:0 0 14px; color:#94a3b8; font-size:13px; line-height:1.5; }
    .karmik-actions { display:flex; flex-wrap:wrap; gap:10px; align-items:center; }
    .karmik-actions button.send { padding:10px 18px; }
    .karmik-actions button.gen { flex:0 0 auto; padding:10px 16px; font-size:13px; }
    .karmik-dl-row { display:flex; flex-wrap:wrap; gap:10px; margin-top:12px; }
    .karmik-dl-row a.dl { flex:0 0 150px; padding:8px 12px; font-size:13px; }
    .kpi-grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(165px,1fr)); gap:12px; margin-bottom:14px; }
    .kpi-card { background:#1e293b; border:1px solid #334155; border-radius:10px; padding:14px 16px; }
    .kpi-card.primary { background:#052e16; border-color:#16a34a; }
    .kpi-card.blue { background:#172554; border-color:#3b82f6; }
    .kpi-card.teal { background:#042f2e; border-color:#14b8a6; }
    .kpi-card.amber { background:#451a03; border-color:#f59e0b; }
    .kpi-card.purple { background:#2e1065; border-color:#a855f7; }
    .kpi-card.sky { background:#0c4a6e; border-color:#38bdf8; }
    .kpi-lbl { font-size:11px; color:#94a3b8; text-transform:uppercase; font-weight:700; letter-spacing:.04em; }
    .kpi-card.primary .kpi-lbl { color:#86efac; }
    .kpi-card.blue .kpi-lbl { color:#93c5fd; }
    .kpi-card.teal .kpi-lbl { color:#5eead4; }
    .kpi-card.amber .kpi-lbl { color:#fcd34d; }
    .kpi-card.purple .kpi-lbl { color:#d8b4fe; }
    .kpi-card.sky .kpi-lbl { color:#7dd3fc; }
    .kpi-val { font-size:24px; font-weight:800; color:#f8fafc; margin-top:4px; }
    .kpi-card.primary .kpi-val { color:#4ade80; }
    .kpi-card.blue .kpi-val { color:#60a5fa; }
    .kpi-card.teal .kpi-val { color:#2dd4bf; }
    .kpi-card.amber .kpi-val { color:#fbbf24; }
    .kpi-card.purple .kpi-val { color:#c084fc; }
    .kpi-card.sky .kpi-val { color:#38bdf8; }
    .kpi-val.sm { font-size:18px; }
    .reg-chips { display:flex; flex-wrap:wrap; gap:8px; margin-bottom:16px; }
    .chip { background:#1e293b; border:1px solid #334155; border-radius:999px; padding:5px 12px; font-size:12px; color:#cbd5e1; }
    .chip strong { color:inherit; }
    .rpill { display:inline-block; padding:3px 10px; border-radius:999px; font-size:11.5px; font-weight:700; }
    .tpill { display:inline-block; padding:3px 10px; border-radius:6px; font-size:12px; font-weight:700; }
    .karmik-search { padding:8px 12px; border-radius:8px; border:1px solid #475569; background:#0f172a; color:#f8fafc; font-size:13px; min-width:220px; }
    .ka-grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(175px,1fr)); gap:12px; margin-bottom:12px; }
    .ka-field { display:flex; flex-direction:column; gap:5px; }
    .ka-field label { font-size:11.5px; color:#94a3b8; font-weight:700; text-transform:uppercase; letter-spacing:.03em; }
    .ka-field input, .ka-field select, .ka-field textarea { width:100%; padding:9px 11px; border-radius:8px; border:1px solid #475569; background:#0f172a; color:#f8fafc; font-size:13px; font-family:inherit; }
    .ka-field textarea { resize:vertical; min-height:66px; }
    .ka-search-row { display:flex; gap:8px; flex-wrap:wrap; align-items:flex-end; margin-bottom:12px; }
    .ka-search-row .ka-field { flex:1; min-width:220px; }
    .ka-note { font-size:12px; color:#94a3b8; margin:0 0 14px; line-height:1.45; }
    .ka-msg { margin-top:10px; font-size:13px; padding:9px 12px; border-radius:8px; display:none; }
    .ka-msg.ok { display:block; background:#052e16; border:1px solid #16a34a; color:#86efac; }
    .ka-msg.err { display:block; background:#450a0a; border:1px solid #dc2626; color:#fca5a5; }
    .ka-msg.info { display:block; background:#172554; border:1px solid #2563eb; color:#bfdbfe; }
    .ka-modes { display:flex; gap:8px; margin-bottom:14px; background:#0f172a; border:1px solid #334155; padding:4px; border-radius:10px; }
    .ka-mode-btn { flex:1; border:0; border-radius:7px; padding:8px 12px; background:transparent; color:#94a3b8; font-weight:700; font-size:12.5px; cursor:pointer; }
    .ka-mode-btn.active { background:#2563eb; color:#fff; }
    .ka-entry-row { display:flex; gap:8px; align-items:center; flex-wrap:wrap; margin-bottom:8px; }
    .ka-entry-row input[type="date"] { flex:0 0 170px; padding:8px 10px; border-radius:8px; border:1px solid #475569; background:#0f172a; color:#f8fafc; font-size:13px; }
    .ka-entry-row input[type="text"] { flex:1; min-width:200px; padding:8px 10px; border-radius:8px; border:1px solid #475569; background:#0f172a; color:#f8fafc; font-size:13px; }
    .ka-rm-btn { border:1px solid #475569; background:#0f172a; color:#fca5a5; border-radius:8px; padding:7px 11px; font-weight:700; font-size:13px; cursor:pointer; }
    .ka-rm-btn:hover { background:#450a0a; border-color:#dc2626; }
    .tbl-scroll { max-height:460px; overflow-y:auto; }
    .tbl-scroll thead th { position:sticky; top:0; background:#0f172a; z-index:1; }
    .pill { display:inline-flex; align-items:center; gap:6px; padding:6px 12px; border-radius:999px; font-size:12px; font-weight:600; background:#1e293b; border:1px solid #334155; }
    .dot { width:8px; height:8px; border-radius:50%; background:#22c55e; }
    .dot.off { background:#ef4444; }
    .dot.busy { background:#f59e0b; animation:pulse 1s infinite; }
    @keyframes pulse { 0%,100%{opacity:1} 50%{opacity:.4} }
    .banner { padding:10px 14px; border-radius:8px; font-size:13px; margin-bottom:16px; }
    .banner.warn { background:#451a03; border:1px solid #92400e; color:#fde68a; }
    .banner.info { background:#172554; border:1px solid #1d4ed8; color:#bfdbfe; }
    .banner.busy { background:#422006; border:1px solid #a16207; color:#fef08a; display:none; }
    .grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(260px,1fr)); gap:14px; margin-bottom:28px; }
    .card { background:#1e293b; border:1px solid #334155; border-radius:12px; padding:18px; display:flex; flex-direction:column; gap:10px; }
    .card h2 { margin:0; font-size:16px; }
    .card p { margin:0; font-size:13px; color:#94a3b8; flex:1; }
    .meta { font-size:12px; color:#cbd5e1; background:#0f172a; padding:8px 10px; border-radius:8px; line-height:1.5; }
    button.send { border:0; border-radius:8px; padding:10px 14px; background:#2563eb; color:#fff; font-weight:600; font-size:14px; cursor:pointer; }
    button.send:hover:not(:disabled) { background:#1d4ed8; }
    button.send:disabled { background:#334155; color:#94a3b8; cursor:not-allowed; }
    .btn-row { display:flex; gap:8px; }
    button.gen { flex:1; border:1px solid #475569; border-radius:8px; padding:7px 10px; background:#0f172a; color:#cbd5e1; font-weight:600; font-size:12px; cursor:pointer; }
    button.gen:hover:not(:disabled) { background:#1e293b; color:#fff; }
    button.gen:disabled { opacity:.5; cursor:not-allowed; }
    a.dl { flex:1; text-align:center; text-decoration:none; border-radius:8px; padding:7px 8px; font-weight:600; font-size:12px; border:1px solid #334155; background:#0f172a; color:#64748b; pointer-events:none; }
    a.dl.ready.xlsx { border-color:#16a34a; color:#86efac; background:#052e16; pointer-events:auto; }
    a.dl.ready.xlsx:hover { background:#14532d; }
    a.dl.ready.pdf { border-color:#dc2626; color:#fca5a5; background:#450a0a; pointer-events:auto; }
    a.dl.ready.pdf:hover { background:#7f1d1d; }
    .dl-note { font-size:11px; color:#64748b; min-height:14px; }
    .hist-dl a { color:#93c5fd; text-decoration:none; font-weight:600; margin-right:8px; font-size:12px; }
    .hist-dl a:hover { text-decoration:underline; }
    .finder { background:#1e293b; border:1px solid #334155; border-radius:12px; padding:16px 18px; margin-bottom:20px; }
    .finder h3 { margin:0 0 10px; font-size:15px; }
    .finder-row { display:flex; gap:8px; flex-wrap:wrap; }
    .finder-row input { flex:1; min-width:180px; padding:9px 12px; border-radius:8px; border:1px solid #475569; background:#0f172a; color:#f8fafc; font-size:14px; }
    .finder-row button { border:0; border-radius:8px; padding:9px 18px; background:#0ea5e9; color:#fff; font-weight:600; font-size:14px; cursor:pointer; }
    .finder-row button:hover { background:#0284c7; }
    .finder-res { margin-top:12px; display:none; }
    .finder-meta { font-size:12px; color:#94a3b8; margin-bottom:8px; }
    .finder-grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(145px,1fr)); gap:8px; }
    .fcell { background:#0f172a; border:1px solid #334155; border-radius:8px; padding:7px 10px; }
    .fcell .fl { font-size:10.5px; color:#94a3b8; text-transform:uppercase; }
    .fcell .fv { font-size:13.5px; font-weight:700; color:#f8fafc; margin-top:2px; }
    .finder-err { color:#fca5a5; font-size:13px; margin-top:8px; }
    .panel { background:#1e293b; border:1px solid #334155; border-radius:12px; overflow:hidden; }
    .panel-head { padding:14px 18px; border-bottom:1px solid #334155; display:flex; justify-content:space-between; align-items:center; }
    .panel-head h3 { margin:0; font-size:15px; }
    table { width:100%; border-collapse:collapse; font-size:13px; }
    th, td { padding:10px 14px; text-align:left; border-bottom:1px solid #334155; vertical-align:top; }
    th { color:#94a3b8; font-weight:600; font-size:12px; }
    tr:last-child td { border-bottom:0; }
    .badge { display:inline-block; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700; text-transform:uppercase; }
    .badge.ok { background:#064e3b; color:#6ee7b7; }
    .badge.skipped { background:#1e3a5f; color:#93c5fd; }
    .badge.error { background:#7f1d1d; color:#fca5a5; }
    .empty { color:#64748b; padding:18px; text-align:center; font-size:13px; }
    a.logout { color:#94a3b8; font-size:12px; text-decoration:none; margin-left:10px; }
    a.logout:hover { color:#fff; }
  </style>
</head>
<body>
  <div class="wrap">
    <header>
      <div>
        <h1>Hasper Work Automation</h1>
        <div class="sub">Fleet Reports &amp; Karmik Attendance &middot; Email recipient: <strong>{{ recipient }}</strong></div>
      </div>
      <div>
        <span class="pill" id="sched-pill"><span class="dot {% if not auto_schedule %}off{% endif %}" id="sched-dot"></span><span id="sched-text">Loading...</span></span>
        {% if auth_enabled %}<a class="logout" href="/logout">Sign out</a>{% endif %}
      </div>
    </header>

    <div class="nav-tabs" role="tablist">
      <button class="nav-tab active" id="tab-btn-fleet" onclick="switchTab('fleet')">Fleet Reports</button>
      <button class="nav-tab" id="tab-btn-karmik" onclick="switchTab('karmik')">Karmik Attendance</button>
    </div>

    <div class="banner info" id="toast" style="display:none;"></div>
    <div class="banner busy" id="running-banner"></div>

    <div class="tab-pane active" id="pane-fleet">
      <div class="finder">
        <h3>Find a Vehicle</h3>
        <form class="finder-row" onsubmit="event.preventDefault(); findVehicle();">
          <input id="veh-input" type="text" placeholder="Type vehicle number (e.g. 71 or HPL 71)" />
          <button type="submit">Find</button>
        </form>
        <div class="finder-res" id="finder-res"></div>
      </div>

      <div class="grid">
        {% for j in jobs %}
        <div class="card">
          <h2>{{ j.title }}</h2>
          <p>{{ j.desc }}</p>
          <div class="meta">
            <div>Schedule: <strong>{{ j.schedule_label }}</strong></div>
            <div>Next auto run: <span data-next="{{ j.id }}">{{ next_runs.get(j.id, 'Off') }}</span></div>
          </div>
          <button class="send" data-job="{{ j.id }}" onclick="triggerJob('{{ j.id }}', true)">Send Report Now</button>
          <button class="gen" data-job="{{ j.id }}" onclick="triggerJob('{{ j.id }}', false)">Generate Only (No Email)</button>
          <div class="btn-row">
            <a class="dl xlsx" id="dl-{{ j.id }}-xlsx" href="/api/download/{{ j.id }}/xlsx">&#8595; Excel</a>
            <a class="dl pdf" id="dl-{{ j.id }}-pdf" href="/api/download/{{ j.id }}/pdf">&#8595; PDF</a>
          </div>
          <div class="dl-note" id="dl-note-{{ j.id }}">No file generated yet since restart.</div>
        </div>
        {% endfor %}
      </div>
    </div>

    <div class="tab-pane" id="pane-karmik">
      <div class="karmik-hero">
        <h2>Add Attendance (Manual Entry)</h2>
        <p class="ka-note">Search an employee by <strong>Name, Aadhaar, Mobile, or PAN</strong>, pick the exact match, then use either <strong>From &rarr; To Range</strong> (one shared Reason for every day) or <strong>Individual Dates</strong> (separate Date + Reason per row). Check-in Date and Check-out Date are always identical, and times are auto-picked inside the employee&rsquo;s project window (<strong>06:00</strong>&ndash;<strong>11:30</strong> for Guntur #601).</p>
        <div class="ka-search-row">
          <div class="ka-field">
            <label for="ka-query">Employee Search (Name / Aadhaar / Mobile / PAN) *</label>
            <input id="ka-query" type="text" placeholder="e.g. SHAIK YUNUS or mobile / Aadhaar" oninput="resetKaEmpSelection()" onkeydown="if(event.key==='Enter'){event.preventDefault();searchKarmikEmployee();}" />
          </div>
          <button class="gen" type="button" id="ka-search-btn" onclick="searchKarmikEmployee()" style="padding:9px 16px; flex:0 0 auto;">Search Employee</button>
        </div>
        <div class="ka-field" id="ka-emp-wrap" style="display:none; margin-bottom:12px;">
          <label for="ka-emp-select">Select Exact Employee *</label>
          <select id="ka-emp-select"></select>
        </div>
        <div class="ka-modes">
          <button type="button" class="ka-mode-btn active" id="ka-mode-range" onclick="setKaMode('range')">From &rarr; To Range (Same Reason)</button>
          <button type="button" class="ka-mode-btn" id="ka-mode-individual" onclick="setKaMode('individual')">Individual Dates (Separate Reason Each)</button>
        </div>
        <div id="ka-panel-range">
          <div class="ka-grid">
            <div class="ka-field">
              <label for="ka-from">From Date *</label>
              <input id="ka-from" type="date" />
            </div>
            <div class="ka-field">
              <label for="ka-to">To Date (optional, same as From for 1 day)</label>
              <input id="ka-to" type="date" />
            </div>
          </div>
          <div class="ka-field" style="margin-bottom:14px;">
            <label for="ka-reason">Reason * (applied to all dates in From &rarr; To)</label>
            <textarea id="ka-reason" placeholder="Enter reason for manual attendance..."></textarea>
          </div>
        </div>
        <div id="ka-panel-individual" style="display:none; margin-bottom:14px;">
          <div id="ka-entries-list"></div>
          <button type="button" class="gen" onclick="addKaEntryRow()" style="padding:8px 14px; flex:0 0 auto; margin-top:4px;">+ Add Another Date</button>
        </div>
        <div class="karmik-actions">
          <button class="send" type="button" id="ka-submit-btn" onclick="submitKarmikAdd()">Add Attendance</button>
        </div>
        <div class="ka-msg" id="ka-msg"></div>
        <div id="ka-res-wrap" style="display:none; margin-top:14px;">
          <div class="sub" id="ka-res-meta" style="margin-bottom:8px;"></div>
          <div class="tbl-scroll" style="max-height:260px;">
            <table>
              <thead>
                <tr>
                  <th style="width:120px;">Date</th>
                  <th style="width:180px;">Reason</th>
                  <th style="width:95px;">Status</th>
                  <th>Details</th>
                </tr>
              </thead>
              <tbody id="ka-res-tbody"></tbody>
            </table>
          </div>
        </div>
      </div>

      <div class="karmik-hero">
        <h2>Karmik Daily Check-in Report &mdash; Guntur Region</h2>
        <p>Downloads <strong>Guntur</strong> check-in records from Karmik Attendance and compiles a colour-coded report with <strong>Supervisors listed first</strong>, then <strong>Drivers</strong> (Emp No, Employee Name, Role, Region, Check-in Time), plus total Supervisors &amp; Drivers summary.</p>
        <div class="karmik-actions">
          <button class="send" data-job="karmik_checkins" onclick="triggerJob('karmik_checkins', false)">Fetch &amp; Generate Report</button>
          <button class="gen" data-job="karmik_checkins" onclick="triggerJob('karmik_checkins', true)">Generate &amp; Send Email</button>
        </div>
        <div class="karmik-dl-row">
          <a class="dl xlsx" id="dl-karmik_checkins-xlsx" href="/api/download/karmik_checkins/xlsx">&#8595; Download Excel</a>
          <a class="dl pdf" id="dl-karmik_checkins-pdf" href="/api/download/karmik_checkins/pdf">&#8595; Download PDF</a>
        </div>
        <div class="dl-note" id="dl-note-karmik_checkins" style="margin-top:8px;">No Karmik report generated yet since restart.</div>
      </div>

      <div id="karmik-summary-wrap" style="display:none;">
        <div class="kpi-grid">
          <div class="kpi-card primary">
            <div class="kpi-lbl">Total Checked In</div>
            <div class="kpi-val" id="k-total">0</div>
          </div>
          <div class="kpi-card purple">
            <div class="kpi-lbl">Supervisors</div>
            <div class="kpi-val" id="k-sup">0</div>
          </div>
          <div class="kpi-card sky">
            <div class="kpi-lbl">Drivers</div>
            <div class="kpi-val" id="k-drv">0</div>
          </div>
          <div class="kpi-card blue">
            <div class="kpi-lbl">Report Date</div>
            <div class="kpi-val sm" id="k-date">-</div>
          </div>
          <div class="kpi-card teal">
            <div class="kpi-lbl">Earliest / Latest</div>
            <div class="kpi-val sm" id="k-range">-</div>
          </div>
        </div>

        <div class="reg-chips" id="k-regions"></div>

        <div class="panel" style="margin-bottom:24px;">
          <div class="panel-head" style="flex-wrap:wrap; gap:10px;">
            <h3>Checked-in Employees</h3>
            <input class="karmik-search" id="k-filter" type="text" placeholder="Filter by emp no, name, role, region..." oninput="renderKarmikRows()" />
          </div>
          <div class="tbl-scroll">
            <table>
              <thead>
                <tr>
                  <th style="width:170px; text-align:center;">Emp No</th>
                  <th>Employee Name</th>
                  <th style="width:130px; text-align:center;">Role</th>
                  <th style="width:130px; text-align:center;">Region</th>
                  <th style="width:120px; text-align:center;">Check-in</th>
                </tr>
              </thead>
              <tbody id="k-tbody"></tbody>
            </table>
          </div>
        </div>
      </div>
    </div>

    <div class="panel" style="margin-top:20px;">
      <div class="panel-head">
        <h3>Recent Runs</h3>
        <span class="sub" id="clock"></span>
      </div>
      <div id="history-wrap">
        <div class="empty">No runs yet since server start.</div>
      </div>
    </div>
  </div>

  <script>
    let busy = false;
    let lastKarmikUpdated = null;
    let lastKarmikAddUpdated = null;
    let karmikRows = [];
    let kaMode = 'range';
    function getTodayIst() {
      try {
        return new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Kolkata' }).format(new Date());
      } catch (e) {
        return '';
      }
    }
    function setKaMode(mode) {
      kaMode = mode === 'individual' ? 'individual' : 'range';
      document.getElementById('ka-mode-range').classList.toggle('active', kaMode === 'range');
      document.getElementById('ka-mode-individual').classList.toggle('active', kaMode === 'individual');
      document.getElementById('ka-panel-range').style.display = kaMode === 'range' ? 'block' : 'none';
      document.getElementById('ka-panel-individual').style.display = kaMode === 'individual' ? 'block' : 'none';
      if (kaMode === 'individual' && !document.querySelectorAll('#ka-entries-list .ka-entry-row').length) {
        addKaEntryRow(getTodayIst(), '');
      }
    }
    function addKaEntryRow(dateVal='', reasonVal='') {
      const list = document.getElementById('ka-entries-list');
      const row = document.createElement('div');
      row.className = 'ka-entry-row';
      row.innerHTML =
        `<input type="date" class="ka-row-date" value="${esc(dateVal)}" aria-label="Date" />` +
        `<input type="text" class="ka-row-reason" value="${esc(reasonVal)}" placeholder="Reason for this date..." aria-label="Reason" />` +
        `<button type="button" class="ka-rm-btn" onclick="removeKaEntryRow(this)" title="Remove row">&times;</button>`;
      list.appendChild(row);
    }
    function removeKaEntryRow(btn) {
      const list = document.getElementById('ka-entries-list');
      const rows = list.querySelectorAll('.ka-entry-row');
      if (rows.length <= 1) {
        rows[0].querySelector('.ka-row-date').value = getTodayIst();
        rows[0].querySelector('.ka-row-reason').value = '';
        return;
      }
      btn.closest('.ka-entry-row').remove();
    }
    (function initKaDates() {
      const todayIst = getTodayIst();
      const f = document.getElementById('ka-from');
      const t = document.getElementById('ka-to');
      if (f && !f.value) f.value = todayIst;
      if (t && !t.value) t.value = todayIst;
      if (document.getElementById('ka-entries-list')) {
        addKaEntryRow(todayIst, '');
      }
    })();
    function resetKaEmpSelection() {
      const wrap = document.getElementById('ka-emp-wrap');
      const sel = document.getElementById('ka-emp-select');
      if (wrap) wrap.style.display = 'none';
      if (sel) sel.innerHTML = '';
    }
    function showKaMsg(msg, kind='info') {
      const el = document.getElementById('ka-msg');
      el.textContent = msg;
      el.className = 'ka-msg ' + kind;
    }
    async function searchKarmikEmployee() {
      const q = document.getElementById('ka-query').value.trim();
      if (q.length < 2) {
        showKaMsg('Enter at least 2 characters to search.', 'err');
        return;
      }
      const btn = document.getElementById('ka-search-btn');
      btn.disabled = true;
      showKaMsg('Searching employees on Karmik...', 'info');
      try {
        const res = await fetch('/api/karmik/employees/search', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ query: q }),
        });
        const data = await res.json();
        if (!res.ok) {
          showKaMsg(data.error || 'Search failed.', 'err');
          return;
        }
        const list = data.employees || [];
        const wrap = document.getElementById('ka-emp-wrap');
        const sel = document.getElementById('ka-emp-select');
        if (!list.length) {
          wrap.style.display = 'none';
          sel.innerHTML = '';
          showKaMsg(`No employees found matching "${q}".`, 'err');
          return;
        }
        sel.innerHTML = list.map(e => {
          const val = esc(e.emp_code || '');
          const label = e.emp_code ? `${e.name} — ${e.emp_code}` : e.name;
          return `<option value="${val}">${esc(label)}</option>`;
        }).join('');
        wrap.style.display = 'flex';
        showKaMsg(`Found ${list.length} matching employee${list.length > 1 ? 's' : ''}. Confirm the selection above.`, 'ok');
      } catch (e) {
        showKaMsg('Network error: ' + e.message, 'err');
      } finally {
        btn.disabled = false;
      }
    }
    async function submitKarmikAdd() {
      const query = document.getElementById('ka-query').value.trim();
      const empWrap = document.getElementById('ka-emp-wrap');
      const empSel = document.getElementById('ka-emp-select');
      const emp_code = (empWrap.style.display !== 'none' && empSel.value) ? empSel.value : '';
      if (!query) { showKaMsg('Please enter an employee name, Aadhaar, mobile, or PAN.', 'err'); return; }

      let payload;
      if (kaMode === 'individual') {
        const rowEls = [...document.querySelectorAll('#ka-entries-list .ka-entry-row')];
        const entries = [];
        const seen = new Set();
        for (let i = 0; i < rowEls.length; i++) {
          const d = rowEls[i].querySelector('.ka-row-date').value.trim();
          const r = rowEls[i].querySelector('.ka-row-reason').value.trim();
          if (!d) { showKaMsg(`Please select a Date for row #${i + 1}.`, 'err'); return; }
          if (!r) { showKaMsg(`Please enter a Reason for ${d}.`, 'err'); return; }
          if (seen.has(d)) { showKaMsg(`Duplicate date ${d}. Remove or change the duplicate row.`, 'err'); return; }
          seen.add(d);
          entries.push({ date: d, reason: r });
        }
        if (!entries.length) { showKaMsg('Please add at least one Date + Reason row.', 'err'); return; }
        payload = { query, emp_code, entries };
      } else {
        const from_date = document.getElementById('ka-from').value.trim();
        const to_date = document.getElementById('ka-to').value.trim() || from_date;
        const reason = document.getElementById('ka-reason').value.trim();
        if (!from_date) { showKaMsg('Please select a From Date.', 'err'); return; }
        if (to_date < from_date) { showKaMsg('To Date cannot be earlier than From Date.', 'err'); return; }
        if (!reason) { showKaMsg('Please enter a Reason.', 'err'); return; }
        payload = { query, emp_code, from_date, to_date, reason };
      }

      setButtonsDisabled(true);
      showKaMsg('Submitting attendance request...', 'info');
      try {
        const res = await fetch('/api/karmik/add-attendance', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(payload),
        });
        const data = await res.json();
        showKaMsg(data.message || data.error || 'Request submitted.', res.ok ? 'info' : 'err');
        await refresh();
      } catch (e) {
        showKaMsg('Network error: ' + e.message, 'err');
        setButtonsDisabled(false);
      }
    }
    async function loadKarmikAddLatest() {
      try {
        const res = await fetch('/api/karmik/add-attendance/latest');
        if (!res.ok) return;
        const data = await res.json();
        if (!data.ready) return;
        lastKarmikAddUpdated = data.updated_at;
        const empLabel = data.emp_code ? `${data.employee_name} (${data.emp_code})` : data.employee_name;
        if (data.error) {
          showKaMsg(`${empLabel}: ${data.error}`, 'err');
        } else {
          const kind = data.failed === 0 ? 'ok' : 'err';
          const spanLabel = data.mode === 'individual'
            ? `${data.total} date${data.total === 1 ? '' : 's'}`
            : `${data.from_date} to ${data.to_date}`;
          showKaMsg(`${empLabel}: ${data.succeeded}/${data.total} saved (${spanLabel}, ${data.check_in_time}–${data.check_out_time}).`, kind);
        }
        const wrap = document.getElementById('ka-res-wrap');
        const meta = document.getElementById('ka-res-meta');
        const tbody = document.getElementById('ka-res-tbody');
        const rows = data.results || [];
        if (rows.length) {
          wrap.style.display = 'block';
          meta.textContent = `Last run (${data.updated_at}) · Mode: ${data.mode === 'individual' ? 'Individual Dates' : 'From → To Range'}`;
          tbody.innerHTML = rows.map(r =>
            `<tr>` +
            `<td>${esc(r.date)}</td>` +
            `<td>${esc(r.reason || data.reason || '-')}</td>` +
            `<td><span class="badge ${esc(r.status)}">${esc(r.status)}</span></td>` +
            `<td>${esc(r.message)}</td>` +
            `</tr>`
          ).join('');
        } else {
          wrap.style.display = 'none';
        }
      } catch (e) {
        console.error(e);
      }
    }
    function switchTab(name) {
      document.getElementById('tab-btn-fleet').classList.toggle('active', name === 'fleet');
      document.getElementById('tab-btn-karmik').classList.toggle('active', name === 'karmik');
      document.getElementById('pane-fleet').classList.toggle('active', name === 'fleet');
      document.getElementById('pane-karmik').classList.toggle('active', name === 'karmik');
    }
    const REG_COLORS = {
      guntur: ['#1e3a8a', '#93c5fd'],
      hidupur: ['#78350f', '#fcd34d'],
      hindupur: ['#78350f', '#fcd34d'],
      gudiwada: ['#064e3b', '#6ee7b7'],
      vijayawada: ['#4c1d95', '#c4b5fd'],
      office: ['#134e4a', '#5eead4'],
      delated: ['#881337', '#fda4af'],
    };
    function regBadgeStyle(name) {
      const k = String(name || '').trim().toLowerCase();
      const [bg, fg] = REG_COLORS[k] || ['#1e293b', '#cbd5e1'];
      return `background:${bg};color:${fg};border:1px solid ${fg}44;`;
    }
    function timeBadgeStyle(t) {
      const m = String(t || '').trim().match(/^(\d{1,2}):(\d{2})/);
      if (!m) return 'background:#1e293b;color:#e2e8f0;';
      const mins = parseInt(m[1], 10) * 60 + parseInt(m[2], 10);
      if (mins < 390) return 'background:#064e3b;color:#6ee7b7;';
      if (mins < 540) return 'background:#0c4a6e;color:#7dd3fc;';
      return 'background:#881337;color:#fda4af;';
    }
    function roleBadgeStyle(role) {
      const k = String(role || '').trim().toLowerCase();
      if (k.includes('supervisor')) return 'background:#4c1d95;color:#d8b4fe;border:1px solid #c084fc44;';
      if (k.includes('driver')) return 'background:#0c4a6e;color:#7dd3fc;border:1px solid #38bdf844;';
      if (!k || k === '-') return 'background:#1e293b;color:#94a3b8;border:1px solid #475569;';
      return 'background:#78350f;color:#fcd34d;border:1px solid #fbbf2444;';
    }
    function roleRank(role) {
      const k = String(role || '').trim().toLowerCase();
      if (k.includes('supervisor')) return 0;
      if (k.includes('driver')) return 1;
      return 2;
    }
    function renderKarmikRows() {
      const q = (document.getElementById('k-filter').value || '').trim().toLowerCase();
      const filtered = q
        ? karmikRows.filter(r =>
            String(r.emp_no || '').toLowerCase().includes(q) ||
            String(r.name || '').toLowerCase().includes(q) ||
            String(r.role || '').toLowerCase().includes(q) ||
            String(r.region || '').toLowerCase().includes(q)
          )
        : karmikRows;
      const tbody = document.getElementById('k-tbody');
      if (!filtered.length) {
        tbody.innerHTML = '<tr><td colspan="5" class="empty">No matching employees.</td></tr>';
        return;
      }
      const groups = [
        ['SUPERVISORS', '#2e1065', '#d8b4fe', filtered.filter(r => roleRank(r.role) === 0)],
        ['DRIVERS', '#0c4a6e', '#7dd3fc', filtered.filter(r => roleRank(r.role) === 1)],
        ['UNSPECIFIED / OTHER ROLE', '#1e293b', '#cbd5e1', filtered.filter(r => roleRank(r.role) === 2)],
      ];
      let html = '';
      for (const [label, bg, fg, list] of groups) {
        if (!list.length) continue;
        html += `<tr><td colspan="5" style="background:${bg};color:${fg};font-weight:700;font-size:12px;letter-spacing:.04em;padding:7px 14px;">${label} (${list.length})</td></tr>`;
        html += list.map(r =>
          `<tr>` +
          `<td style="text-align:center;color:#cbd5e1;font-size:12px;font-family:monospace;">${esc(r.emp_no || '-')}</td>` +
          `<td>${esc(r.name)}</td>` +
          `<td style="text-align:center;"><span class="rpill" style="${roleBadgeStyle(r.role)}">${esc(r.role || '-')}</span></td>` +
          `<td style="text-align:center;"><span class="rpill" style="${regBadgeStyle(r.region)}">${esc(r.region || '-')}</span></td>` +
          `<td style="text-align:center;"><span class="tpill" style="${timeBadgeStyle(r.time)}">${esc(r.time)}</span></td>` +
          `</tr>`
        ).join('');
      }
      tbody.innerHTML = html;
    }
    async function loadKarmikLatest() {
      try {
        const res = await fetch('/api/karmik/latest');
        if (!res.ok) return;
        const data = await res.json();
        if (!data.ready) return;
        document.getElementById('karmik-summary-wrap').style.display = 'block';
        document.getElementById('k-total').textContent = data.total ?? 0;
        document.getElementById('k-sup').textContent = data.supervisors ?? 0;
        document.getElementById('k-drv').textContent = data.drivers ?? 0;
        document.getElementById('k-date').textContent = data.date_label || '-';
        document.getElementById('k-range').textContent = `${data.earliest || '-'} – ${data.latest || '-'}`;
        const regs = (data.regions || []).filter(r => r.count > 0);
        document.getElementById('k-regions').innerHTML = regs.length
          ? regs.map(r => `<span class="chip" style="${regBadgeStyle(r.region)}">${esc(r.region)}: <strong>${esc(r.count)}</strong></span>`).join('')
          : '<span class="chip">No check-ins recorded</span>';
        karmikRows = data.rows || [];
        renderKarmikRows();
        lastKarmikUpdated = data.updated_at;
      } catch (e) {
        console.error(e);
      }
    }
    function esc(s) {
      return String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
    }
    function showToast(msg, isErr=false) {
      const el = document.getElementById('toast');
      el.textContent = msg;
      el.className = 'banner ' + (isErr ? 'warn' : 'info');
      el.style.display = 'block';
    }
    function setButtonsDisabled(disabled) {
      document.querySelectorAll('button.send, button.gen').forEach(b => b.disabled = disabled);
    }
    async function triggerJob(jobId, sendEmail = true) {
      setButtonsDisabled(true);
      try {
        const qs = sendEmail ? '' : '?email=0';
        const res = await fetch('/api/trigger/' + encodeURIComponent(jobId) + qs, { method: 'POST' });
        const data = await res.json();
        showToast(data.message || data.error || 'Request sent.', !res.ok);
        await refresh();
      } catch (e) {
        showToast('Network error: ' + e.message, true);
        setButtonsDisabled(false);
      }
    }
    async function refresh() {
      try {
        const res = await fetch('/api/status');
        if (res.status === 401) { window.location = '/login'; return; }
        const data = await res.json();
        document.getElementById('clock').textContent = data.time_ist;
        const dot = document.getElementById('sched-dot');
        const stext = document.getElementById('sched-text');
        const runningBanner = document.getElementById('running-banner');

        if (data.current_job) {
          busy = true;
          dot.className = 'dot busy';
          stext.textContent = 'Running: ' + data.current_job.title;
          runningBanner.style.display = 'block';
          runningBanner.textContent = `Running "${data.current_job.title}" (${data.current_job.trigger}) — started ${data.current_job.started_at}...`;
          setButtonsDisabled(true);
        } else {
          busy = false;
          dot.className = data.scheduler_running ? 'dot' : 'dot off';
          stext.textContent = data.scheduler_running ? 'Auto-Schedule Active' : 'Auto-Schedule Off';
          runningBanner.style.display = 'none';
          setButtonsDisabled(false);
        }

        for (const [id, next] of Object.entries(data.next_runs || {})) {
          const el = document.querySelector(`[data-next="${id}"]`);
          if (el) el.textContent = next;
        }

        const latest = data.latest_files || {};
        document.querySelectorAll('a.dl').forEach(a => {
          const m = a.id.match(/^dl-(.+)-(xlsx|pdf)$/);
          if (!m) return;
          const info = (latest[m[1]] || {})[m[2]];
          if (info) {
            a.classList.add('ready');
            a.title = `${info.name} (${info.updated_at})`;
          } else {
            a.classList.remove('ready');
            a.removeAttribute('title');
          }
        });
        Object.keys(latest).forEach(id => {
          const note = document.getElementById(`dl-note-${id}`);
          const anyFile = latest[id].xlsx || latest[id].pdf;
          if (note && anyFile) {
            note.textContent = `Ready (${anyFile.updated_at})`;
          }
        });

        const km = data.karmik_meta || {};
        if (km.ready && km.updated_at && km.updated_at !== lastKarmikUpdated) {
          await loadKarmikLatest();
        }
        const kam = data.karmik_add_meta || {};
        if (kam.ready && kam.updated_at && kam.updated_at !== lastKarmikAddUpdated) {
          await loadKarmikAddLatest();
        }

        const hw = document.getElementById('history-wrap');
        if (!data.history || !data.history.length) {
          hw.innerHTML = '<div class="empty">No runs yet since server start.</div>';
        } else {
          const rows = data.history.map(h => {
            const lf = latest[h.job] || {};
            const links = [];
            if (h.status === 'ok' && lf.xlsx) links.push(`<a href="/api/download/${encodeURIComponent(h.job)}/xlsx">Excel</a>`);
            if (h.status === 'ok' && lf.pdf) links.push(`<a href="/api/download/${encodeURIComponent(h.job)}/pdf">PDF</a>`);
            return `
            <tr>
              <td>${esc(h.finished_at)}</td>
              <td><strong>${esc(h.title)}</strong></td>
              <td>${esc(h.trigger)}</td>
              <td><span class="badge ${esc(h.status)}">${esc(h.status)}</span></td>
              <td>${esc(h.message)}${links.length ? `<div class="hist-dl">${links.join('')}</div>` : ''}</td>
            </tr>`;
          }).join('');
          hw.innerHTML = `<table><thead><tr><th>Finished</th><th>Report</th><th>Trigger</th><th>Status</th><th>Details</th></tr></thead><tbody>${rows}</tbody></table>`;
        }
      } catch (e) {
        console.error(e);
      }
    }
    async function findVehicle() {
      const q = document.getElementById('veh-input').value.trim();
      const box = document.getElementById('finder-res');
      if (!q) { box.style.display = 'none'; return; }
      box.style.display = 'block';
      box.innerHTML = '<div class="finder-meta">Searching latest generated reports...</div>';
      try {
        const res = await fetch('/api/find-vehicle?q=' + encodeURIComponent(q));
        const data = await res.json();
        if (!res.ok || !data.found) {
          box.innerHTML = `<div class="finder-err">${esc(data.error || 'Vehicle not found.')}</div>`;
          return;
        }
        const cells = (data.fields || []).map(f =>
          `<div class="fcell"><div class="fl">${esc(f.label)}</div><div class="fv">${esc(f.value)}</div></div>`
        ).join('');
        box.innerHTML = `<div class="finder-meta">Showing <strong>${esc(data.vehicle)}</strong> from <strong>${esc(data.source)}</strong> (${esc(data.updated_at)})</div><div class="finder-grid">${cells}</div>`;
      } catch (e) {
        box.innerHTML = `<div class="finder-err">Network error: ${esc(e.message)}</div>`;
      }
    }
    refresh();
    setInterval(() => refresh(), 3000);
  </script>
</body>
</html>"""


if not os.environ.get("DISABLE_SCHEDULER"):
    start_scheduler()

if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    app.run(host="0.0.0.0", port=port, use_reloader=False)
