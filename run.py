"""Entry point. One run = one job.

Usage (Render cron or local):
  python run.py --job status_0940
  python run.py --job finished_1200
  python run.py --job charge_check
  python run.py --job pending_1500
  python run.py --job distance_1530

Local test without the website:
  python run.py --job status_0940 --csv path/to/export.csv --dry-run
"""
import argparse
import asyncio
import datetime as dt
import os
import sys
import tempfile
import traceback
from zoneinfo import ZoneInfo

import reports
from mailer import send_email

IST = ZoneInfo("Asia/Kolkata")
CHARGE_THRESHOLD = int(os.environ.get("CHARGE_THRESHOLD", "35"))
REPORT_TO = os.environ.get("REPORT_TO_EMAIL", "")


def now_ist():
    return dt.datetime.now(IST)


def safe(name):
    return name.replace(":", "").replace(" ", "_")


def get_export(csv_override):
    if csv_override:
        return csv_override
    from fetch_export import download_live_fleet
    return asyncio.run(download_live_fleet())


def job_status(df, stamp, out):
    path = os.path.join(out, safe(f"Fleet_Status_{stamp}.xlsx"))
    s = reports.build_status_report(df, stamp, path)
    body = (f"<p>Fleet status at {stamp}</p><ul>"
            f"<li>Running: {s['running']}</li><li>Finished: {s['finished']}</li>"
            f"<li>Remaining: {s['remaining']}</li><li>Total: {s['total']}</li></ul>")
    return f"Fleet Status {stamp}", body, [(path, os.path.basename(path))]


def job_finished(df, stamp, out):
    path = os.path.join(out, safe(f"Finished_Vehicles_{stamp}.xlsx"))
    f = reports.build_finished_report(df, stamp, path)
    body = (f"<p>Finished vehicles at {stamp}: <b>{f['finished']}</b></p>"
            f"<p>Total distance {f['total_dist']} km, total dumpyard trips {f['total_trips']}.</p>")
    return f"Finished Vehicles {stamp}", body, [(path, os.path.basename(path))]


def job_pending(df, stamp, out):
    path = os.path.join(out, safe(f"Pending_Vehicles_{stamp}.xlsx"))
    p = reports.build_pending_report(df, stamp, path)
    body = f"<p>Pending vehicles at {stamp}: <b>{p['pending']}</b></p>"
    return f"Pending Vehicles {stamp}", body, [(path, os.path.basename(path))]


def job_distance(df, stamp, out):
    path = os.path.join(out, safe(f"Trips_Distance_{stamp}.xlsx"))
    reports.build_distance_report(df, stamp, path)
    body = f"<p>All {len(df)} vehicles sorted by dumpyard trips (most to least), then distance.</p>"
    return f"Trips and Distance {stamp}", body, [(path, os.path.basename(path))]


def job_charge(df, stamp, out):
    low = reports.charge_alerts(df, CHARGE_THRESHOLD)
    if low.empty:
        return None  # no email when nothing is low
    rows = "".join(
        f"<tr><td>{r.ward}</td><td>{r.vehicle}</td><td>{r.driver}</td><td>{r.status}</td><td>{int(r.charge)}%</td></tr>"
        for r in low.itertuples(index=False))
    body = (f"<p>Charge alert at {stamp}: {len(low)} vehicle(s) below {CHARGE_THRESHOLD}%.</p>"
            "<table border='1' cellpadding='4' cellspacing='0'>"
            "<tr><th>Ward</th><th>Vehicle</th><th>Driver</th><th>Status</th><th>Charge</th></tr>"
            f"{rows}</table>")
    return f"CHARGE ALERT below {CHARGE_THRESHOLD}% - {stamp}", body, []


JOBS = {
    "status_0940": job_status,
    "finished_1200": job_finished,
    "pending_1500": job_pending,
    "distance_1530": job_distance,
    "charge_check": job_charge,
}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--job", required=True, choices=JOBS.keys())
    ap.add_argument("--csv", help="use a local export file instead of logging in")
    ap.add_argument("--dry-run", action="store_true", help="build files but do not send email")
    args = ap.parse_args()

    now = now_ist()
    stamp = now.strftime("%d %b %Y %H:%M")
    out = tempfile.mkdtemp(prefix="report_")
    try:
        export = get_export(args.csv)
        df = reports.load_fleet(export)
        result = JOBS[args.job](df, stamp, out)
        if result is None:
            print(f"[{stamp}] {args.job}: nothing to send")
            return
        subject, html, attachments = result
        if args.dry_run:
            print(f"[dry-run] would email {REPORT_TO}: {subject}; files: {[n for _, n in attachments]}")
            for p, n in attachments:
                os.replace(p, os.path.join(os.getcwd(), n))
                print("saved", n)
            return
        msg_id = send_email(subject, html, REPORT_TO, attachments)
        print(f"[{stamp}] sent {subject} (messageId {msg_id})")
    except Exception as exc:
        err = traceback.format_exc()
        print(err, file=sys.stderr)
        if not args.dry_run and REPORT_TO and os.environ.get("BREVO_API_KEY"):
            try:
                send_email(f"ERROR: {args.job} failed at {stamp}", f"<pre>{err}</pre>", REPORT_TO)
            except Exception:
                pass
        sys.exit(1)


if __name__ == "__main__":
    main()
