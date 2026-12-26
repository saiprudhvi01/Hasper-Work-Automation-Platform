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
import shutil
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
    body = f"<p>Pending vehicles (Covering route) at {stamp}: <b>{p['pending']}</b></p>"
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
    "daily_ops_1600": None,  # special Reports-section fetcher & styled 21-column builder
}


def _run_daily_ops_job(csv_override, stamp, report_date_str, out):
    if csv_override:
        export = csv_override
        downloaded_dir = None
    else:
        from fetch_export import download_daily_operations_report
        export = asyncio.run(download_daily_operations_report())
        downloaded_dir = os.path.dirname(export)

    out_xlsx = os.path.join(out, safe(f"Daily_Vehicle_Operations_{report_date_str}.xlsx"))
    try:
        df = reports.load_daily_operations(export)
        stats = reports.build_daily_operations_report(df, report_date_str, out_xlsx)
        nd_note = f", No data (ND): {stats['nd_count']}" if stats["nd_count"] else ""
        missing_keys = df.attrs.get("missing_keys") or []
        warn_html = ""
        if missing_keys:
            src_hdrs = ", ".join(h for h in df.attrs.get("source_headers", []) if h)
            warn_html = (
                f"<p style='color:#9C0006'><b>Note:</b> Could not match columns {missing_keys} "
                f"in source file. Source headers were: <code>{src_hdrs}</code></p>"
            )
        body = (
            f"<p><b>Guntur Municipal Corporation \u2013 Daily Vehicle Operations Report</b></p>"
            f"<p>Report date: {report_date_str} (generated {stamp} IST)</p>"
            f"<ul>"
            f"<li>Total vehicles: {stats['total']}</li>"
            f"<li>Active vehicles (&gt;0 km): {stats['active']}</li>"
            f"<li>Total dumpyard trips: {stats['total_trips']}</li>"
            f"<li>Total distance: {stats['total_dist']:,} km{nd_note}</li>"
            f"</ul>"
            f"{warn_html}"
            f"<p>Includes the interactive <b>Find Vehicle</b> sheet and exact colour coding.</p>"
        )
        return (
            f"Daily Vehicle Operations Report - {report_date_str}",
            body,
            [(out_xlsx, os.path.basename(out_xlsx))],
            downloaded_dir,
        )
    except Exception:
        # If the downloaded file is a PDF whose table layout could not be parsed, still deliver it.
        if str(export).lower().endswith(".pdf") and os.path.exists(export):
            raw_name = os.path.basename(export)
            body = (
                f"<p><b>Daily Vehicle Operations Report</b> ({report_date_str})</p>"
                f"<p>Downloaded PDF from Reports section (attached directly).</p>"
            )
            return (
                f"Daily Vehicle Operations Report - {report_date_str}",
                body,
                [(export, raw_name)],
                downloaded_dir,
            )
        if downloaded_dir and os.path.basename(downloaded_dir).startswith("fleet_"):
            shutil.rmtree(downloaded_dir, ignore_errors=True)
        raise


def execute_job(job_name, csv_override=None, dry_run=False, notify_error=True):
    """Run one report job and return a structured result dict."""
    if job_name not in JOBS:
        raise ValueError(f"Unknown job: {job_name}")
    report_to = os.environ.get("REPORT_TO_EMAIL", "")
    now = now_ist()
    stamp = now.strftime("%d %b %Y %H:%M")
    report_date_str = now.strftime("%d %B %Y")
    out = tempfile.mkdtemp(prefix="report_")
    downloaded_dir = None
    try:
        if job_name == "daily_ops_1600":
            subject, html, attachments, downloaded_dir = _run_daily_ops_job(
                csv_override, stamp, report_date_str, out
            )
        else:
            export = get_export(csv_override)
            if not csv_override and export:
                downloaded_dir = os.path.dirname(export)
            df = reports.load_fleet(export)
            result = JOBS[job_name](df, stamp, out)
            if result is None:
                msg = f"[{stamp}] {job_name}: nothing to send (no vehicle below {CHARGE_THRESHOLD}%)"
                print(msg)
                return {"status": "skipped", "job": job_name, "stamp": stamp, "message": msg}
            subject, html, attachments = result
        if dry_run:
            saved = []
            for p, n in attachments:
                dest = os.path.join(os.getcwd(), n)
                shutil.move(p, dest)
                saved.append(n)
                print("saved", n)
            msg = f"[dry-run] would email {report_to}: {subject}; files: {saved}"
            print(msg)
            return {"status": "ok", "job": job_name, "stamp": stamp, "subject": subject, "message": msg}
        if not report_to:
            raise ValueError("REPORT_TO_EMAIL environment variable is not set")
        msg_id = send_email(subject, html, report_to, attachments)
        msg = f"Sent '{subject}' to {report_to} (messageId {msg_id})"
        print(f"[{stamp}] {msg}")
        return {"status": "ok", "job": job_name, "stamp": stamp, "subject": subject, "message_id": msg_id, "message": msg}
    except Exception as exc:
        if exc.__class__.__name__ == "ReportNotReadyError" and not notify_error:
            msg = f"[{stamp}] {job_name}: not ready yet ({exc})"
            print(msg)
            return {"status": "skipped", "job": job_name, "stamp": stamp, "message": msg}
        err = traceback.format_exc()
        print(err, file=sys.stderr)
        if notify_error and not dry_run and report_to and os.environ.get("BREVO_API_KEY"):
            try:
                send_email(f"ERROR: {job_name} failed at {stamp}", f"<pre>{err}</pre>", report_to)
            except Exception:
                pass
        raise
    finally:
        shutil.rmtree(out, ignore_errors=True)
        if downloaded_dir and os.path.basename(downloaded_dir).startswith("fleet_"):
            shutil.rmtree(downloaded_dir, ignore_errors=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--job", required=True, choices=JOBS.keys())
    ap.add_argument("--csv", help="use a local export file instead of logging in")
    ap.add_argument("--dry-run", action="store_true", help="build files but do not send email")
    args = ap.parse_args()

    try:
        execute_job(args.job, csv_override=args.csv, dry_run=args.dry_run)
    except Exception:
        sys.exit(1)


if __name__ == "__main__":
    main()
