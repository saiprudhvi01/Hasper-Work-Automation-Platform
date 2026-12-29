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
import html as html_lib
import os
import shutil
import sys
import tempfile
import traceback
from zoneinfo import ZoneInfo

import karmik
import pdf_report
import reports
from mailer import send_email


def _load_dotenv():
    """Load key=value pairs from a local .env file without overriding existing env vars."""
    env_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env")
    if not os.path.exists(env_path):
        return
    try:
        with open(env_path, "r", encoding="utf-8") as fh:
            for raw in fh:
                line = raw.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                k = k.strip()
                v = v.strip().strip('"').strip("'")
                if k:
                    os.environ.setdefault(k, v)
    except Exception:
        pass


_load_dotenv()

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


def _whatsapp_block(text):
    """Render a copy-paste-ready WhatsApp overview block for the EMAIL body only."""
    esc = html_lib.escape(text)
    return (
        "<div style='margin-top:16px;padding:12px 14px;background:#E7F8ED;"
        "border-left:4px solid #16A34A;border-radius:6px;'>"
        "<div style='font-family:Arial,sans-serif;font-size:12px;font-weight:bold;"
        "color:#166534;margin-bottom:6px;'>WhatsApp Overview (copy &amp; share)</div>"
        f"<pre style='margin:0;white-space:pre-wrap;font-family:Consolas,monospace;"
        f"font-size:13px;line-height:1.45;color:#111827;'>{esc}</pre>"
        "</div>"
    )


def _attach_pdf(xlsx_path, out_dir, report_kind, stamp, stats):
    pdf_name = os.path.splitext(os.path.basename(xlsx_path))[0] + ".pdf"
    pdf_path = os.path.join(out_dir, pdf_name)
    footer = f"Guntur Municipal Corporation \u2013 Fleet Reports   |   Generated {stamp} IST"
    pdf_report.build_pdf_from_excel(xlsx_path, pdf_path, report_kind=report_kind, footer_text=footer, stats=stats)
    return [(xlsx_path, os.path.basename(xlsx_path)), (pdf_path, pdf_name)]


def job_status(df, stamp, out):
    path = os.path.join(out, safe(f"Fleet_Status_{stamp}.xlsx"))
    s = reports.build_status_report(df, stamp, path)
    attachments = _attach_pdf(path, out, "status", stamp, s)
    wa = (
        f"*Guntur Municipal Corporation – Fleet Status*\n"
        f"Time: {stamp} IST\n\n"
        f"Total Vehicles: {s['total']}\n"
        f"Running: {s['running']} (Covering route + Started)\n"
        f"Finished: {s['finished']}\n"
        f"Remaining: {s['remaining']} (Not dispatched + No signal)\n\n"
        f"Excel & PDF reports attached."
    )
    body = (f"<p>Fleet status at {stamp} IST</p><ul>"
            f"<li>Running: {s['running']}</li><li>Finished: {s['finished']}</li>"
            f"<li>Remaining: {s['remaining']}</li><li>Total: {s['total']}</li></ul>"
            f"{_whatsapp_block(wa)}")
    return f"Fleet Status {stamp}", body, attachments


def job_finished(df, stamp, out):
    path = os.path.join(out, safe(f"Finished_Vehicles_{stamp}.xlsx"))
    f = reports.build_finished_report(df, stamp, path)
    attachments = _attach_pdf(path, out, "finished", stamp, f)
    wa = (
        f"*Guntur Municipal Corporation – Finished Vehicles*\n"
        f"Time: {stamp} IST\n\n"
        f"Finished Vehicles: {f['finished']}\n"
        f"Total Distance: {f['total_dist']:,} km\n"
        f"Dumpyard Trips: {f['total_trips']:,}\n\n"
        f"Excel & PDF reports attached."
    )
    body = (f"<p>Finished vehicles at {stamp} IST: <b>{f['finished']}</b></p>"
            f"<p>Total distance {f['total_dist']:,} km, total dumpyard trips {f['total_trips']:,}.</p>"
            f"{_whatsapp_block(wa)}")
    return f"Finished Vehicles {stamp}", body, attachments


def job_pending(df, stamp, out):
    path = os.path.join(out, safe(f"Pending_Vehicles_{stamp}.xlsx"))
    p = reports.build_pending_report(df, stamp, path)
    attachments = _attach_pdf(path, out, "pending", stamp, p)
    wa = (
        f"*Guntur Municipal Corporation – Pending Vehicles*\n"
        f"Time: {stamp} IST\n\n"
        f"Pending (Covering route): {p['pending']}\n\n"
        f"Excel & PDF reports attached."
    )
    body = (f"<p>Pending vehicles (Covering route) at {stamp} IST: <b>{p['pending']}</b></p>"
            f"{_whatsapp_block(wa)}")
    return f"Pending Vehicles {stamp}", body, attachments


def job_distance(df, stamp, out):
    path = os.path.join(out, safe(f"Trips_Distance_{stamp}.xlsx"))
    d_stats = reports.build_distance_report(df, stamp, path)
    attachments = _attach_pdf(path, out, "distance", stamp, d_stats)
    total_trips = int(df.trips.sum()) if len(df) else 0
    total_dist = int(df.dist.sum()) if len(df) else 0
    over_45 = int((df.dist > 45).sum()) if len(df) else 0
    wa = (
        f"*Guntur Municipal Corporation – Trips & Distance*\n"
        f"Time: {stamp} IST\n\n"
        f"Total Vehicles: {len(df)}\n"
        f"Total Trips: {total_trips:,}\n"
        f"Total Distance: {total_dist:,} km\n"
        f"Above 45 km: {over_45}\n\n"
        f"Excel & PDF reports attached."
    )
    body = (f"<p>All {len(df)} vehicles sorted by dumpyard trips (most to least), then distance.</p>"
            f"{_whatsapp_block(wa)}")
    return f"Trips and Distance {stamp}", body, attachments


def job_charge(df, stamp, out, always_build=False):
    low = reports.charge_alerts(df, CHARGE_THRESHOLD)
    if low.empty and not always_build:
        return None  # no auto-email when nothing is low
    path = os.path.join(out, safe(f"Low_Charge_Alert_{stamp}.xlsx"))
    stats = reports.build_charge_report(df, stamp, path, threshold=CHARGE_THRESHOLD)
    attachments = _attach_pdf(path, out, "charge", stamp, stats)
    if low.empty:
        wa = (
            f"*GMC Fleet Charge Check (<{CHARGE_THRESHOLD}%)*\n"
            f"Time: {stamp} IST\n\n"
            f"All vehicles are at or above {CHARGE_THRESHOLD}% charge.\n"
            f"Excel & PDF report attached."
        )
        body = (f"<p>All vehicles are at or above {CHARGE_THRESHOLD}% charge at {stamp} IST.</p>"
                f"{_whatsapp_block(wa)}")
        return f"Low Charge Report (All OK) - {stamp}", body, attachments

    rows = "".join(
        f"<tr><td>{r.ward}</td><td>{r.vehicle}</td><td>{r.driver}</td><td>{r.status}</td><td>{int(r.charge)}%</td></tr>"
        for r in low.itertuples(index=False))
    wa_lines = [f"• {r.vehicle} (Ward {r.ward}) – {int(r.charge)}%" for r in low.itertuples(index=False)]
    wa = (
        f"*GMC Fleet Charge Alert (<{CHARGE_THRESHOLD}%)*\n"
        f"Time: {stamp} IST\n"
        f"Vehicles low: {len(low)}\n\n"
        + "\n".join(wa_lines)
        + "\n\nExcel & PDF reports attached."
    )
    body = (f"<p>Charge alert at {stamp} IST: {len(low)} vehicle(s) below {CHARGE_THRESHOLD}%.</p>"
            "<table border='1' cellpadding='4' cellspacing='0'>"
            "<tr><th>Ward</th><th>Vehicle</th><th>Driver</th><th>Status</th><th>Charge</th></tr>"
            f"{rows}</table>"
            f"{_whatsapp_block(wa)}")
    return f"CHARGE ALERT below {CHARGE_THRESHOLD}% - {stamp}", body, attachments


JOBS = {
    "status_0940": job_status,
    "finished_1200": job_finished,
    "pending_1500": job_pending,
    "distance_1530": job_distance,
    "charge_check": job_charge,
    "daily_ops_1600": None,  # special Reports-section fetcher & styled 21-column builder
    "karmik_checkins": None,  # Karmik multi-region daily check-in report
}


def _run_karmik_job(csv_override, stamp, out):
    if csv_override:
        if os.path.isdir(csv_override):
            files = [
                (os.path.splitext(fn)[0], os.path.join(csv_override, fn))
                for fn in sorted(os.listdir(csv_override))
                if fn.lower().endswith((".csv", ".xlsx", ".xls"))
            ]
        else:
            files = [("Local", csv_override)]
        report_date_iso = now_ist().strftime("%Y-%m-%d")
        downloaded_dir = None
    else:
        files, report_date_iso, downloaded_dir = asyncio.run(karmik.download_all_checkins())

    try:
        report_date_label = dt.datetime.strptime(report_date_iso, "%Y-%m-%d").strftime("%d %B %Y")
    except Exception:
        report_date_label = report_date_iso

    data = karmik.load_checkins(files)
    base_name = safe(f"Karmik_Checkins_{report_date_iso}")
    xlsx_path = os.path.join(out, f"{base_name}.xlsx")
    pdf_path = os.path.join(out, f"{base_name}.pdf")
    karmik.build_karmik_excel(data, report_date_label, stamp, xlsx_path)
    karmik.build_karmik_pdf(data, report_date_label, stamp, pdf_path)

    attachments = [
        (xlsx_path, os.path.basename(xlsx_path)),
        (pdf_path, os.path.basename(pdf_path)),
    ]
    active_regions = [r for r in data["regions"] if r["count"] > 0]
    reg_lines = [f"• {r['region']}: {r['count']}" for r in active_regions]
    reg_block = "\n".join(reg_lines) if reg_lines else "• No check-ins recorded"
    wa = (
        f"*Karmik Daily Check-in Report*\n"
        f"Date: {report_date_label} | Time: {stamp} IST\n\n"
        f"Total Employees Checked In: {data['total']}\n"
        f"Supervisors: {data['supervisors']} | Drivers: {data['drivers']}"
        + (f" | Unspecified: {data['other_roles']}" if data['other_roles'] else "")
        + f"\n"
        f"Earliest: {data['earliest']} | Latest: {data['latest']}\n\n"
        f"{reg_block}\n\n"
        f"Excel & PDF reports attached (Emp No, Employee Name, Role, Region & Check-in Time)."
    )
    reg_html = "".join(
        f"<li>{html_lib.escape(r['region'])}: <b>{r['count']}</b></li>"
        for r in active_regions
    ) or "<li>No check-ins recorded</li>"
    body = (
        f"<p><b>Karmik Daily Check-in Report</b></p>"
        f"<p>Date: {html_lib.escape(report_date_label)} (generated {stamp} IST)</p>"
        f"<p style='font-size:15px;'>Total Employees Checked In: <b>{data['total']}</b></p>"
        f"<p>Supervisors: <b>{data['supervisors']}</b> &middot; Drivers: <b>{data['drivers']}</b>"
        + (f" &middot; Unspecified/Other: <b>{data['other_roles']}</b>" if data['other_roles'] else "")
        + f"</p>"
        f"<ul>{reg_html}</ul>"
        f"<p>Earliest check-in: <b>{html_lib.escape(data['earliest'])}</b> &middot; "
        f"Latest check-in: <b>{html_lib.escape(data['latest'])}</b></p>"
        f"{_whatsapp_block(wa)}"
        f"<p>Attached Excel and PDF contain <b>Emp No</b>, <b>Employee Name</b>, <b>Role</b>, <b>Region</b>, <b>Check-in Time</b>, and the summary.</p>"
    )
    karmik_summary = {
        "date_iso": report_date_iso,
        "date_label": report_date_label,
        "total": data["total"],
        "supervisors": data["supervisors"],
        "drivers": data["drivers"],
        "other_roles": data["other_roles"],
        "earliest": data["earliest"],
        "latest": data["latest"],
        "regions": data["regions"],
        "rows": data["rows"],
    }
    return (
        f"Karmik Check-in Report - {report_date_label} ({data['total']} Checked In)",
        body,
        attachments,
        downloaded_dir,
        karmik_summary,
    )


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
        attachments = _attach_pdf(out_xlsx, out, "daily_ops", stamp, stats)
        over_45 = sum(
            1 for v in df["daily_km"]
            if isinstance(v, (int, float)) and not isinstance(v, bool) and v > 45
        ) if "daily_km" in df.columns else 0
        nd_line = f"\nNo Data (ND): {stats['nd_count']}" if stats["nd_count"] else ""
        wa = (
            f"*Guntur Municipal Corporation – Daily Vehicle Operations*\n"
            f"Date: {report_date_str} | Time: {stamp} IST\n\n"
            f"Total Vehicles: {stats['total']}\n"
            f"Active (>0 km): {stats['active']}\n"
            f"Dumpyard Trips: {stats['total_trips']:,}\n"
            f"Total Distance: {stats['total_dist']:,} km\n"
            f"Above 45 km: {over_45}{nd_line}\n\n"
            f"Excel & PDF reports attached."
        )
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
            f"<li>Total dumpyard trips: {stats['total_trips']:,}</li>"
            f"<li>Total distance: {stats['total_dist']:,} km{nd_note}</li>"
            f"<li>Vehicles above 45 km: {over_45}</li>"
            f"</ul>"
            f"{warn_html}"
            f"{_whatsapp_block(wa)}"
            f"<p>Includes Excel (with interactive <b>Find Vehicle</b> sheet) and colour-coded PDF.</p>"
        )
        return (
            f"Daily Vehicle Operations Report - {report_date_str}",
            body,
            attachments,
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


def execute_job(job_name, csv_override=None, dry_run=False, notify_error=True, keep_dir=None, send_mail=True):
    """Run one report job and return a structured result dict."""
    if job_name not in JOBS:
        raise ValueError(f"Unknown job: {job_name}")
    report_to = os.environ.get("REPORT_TO_EMAIL", "")
    now = now_ist()
    stamp = now.strftime("%d %b %Y %H:%M")
    report_date_str = now.strftime("%d %B %Y")
    out = tempfile.mkdtemp(prefix="report_")
    downloaded_dir = None
    karmik_summary = None
    try:
        if job_name == "karmik_checkins":
            subject, html, attachments, downloaded_dir, karmik_summary = _run_karmik_job(
                csv_override, stamp, out
            )
        elif job_name == "daily_ops_1600":
            subject, html, attachments, downloaded_dir = _run_daily_ops_job(
                csv_override, stamp, report_date_str, out
            )
        else:
            export = get_export(csv_override)
            if not csv_override and export:
                downloaded_dir = os.path.dirname(export)
            df = reports.load_fleet(export)
            if job_name == "charge_check":
                # On Generate Only (send_mail=False) or dry-run, always build Excel + PDF
                result = job_charge(df, stamp, out, always_build=(dry_run or not send_mail))
            else:
                result = JOBS[job_name](df, stamp, out)
            if result is None:
                msg = f"[{stamp}] {job_name}: nothing to send (no vehicle below {CHARGE_THRESHOLD}%)"
                print(msg)
                return {"status": "skipped", "job": job_name, "stamp": stamp, "message": msg}
            subject, html, attachments = result

        kept_files = {}
        if keep_dir and attachments:
            os.makedirs(keep_dir, exist_ok=True)
            for p, n in attachments:
                ext = os.path.splitext(n)[1].lower().lstrip(".")
                if ext in ("xlsx", "pdf"):
                    dest = os.path.join(keep_dir, f"{job_name}.{ext}")
                    shutil.copy2(p, dest)
                    kept_files[ext] = {"path": dest, "name": n}

        if dry_run:
            saved = []
            for p, n in attachments:
                dest = os.path.join(os.getcwd(), n)
                shutil.move(p, dest)
                saved.append(n)
                print("saved", n)
            msg = f"[dry-run] would email {report_to}: {subject}; files: {saved}"
            print(msg)
            return {
                "status": "ok", "job": job_name, "stamp": stamp,
                "subject": subject, "message": msg, "files": kept_files,
                "karmik_summary": karmik_summary,
            }
        if not send_mail:
            names = [n for _, n in attachments]
            msg = f"Generated {', '.join(names)} (ready to download, no email sent)"
            print(f"[{stamp}] {msg}")
            return {
                "status": "ok", "job": job_name, "stamp": stamp,
                "subject": subject, "message": msg, "files": kept_files,
                "karmik_summary": karmik_summary,
            }
        if not report_to:
            raise ValueError("REPORT_TO_EMAIL environment variable is not set")
        msg_id = send_email(subject, html, report_to, attachments)
        msg = f"Sent '{subject}' to {report_to} (messageId {msg_id})"
        print(f"[{stamp}] {msg}")
        return {
            "status": "ok", "job": job_name, "stamp": stamp,
            "subject": subject, "message_id": msg_id, "message": msg, "files": kept_files,
            "karmik_summary": karmik_summary,
        }
    except Exception as exc:
        if exc.__class__.__name__ == "ReportNotReadyError" and not notify_error:
            msg = f"[{stamp}] {job_name}: not ready yet ({exc})"
            print(msg)
            return {"status": "skipped", "job": job_name, "stamp": stamp, "message": msg}
        err = traceback.format_exc()
        print(err, file=sys.stderr)
        if notify_error and not dry_run and send_mail and report_to and os.environ.get("BREVO_API_KEY"):
            try:
                send_email(f"ERROR: {job_name} failed at {stamp}", f"<pre>{err}</pre>", report_to)
            except Exception:
                pass
        raise
    finally:
        shutil.rmtree(out, ignore_errors=True)
        if downloaded_dir and os.path.basename(downloaded_dir).startswith(("fleet_", "karmik_")):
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
