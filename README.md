# Fleet Report Automation

Runs on Render (Cron Jobs). Logs in to gespl-hpleautos.com, exports Live Fleet,
builds Excel reports, and emails them through Brevo.

## Schedule (IST)

| Time | Job | Email |
|---|---|---|
| 09:40 | status_0940 | Fleet Status: Running, Finished, Remaining, all in one Excel |
| 09:00, 10:00, 11:00, 12:00 | charge_check | Only if any vehicle charge is below 35% |
| 12:00 | finished_1200 | Finished vehicles Excel (same colour coding as before) |
| 15:00 | pending_1500 | Pending vehicles Excel (Covering route) |
| 15:30 | distance_1530 | All vehicles sorted by trips (most to least), with distance |
| 16:00–17:00 | daily_ops_1600 | Daily Vehicle Operations Report from Reports section (21 columns, exact colour coding + Find Vehicle sheet; retries every 10 min until available) |

Definitions: Running = Covering route + Started. Trips = Dumpyard visits.
Render cron uses UTC; render.yaml already converts the IST times.

## Files

- `run.py` - entry point, one job per run
- `fetch_export.py` - website login and Live Fleet export (Playwright)
- `reports.py` - reads the export, builds the Excel files, checks charge
- `mailer.py` - sends email through Brevo
- `render.yaml` - Render Blueprint with the five cron jobs
- `requirements.txt`

## Setup

1. Push this folder to a GitHub repository.
2. In Render: New > Blueprint, select the repository. Render reads `render.yaml`.
   Cron Jobs need a paid Render plan.
3. Fill in the secret values in Render (marked "sync: false"):
   - `SITE_USER`, `SITE_PASSWORD` - website login
   - `BREVO_API_KEY` - from Brevo > SMTP & API > API keys
   - `BREVO_SENDER_EMAIL` - must be a sender verified in Brevo
   - `REPORT_TO_EMAIL` - your Gmail address
4. Find the selectors (one time). Open the site in Chrome, press F12, and copy
   the CSS selector for the email box, password box, login button, Live Fleet
   menu, and Export button. Set them as `SEL_EMAIL`, `SEL_PASSWORD`,
   `SEL_LOGIN_BUTTON`, `SEL_LIVE_FLEET`, `SEL_EXPORT` in Render. The defaults
   are generic and may not match your site.
5. Test one job manually: in Render, open a cron job and choose "Trigger run".
   Check the logs and your inbox.

## Local test without the website

    pip install -r requirements.txt
    python run.py --job status_0940 --csv fleet_export.csv --dry-run

`--dry-run` builds the Excel file and saves it in the current folder without emailing.

## If something fails

The script emails you an "ERROR" message with the traceback. The usual causes
are a changed website layout (update the selectors) or a wrong password.
"# Hasper-Work-Automation-Platform" 
