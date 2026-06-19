# Othership Flatiron availability monitor

Tracks **Othership Flatiron**'s class schedule and produces three things, refreshed all day:

1. **A live dashboard** (`data/dashboard.html`) — every class today with how many spots are **open out of the class total**, e.g. `12/45 open`. Once a session begins it flips to **Started**.
2. **A daily poll log** (`data/logs/poll_YYYY-MM-DD.csv`) — every reading it ever took, in case you want the full history.
3. **The daily Excel you asked for** (`data/excel/othership_flatiron_YYYY-MM-DD.xlsx`) — one row per class showing, **5 minutes before that class started**, how many spots were open and the class's total capacity, plus booked count and fill rate.

It reads Othership's public booking schedule (their booking runs on Mariana Tek). Nothing here logs in or books anything — it only reads the same availability the schedule page shows.

---

## How it works (the important constraint)

This has to **run somewhere that's on and online** during Othership's hours (~7am–midnight ET). It can't live "on Othership's website" — it lives wherever you run it and reads their schedule. Two ways to run it:

### Option A — always-on machine (most accurate)
A laptop that stays awake, a home server, or a cheap cloud box (a $5/mo VM is plenty). It polls **every minute**, so the 5-minutes-before snapshot is precise.

### Option B — GitHub Actions (no machine of yours stays on)
Push this folder to a GitHub repo and enable Actions; the included workflow polls on a schedule in GitHub's cloud and commits the data back. Easier to keep alive, but GitHub's scheduler fires roughly every 5 minutes and can be delayed, so the T-5 snapshot is approximate (±5 min).

---

## Setup

```bash
pip install -r requirements.txt
```

### First run — verify the connection (do this once)
Because Mariana Tek tenants differ slightly, confirm the feed before leaving it running:

```bash
python othership_monitor.py --debug
```

- It prints the request URL, the HTTP status, and a sample class object, then writes a dashboard + Excel for whatever it found.
- **If it returns classes:** you're done — check that the location names contain "Flatiron" and that the sample object has a spots-open field and a total/capacity field. If the field names differ from the defaults, add yours to `OPEN_FIELDS` / `TOTAL_FIELDS` at the top of `othership_monitor.py`.
- **If it returns a 401/403 (auth required):** open Othership's schedule in Chrome → DevTools (⌥⌘I) → **Network** tab → reload → click the request named `classes` → copy the `Authorization: Bearer …` value, and run with it set:
  ```bash
  OTHERSHIP_TOKEN="the-token-value" python othership_monitor.py --debug
  ```
  (Tokens can expire; if so you'll grab a fresh one. If this becomes a recurring need, a short headless-browser step can fetch it automatically — ask and we can add it.)

---

## Running it

**Option A — keep the loop running:**
```bash
python othership_monitor.py
```
Leave it running. It polls every 60s, rolls over to a new log/Excel at midnight ET on its own. To keep it alive across reboots/logouts use whatever your OS prefers:
- macOS: `launchd` plist, or quick-and-dirty `nohup python othership_monitor.py &`
- Linux: a `systemd` service, or `pm2 start othership_monitor.py --interpreter python3`
- Windows: Task Scheduler → "At log on" → run `pythonw othership_monitor.py`

**Option B — GitHub Actions:** push this folder to a repo, open the **Actions** tab, enable workflows. `.github/workflows/monitor.yml` does the rest. Tip: turn on **GitHub Pages** for the repo to view `data/dashboard.html` as a live web page.

**Viewing the dashboard:** open `data/dashboard.html` in any browser. It re-reads itself every minute. (On an always-on machine you can also point a tiny static server at the `data/` folder, or use GitHub Pages with Option B.)

---

## Configuration (environment variables)

| Variable | Default | Meaning |
|---|---|---|
| `OTHERSHIP_TENANT` | `othership` | Mariana Tek tenant (the subdomain of `*.marianatek.com`) |
| `OTHERSHIP_LOCATION` | `Flatiron` | Substring matched against each class's location name |
| `OTHERSHIP_POLL_SECONDS` | `60` | Seconds between polls (Option A) |
| `OTHERSHIP_LEAD_MIN` | `5` | How many minutes before start to capture the snapshot |
| `OTHERSHIP_TOKEN` | _(unset)_ | Bearer token, only if the feed requires auth |
| `OTHERSHIP_OUTDIR` | `data` | Where outputs are written |

---

## Notes
- Built and unit-tested against mock data; the live API call was not reachable from the build environment, so the one-time `--debug` verification above matters.
- Polling is light (one request a minute). Keep it that way, and check Othership's terms of use — this reads their public schedule for your own competitive research.
- All times are handled in `America/New_York` regardless of where the script runs.
