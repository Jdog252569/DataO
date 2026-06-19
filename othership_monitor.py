#!/usr/bin/env python3
"""Othership Flatiron availability monitor.

Polls Othership's Mariana Tek booking API for today's Flatiron classes and,
on every poll:
  1. refreshes a live dashboard (dashboard.html) showing, per class, how many
     spots are open out of the class total -- or "STARTED" once it begins;
  2. appends every reading to a daily poll log (logs/poll_YYYY-MM-DD.csv);
  3. captures the reading ~5 minutes before each class starts and keeps the
     daily Excel (excel/othership_flatiron_YYYY-MM-DD.xlsx) up to date.

Run it once and leave it running (see README). It handles the day rollover on
its own, so each day gets its own log, Excel, and dashboard refresh.
"""
import argparse
import csv
import json
import os
from datetime import datetime, date
from pathlib import Path

try:
    from zoneinfo import ZoneInfo
except ImportError:  # pragma: no cover
    from backports.zoneinfo import ZoneInfo

import requests

from build_excel import write_excel

# ----------------------------- configuration ------------------------------- #
TENANT = os.environ.get("OTHERSHIP_TENANT", "othership")
BASE = f"https://{TENANT}.marianatek.com"
CLASSES_URL = f"{BASE}/api/customer/v1/classes/"
LOCATION_FILTER = os.environ.get("OTHERSHIP_LOCATION", "Flatiron")  # substring of location name
AUTH_TOKEN = os.environ.get("OTHERSHIP_TOKEN", "")  # set only if your endpoint requires it
POLL_SECONDS = int(os.environ.get("OTHERSHIP_POLL_SECONDS", "60"))
SNAPSHOT_LEAD_MIN = int(os.environ.get("OTHERSHIP_LEAD_MIN", "5"))
OUTDIR = Path(os.environ.get("OTHERSHIP_OUTDIR", "data"))
TZ = ZoneInfo("America/New_York")

# Mariana Tek field names vary slightly between tenants; try these in order.
OPEN_FIELDS = ["available_spot_count", "available_spots", "open_spots",
               "spots_available", "available_capacity"]
TOTAL_FIELDS = ["total_spot_count", "capacity", "max_capacity",
                "total_spots", "spot_count", "total_capacity"]

UA = "Mozilla/5.0 (Othership availability monitor; internal research)"


def fmt_time(dt):
    """'7:00 AM' without platform-specific strftime codes."""
    h = dt.hour % 12 or 12
    return f"{h}:{dt.minute:02d} {'AM' if dt.hour < 12 else 'PM'}"


def fmt_date(dt):
    return f"{dt:%A, %B} {dt.day}"


# ------------------------------- fetching ---------------------------------- #
def fetch_classes(day, debug=False):
    """Return today's raw class objects from the booking API."""
    headers = {"Accept": "application/json", "User-Agent": UA}
    if AUTH_TOKEN:
        headers["Authorization"] = f"Bearer {AUTH_TOKEN}"
    params = {"min_start_date": day.isoformat(),
              "max_start_date": day.isoformat(),
              "page_size": 100}
    out, url, first = [], CLASSES_URL, True
    while url:
        resp = requests.get(url, headers=headers, params=params if first else None, timeout=20)
        if debug:
            print(f"GET {resp.url} -> {resp.status_code}")
        resp.raise_for_status()
        data = resp.json()
        if debug and first:
            results = data.get("results", data if isinstance(data, list) else [])
            print(json.dumps(results[0], indent=2)[:1500] if results else "no results")
        out.extend(data.get("results", data if isinstance(data, list) else []))
        url = data.get("next") if isinstance(data, dict) else None
        first = False
    return out


def _first(obj, names):
    for n in names:
        v = obj.get(n)
        if v is not None:
            return v
    return None


def _loc_name(c):
    for key in ("location", "venue", "region", "studio"):
        v = c.get(key)
        if isinstance(v, dict):
            n = v.get("name") or v.get("display_name")
            if n:
                return n
        elif isinstance(v, str) and v:
            return v
    return ""


def _class_name(c):
    v = c.get("name")
    if v:
        return v
    for key in ("class_type", "classes_type", "class_session_type"):
        sub = c.get(key)
        if isinstance(sub, dict) and sub.get("name"):
            return sub["name"]
    return "Class"


def _start_dt(c):
    raw = (c.get("start_datetime") or c.get("start_date_time")
           or c.get("start") or c.get("starts_at"))
    if not raw:
        return None
    raw = raw.replace("Z", "+00:00")
    try:
        dt = datetime.fromisoformat(raw)
    except ValueError:
        return None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=TZ)
    return dt.astimezone(TZ)


def parse(classes):
    """Normalize raw class objects to the fields we care about, Flatiron only."""
    rows = []
    for c in classes:
        if LOCATION_FILTER.lower() not in _loc_name(c).lower():
            continue
        start = _start_dt(c)
        if start is None:
            continue
        rows.append({
            "id": str(c.get("id") or f"{_class_name(c)}|{start.isoformat()}"),
            "name": _class_name(c),
            "start": start,
            "open": _first(c, OPEN_FIELDS),
            "total": _first(c, TOTAL_FIELDS),
            "cancelled": bool(c.get("is_cancelled") or c.get("is_canceled")),
        })
    rows.sort(key=lambda x: x["start"])
    return rows


# ------------------------------- state I/O --------------------------------- #
def paths_for(day):
    OUTDIR.mkdir(parents=True, exist_ok=True)
    (OUTDIR / "logs").mkdir(exist_ok=True)
    (OUTDIR / "excel").mkdir(exist_ok=True)
    (OUTDIR / "state").mkdir(exist_ok=True)
    return {
        "log": OUTDIR / "logs" / f"poll_{day}.csv",
        "excel": OUTDIR / "excel" / f"othership_flatiron_{day}.xlsx",
        "state": OUTDIR / "state" / f"state_{day}.json",
        "dashboard": OUTDIR / "dashboard.html",
    }


def load_state(p):
    if p.exists():
        return json.loads(p.read_text())
    return {}


def save_state(p, state):
    p.write_text(json.dumps(state, indent=2))


# ------------------------------- core poll --------------------------------- #
def status_for(row, now):
    if row["cancelled"]:
        return "CANCELLED"
    if now >= row["start"]:
        return "STARTED"
    o, t = row["open"], row["total"]
    if o is None or t is None:
        return "—"
    return f"{o} of {t} open"


def run_once(now=None, injected=None, debug=False):
    """One poll cycle. Returns (rows, state, paths) for the current ET day."""
    now = now or datetime.now(TZ)
    day = now.date().isoformat()
    p = paths_for(day)
    state = load_state(p["state"])

    classes = injected if injected is not None else fetch_classes(now.date(), debug=debug)
    rows = parse(classes)

    # 1) append every reading to the poll log
    new_log = not p["log"].exists()
    with p["log"].open("a", newline="") as f:
        w = csv.writer(f)
        if new_log:
            w.writerow(["polled_at_et", "class_id", "class", "start_et", "status", "open", "total"])
        for r in rows:
            w.writerow([now.strftime("%Y-%m-%d %H:%M:%S"), r["id"], r["name"],
                        r["start"].strftime("%Y-%m-%d %H:%M"), status_for(r, now),
                        r["open"], r["total"]])

    # 2) capture the T-5 snapshot for any class entering its pre-start window
    snapshot_added = False
    for r in rows:
        sid = r["id"]
        if sid in state and state[sid].get("snapshotted"):
            continue
        lead = (r["start"] - now).total_seconds() / 60.0
        if r["cancelled"]:
            continue
        # within the window [start-lead, start): take the first reading we see
        if 0 <= lead <= SNAPSHOT_LEAD_MIN:
            state[sid] = {
                "name": r["name"],
                "start_str": fmt_time(r["start"]),
                "start_iso": r["start"].isoformat(),
                "snap_str": fmt_time(now),
                "open": r["open"], "total": r["total"],
                "snapshotted": True, "missed": False,
                "note": f"Captured {round(lead)} min before start",
            }
            snapshot_added = True
        # class already started and we never captured it -> record as missed
        elif now >= r["start"] and sid not in state:
            state[sid] = {
                "name": r["name"],
                "start_str": fmt_time(r["start"]),
                "start_iso": r["start"].isoformat(),
                "snap_str": "", "open": None, "total": r["total"],
                "snapshotted": True, "missed": True,
                "note": "Missed — class already started when monitoring began",
            }
            snapshot_added = True

    if snapshot_added:
        save_state(p["state"], state)
        rebuild_excel(state, day, p["excel"], now)

    # 3) refresh the live dashboard every poll
    write_dashboard(rows, now, p["dashboard"])
    return rows, state, p


def rebuild_excel(state, day, path, now):
    rows = [{
        "name": s["name"], "start_str": s["start_str"], "snap_str": s["snap_str"],
        "open": s["open"], "total": s["total"], "note": s["note"], "missed": s.get("missed"),
    } for s in state.values()]
    meta = {"location": LOCATION_FILTER, "day": day,
            "generated_str": now.strftime("%Y-%m-%d %H:%M ET")}
    write_excel(rows, meta, str(path))


# ------------------------------- dashboard --------------------------------- #
def write_dashboard(rows, now, path):
    cards = []
    for r in rows:
        st = status_for(r, now)
        started = st in ("STARTED", "CANCELLED")
        o, t = r["open"], r["total"]
        pct = 0 if not t else max(0, min(100, round((t - (o or 0)) / t * 100)))
        when = fmt_time(r["start"])
        if started:
            badge = f'<span class="badge started">{st.title()}</span>'
            bar = ""
        else:
            tone = "low" if (t and o is not None and o <= max(1, t * 0.15)) else "open"
            badge = f'<span class="count {tone}">{o if o is not None else "—"}<small>/{t if t is not None else "—"} open</small></span>'
            bar = f'<div class="bar"><span style="width:{pct}%"></span></div>'
        cards.append(f'''<li class="row {'is-started' if started else ''}">
        <span class="time">{when}</span>
        <span class="name">{r["name"]}</span>
        {badge}{bar}
      </li>''')
    body = "\n".join(cards) if cards else '<li class="row empty">No Flatiron classes found for today.</li>'
    updated = f"{fmt_time(now)[:-3]}:{now.second:02d}{fmt_time(now)[-3:]} ET"
    html = DASHBOARD_TEMPLATE.replace("{{ROWS}}", body).replace("{{UPDATED}}", updated).replace("{{DATE}}", fmt_date(now))
    path.write_text(html)


DASHBOARD_TEMPLATE = """<!doctype html>
<html lang="en"><head>
<meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="refresh" content="60">
<title>Othership Flatiron — live availability</title>
<style>
  :root{
    --ink:#F2EFEA; --muted:#9aa0ad; --bg:#0e1014; --card:#171a21;
    --line:#262b35; --heat:#F0883E; --cold:#5BA8D6; --low:#E5604D; --open:#8FC9A0;
  }
  @media (prefers-reduced-motion: reduce){ *{transition:none!important} }
  *{box-sizing:border-box} body{margin:0;background:var(--bg);color:var(--ink);
    font-family:"Inter",system-ui,-apple-system,Segoe UI,Roboto,sans-serif}
  .wrap{max-width:760px;margin:0 auto;padding:28px 20px 60px}
  .heatline{height:3px;border-radius:3px;background:linear-gradient(90deg,var(--heat),#caa,var(--cold));margin-bottom:22px}
  header{display:flex;justify-content:space-between;align-items:baseline;gap:12px;flex-wrap:wrap;margin-bottom:6px}
  h1{font-size:20px;letter-spacing:.04em;font-weight:700;margin:0}
  h1 small{display:block;font-weight:400;color:var(--muted);font-size:12px;letter-spacing:.12em;text-transform:uppercase;margin-bottom:4px}
  .date{color:var(--muted);font-size:13px}
  .updated{color:var(--muted);font-size:12px;font-variant-numeric:tabular-nums;margin:2px 0 18px}
  ul{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:8px}
  .row{display:grid;grid-template-columns:84px 1fr auto;align-items:center;gap:14px;
    background:var(--card);border:1px solid var(--line);border-radius:12px;padding:13px 16px}
  .row.is-started{opacity:.55}
  .time{font-variant-numeric:tabular-nums;color:var(--muted);font-size:14px;letter-spacing:.02em}
  .name{font-size:15px}
  .count{font-family:"SF Mono",ui-monospace,Menlo,monospace;font-size:20px;font-weight:700;color:var(--open);text-align:right;white-space:nowrap}
  .count.low{color:var(--low)}
  .count small{font-size:11px;font-weight:500;color:var(--muted);margin-left:3px}
  .badge{font-size:11px;letter-spacing:.14em;text-transform:uppercase;padding:5px 10px;border-radius:999px}
  .badge.started{background:rgba(91,168,214,.14);color:var(--cold);border:1px solid rgba(91,168,214,.3)}
  .bar{grid-column:2 / 4;height:4px;background:#0c0e12;border-radius:3px;overflow:hidden;margin-top:2px}
  .bar span{display:block;height:100%;background:linear-gradient(90deg,var(--heat),var(--cold))}
  .empty{justify-items:center;color:var(--muted);text-align:center;display:block}
  footer{margin-top:26px;color:var(--muted);font-size:11px;text-align:center;line-height:1.6}
</style></head>
<body><div class="wrap">
  <div class="heatline"></div>
  <header>
    <h1><small>Othership · Flatiron</small>Live class availability</h1>
    <span class="date">{{DATE}}</span>
  </header>
  <div class="updated">Updated {{UPDATED}} · refreshes every minute</div>
  <ul>
{{ROWS}}
  </ul>
  <footer>Open spots out of class capacity. A session shows “Started” once it begins.<br>
  Unofficial monitor built from Othership’s public booking schedule.</footer>
</div></body></html>"""


# --------------------------------- main ------------------------------------ #
def main():
    ap = argparse.ArgumentParser(description="Othership Flatiron availability monitor")
    ap.add_argument("--once", action="store_true", help="run a single poll and exit")
    ap.add_argument("--debug", action="store_true", help="print API URL/status and a sample class object")
    args = ap.parse_args()

    if args.once or args.debug:
        rows, state, p = run_once(debug=args.debug)
        print(f"Polled {len(rows)} Flatiron classes. Dashboard: {p['dashboard']}  Excel: {p['excel']}")
        return

    import time
    print(f"Monitoring Othership {LOCATION_FILTER} every {POLL_SECONDS}s. Output -> {OUTDIR.resolve()}")
    while True:
        try:
            run_once()
        except Exception as e:  # keep running across transient errors
            print(f"[{datetime.now(TZ):%H:%M:%S}] poll error: {e}")
        time.sleep(POLL_SECONDS)


if __name__ == "__main__":
    main()
