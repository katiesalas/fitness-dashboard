#!/usr/bin/env python3
"""
Build katie-fitness-dashboard-built.html by injecting live data from:
  - otf_data.csv          (OTF Gmail pull)
  - Activities.csv        (Garmin export)
  - Body Composition-*.xlsx (Arboleaf scale)
"""

import csv
import json
import re
import sys
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path

try:
    import openpyxl
except ImportError:
    sys.exit("Missing dependency: pip install openpyxl")

DOWNLOADS  = Path.home() / "Downloads"
OTF_CSV    = DOWNLOADS / "otf_data.csv"
GARMIN_CSV = DOWNLOADS / "Activities.csv"
_arboleaf_matches = sorted(DOWNLOADS.glob("Body Composition-*-arboleaf-*.xlsx"))
if not _arboleaf_matches:
    sys.exit("Arboleaf file not found. Export from the Arboleaf app and drop in ~/Downloads.")
ARBOLEAF = _arboleaf_matches[-1]  # most recent export
TEMPLATE   = DOWNLOADS / "katie-fitness-dashboard.html"
OUTPUT     = DOWNLOADS / "katie-fitness-dashboard-built.html"


# ── helpers ──────────────────────────────────────────────────────────────────

def num(v, t=float):
    if v in (None, "", "--", "- -"):
        return None
    try:
        return t(str(v).replace(",", "").strip())
    except (ValueError, TypeError):
        return None

def pdate(s, fmt):
    try:
        return datetime.strptime(str(s).strip()[:len(fmt)+2], fmt)
    except (ValueError, AttributeError):
        return None

def mean(vals):
    v = [x for x in vals if x is not None]
    return round(sum(v) / len(v), 1) if v else None

def next_month(dt):
    return (dt.replace(day=28) + timedelta(days=4)).replace(day=1)

def week_mon(dt):
    return dt - timedelta(days=dt.weekday())

def fmt_day(dt):
    return dt.strftime("%b %-d")  # "May 5" (macOS/Linux)


# ── 1. OTF ───────────────────────────────────────────────────────────────────

otf = []
with open(OTF_CSV) as f:
    for row in csv.DictReader(f):
        dt = pdate(row["class_date"], "%m/%d/%Y")
        if not dt:
            continue
        otf.append({
            "dt":          dt,
            "calories":    num(row["calories"], int),
            "splat":       num(row["splat_points"], int),
            "avg_hr":      num(row["avg_hr"], int),
            "max_hr":      num(row["max_hr"], int),
            "zone_gray":   num(row["zone_gray_min"], int),
            "zone_blue":   num(row["zone_blue_min"], int),
            "zone_green":  num(row["zone_green_min"], int),
            "zone_orange": num(row["zone_orange_min"], int),
            "zone_red":    num(row["zone_red_min"], int),
            "miles":       num(row["treadmill_miles"]),
        })

otf.sort(key=lambda r: r["dt"])
total_otf = len(otf)

# Monthly calendar from first to last class
months_dt = []
if otf:
    cur = otf[0]["dt"].replace(day=1)
    end = otf[-1]["dt"].replace(day=1)
    while cur <= end:
        months_dt.append(cur)
        cur = next_month(cur)

by_month = defaultdict(list)
for r in otf:
    by_month[r["dt"].replace(day=1)].append(r)

month_full   = [m.strftime("%b %y") for m in months_dt]      # "Jan 26"
month_short  = [m.strftime("%b")[0] for m in months_dt]       # "J"
month_counts = [len(by_month[m]) for m in months_dt]

# Zone averages across all classes
zones = {z: mean([r[f"zone_{z}"] for r in otf]) or 0
         for z in ("gray", "blue", "green", "orange", "red")}
total_zone = sum(zones.values()) or 1

# Current week scorecard (Mon–Sun)
today = datetime.now()
mon   = week_mon(today).replace(hour=0, minute=0, second=0, microsecond=0)
week  = [r for r in otf if r["dt"] >= mon]
wk_classes = len(week)
wk_cal     = sum(r["calories"] or 0 for r in week)
wk_splat   = sum(r["splat"] or 0 for r in week)
wk_miles   = round(sum(r["miles"] or 0 for r in week), 2)

# PRs from available data
pr_cal   = max((r for r in otf if r["calories"]),  key=lambda r: r["calories"],  default=None)
pr_splat = max((r for r in otf if r["splat"]),     key=lambda r: r["splat"],     default=None)
pr_miles = max((r for r in otf if r["miles"]),     key=lambda r: r["miles"],     default=None)
pr_hr    = max((r for r in otf if r["max_hr"]),    key=lambda r: r["max_hr"],    default=None)


# ── 2. Garmin ────────────────────────────────────────────────────────────────

garmin = []
with open(GARMIN_CSV) as f:
    for row in csv.DictReader(f):
        dt = pdate(row["Date"][:10], "%Y-%m-%d")
        if not dt:
            continue
        garmin.append({
            "dt":   dt,
            "type": row["Activity Type"],
            "dist": num(row["Distance"]),
            "cal":  num(row["Calories"], int),
            "time": row.get("Total Time", ""),
            "avghr": num(row["Avg HR"], int),
            "maxhr": num(row["Max HR"], int),
        })

garmin.sort(key=lambda r: r["dt"])
runs  = [r for r in garmin if r["type"] == "Running"]
walks = [r for r in garmin if r["type"] == "Walking"]

total_run_mi  = round(sum(r["dist"] or 0 for r in runs), 1)
total_walk_mi = round(sum(r["dist"] or 0 for r in walks), 1)

# Recent 7 runs, newest first
recent_runs = sorted(runs, key=lambda r: r["dt"], reverse=True)[:7]

# Weekly run mileage (last 6 calendar weeks that appear in data)
run_by_week = defaultdict(float)
for r in runs:
    run_by_week[week_mon(r["dt"])] += r["dist"] or 0

all_wks = sorted(run_by_week)
last6   = all_wks[-6:]
run_wk_labels = [fmt_day(w) for w in last6]
run_wk_miles  = [round(run_by_week[w], 2) for w in last6]


# ── 3. Arboleaf ──────────────────────────────────────────────────────────────

wb = openpyxl.load_workbook(str(ARBOLEAF))
ws = wb.active
hdrs = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
body = []
for row in ws.iter_rows(min_row=2, values_only=True):
    d    = dict(zip(hdrs, row))
    dt   = pdate(str(d.get("Measure Time", ""))[:10], "%m/%d/%Y")
    if not dt:
        continue
    body.append({
        "dt":          dt,
        "weight":      num(d.get("Weight(lb)")),
        "body_fat":    num(d.get("Body Fat(%)")),
        "bmi":         num(d.get("BMI")),
        "skel_mus":    num(d.get("Skeletal Muscle(%)")),
        "muscle_mass": num(d.get("Muscle Mass(lb)")),
    })

body.sort(key=lambda r: r["dt"])
latest_w    = next((r for r in reversed(body) if r["weight"] is not None), None)
first_w     = next((r for r in body if r["weight"] is not None), None)
latest_full = next((r for r in reversed(body)
                    if all(r[k] is not None for k in ("weight","body_fat","skel_mus","muscle_mass"))), None)
first_full  = next((r for r in body
                    if all(r[k] is not None for k in ("weight","body_fat","skel_mus","muscle_mass"))), None)

wt_entries = [(r["dt"], r["weight"]) for r in body if r["weight"] is not None]
wt_labels  = [fmt_day(dt) for dt, _ in wt_entries]
wt_vals    = [w for _, w in wt_entries]
wt_min     = (int(min(wt_vals)) - 3) if wt_vals else 170
wt_max     = (int(max(wt_vals)) + 3) if wt_vals else 200

weight_delta = None
if first_w and latest_w and first_w["weight"] and latest_w["weight"]:
    weight_delta = round(latest_w["weight"] - first_w["weight"], 1)


# ── 4. Print summary ─────────────────────────────────────────────────────────

print(f"OTF:     {total_otf} classes  |  week: {wk_classes} classes, {wk_cal} cal, {wk_splat} splat, {wk_miles} mi")
print(f"Garmin:  {len(runs)} runs ({total_run_mi} mi)  |  {len(walks)} walks ({total_walk_mi} mi)")
if latest_full:
    print(f"Arboleaf: {latest_full['weight']} lb  |  {latest_full['body_fat']}% fat  |  {latest_full['muscle_mass']} lb muscle")
print()


# ── 5. Inject into HTML ───────────────────────────────────────────────────────

html = TEMPLATE.read_text()

# ── helper: replace inside html ──
def sub(old, new):
    global html
    if old not in html:
        print(f"  [WARN] pattern not found, skipping: {old[:60]!r}")
        return
    html = html.replace(old, new, 1)

def rx(pattern, repl, flags=re.DOTALL):
    global html
    html = re.sub(pattern, repl, html, count=1, flags=flags)


# ─── A. Inject data block right before the existing <script> ─────────────────

runs_js = [
    {"dt": r["dt"].strftime("%Y-%m-%d"), "dist": r["dist"],
     "cal": r["cal"], "time": r["time"], "avghr": r["avghr"], "maxhr": r["maxhr"]}
    for r in runs
]
body_js = [
    {"dt": r["dt"].strftime("%Y-%m-%d"), "weight": r["weight"],
     "body_fat": r["body_fat"], "bmi": r["bmi"],
     "skel_mus": r["skel_mus"], "muscle_mass": r["muscle_mass"]}
    for r in body
]
otf_js = [
    {"dt": r["dt"].strftime("%Y-%m-%d"),
     **{k: v for k, v in r.items() if k != "dt"}}
    for r in otf
]

data_block = f"""<script>
/* ── injected by build_dashboard.py — do not edit ── */
const DATA_OTF    = {json.dumps(otf_js)};
const DATA_GARMIN = {json.dumps(runs_js)};
const DATA_BODY   = {json.dumps(body_js)};
</script>
"""
sub("<script>\nChart.defaults", data_block + "<script>\nChart.defaults")


# ─── B. monthChart ────────────────────────────────────────────────────────────

sub(
    "labels: ['M','A','M','J','J','A','S','O','N','D','J','F','M','A','M'],",
    f"labels: {json.dumps(month_short)},"
)
sub(
    "data: [2,12,10,6,8,9,9,9,13,8,5,10,12,9,4],",
    f"data: {json.dumps(month_counts)},"
)
# Tooltip full-month names
sub(
    "const months = ['Mar 25','Apr 25','May 25','Jun 25','Jul 25','Aug 25','Sep 25','Oct 25','Nov 25','Dec 25','Jan 26','Feb 26','Mar 26','Apr 26','May 26'];",
    f"const months = {json.dumps(month_full)};"
)
# Shade last N bars lighter (current month onwards marker)
# Leave backgroundColor logic as-is — it colours by index which still works


# ─── C. runChart ─────────────────────────────────────────────────────────────

sub(
    "labels: ['Apr 14','Apr 21','Apr 28','May 5','May 12','May 19'],",
    f"labels: {json.dumps(run_wk_labels)},"
)
sub(
    "data: [2.8, 1.5, 3.2, 4.1, 6.8, 7.6],",
    f"data: {json.dumps(run_wk_miles)},"
)


# ─── D. weightChart ──────────────────────────────────────────────────────────

sub(
    "labels: ['Dec 25','Jan 19','Jan 30','Feb 6','Feb 12','Feb 22','Feb 28','Mar 6','Mar 12','Mar 15','Mar 27','Mar 29','Apr 2','Apr 17','Apr 21','May 5','May 10'],",
    f"labels: {json.dumps(wt_labels)},"
)
sub(
    "data: [192.5,187.8,188.5,190.3,188.4,186.5,185.2,185.1,186.4,188.1,186.3,187.2,186.1,186.1,184.2,185.6,183.9],",
    f"data: {json.dumps(wt_vals)},"
)
sub(
    "y: { grid: { color: grid }, min: 180, max: 195,",
    f"y: {{ grid: {{ color: grid }}, min: {wt_min}, max: {wt_max},"
)


# ─── E. Hero stats ────────────────────────────────────────────────────────────

# OTF class count
sub(
    '<div class="hero-stat-label">OTF classes</div>\n      <div class="hero-stat-val">150</div>',
    f'<div class="hero-stat-label">OTF classes</div>\n      <div class="hero-stat-val">{total_otf}</div>'
)

# Weight lost
if weight_delta is not None and first_w and latest_w:
    sign = "−" if weight_delta < 0 else "+"
    delta_str = f"{sign}{abs(weight_delta)}"
    sub(
        '<div class="hero-stat-label">Weight lost</div>\n      <div class="hero-stat-val">−8.6</div>',
        f'<div class="hero-stat-label">Weight lost</div>\n      <div class="hero-stat-val">{delta_str}</div>'
    )
    sub(
        '<div class="hero-stat-sub good">↓ 192.5 → 183.9 lb</div>',
        f'<div class="hero-stat-sub good">↓ {first_w["weight"]} → {latest_w["weight"]} lb</div>'
    )

# Muscle maintained
if latest_full:
    sub(
        '<div class="hero-stat-val">114 lb</div>',
        f'<div class="hero-stat-val">{latest_full["muscle_mass"]} lb</div>'
    )


# ─── F. Weekly scorecard ─────────────────────────────────────────────────────

week_label = f"Week of {mon.strftime('%b %-d')}–{(mon + timedelta(days=6)).strftime('%-d, %Y')}"
sub('Week of May 19–25, 2026', week_label)

sub(
    '<div class="score-item on">\n      <div class="score-val">2</div>\n      <div class="score-label">OTF classes</div>',
    f'<div class="score-item {"on" if wk_classes > 0 else ""}">\n      <div class="score-val">{wk_classes}</div>\n      <div class="score-label">OTF classes</div>'
)
sub(
    '<div class="score-val">752</div>\n      <div class="score-label">Calories burned</div>',
    f'<div class="score-val">{wk_cal}</div>\n      <div class="score-label">Calories burned</div>'
)
sub(
    '<div class="score-val">27</div>\n      <div class="score-label">Splat points</div>',
    f'<div class="score-val">{wk_splat}</div>\n      <div class="score-label">Splat points</div>'
)
sub(
    '<div class="score-val">3.44</div>\n      <div class="score-label">Tread miles</div>',
    f'<div class="score-val">{wk_miles}</div>\n      <div class="score-label">Tread miles</div>'
)
if latest_w:
    sub(
        '<div class="score-val">183.9</div>\n      <div class="score-label">Last weigh-in (lb)</div>',
        f'<div class="score-val">{latest_w["weight"]}</div>\n      <div class="score-label">Last weigh-in (lb)</div>'
    )

# Goal nudge: remaining classes to hit 3/week target
remaining = max(0, 3 - wk_classes)
if remaining == 0:
    nudge = "Goal: 3 OTF classes/week — you hit your target this week 🎉"
else:
    nudge = f"Goal: 3 OTF classes/week — {remaining} more to hit your target this week"
sub(
    "Goal: 3 OTF classes/week — 1 more to hit your target this week",
    nudge
)


# ─── G. Zone averages ────────────────────────────────────────────────────────

def zone_width(z):
    return round(zones[z] / total_zone * 100)

def zone_fmt(z):
    v = zones[z]
    return f"{v:.0f} min" if v else "—"

sub(
    '<div class="zone-fill" style="width:14%;background:#ccc;"></div></div>\n          <div class="zone-mins">6.5 min</div>',
    f'<div class="zone-fill" style="width:{zone_width("gray")}%;background:#ccc;"></div></div>\n          <div class="zone-mins">{zone_fmt("gray")}</div>'
)
sub(
    '<div class="zone-fill" style="width:24%;background:#4b9eff;"></div></div>\n          <div class="zone-mins">11 min</div>',
    f'<div class="zone-fill" style="width:{zone_width("blue")}%;background:#4b9eff;"></div></div>\n          <div class="zone-mins">{zone_fmt("blue")}</div>'
)
sub(
    '<div class="zone-fill" style="width:58%;background:#2d9e6e;"></div></div>\n          <div class="zone-mins">27 min</div>',
    f'<div class="zone-fill" style="width:{zone_width("green")}%;background:#2d9e6e;"></div></div>\n          <div class="zone-mins">{zone_fmt("green")}</div>'
)
sub(
    '<div class="zone-fill" style="width:20%;background:var(--coral);"></div></div>\n          <div class="zone-mins">9 min</div>',
    f'<div class="zone-fill" style="width:{zone_width("orange")}%;background:var(--coral);"></div></div>\n          <div class="zone-mins">{zone_fmt("orange")}</div>'
)
sub(
    '<div class="zone-fill" style="width:2%;background:#c0392b;"></div></div>\n          <div class="zone-mins">1 min</div>',
    f'<div class="zone-fill" style="width:{zone_width("red")}%;background:#c0392b;"></div></div>\n          <div class="zone-mins">{zone_fmt("red")}</div>'
)


# ─── H. Personal records ─────────────────────────────────────────────────────

if pr_cal:
    sub(
        '<div class="pr-name">Most calories</div><div class="pr-date">Oct 13, 2025</div></div>\n        <div class="pr-val">462 cal</div>',
        f'<div class="pr-name">Most calories</div><div class="pr-date">{pr_cal["dt"].strftime("%b %-d, %Y")}</div></div>\n        <div class="pr-val">{pr_cal["calories"]} cal</div>'
    )
if pr_splat:
    sub(
        '<div class="pr-name">Most splat points</div><div class="pr-date">Sep 28, 2025 · Dri-Tri</div></div>\n        <div class="pr-val">34 pts</div>',
        f'<div class="pr-name">Most splat points</div><div class="pr-date">{pr_splat["dt"].strftime("%b %-d, %Y")}</div></div>\n        <div class="pr-val">{pr_splat["splat"]} pts</div>'
    )
if pr_miles:
    sub(
        '<div class="pr-name">Most tread miles</div><div class="pr-date">Nov 29, 2025</div></div>\n        <div class="pr-val">3.07 mi</div>',
        f'<div class="pr-name">Most tread miles</div><div class="pr-date">{pr_miles["dt"].strftime("%b %-d, %Y")}</div></div>\n        <div class="pr-val">{pr_miles["miles"]:.2f} mi</div>'
    )


# ─── I. Recent runs table ────────────────────────────────────────────────────

if recent_runs:
    rows_html = ""
    for r in recent_runs:
        dist = f"{r['dist']:.2f} mi" if r["dist"] else "—"
        cal  = r["cal"] or "—"
        avghr = r["avghr"] or "—"
        maxhr = r["maxhr"] or "—"
        rows_html += (
            f'          <tr><td>{fmt_day(r["dt"])}</td>'
            f'<td class="ac">{dist}</td>'
            f'<td>{cal}</td>'
            f'<td>{avghr}</td>'
            f'<td>{maxhr}</td></tr>\n'
        )

    sub(
        "          <tr><td>May 23</td><td class=\"ac\">1.72 mi</td><td>335</td><td>130</td><td>161</td></tr>\n"
        "          <tr><td>May 21</td><td class=\"ac\">2.03 mi</td><td>266</td><td>117</td><td>155</td></tr>\n"
        "          <tr><td>May 17</td><td class=\"ac\">2.67 mi</td><td>424</td><td>143</td><td>171</td></tr>\n"
        "          <tr><td>May 15</td><td class=\"ac\">2.75 mi</td><td>413</td><td>142</td><td>175</td></tr>\n"
        "          <tr><td>May 14</td><td class=\"ac\">1.87 mi</td><td>329</td><td>145</td><td>165</td></tr>\n"
        "          <tr><td>May 9</td><td class=\"ac\">3.01 mi</td><td>468</td><td>121</td><td>166</td></tr>\n"
        "          <tr><td>May 5</td><td class=\"ac\">1.68 mi</td><td>247</td><td>138</td><td>167</td></tr>",
        rows_html.rstrip()
    )


# ─── J. Body composition panel ───────────────────────────────────────────────

if latest_full and first_full:
    lf, ff = latest_full, first_full

    sub(
        '<div class="card-label">Latest · May 10, 2026</div>',
        f'<div class="card-label">Latest · {lf["dt"].strftime("%b %-d, %Y")}</div>'
    )
    sub(
        '<div class="trend-val">183.9 lb</div>\n          <div class="trend-change t-down">↓ 8.6 lb since Dec</div>',
        f'<div class="trend-val">{lf["weight"]} lb</div>\n          <div class="trend-change t-down">↓ {abs(round(lf["weight"]-ff["weight"],1))} lb since {ff["dt"].strftime("%b")}</div>'
    )
    sub(
        '<div class="trend-val">33.7%</div>\n          <div class="trend-change t-down">↓ 2.1% since Dec</div>',
        f'<div class="trend-val">{lf["body_fat"]}%</div>\n          <div class="trend-change t-down">↓ {abs(round(lf["body_fat"]-ff["body_fat"],1))}% since {ff["dt"].strftime("%b")}</div>'
    )
    sub(
        '<div class="trend-val">114.4 lb</div>\n          <div class="trend-change t-hold">→ maintained</div>',
        f'<div class="trend-val">{lf["muscle_mass"]} lb</div>\n          <div class="trend-change t-hold">→ maintained</div>'
    )
    sub(
        '<div class="trend-val">38.6%</div>\n          <div class="trend-change t-up">↑ 1.1% since Dec</div>',
        f'<div class="trend-val">{lf["skel_mus"]}%</div>\n          <div class="trend-change t-up">↑ {abs(round(lf["skel_mus"]-ff["skel_mus"],1))}% since {ff["dt"].strftime("%b")}</div>'
    )
    if lf["bmi"] and ff["bmi"]:
        sub(
            '<div class="trend-val">27.9</div>\n          <div class="trend-change t-down">↓ 1.3 since Dec</div>',
            f'<div class="trend-val">{lf["bmi"]}</div>\n          <div class="trend-change t-down">↓ {abs(round(lf["bmi"]-ff["bmi"],1))} since {ff["dt"].strftime("%b")}</div>'
        )

# Goals section body comp baseline
if latest_full:
    lf = latest_full
    sub(
        'Muscle: 114.4 lb · Body fat: 33.7% · Skeletal muscle: 38.6%',
        f'Muscle: {lf["muscle_mass"]} lb · Body fat: {lf["body_fat"]}% · Skeletal muscle: {lf["skel_mus"]}%'
    )

# Goal cards current values
if latest_full:
    sub(
        '<div class="goal-current">114.4 lb</div>',
        f'<div class="goal-current">{latest_full["muscle_mass"]} lb</div>'
    )
    sub(
        '<div class="goal-current">183.9 lb</div>',
        f'<div class="goal-current">{latest_w["weight"]} lb</div>'
    )

# Footer updated date
sub(
    'Updated May 2026',
    f'Updated {today.strftime("%b %Y")}'
)

# ─── Write output ─────────────────────────────────────────────────────────────

OUTPUT.write_text(html)
print(f"Written → {OUTPUT}")
print(f"Open:     open '{OUTPUT}'")
