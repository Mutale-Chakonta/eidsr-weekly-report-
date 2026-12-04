"""
eIDSR Weekly Surveillance Report Generator
District Health Office

What it does every time it runs:
  1. FETCH     weekly case counts for every priority disease in the CONFIG list,
               per facility, from DHIS2 (eIDSR), plus reporting completeness
               and timeliness for the eIDSR weekly dataset
               (values are read straight from the dataset, so the DHIS2
               analytics tables do not need to be up to date)
  2. FLAG      alerts using the rule set for each disease:
                 "single_case" : any case is an alert (immediately notifiable)
                 "fixed"       : alert when cases reach a fixed number
                 "baseline"    : alert when cases exceed mean + 2 SD of the
                                 same weeks in previous years
  3. CHART     district trend charts for diseases with alerts (and any you
               always want to see), plus facility charts for baseline alerts
  4. REPORT    a Word report: summary, completeness and timeliness, disease
               table, alert list, charts and recommended actions (narrative
               drafted by Claude if an API key is set, otherwise a template)

First run (made-up data, nothing to configure):
    python updated_eidsr_weekly_report.py --demo

Real run after filling in the CONFIG section:
    python updated_eidsr_weekly_report.py               (reports the last completed week)
    python updated_eidsr_weekly_report.py --week 47     (reports a specific week)

Requirements:
    pip install requests pandas matplotlib python-docx anthropic

See SETUP.md (the Set Up Manual) for step by step instructions on installing
the script, scheduling it and entering every value it needs.
"""

import argparse
import datetime as dt
import os
import sys
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import MaxNLocator
import numpy as np
import pandas as pd
import requests
from docx import Document
from docx.shared import Inches, Pt

# =============================================================================
# CONFIG: THE ONLY SECTION YOU NEED TO EDIT
# =============================================================================

# ---- [A] DHIS2 connection -----------------------------------------------------
DHIS2_URL = "https://your-dhis2-server.org"        # [A1] no "/" at the end
DHIS2_USERNAME = os.getenv("DHIS2_USERNAME", "")       # [A2] set as environment variable
DHIS2_PASSWORD = os.getenv("DHIS2_PASSWORD", "")       # [A3] set as environment variable

# ---- [B] Where -----------------------------------------------------------------
DISTRICT_ORG_UNIT_ID = "REPLACE_DISTRICT_ID"    # [B1] your district org unit ID
FACILITY_LEVEL = 6                                     # [B2] org unit level of health facilities
DISTRICT_NAME = "Your District"                        # [B3] name printed on the report

# ---- [C] eIDSR weekly dataset (for completeness and timeliness) ---------------
EIDSR_DATASET_ID = "REPLACE_DATASET_ID"         # [C1] ID of the eIDSR weekly dataset

# ---- [D] Diseases --------------------------------------------------------------
# One line per disease. Replace each "REPLACE_..." with the data element ID
# from your DHIS2. Lines that still say REPLACE are skipped automatically,
# so you can fill them in gradually. Delete diseases you do not report on.
#
#   rule "single_case" : 1 case = alert (immediately notifiable)
#   rule "fixed"       : alert at "limit" cases or more in a facility in one week
#   rule "baseline"    : alert above mean + 2 SD of previous years
DISEASES = [
    # name                                         data element ID   rule           limit
    # Common priority diseases (baseline alerts)
    {"name": "Malaria (confirmed)",                "id": "rOWEFLodMwo", "rule": "baseline"},
    {"name": "Diarrhoea non-bloody",               "id": "eDgoVyohFOK", "rule": "baseline"},
    {"name": "Bilharzia (schistosomiasis)",        "id": "lDtK1hs3tPX", "rule": "baseline"},
    {"name": "Scabies",                            "id": "Yl0rXuEzcne", "rule": "baseline"},
    {"name": "Chicken pox",                        "id": "zUC9wBQIoG6", "rule": "baseline"},
    {"name": "Typhoid fever",                      "id": "IDEVv6Epwi9", "rule": "baseline"},
    {"name": "Dog bite",                           "id": "WM0EuuoH2XB", "rule": "baseline"},
    {"name": "Tuberculosis",                       "id": "ZsxbuGu2lca", "rule": "baseline"},
    {"name": "Pneumonia",                          "id": "zhIFB6815t0", "rule": "baseline"},
    # Common immediately notifiable diseases (any case is an alert)
    {"name": "Anthrax",                            "id": "zBFmdwpO2LZ", "rule": "single_case"},
    {"name": "Diarrhoea with blood (suspected dysentery)", "id": "AW99TH1knkR", "rule": "single_case"},
]

# Diseases that always get a trend chart, even with no alert
ALWAYS_CHART = ["Malaria (confirmed)", "Diarrhoea non-bloody"]

# ---- [E] Report week ----------------------------------------------------------
# None = last completed week (Monday to Sunday). Running on Monday 23 Nov 2026
# gives week 47. Put a number (e.g. 47) to fix it, or use --week when running.
REPORT_WEEK = None                                     # [E1]
REPORT_YEAR = None                                     # [E2] None = current year

# How DHIS2 names weekly periods for the eIDSR dataset. Leave as is for
# standard (Monday start) weeks. Use "{year}SunW{week}" for Sunday start,
# "{year}SatW{week}" for Saturday start, "{year}WedW{week}" for Wednesday start.
WEEK_PERIOD_FORMAT = "{year}W{week}"                   # [E3]

# ---- [F] Alert settings -------------------------------------------------------
BASELINE_YEARS = 5          # [F1] previous years used for the baseline
WEEK_WINDOW = 1             # [F2] also use the week before and after
SD_MULTIPLIER = 2           # [F3] threshold = mean + 2 SD
MIN_CASES_TO_FLAG = 5       # [F4] baseline alerts need at least this many cases

# ---- [G] Report details -------------------------------------------------------
REPORT_AUTHOR = "Your Name, Your Office"                 # [G1]
OUTPUT_DIR = Path("reports")                                          # [G2]
CLAUDE_MODEL = "claude-sonnet-5-5"     # [G3] key read from ANTHROPIC_API_KEY

# =============================================================================
# END OF CONFIG. Nothing below needs to change.
# =============================================================================


def active_diseases():
    return [d for d in DISEASES if not d["id"].startswith("REPLACE")]


def iso_weeks_for_year(year, max_week=None):
    """Weekly period IDs for a year. max_week stops the list at the report week,
    so DHIS2 is never asked for weeks that have not happened yet (this also
    avoids requesting week 53 before it is needed)."""
    last_week = dt.date(year, 12, 28).isocalendar()[1]
    if max_week:
        last_week = min(last_week, max_week)
    return [WEEK_PERIOD_FORMAT.format(year=year, week=w) for w in range(1, last_week + 1)]


# =============================================================================
# 1. FETCH
# =============================================================================

def _api(path, params, what, allow_fail=False):
    """GET from DHIS2. Stops with a clear message on a problem, unless
    allow_fail is True, in which case it returns None."""
    if not DHIS2_USERNAME or not DHIS2_PASSWORD:
        sys.exit("Set the DHIS2_USERNAME and DHIS2_PASSWORD environment variables first.")
    try:
        r = requests.get(f"{DHIS2_URL}/api/{path}", params=params,
                         auth=(DHIS2_USERNAME, DHIS2_PASSWORD),
                         headers={"Accept": "application/json"}, timeout=300)
    except requests.RequestException as e:
        sys.exit(f"Could not reach DHIS2 while fetching {what}: {e}")
    if r.status_code == 401:
        sys.exit("DHIS2 rejected the username or password (401).")
    if r.status_code != 200:
        if allow_fail:
            return None
        print(f"DHIS2 returned HTTP {r.status_code} while fetching {what}.")
        print("Server message: " + r.text[:1500])
        if params and params.get("period"):
            per = params["period"]
            per = ";".join(per) if isinstance(per, list) else str(per)
            print("Request periods: " + per[:200])
        sys.exit("Stopped. Fix the problem named in the server message above.")
    return r.json()


def week_end(year, week):
    """Last day (Sunday for standard weeks) of the reporting week."""
    start_dow = 0                                   # Monday
    for key, dow in (("SunW", 6), ("SatW", 5), ("WedW", 2), ("ThuW", 3)):
        if key in WEEK_PERIOD_FORMAT:
            start_dow = dow
    jan4 = dt.date(year, 1, 4)
    week1_start = jan4 - dt.timedelta(days=(jan4.weekday() - start_dow) % 7)
    return week1_start + dt.timedelta(weeks=week - 1, days=6)


def fetch_facilities():
    """{org unit ID: name} of the reporting facilities under the district."""
    base = {"fields": "id,name", "paging": "false",
            "filter": [f"path:like:{DISTRICT_ORG_UNIT_ID}", f"level:eq:{FACILITY_LEVEL}"]}
    assigned = dict(base)
    assigned["filter"] = base["filter"] + [f"dataSets.id:eq:{EIDSR_DATASET_ID}"]
    data = _api("organisationUnits.json", assigned, "the facility list", allow_fail=True)
    units = (data or {}).get("organisationUnits", [])
    if not units:
        data = _api("organisationUnits.json", base, "the facility list")
        units = data.get("organisationUnits", [])
    if not units:
        sys.exit("No facilities found. Check DISTRICT_ORG_UNIT_ID [B1] and FACILITY_LEVEL [B2].")
    return {u["id"]: u["name"] for u in units}


def _data_values(periods, element_ids=None):
    """Raw values from the eIDSR dataset for the district and its facilities.
    Reads the data directly, not the analytics tables."""
    base = {"dataSet": EIDSR_DATASET_ID, "orgUnit": DISTRICT_ORG_UNIT_ID,
            "children": "true", "period": periods}
    data = None
    if element_ids:
        narrowed = dict(base)
        narrowed["dataElement"] = element_ids       # keeps the download small
        data = _api("dataValueSets.json", narrowed, "weekly values", allow_fail=True)
    if data is None:                                # older servers: no dataElement filter
        data = _api("dataValueSets.json", base, "weekly values")
    return pd.DataFrame(data.get("dataValues", []))


def fetch_cases(years, diseases, report_year, report_week):
    id_to_name = {d["id"]: d["name"] for d in diseases}
    fac = fetch_facilities()
    frames = []
    for year in years:
        print(f"  reading {year} ...")
        cap = report_week if year == report_year else None
        vals = _data_values(iso_weeks_for_year(year, cap), list(id_to_name))
        if vals.empty:
            continue
        vals = vals[vals["dataElement"].isin(id_to_name) & vals["orgUnit"].isin(fac)].copy()
        if vals.empty:
            continue
        vals["disease"] = vals["dataElement"].map(id_to_name)
        vals["facility"] = vals["orgUnit"].map(fac)
        parts = vals["period"].str.extract(r"^(\d{4})\D*W(\d+)$")
        vals["year"] = parts[0].astype(int)
        vals["week"] = parts[1].astype(int)
        vals["cases"] = pd.to_numeric(vals["value"], errors="coerce")
        frames.append(vals[["disease", "facility", "year", "week", "cases"]])
    if not frames:
        sys.exit("DHIS2 returned no case data. Check the IDs in sections B, C and D.")
    return pd.concat(frames, ignore_index=True), set(fac.values())


def fetch_reporting(year, week):
    """Per facility reporting and on time reporting for one week.
    Reported  = the facility has values in the dataset for that week.
    On time   = submitted within the dataset's timely days after the week ends
                (completion date if the form was completed, otherwise the date
                the values were first entered)."""
    fac = fetch_facilities()
    period = WEEK_PERIOD_FORMAT.format(year=year, week=week)
    ds = _api(f"dataSets/{EIDSR_DATASET_ID}.json", {"fields": "timelyDays"},
              "dataset settings", allow_fail=True) or {}
    timely_days = int(ds.get("timelyDays", 15))
    deadline = week_end(year, week) + dt.timedelta(days=timely_days)

    vals = _data_values([period])
    first_entry = {}
    has_values = set()
    if not vals.empty:
        vals = vals[vals["orgUnit"].isin(fac)].copy()
        vals = vals[vals["value"].astype(str).str.strip() != ""]
        has_values = set(vals["orgUnit"])
        if "created" in vals.columns:
            vals["created_dt"] = pd.to_datetime(vals["created"], errors="coerce", utc=True)
            first_entry = vals.groupby("orgUnit")["created_dt"].min().dropna().to_dict()

    completed = {}
    reg = _api("completeDataSetRegistrations.json",
               {"dataSet": EIDSR_DATASET_ID, "period": period,
                "orgUnit": DISTRICT_ORG_UNIT_ID, "children": "true"},
               "completion records", allow_fail=True) or {}
    for c in reg.get("completeDataSetRegistrations", []):
        ou = c.get("organisationUnit")
        ou = ou.get("id") if isinstance(ou, dict) else ou
        when = pd.to_datetime(c.get("date") or c.get("lastUpdated"), errors="coerce", utc=True)
        if ou in fac and pd.notna(when):
            completed[ou] = when

    rows = []
    for ou, name in fac.items():
        reported = ou in has_values or ou in completed
        sent = completed.get(ou, first_entry.get(ou))
        on_time = bool(reported and sent is not None and sent.date() <= deadline)
        rows.append({"facility": name, "reported": reported, "on_time": on_time})
    return pd.DataFrame(rows, columns=["facility", "reported", "on_time"])


# ---- demo data ---------------------------------------------------------------

DEMO_FACILITIES = ["Facility A", "Facility B", "Facility C", "Facility D", "Facility E",
                   "Facility F", "Facility G", "Facility H", "Facility I", "Facility J"]
DEMO_RATES = {"Malaria (confirmed)": 25, "Diarrhoea non-bloody": 9,
              "Bilharzia (schistosomiasis)": 0.8, "Scabies": 1.5, "Chicken pox": 0.3,
              "Typhoid fever": 0.3, "Dog bite": 0.8,
              "Tuberculosis": 0.5, "Pneumonia": 2.0}


def make_demo(years, year, week):
    rng = np.random.default_rng(7)
    rows = []
    for d in DISEASES:
        rate = DEMO_RATES.get(d["name"], 0.002)
        for fi, fac in enumerate(DEMO_FACILITIES):
            base = rate * rng.uniform(0.5, 1.6)
            for y in years:
                last = week if y == year else len(iso_weeks_for_year(y))
                for w in range(1, last + 1):
                    season = 1 + 0.8 * np.cos((w - 8) / 52 * 2 * np.pi)
                    if "Diarrhoea" in d["name"]:
                        season = 1 + 0.5 * np.cos((w - 2) / 52 * 2 * np.pi)
                    c = rng.poisson(base * season)
                    if y == year and w > week - 3:
                        if d["name"].startswith("Malaria") and fi in (1, 4):
                            c = int(c * 2.6) + 10
                        if d["name"] == "Diarrhoea non-bloody" and fi == 0:
                            c = int(c * 2.5) + 8
                    if y == year and w == week and d["name"] == "Anthrax" and fi == 2:
                        c = 2
                    if y == year and w == week and d["name"].startswith("Diarrhoea with blood") and fi == 6:
                        c = 1
                    rows.append((d["name"], fac, y, w, c))
    df = pd.DataFrame(rows, columns=["disease", "facility", "year", "week", "cases"])
    rep = pd.DataFrame({"facility": DEMO_FACILITIES})
    rep["reported"] = ~rep["facility"].isin(["Facility J"])
    rep["on_time"] = rep["reported"] & ~rep["facility"].isin(["Facility I", "Facility H"])
    df = df[~((df["year"] == year) & (df["week"] == week) & (df["facility"] == "Facility J"))]
    return df, rep, DEMO_FACILITIES


# =============================================================================
# 2. FLAG
# =============================================================================

def complete_grid(df, facilities, years, year, week):
    """DHIS2 often leaves zeros out. Fill them back in as 0."""
    diseases = [d["name"] for d in active_or_demo()]
    idx = []
    for y in years:
        last = week if y == year else len(iso_weeks_for_year(y))
        idx.append(pd.MultiIndex.from_product(
            [diseases, facilities, [y], range(1, last + 1)],
            names=["disease", "facility", "year", "week"]))
    full = pd.DataFrame(index=idx[0].append(idx[1:])).reset_index()
    df = df.groupby(["disease", "facility", "year", "week"], as_index=False)["cases"].sum()
    out = full.merge(df, how="left", on=["disease", "facility", "year", "week"])
    out["cases"] = out["cases"].fillna(0)
    return out


def baseline_table(df, year):
    hist = df[df["year"] < year]
    cur = df[df["year"] == year]
    h = hist.groupby(["disease", "facility", "week"])["cases"].apply(list).to_dict()
    means, thrs = [], []
    for _, r in cur.iterrows():
        vals = []
        for w in range(r["week"] - WEEK_WINDOW, r["week"] + WEEK_WINDOW + 1):
            vals += h.get((r["disease"], r["facility"], w), [])
        if len(vals) > 1:
            m, s = float(np.mean(vals)), float(np.std(vals, ddof=1))
            means.append(round(m, 1)); thrs.append(round(m + SD_MULTIPLIER * s, 1))
        else:
            means.append(np.nan); thrs.append(np.nan)
    cur = cur.copy()
    cur["baseline_mean"], cur["threshold"] = means, thrs
    return cur


def is_alert(rule, cases, threshold, limit):
    if rule == "single_case":
        return cases >= 1
    if rule == "fixed":
        return cases >= limit
    return pd.notna(threshold) and cases > threshold and cases >= MIN_CASES_TO_FLAG


def find_alerts(cur, week, reporting):
    rules = {d["name"]: d for d in active_or_demo()}
    not_reporting = set(reporting.loc[~reporting["reported"], "facility"])
    wk = cur[(cur["week"] == week) & (~cur["facility"].isin(not_reporting))]
    alerts = []
    for _, r in wk.iterrows():
        d = rules[r["disease"]]
        if is_alert(d["rule"], r["cases"], r["threshold"], d.get("limit")):
            # consecutive weeks in alert for baseline diseases
            streak = 0
            g = cur[(cur["disease"] == r["disease"]) & (cur["facility"] == r["facility"])
                    & (cur["week"] <= week)].sort_values("week", ascending=False)
            for _, x in g.iterrows():
                if is_alert(d["rule"], x["cases"], x["threshold"], d.get("limit")):
                    streak += 1
                else:
                    break
            if d["rule"] == "single_case":
                basis = "Immediately notifiable: any case"
            elif d["rule"] == "fixed":
                basis = f"Fixed limit: {d['limit']} cases"
            else:
                basis = f"Threshold {r['threshold']} (baseline mean {r['baseline_mean']})"
            alerts.append({"disease": r["disease"], "facility": r["facility"],
                           "cases": int(r["cases"]), "rule": d["rule"], "basis": basis,
                           "weeks_in_alert": streak})
    order = {"single_case": 0, "fixed": 1, "baseline": 2}
    return sorted(alerts, key=lambda a: (order[a["rule"]], -a["cases"]))


def disease_summary(cur, week, alerts):
    rows = []
    alert_count = pd.Series([a["disease"] for a in alerts]).value_counts().to_dict()
    for d in active_or_demo():
        g = cur[cur["disease"] == d["name"]]
        rows.append({
            "disease": d["name"],
            "this_week": int(g[g["week"] == week]["cases"].sum()),
            "last_week": int(g[g["week"] == week - 1]["cases"].sum()),
            "cumulative": int(g[g["week"] <= week]["cases"].sum()),
            "alerts": alert_count.get(d["name"], 0),
        })
    return pd.DataFrame(rows)


# =============================================================================
# 3. CHART
# =============================================================================

def chart_district(cur, disease, week, year, out_dir):
    g = cur[(cur["disease"] == disease) & (cur["week"] <= week)]
    d = g.groupby("week")[["cases", "baseline_mean"]].sum(min_count=1)
    fig, ax = plt.subplots(figsize=(9, 3.6))
    ax.plot(d.index, d["cases"], marker="o", ms=3, lw=2, color="#1f5f8b", label=f"Cases {year}")
    if d["baseline_mean"].notna().any():
        ax.plot(d.index, d["baseline_mean"], ls="--", color="#e08a2e", label="Baseline mean")
    ax.axvline(week, color="grey", lw=0.8, ls=":")
    ax.set_title(f"{disease}: weekly cases, {DISTRICT_NAME}, {year}", fontsize=11)
    ax.set_xlabel("Epidemiological week"); ax.set_ylabel("Cases")
    ax.yaxis.set_major_locator(MaxNLocator(integer=True))
    ax.legend(frameon=False, fontsize=8); ax.grid(alpha=0.3)
    fig.tight_layout()
    path = out_dir / f"trend_{_safe(disease)}.png"
    fig.savefig(path, dpi=150); plt.close(fig)
    return path


def chart_facility(cur, disease, facility, week, out_dir):
    g = cur[(cur["disease"] == disease) & (cur["facility"] == facility)
            & (cur["week"] <= week)].sort_values("week")
    fig, ax = plt.subplots(figsize=(7, 2.8))
    ax.bar(g["week"], g["cases"], color="#4a7fb5", label="Cases")
    ax.plot(g["week"], g["threshold"], color="red", ls=":", lw=2, label="Alert threshold")
    ax.set_title(f"{disease}: {facility}", fontsize=10)
    ax.set_xlabel("Epidemiological week"); ax.set_ylabel("Cases")
    ax.yaxis.set_major_locator(MaxNLocator(integer=True))
    ax.legend(frameon=False, fontsize=8); ax.grid(axis="y", alpha=0.3)
    fig.tight_layout()
    path = out_dir / f"facility_{_safe(disease)}_{_safe(facility)}.png"
    fig.savefig(path, dpi=150); plt.close(fig)
    return path


def _safe(s):
    return "".join(c if c.isalnum() else "_" for c in s)[:40]


# =============================================================================
# 4. REPORT
# =============================================================================

def summary_for_ai(week, year, reporting, summary, alerts):
    n = len(reporting)
    rep = int(reporting["reported"].sum())
    ont = int(reporting["on_time"].sum())
    lines = [f"District: {DISTRICT_NAME}", f"Epidemiological week {week}, {year}",
             f"Completeness: {rep}/{n} facilities ({rep / n * 100:.0f}%)",
             f"Timeliness: {ont}/{n} facilities ({ont / n * 100:.0f}%)",
             "Not reporting: " + (", ".join(reporting.loc[~reporting['reported'], 'facility']) or "none"),
             "Late reporting: " + (", ".join(reporting.loc[reporting['reported'] & ~reporting['on_time'], 'facility']) or "none"),
             "", "Disease totals (this week / last week / cumulative):"]
    for _, r in summary.iterrows():
        lines.append(f"  {r['disease']}: {r['this_week']} / {r['last_week']} / {r['cumulative']}")
    lines += ["", "Alerts:"]
    lines += [f"  {a['disease']} at {a['facility']}: {a['cases']} case(s). {a['basis']}. "
              f"{a['weeks_in_alert']} consecutive week(s) in alert." for a in alerts] or ["  none"]
    return "\n".join(lines)


SECTIONS = ["Situation Summary", "Alerts and Response", "Recommended Actions"]


def ai_narrative(text):
    if not os.getenv("ANTHROPIC_API_KEY"):
        return None
    try:
        import anthropic
        prompt = (
            "You are helping a District Health Office in Zambia write its weekly eIDSR "
            "surveillance report. Using ONLY the figures below, write three short sections "
            f"with these exact headings on their own lines: {', '.join(SECTIONS)}. "
            "Plain professional English. Do not use dashes as punctuation. Do not invent "
            "numbers. For immediately notifiable diseases, state that case investigation, "
            "and notification to the province is required. For "
            "threshold alerts, recommend data verification first, then investigation and "
            "response. Address non-reporting and late reporting facilities. Use short bullet "
            "points starting with '- ' for actions.\n\n" + text)
        msg = anthropic.Anthropic().messages.create(
            model=CLAUDE_MODEL, max_tokens=1500,
            messages=[{"role": "user", "content": prompt}])
        return msg.content[0].text
    except Exception as e:
        print(f"Claude step skipped ({e}). Using the standard template.")
        return None


def template_narrative(week, reporting, summary, alerts):
    n = len(reporting); rep = int(reporting["reported"].sum()); ont = int(reporting["on_time"].sum())
    missing = list(reporting.loc[~reporting["reported"], "facility"])
    late = list(reporting.loc[reporting["reported"] & ~reporting["on_time"], "facility"])
    notif = [a for a in alerts if a["rule"] == "single_case"]
    other = [a for a in alerts if a["rule"] != "single_case"]
    t = ["Situation Summary",
         f"In epidemiological week {week}, {rep} of {n} facilities submitted eIDSR weekly "
         f"reports ({rep / n * 100:.0f}% completeness) and {ont} reported on time "
         f"({ont / n * 100:.0f}% timeliness). {len(alerts)} alert(s) were generated: "
         f"{len(notif)} for immediately notifiable diseases and {len(other)} for diseases "
         f"above their alert threshold.", "", "Alerts and Response"]
    if not alerts:
        t.append("No alerts were generated this week.")
    for a in alerts:
        t.append(f"- {a['disease']} at {a['facility']}: {a['cases']} case(s). {a['basis']}.")
    t += ["", "Recommended Actions"]
    if notif:
        t.append("- Immediately notifiable diseases: conduct case investigation"
                 ", and notify the Provincial Health Office within 24 hours.")
    if other:
        t.append("- Threshold alerts: verify the data with facility Disease Surveillance Focal Point Staff, then investigate "
                 "and respond where the increase is confirmed.")
    if missing:
        t.append(f"- Follow up on non-reporting facilities: {', '.join(missing)}.")
    if late:
        t.append(f"- Remind late reporting facilities of the submission deadline: {', '.join(late)}.")
    return "\n".join(t)


def _table(doc, headers, rows, widths=None):
    tb = doc.add_table(rows=1, cols=len(headers))
    tb.style = "Light Grid Accent 1"
    for c, h in zip(tb.rows[0].cells, headers):
        c.text = h
    for r in rows:
        for c, v in zip(tb.add_row().cells, r):
            c.text = str(v)
    if widths:
        tb.autofit = False
        for col, w in zip(tb.columns, widths):
            col.width = Inches(w)
        for row in tb.rows:
            for c, w in zip(row.cells, widths):
                c.width = Inches(w)
    return tb


def write_report(path, week, year, narrative, used_ai, reporting, summary, alerts, charts):
    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)

    doc.add_heading(f"{DISTRICT_NAME} Weekly eIDSR Surveillance Report", level=1)
    doc.add_paragraph(f"Epidemiological week {week}, {year}")
    doc.add_paragraph(f"Prepared by: {REPORT_AUTHOR}")
    doc.add_paragraph(f"Date generated: {dt.date.today():%d %B %Y}")

    for line in narrative.splitlines():
        s = line.strip().strip("#").strip().strip("*").strip()
        if not s:
            continue
        if s.rstrip(":") in SECTIONS:
            doc.add_heading(s.rstrip(":"), level=2)
        elif line.strip().startswith(("- ", "* ")):
            doc.add_paragraph(s.lstrip("-* ").strip(), style="List Bullet")
        else:
            doc.add_paragraph(s)

    doc.add_heading("Reporting Completeness and Timeliness", level=2)
    rows = [(r["facility"], "Yes" if r["reported"] else "No",
             "Yes" if r["on_time"] else ("No" if r["reported"] else ""))
            for _, r in reporting.sort_values("facility").iterrows()]
    _table(doc, ["Facility", "Reported", "On time"], rows, [3.2, 1.4, 1.4])

    doc.add_heading("Disease Summary", level=2)
    rows = [(r["disease"], r["this_week"], r["last_week"], r["cumulative"],
             r["alerts"] if r["alerts"] else "") for _, r in summary.iterrows()]
    _table(doc, ["Disease", f"Week {week}", f"Week {week - 1}", "Cumulative", "Alerts"],
           rows, [2.6, 0.9, 0.9, 1.1, 0.7])

    if alerts:
        doc.add_heading("Alert Line List", level=2)
        rows = [(a["disease"], a["facility"], a["cases"], a["basis"], a["weeks_in_alert"])
                for a in alerts]
        _table(doc, ["Disease", "Facility", "Cases", "Alert basis", "Weeks"],
               rows, [1.6, 1.5, 0.6, 2.2, 0.6])

    if charts["district"]:
        doc.add_heading("District Trends", level=2)
        for p in charts["district"]:
            doc.add_picture(str(p), width=Inches(6.3))
    if charts["facility"]:
        doc.add_heading("Facilities Above Threshold", level=2)
        for p in charts["facility"]:
            doc.add_picture(str(p), width=Inches(5.5))

    note = ("Narrative drafted with AI assistance; reviewed by the officer before release."
            if used_ai else "Narrative generated from a standard template.")
    p = doc.add_paragraph(
        f"Method: baseline alert threshold = mean + {SD_MULTIPLIER} SD of the same weeks "
        f"(plus or minus {WEEK_WINDOW}) over the previous {BASELINE_YEARS} years, with at "
        f"least {MIN_CASES_TO_FLAG} cases. Immediately notifiable diseases alert on any case. "
        f"Missing values in DHIS2 are treated as zero for facilities that reported. {note}")
    for run in p.runs:
        run.font.size = Pt(9)
    doc.save(path)


# =============================================================================
# MAIN
# =============================================================================

_DEMO = False


def active_or_demo():
    return DISEASES if _DEMO else active_diseases()


def main():
    global _DEMO
    ap = argparse.ArgumentParser(description="Weekly eIDSR surveillance report")
    ap.add_argument("--demo", action="store_true", help="use made-up data")
    ap.add_argument("--week", type=int, help="epidemiological week to report")
    ap.add_argument("--year", type=int, help="year to report")
    args = ap.parse_args()
    _DEMO = args.demo

    last = (dt.date.today() - dt.timedelta(days=7)).isocalendar()
    year = args.year or REPORT_YEAR or last[0]
    week = args.week or REPORT_WEEK or last[1]
    years = list(range(year - BASELINE_YEARS, year + 1))

    if not _DEMO and not active_diseases():
        sys.exit("No disease IDs entered yet. Fill in section D of the CONFIG.")
    if not _DEMO:
        skipped = [d["name"] for d in DISEASES if d["id"].startswith("REPLACE")]
        if skipped:
            print("Skipping (no ID entered): " + ", ".join(skipped))

    print(f"eIDSR report: week {week}, {year} ({'DEMO data' if _DEMO else 'DHIS2'})")

    # 1. FETCH
    if _DEMO:
        raw, reporting, facilities = make_demo(years, year, week)
    else:
        raw, facilities = fetch_cases(years, active_diseases(), year, week)
        reporting = fetch_reporting(year, week)
        facilities = sorted(set(facilities) | set(reporting["facility"]))
        reporting = (pd.DataFrame({"facility": facilities})
                     .merge(reporting, how="left", on="facility"))
        for col in ("reported", "on_time"):
            reporting[col] = reporting[col].astype("boolean").fillna(False).astype(bool)

    # 2. FLAG
    df = complete_grid(raw, facilities, years, year, week)
    cur = baseline_table(df, year)
    alerts = find_alerts(cur, week, reporting)
    summary = disease_summary(cur, week, alerts)

    # 3. CHART
    out_dir = OUTPUT_DIR / f"{year}_W{week:02d}"
    out_dir.mkdir(parents=True, exist_ok=True)
    chart_names = [d for d in ALWAYS_CHART if d in set(summary["disease"])]
    chart_names += [a["disease"] for a in alerts if a["disease"] not in chart_names]
    chart_names = list(dict.fromkeys(chart_names))
    charts = {
        "district": [chart_district(cur, d, week, year, out_dir) for d in chart_names],
        "facility": [chart_facility(cur, a["disease"], a["facility"], week, out_dir)
                     for a in alerts if a["rule"] == "baseline"],
    }

    # 4. REPORT
    facts = summary_for_ai(week, year, reporting, summary, alerts)
    print("\n" + facts + "\n")
    narrative = ai_narrative(facts)
    used_ai = narrative is not None
    if not used_ai:
        narrative = template_narrative(week, reporting, summary, alerts)

    path = out_dir / f"eIDSR_Weekly_Report_{year}_W{week:02d}.docx"
    write_report(path, week, year, narrative, used_ai, reporting, summary, alerts, charts)
    summary.to_csv(out_dir / "disease_summary.csv", index=False)
    pd.DataFrame(alerts).to_csv(out_dir / "alerts.csv", index=False)
    print(f"Report saved: {path}")
    print("REVIEW the report and verify every alert before sending it out.")


if __name__ == "__main__":
    main()
