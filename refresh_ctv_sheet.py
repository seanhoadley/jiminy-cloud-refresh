#!/usr/bin/env python3
"""
refresh_ctv_sheet.py - recurring refresh for Jiminy's CTV data from the
"CTV Jiminy.csv" Google Sheet (daily-refreshing, rolling window, single tab).

WHAT IT DOES
    Takes an .xlsx export of that Sheet and replaces Jiminy's "CTV" platform rows
    with it, using the exact same per-week truncation guard that
    refresh_from_smartly_sheet.py already uses for Social/YouTube/PMax. Every
    other platform (Display, Meta, Native, PMax, Snapchat, TikTok, YouTube) is
    left completely untouched.

    "CTV" ALSO GETS A SECOND VENDOR FROM A DIFFERENT SCRIPT (2026-12-04): since
    refresh_looker_topline.py started adding amazon_dsp/ProgCTV rows (vendor
    "Amazon DSP") to this same platform, this script's own merge/untouched split
    is scoped by (platform AND vendor), not platform alone - rows with vendor ==
    "Amazon DSP" are left strictly to that other script, even for weeks this
    Sheet also covers, so a platform-only merge here can never silently delete
    them. This script's own vendors (LG / Samsung / Roku / Amazon Fire TV) are
    unaffected either way.

WHY THIS ISN'T A BLIND "WIPE AND RELOAD"
    Same reasoning as the other two recurring scripts: the Sheet is a rolling
    window (observed: ~12-13 weeks back from today), not full history, so a
    blind reload would silently delete older CTV weeks once the dashboard has
    accumulated more than the Sheet's own window. Merged per the standard rule:
      - a week the dashboard already has, that the Sheet doesn't cover -> kept.
      - a week both cover -> replaced with the Sheet's version...
      - ...UNLESS it's the Sheet's own OLDEST week and the dashboard already has
        it, in which case the existing figure is kept (the Sheet's edge week has
        been observed elsewhere in this project to arrive under-reported).
      - the newest week is always taken even though it's partial.

DAILY -> WEEKLY AGGREGATION (the one thing unique to this source)
    Every other Jiminy source already arrives pre-aggregated into Jiminy's own
    Sunday-start weekly buckets. This Sheet's own "Day" column is a single
    calendar day, so each row is first bucketed into the Sunday-start week it
    falls in (the dashboard's own week-label format), then every row sharing
    the same (week, market, vendor, title) is summed before merging - RAW_C
    stores one row per week per combo, never per day.

VENDOR
    The Sheet's "Vendor Name" column (LG / Samsung / Roku / Amazon Fire TV) is
    CTV's own distribution-vendor dimension, carried the same way Display
    already carries Amazon DSP / Yahoo Display - stored in VENDORS, not folded
    into the title or market.

EXECUTION TYPE
    The Sheet carries no creative-format column. Every CTV row is tagged
    "Video" (CTV inventory is inherently video) - the same EXEC_TYPES value
    already used elsewhere in the dashboard, not a new one.

TITLE ALIASES
    Confirmed directly against the Sheet's 84 distinct raw titles and the
    dashboard's existing TITLES list (see CTV_ALIASES below for the exact
    raw->canonical map, confirmed with Sean 2026-12-02). Everything else -
    including "HoPo" (kept deliberately separate from "HighPotential") and the
    "ActiveControlFY26Q4" / "InactiveControlFY26Q4" measurement-control rows
    (kept deliberately separate from each other and from every real creative)
    - passes through as its own title, new or already-exact-matching.

MARKETS
    All 21 of the Sheet's market codes were confirmed already clean against
    the dashboard's existing MARKETS list (no rollup needed) - any code outside
    that list is refused rather than guessed.

NON-DATA ROWS
    The Sheet carries fully-blank padding rows past the real data (same
    pattern as every other live Sheet in this project) - detected by every
    column being None, and silently skipped.

USAGE
    python3 refresh_ctv_sheet.py "CTV Jiminy.csv.xlsx"

    Optional:
        --dashboard PATH   dashboard HTML (default: the dev build - see
                            DEFAULT_DASHBOARD below)
        --dry-run          report what would change, write nothing
        --no-backup        skip creating a .bak file
"""

import argparse
import json
import os
import re
import shutil
import sys
from collections import defaultdict
from datetime import datetime, date, timedelta

try:
    import openpyxl
except ImportError:
    print("ERROR: openpyxl is required (pip install openpyxl)", file=sys.stderr)
    sys.exit(1)

DEFAULT_DASHBOARD = "/Users/HOADS002/Claude/Artifacts/jiminy-emea-social-performance-dev/index.html"

OUT_SEP = " - "
PLATFORM = "CTV"
EXECTYPE = "Video"

# ---------------------------------------------------------------- title aliasing
# Confirmed with Sean 2026-12-02, derived directly from the Sheet's 84 distinct
# raw titles cross-checked against the dashboard's existing TITLES list. Only
# raw spellings that do NOT already exactly match an existing dashboard title
# are listed here - everything else (including cases where the Sheet itself
# contains two different raw spellings of the same thing, e.g. "ToyStory5" AND
# "Toy Story 5") passes straight through unless listed below.
CTV_ALIASES = {
    "Toy Story 5": "ToyStory5",
    "HomeAlone": "Home Alone",
    "Remarried Empress": "The Remarried Empress",
    "TheRemarriedEmpress": "The Remarried Empress",
    "Vienna Game": "ViennaGame",
    "The Mandalorian and Grogu": "MandalorianGrogu",
    "American Horror Story": "AmericanHorrorStory",
    "Modern Family": "ModernFamily",
    "Shards": "TheShards",
    "The Shards": "TheShards",
    "Secret Lives of Mormon Wives": "TheSecretLivesofMormonWives",
    "Percy Jackson and the Olympians": "PercyJacksonOlympians",
    "CaptainAmerica": "CapAmericaBNW",
    "CapAmBNW": "CapAmericaBNW",
    "Countdown to Doomsday": "Avengers Countdown to Doomsday",
    "CountdowntoDoomsday": "Avengers Countdown to Doomsday",
    "Moana": "Moana2026",
    "Moana 2026": "Moana2026",
    "MalcolmInTheMiddle": "MalcMiddleUnfair",
}


# ------------------------------------------------------------------------- utils

def die(msg):
    print("\nERROR: " + msg, file=sys.stderr)
    sys.exit(1)


def money(n):
    return "{:,.0f}".format(n)


def week_start(label, sep=OUT_SEP):
    try:
        return datetime.strptime(label.split(sep)[0].strip(), "%Y-%m-%d")
    except (ValueError, IndexError, AttributeError):
        return None


def cell_str(v):
    """Google Sheets auto-numbers a purely-numeric-looking title - render it back
    as plain digits rather than losing it or appending '.0' (same helper as
    refresh_from_smartly_sheet.py)."""
    if v is None:
        return ""
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else repr(v)
    return str(v).strip()


def week_label_for(d):
    """Bucket a calendar date/datetime into the dashboard's Sunday-start week
    label, e.g. 2026-09-04 (a Friday) -> '2026-08-30 - 2026-09-05'."""
    if isinstance(d, datetime):
        d = d.date()
    elif not isinstance(d, date):
        return None
    offset = (d.weekday() + 1) % 7  # Monday=0..Sunday=6 -> days back to the prior Sunday
    start = d - timedelta(days=offset)
    end = start + timedelta(days=6)
    return "%s%s%s" % (start.isoformat(), OUT_SEP, end.isoformat())


def canonicalize(raw_title):
    return CTV_ALIASES.get(raw_title, raw_title)


def extract_array(html, name, required=True):
    m = re.search(r"const %s = (\[.*?\]);\n" % name, html, re.S)
    if not m:
        if required:
            die("could not find '%s' in the dashboard. Has the file structure changed?" % name)
        return []
    try:
        return json.loads(m.group(1))
    except json.JSONDecodeError as e:
        die("'%s' in the dashboard is not valid JSON: %s" % (name, e))


def extract_object(html, name):
    m = re.search(r"const %s = (\{.*?\});\n" % name, html, re.S)
    if not m:
        return {}
    try:
        return json.loads(m.group(1))
    except json.JSONDecodeError as e:
        die("'%s' in the dashboard is not valid JSON: %s" % (name, e))


def js_str_array(arr):
    return "[" + ", ".join(json.dumps(x, ensure_ascii=False) for x in arr) + "]"


def js_num(n):
    return str(int(n)) if float(n).is_integer() else repr(n)


def js_raw_c(rows):
    # 9th element (content-type index) is sparse-optional: only rows that carry one (Social) emit it.
    body = ",".join(
        "[%d,%d,%d,%d,%s,%s,%d,%d%s]" % (r[0], r[1], r[2], r[3], js_num(r[4]), js_num(r[5]), r[6], r[7],
                                         ((",%d" % r[8]) if len(r) > 8 else "") + ((",%d" % r[9]) if len(r) > 9 else ""))
        for r in rows
    )
    return "[" + body + "\n]"


# ------------------------------------------------------------------------- load dashboard

def load_dashboard(path):
    if not os.path.isfile(path):
        die("dashboard not found: %s" % path)
    with open(path, encoding="utf-8") as f:
        html = f.read()
    weeks = extract_array(html, "ALL_WEEKS")
    platforms = extract_array(html, "PLATFORMS")
    markets = extract_array(html, "MARKETS")
    titles = extract_array(html, "TITLES")
    exec_types = extract_array(html, "EXEC_TYPES", required=False)
    vendors = extract_array(html, "VENDORS", required=False)
    content_types = extract_array(html, "CONTENT_TYPES", required=False)
    details = extract_array(html, "DETAILS", required=False)
    raw_c = extract_array(html, "RAW_C")
    raw_variants = extract_object(html, "TITLE_RAW_VARIANTS")

    rows = []
    for r in raw_c:
        try:
            exectype = exec_types[r[6]] if len(r) > 6 else "Unknown"
            vendor = vendors[r[7]] if len(r) > 7 else "N/A"
            row = [weeks[r[0]], platforms[r[1]], titles[r[2]], markets[r[3]], r[4], r[5], exectype, vendor]
            if len(r) > 8:
                row.append(content_types[r[8]])
            if len(r) > 9:
                row.append(details[r[9]])
            rows.append(row)
        except IndexError:
            die("RAW_C contains an out-of-range index (%s)." % r)
    return html, set(weeks), set(markets), rows, raw_variants


# ------------------------------------------------------------------------- load the xlsx

def load_ctv(wb, known_weeks, known_markets, raw_variants):
    ws = wb[wb.sheetnames[0]]
    daily = defaultdict(lambda: [0.0, 0.0])  # (week, market, vendor, canonical_title) -> [spend, conv]
    blank_rows = 0
    unknown_markets = set()
    unknown_weeks = set()
    alias_hits = defaultdict(set)

    for r in ws.iter_rows(min_row=2, values_only=True):
        if r is None or all(v is None for v in r):
            blank_rows += 1
            continue
        if len(r) < 8:
            blank_rows += 1
            continue
        _, vendor_raw, market_raw, day, spend, _clicks, conv, title_raw = r[:8]

        label = week_label_for(day)
        if label is None or label not in known_weeks:
            unknown_weeks.add(str(day))
            continue

        market = cell_str(market_raw)
        if market not in known_markets:
            unknown_markets.add(market)
            continue

        vendor = cell_str(vendor_raw) or "N/A"
        raw_title = cell_str(title_raw)
        canonical = canonicalize(raw_title)
        if canonical != raw_title:
            alias_hits[canonical].add(raw_title)

        key = (label, market, vendor, canonical)
        daily[key][0] += float(spend or 0)
        daily[key][1] += float(conv or 0)

    if unknown_weeks:
        die("CTV: %d row(s) fell outside the dashboard's known week range (sample: %s) - "
            "extend ALL_WEEKS before ingesting rather than silently dropping them"
            % (len(unknown_weeks), ", ".join(sorted(unknown_weeks)[:5])))
    if unknown_markets:
        die("CTV: unrecognised market(s) %s - add to the dashboard's MARKETS before ingesting"
            % ", ".join(sorted(unknown_markets)))
    if blank_rows:
        print("  CTV       : skipped %d non-data row(s) (blank padding)" % blank_rows)

    for canonical, raws in alias_hits.items():
        raw_variants.setdefault(canonical, [])
        for raw in sorted(raws):
            entry = {"raw": raw, "source": "CTV"}
            if entry not in raw_variants[canonical]:
                raw_variants[canonical].append(entry)

    rows = [
        [week, PLATFORM, title, market, spend, conv, EXECTYPE, vendor]
        for (week, market, vendor, title), (spend, conv) in daily.items()
    ]
    return rows


# ----------------------------------------------------------------------------- merge

def week_totals(rows):
    t = defaultdict(lambda: [0, 0.0, 0.0])
    for r in rows:
        w, s, c = r[0], r[4], r[5]
        t[w][0] += 1
        t[w][1] += s
        t[w][2] += c
    return t


def merge_group(existing, incoming, group_label):
    """Same algorithm as refresh_from_smartly_sheet.py's merge_group()."""
    if not incoming:
        return existing, {"group": group_label, "skipped": True}

    ex_t, in_t = week_totals(existing), week_totals(incoming)
    in_weeks = sorted(in_t)
    oldest = in_weeks[0]
    guard_fired = oldest in ex_t
    replace = set(in_weeks) - ({oldest} if guard_fired else set())

    kept = [r for r in existing if r[0] not in replace]
    taken = [r for r in incoming if r[0] in replace]
    merged = kept + taken

    comparison = []
    for w in sorted(set(ex_t) | set(in_weeks)):
        e, n = ex_t.get(w), in_t.get(w)
        if e and n:
            delta = n[1] - e[1]
            pct = (delta / e[1] * 100) if e[1] else 0.0
            if w == oldest and guard_fired:
                verdict = "GUARDED - kept existing (sheet's oldest week may be under-reported)"
            elif abs(delta) < 1:
                verdict = "identical"
            elif pct > 1:
                verdict = "grew"
            elif pct < -1:
                verdict = "SHRANK - investigate"
            else:
                verdict = "minor"
            comparison.append((w, e[1], n[1], delta, pct, verdict))
        elif e:
            comparison.append((w, e[1], None, None, None, "dashboard only (outside sheet's window) - retained"))
        else:
            comparison.append((w, None, n[1], None, None, "new week"))

    return merged, {
        "group": group_label, "skipped": False,
        "guard_fired": guard_fired, "guarded_week": oldest if guard_fired else None,
        "weeks_taken": len(replace), "rows_kept": len(kept), "rows_taken": len(taken),
        "comparison": comparison,
    }


def print_group_report(report):
    print()
    print("  %s" % report["group"])
    if report.get("skipped"):
        print("    (no rows loaded from the sheet for this group - left untouched)")
        return
    for w, e, n, d, pct, verdict in report["comparison"]:
        es = money(e) if e is not None else "-"
        ns = money(n) if n is not None else "-"
        ds = "{:+,.0f} ({:+.1f}%)".format(d, pct) if d is not None else ""
        print("    {:<26} existing {:>12}  sheet {:>12}  {:<22} {}".format(w, es, ns, ds, verdict))
    if report["guard_fired"]:
        print("    TRUNCATION GUARD FIRED for %s - kept existing figures" % report["guarded_week"])
    shrank = [c for c in report["comparison"] if c[5] == "SHRANK - investigate"]
    if shrank:
        print("    WARNING: %d week(s) shrank unexpectedly - check before trusting this refresh" % len(shrank))


# ----------------------------------------------------------------------------- rebuild + write

def rebuild(all_rows):
    weeks = sorted({r[0] for r in all_rows})
    platforms = sorted({r[1] for r in all_rows})
    markets = sorted({r[3] for r in all_rows})
    titles = sorted({r[2] for r in all_rows})
    exec_types = sorted({r[6] for r in all_rows})
    vendors = sorted({r[7] for r in all_rows})
    content_types = sorted({r[8] for r in all_rows if len(r) > 8})
    details = sorted({r[9] for r in all_rows if len(r) > 9 and r[9]})

    wi = {w: i for i, w in enumerate(weeks)}
    pi = {p: i for i, p in enumerate(platforms)}
    ti = {t: i for i, t in enumerate(titles)}
    gi = {g: i for i, g in enumerate(markets)}
    ei = {e: i for i, e in enumerate(exec_types)}
    vi = {v: i for i, v in enumerate(vendors)}
    ci = {c: i for i, c in enumerate(content_types)}
    di = {d: i for i, d in enumerate(details)}

    raw_c = []
    for row in sorted(all_rows, key=lambda r: -r[5]):
        w, p, t, g, s, c, e, v = row[:8]
        item = [wi[w], pi[p], ti[t], gi[g], s, c, ei[e], vi[v]]
        if len(row) > 8:
            item.append(ci[row[8]])
        if len(row) > 9 and row[9]:
            item.append(di[row[9]])
        raw_c.append(item)
    return {
        "ALL_WEEKS": weeks, "PLATFORMS": platforms, "MARKETS": markets,
        "TITLES": titles, "EXEC_TYPES": exec_types, "VENDORS": vendors, "CONTENT_TYPES": content_types, "DETAILS": details, "RAW_C": raw_c,
    }


def write_dashboard(html, data, raw_variants, path):
    replacements = {
        "ALL_WEEKS": js_str_array(data["ALL_WEEKS"]),
        "PLATFORMS": js_str_array(data["PLATFORMS"]),
        "MARKETS": js_str_array(data["MARKETS"]),
        "TITLES": js_str_array(data["TITLES"]),
        "EXEC_TYPES": js_str_array(data["EXEC_TYPES"]),
        "VENDORS": js_str_array(data["VENDORS"]),
        "CONTENT_TYPES": js_str_array(data["CONTENT_TYPES"]),
        "DETAILS": js_str_array(data["DETAILS"]),
        "RAW_C": js_raw_c(data["RAW_C"]),
    }
    for name, value in replacements.items():
        html, n = re.subn(
            r"const %s = \[.*?\];\n" % name,
            lambda _m, v=value, k=name: "const %s = %s;\n" % (k, v),
            html, count=1, flags=re.S,
        )
        if n != 1:
            die("failed to replace '%s' (matched %d times)" % (name, n))

    variants_value = json.dumps(raw_variants, ensure_ascii=False)
    html, n = re.subn(
        r"const TITLE_RAW_VARIANTS = \{.*?\};\n",
        lambda _m, v=variants_value: "const TITLE_RAW_VARIANTS = %s;\n" % v,
        html, count=1, flags=re.S,
    )
    if n != 1:
        die("failed to replace 'TITLE_RAW_VARIANTS' (matched %d times)" % n)

    with open(path, "w", encoding="utf-8") as f:
        f.write(html)
    return html


def check_gaps(weeks):
    gaps = []
    for a, b in zip(weeks, weeks[1:]):
        da, db = week_start(a), week_start(b)
        if da and db and (db - da) != timedelta(days=7):
            gaps.append((a, b, (db - da).days))
    return gaps


# ------------------------------------------------------------------------- verify

def verify(path, expected_raw_c_len, expected_spend):
    problems = []
    with open(path, encoding="utf-8") as f:
        html = f.read()
    try:
        weeks = extract_array(html, "ALL_WEEKS")
        platforms = extract_array(html, "PLATFORMS")
        markets = extract_array(html, "MARKETS")
        titles = extract_array(html, "TITLES")
        exec_types = extract_array(html, "EXEC_TYPES")
        vendors = extract_array(html, "VENDORS")
        raw_c = extract_array(html, "RAW_C")
        extract_object(html, "TITLE_RAW_VARIANTS")
    except SystemExit:
        return ["the written file could not be re-parsed"]

    if len(raw_c) != expected_raw_c_len:
        problems.append("RAW_C row count is %d, expected %d" % (len(raw_c), expected_raw_c_len))
    got_spend = sum(r[4] for r in raw_c)
    if abs(got_spend - expected_spend) > 1:
        problems.append("total RAW_C spend is %s, expected %s" % (money(got_spend), money(expected_spend)))

    sizes = (len(weeks), len(platforms), len(titles), len(markets), len(exec_types), len(vendors))
    for r in raw_c:
        ok = r[0] < sizes[0] and r[1] < sizes[1] and r[2] < sizes[2] and r[3] < sizes[3]
        if ok and len(r) > 6:
            ok = r[6] < sizes[4]
        if ok and len(r) > 7:
            ok = r[7] < sizes[5]
        if not ok:
            problems.append("RAW_C contains an out-of-range index: %s" % r)
            break

    m = re.search(r"<script>(.*?)</script>", html, re.S)
    if not m:
        problems.append("the main <script> block is missing or unterminated")
    else:
        body = m.group(1)
        for open_c, close_c, label in [("{", "}", "braces"), ("(", ")", "parens"), ("[", "]", "brackets")]:
            if body.count(open_c) != body.count(close_c):
                problems.append("unbalanced %s in the script block (%d vs %d)"
                                 % (label, body.count(open_c), body.count(close_c)))

    for marker, label in [
        ("function computeOptimizations", "Optimisations engine"),
        ("function renderChannelTab", "Channel tabs"),
        ("const AIRTABLE", "Airtable config"),
        ("function scoreBadge", "Unified scoring"),
        ("function titleCell", "Title hover-detail"),
    ]:
        if marker not in html:
            problems.append("%s is missing from the written file" % label)

    gaps = check_gaps(weeks)
    if gaps:
        problems.append("gap(s) in the week sequence: %s" % gaps)

    if "CTV" not in platforms:
        problems.append("'CTV' is missing from PLATFORMS after the write")

    return problems


# --------------------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(
        description="Refresh Jiminy's CTV data from the CTV Jiminy.csv Sheet export.")
    ap.add_argument("xlsx", help="the downloaded 'CTV Jiminy.csv' .xlsx (single tab)")
    ap.add_argument("--dashboard", default=DEFAULT_DASHBOARD, help="path to the dashboard HTML")
    ap.add_argument("--dry-run", action="store_true", help="report changes without writing")
    ap.add_argument("--no-backup", action="store_true", help="skip creating a .bak file")
    args = ap.parse_args()

    print("Jiminy refresh - CTV Sheet")
    print("  dashboard : %s" % args.dashboard)
    print("  xlsx      : %s" % args.xlsx)
    print()

    if not os.path.isfile(args.xlsx):
        die("xlsx not found: %s" % args.xlsx)
    wb = openpyxl.load_workbook(args.xlsx, read_only=True, data_only=True)

    html, known_weeks, dash_markets, existing_rows, raw_variants = load_dashboard(args.dashboard)

    print("Loading the sheet...")
    ctv_incoming = load_ctv(wb, known_weeks, dash_markets, raw_variants)
    print("  CTV       : %6d usable (week, market, vendor, title) rows after daily->weekly aggregation"
          % len(ctv_incoming))

    # Vendor-scoped, not just platform-scoped: "Amazon DSP" CTV rows belong to
    # refresh_looker_topline.py, from a different Sheet - never touch them here,
    # even for a week this Sheet also covers (see module docstring).
    existing_group = [r for r in existing_rows if r[1] == PLATFORM and r[7] != "Amazon DSP"]
    untouched = [r for r in existing_rows if r[1] != PLATFORM or r[7] == "Amazon DSP"]

    merged, report = merge_group(existing_group, ctv_incoming, "CTV")

    print()
    print("Week-by-week comparison")
    print_group_report(report)

    all_rows = untouched + merged
    data = rebuild(all_rows)

    print()
    print("Result")
    print("  rows        : %d  (%d untouched e.g. other platforms, %d CTV)"
          % (len(all_rows), len(untouched), len(merged)))
    print("  weeks       : %d   range: %s -> %s" % (len(data["ALL_WEEKS"]), data["ALL_WEEKS"][0], data["ALL_WEEKS"][-1]))
    print("  platforms   : %s" % ", ".join(data["PLATFORMS"]))
    print("  vendors     : %s" % ", ".join(data["VENDORS"]))
    print("  markets     : %d   titles: %d" % (len(data["MARKETS"]), len(data["TITLES"])))
    print("  total spend : $%s   conversions: %s" % (money(sum(r[4] for r in all_rows)), money(sum(r[5] for r in all_rows))))

    gaps = check_gaps(data["ALL_WEEKS"])
    if gaps:
        print()
        print("  WARNING: gap(s) in the week sequence:")
        for a, b, days in gaps:
            print("    %s -> %s (%d days apart, expected 7)" % (a, b, days))

    if args.dry_run:
        print()
        print("Dry run - nothing written.")
        return

    backup = args.dashboard + ".bak"
    if not args.no_backup:
        shutil.copy2(args.dashboard, backup)
        print()
        print("  backup : %s" % backup)

    expected_spend = sum(r[4] for r in all_rows)
    write_dashboard(html, data, raw_variants, args.dashboard)
    problems = verify(args.dashboard, len(data["RAW_C"]), expected_spend)

    if problems:
        print()
        print("VERIFICATION FAILED:")
        for p in problems:
            print("  - %s" % p)
        if not args.no_backup:
            shutil.copy2(backup, args.dashboard)
            print()
            print("  Original restored from backup. The dashboard is unchanged.")
        else:
            print()
            print("  No backup was made (--no-backup). The dashboard may be in a bad state.")
        sys.exit(1)

    print()
    print("Verification passed. Dashboard updated.")


if __name__ == "__main__":
    main()
