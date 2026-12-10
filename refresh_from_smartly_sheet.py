#!/usr/bin/env python3
"""
refresh_from_smartly_sheet.py - recurring refresh for Jiminy's Social/YouTube/PMax
data from the "Smartly Reports" Google Sheet (daily-refreshing, replaces the old
manual weekly CSV drops for these three sources).

WHAT IT DOES
    Takes an .xlsx export of that Sheet (three tabs: SOCIAL, DEMANDGEN, PMAX) and
    replaces Jiminy's Meta/Snapchat/TikTok/YouTube/PMax data with it, one "source
    group" at a time, using the exact same per-week truncation guard that
    refresh_jiminy.py has always used for Social. Display (and anything else not
    covered by this Sheet) is left completely untouched.

HOW TO GET THE .xlsx INPUT
    This script cannot reach Google Drive on its own - a Claude session with the
    Drive connector downloads the Sheet each time (download_file_content,
    exportMimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet)
    and hands this script the resulting local file.

WHY THIS ISN'T A BLIND "WIPE AND RELOAD"
    The Sheet is a ROLLING WINDOW (observed: ~14 weeks back from today), not full
    history. Social's actual history in the dashboard goes back much further
    (observed: to 2026-05-10). A blind full reload would silently delete every week
    older than the Sheet's own window. So each source group (Social; YouTube; PMax)
    is merged the same way refresh_jiminy.py has always merged Social:
      - a week the dashboard already has, that the Sheet DOESN'T cover -> kept as-is.
      - a week both cover -> replaced with the Sheet's version...
      - ...UNLESS it's the SHEET'S OWN OLDEST week AND the dashboard already has it,
        in which case the existing figure is kept. The Sheet refreshes from Smartly
        daily and - same as the old manual exports - its oldest week in any given
        pull has sometimes arrived under-reported (observed once: Meta's oldest week
        in a pull was 54% of the already-stored figure, with every other week
        matching or exceeding what was stored). This guard is the same one
        refresh_jiminy.py has always used, just re-applied per source group since
        each tab is effectively its own independent export with its own edge risk.
      - the newest week is always taken even though it's partial - same as before,
        the dashboard flags partial weeks on its own.
    Each group's own oldest/newest week is judged independently: Social, YouTube and
    PMax do not all necessarily start on the same date in the Sheet.

TITLE ALIASES
    YouTube (DEMANDGEN tab) and PMax (PMAX tab) reuse the exact alias maps and
    suffix-stripping approved for ingest_channels.py's one-time build (whitespace
    trims, "X - Static"/"X - Video" suffix -> Execution Type, and the confirmed
    canonical<->raw merges). Any brand-new title not covered by these maps is simply
    added as its own new canonical title - no approval loop, same as Social has
    always worked. New merges are still recorded into TITLE_RAW_VARIANTS so the
    hover-detail audit trail keeps growing.
    Social titles are never aliased (same as production has always done).

MARKETS
    Social reuses refresh_jiminy.py's canonical_market() rollup (dozens of granular
    MENA/IL/ZA campaign-targeting labels -> five clean codes) and drops any row with
    a blank Platform (Search/Smart+/retargeting, out of Jiminy's scope). YouTube and
    PMax's own geo column was confirmed already clean (exact market codes, no rollup
    needed) - any code outside the dashboard's known MARKETS list is refused rather
    than guessed.

NON-DATA ROWS
    Each tab's live export carries two non-data rows past the real data: one fully
    blank row, and one "Last refreshed: <timestamp>" note (observed in column A).
    Both are silently skipped (detected by: the Week column doesn't parse as a
    "YYYY-MM-DD <endash> YYYY-MM-DD" label) - this is an expected artifact of the
    live Sheet, not a data problem worth failing on.

USAGE
    python3 refresh_from_smartly_sheet.py "Smartly Reports.xlsx"

    Optional:
        --dashboard PATH   dashboard HTML (default: the dev build next to this
                            script's sibling folder - see DEFAULT_DASHBOARD below)
        --dry-run          report what would change, write nothing
        --no-backup        skip the .bak file (not recommended)
"""

import argparse
import json
import os
import re
import shutil
import sys
from collections import defaultdict
from datetime import datetime, timedelta

try:
    import openpyxl
except ImportError:
    print("ERROR: openpyxl is required (pip install openpyxl)", file=sys.stderr)
    sys.exit(1)

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_DASHBOARD = "/Users/HOADS002/Claude/Artifacts/jiminy-emea-social-performance-dev/index.html"

DASH = "–"   # en-dash the live Sheet uses in its own week labels
OUT_SEP = " - "   # plain-ASCII separator the dashboard stores/displays labels with
PARTIAL_SPEND_RATIO = 0.6  # unused here (dashboard computes FULL/PARTIAL client-side) - kept for reference

# ---------------------------------------------------------------- Social (refresh_jiminy.py's logic)

PLATFORM_MAP = {"FBIG": "Meta", "SC": "Snapchat", "TikTok": "TikTok"}

EXISTING_MARKETS = {
    "AT", "BE", "BW3", "CH", "CZ", "DE", "DK", "ES", "FI", "FR", "GB", "GR",
    "GSA", "HR", "HU", "IE", "IT", "NL", "NO", "Nordics", "PL", "PT", "RO",
    "SE", "SK", "TR", "UKI",
}
NEW_MARKET_PREFIXES = ("KSA", "UAE", "ZA", "IL")
NEW_MARKETS = {"KSA", "UAE", "RoGCC", "IL", "ZA"}
KNOWN_MARKETS = EXISTING_MARKETS | NEW_MARKETS


def canonical_market(geo):
    g = geo.strip()
    if g == "RoGCC":
        return "RoGCC"
    for prefix in NEW_MARKET_PREFIXES:
        if g == prefix or g.startswith(prefix + " ") or g.startswith(prefix + "+") or g.startswith(prefix + "'"):
            return prefix
    return g


# ---------------------------------------------------------------- title aliasing (from ingest_channels.py)

SUFFIX_RE = re.compile(r" - (Static|Video)$")  # Demand Gen's baked-in exec-type suffix

DEMAND_GEN_ALIASES = {
    "AThousandBlows": ["A Thousand Blows S2"],
    "AvatarFireAsh": ["Avatar: Fire & Ash"],
    "GreysAnatomy": ["Greys Anatomy S22"],
    "HighPotential": ["High Potential S2"],
    "Paradise": ["Paradise S2"],
    "TheBear": ["The Bear Season 5"],
    "Testaments": ["The Testaments S1"],
    "PercyJacksonOlympians": ["Percy Jackson and the Olympians"],
    "DevilWearsPrada2": ["The Devil Wears Prada 2"],
    "Lilo&Stitch": ["Lilo&Stitch2025"],
    "TellMeLies": ["Tell Me Lies"],
    "WonderMan": ["Wonder Man"],
    "Zootopia2": ["Zootropolis 2 Scene Lift"],
}

PMAX_ALIASES = {
    "GreysAnatomy": ["Grey's Anatomy"],
    "TheKardashians": ["The Kardashians"],
    "TheKardashiansS8": ["TheKardashianS8"],
    "PercyJacksonOlympians": ["Percy Jackson and the Olympians"],
}


def build_reverse_alias_map(aliases):
    rev = {}
    for canonical, raws in aliases.items():
        for raw in raws:
            rev[raw] = canonical
    return rev


def canonicalize(raw_title, alias_map, source_label, raw_variants):
    stripped = raw_title.strip()
    m = SUFFIX_RE.search(stripped)
    exectype = m.group(1) if m else None
    base = SUFFIX_RE.sub("", stripped)
    canonical = alias_map.get(base, base)
    if canonical != raw_title:
        raw_variants.setdefault(canonical, [])
        entry = {"raw": raw_title, "source": source_label}
        if entry not in raw_variants[canonical]:
            raw_variants[canonical].append(entry)
    return canonical, exectype


# ---------------------------------------------------------------------- utils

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


def pretty_week(label, sep=OUT_SEP):
    try:
        a, b = (p.strip() for p in label.split(sep))
        def pd(d):
            y, m, dd = d.split("-")
            return "%s/%s/%s" % (dd, m, y[2:])
        return "%s - %s" % (pd(a), pd(b))
    except (ValueError, IndexError):
        return label


def cell_str(v):
    """Google Sheets auto-numbers a purely-numeric-looking title (observed: the
    creative title '911' comes back as the float 911.0) - render it back as the
    plain digits rather than losing it or appending '.0'."""
    if v is None:
        return ""
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else repr(v)
    return str(v).strip()


def convert_week_label(raw):
    """'2026-08-23 – 2026-08-29' -> '2026-08-23 - 2026-08-29'. None if unparseable."""
    if not isinstance(raw, str) or DASH not in raw:
        return None
    parts = [p.strip() for p in raw.split(DASH)]
    if len(parts) != 2:
        return None
    if week_start(OUT_SEP.join(parts)) is None:
        return None
    return OUT_SEP.join(parts)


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
    return html, markets, rows, raw_variants


# ------------------------------------------------------------------------- load the xlsx tabs

def sheet_rows(wb, sheet_name):
    ws = wb[sheet_name]
    return list(ws.iter_rows(min_row=2, values_only=True))


def is_influencer_ct(ct):
    t = re.sub(r"[^a-z]", "", re.sub(r"^dnu\s*-\s*", "", (ct or "").lower().strip()))
    return t.startswith("influenc")


def clean_detail(v, canon):
    """Influencer name from the Detail freeform column: trimmed, whitespace-collapsed, case variants
    unified (first spelling seen wins); blanks / NA -> ''."""
    d = re.sub(r"\s+", " ", cell_str(v)).strip()
    if d.lower() in ("", "na", "n/a", "none", "-"):
        return ""
    return canon.setdefault(d.lower(), d)


def load_social(wb, raw_variants):
    """SOCIAL tab -> Meta/Snapchat/TikTok rows. Same logic as refresh_jiminy.py's load_csv."""
    rows, unknown_platforms, unknown_markets = [], set(), set()
    skipped, blank_platform = 0, 0
    detail_canon = {}
    for r in sheet_rows(wb, "SOCIAL"):
        if len(r) < 8:
            skipped += 1
            continue
        # Current layout: Title, Geo, Week, Platform, Exec type, Detail freeform, Creative content type, Spend, Sign-ups, CPA
        title, geo, wk, plat, exe, detail, ctype, spend, conv = r[:9]
        label = convert_week_label(wk)
        if label is None:
            skipped += 1
            continue
        raw_plat = (plat or "").strip()
        if raw_plat == "":
            blank_platform += 1
            continue
        if raw_plat not in PLATFORM_MAP:
            unknown_platforms.add(raw_plat)
            continue
        market = canonical_market((geo or "").strip())
        if market not in KNOWN_MARKETS:
            unknown_markets.add(market)
            continue
        exectype = (exe or "").strip() or "Unknown"
        ct_clean = cell_str(ctype).strip() or "Unknown"
        row = [
            label, PLATFORM_MAP[raw_plat], cell_str(title), market,
            float(spend or 0), float(conv or 0), exectype, "N/A", ct_clean,
        ]
        # The Detail column is only meaningful (influencer name) on influencer rows; elsewhere it holds
        # season / audience tags, so it is not carried.
        if is_influencer_ct(ct_clean):
            d = clean_detail(detail, detail_canon)
            if d:
                row.append(d)
        rows.append(row)
    if unknown_platforms:
        die("SOCIAL tab: unrecognised platform code(s) %s" % ", ".join(sorted(unknown_platforms)))
    if unknown_markets:
        die("SOCIAL tab: unrecognised market(s) after rollup: %s" % ", ".join(sorted(unknown_markets)))
    if blank_platform:
        print("  SOCIAL    : skipped %d row(s) with a blank platform (out of Meta/Snapchat/TikTok scope)" % blank_platform)
    if skipped:
        print("  SOCIAL    : skipped %d non-data row(s) (blank / 'Last refreshed' footer)" % skipped)
    return rows


def load_title_level(wb, sheet_name, title_idx, geo_idx, wk_idx, spend_idx, conv_idx,
                      platform, alias_map, source_label, known_markets, raw_variants):
    rows, unknown_markets = [], set()
    skipped, blank_title = 0, 0
    for r in sheet_rows(wb, sheet_name):
        if len(r) <= max(title_idx, geo_idx, wk_idx, spend_idx, conv_idx):
            skipped += 1
            continue
        wk = r[wk_idx]
        label = convert_week_label(wk)
        if label is None:
            skipped += 1
            continue
        raw_title = cell_str(r[title_idx])
        if not raw_title:
            blank_title += 1
            continue
        market = cell_str(r[geo_idx])
        if market not in known_markets:
            unknown_markets.add(market)
            continue
        canonical, exectype = canonicalize(raw_title, alias_map, source_label, raw_variants)
        spend, conv = r[spend_idx], r[conv_idx]
        rows.append([label, platform, canonical, market, float(spend or 0), float(conv or 0),
                     exectype or "Unknown", "N/A"])
    if unknown_markets:
        die("%s: unrecognised market(s) %s - add to KNOWN_MARKETS before ingesting"
            % (source_label, ", ".join(sorted(unknown_markets))))
    if blank_title:
        print("  %-9s : skipped %d row(s) with no creative title (untitled spend, same as the one-time build)"
              % (source_label, blank_title))
    if skipped:
        print("  %-9s : skipped %d non-data row(s) (blank / 'Last refreshed' footer)" % (source_label, skipped))
    return rows


# ----------------------------------------------------------------------------- merge (per source group)

def week_totals(rows):
    t = defaultdict(lambda: [0, 0.0, 0.0])
    for r in rows:
        w, s, c = r[0], r[4], r[5]
        t[w][0] += 1
        t[w][1] += s
        t[w][2] += c
    return t


def merge_group(existing, incoming, group_label):
    """Same algorithm as refresh_jiminy.py's merge(), generalised to 8-wide rows and
    labelled per source group for reporting. Returns (merged_rows, report_dict)."""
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

    return problems


# --------------------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(
        description="Refresh Jiminy's Social/YouTube/PMax data from the Smartly Reports Sheet export.")
    ap.add_argument("xlsx", help="the downloaded Smartly Reports .xlsx (tabs: SOCIAL, DEMANDGEN, PMAX)")
    ap.add_argument("--dashboard", default=DEFAULT_DASHBOARD, help="path to the dashboard HTML")
    ap.add_argument("--dry-run", action="store_true", help="report changes without writing")
    ap.add_argument("--no-backup", action="store_true", help="skip creating a .bak file")
    args = ap.parse_args()

    print("Jiminy refresh - Smartly Reports Sheet")
    print("  dashboard : %s" % args.dashboard)
    print("  xlsx      : %s" % args.xlsx)
    print()

    if not os.path.isfile(args.xlsx):
        die("xlsx not found: %s" % args.xlsx)
    wb = openpyxl.load_workbook(args.xlsx, read_only=True, data_only=True)
    for required in ("SOCIAL", "DEMANDGEN", "PMAX"):
        if required not in wb.sheetnames:
            die("expected tab '%s' not found in the workbook. Tabs present: %s"
                % (required, ", ".join(wb.sheetnames)))

    html, dash_markets, existing_rows, raw_variants = load_dashboard(args.dashboard)
    known_markets = set(dash_markets)

    print("Loading tabs from the sheet...")
    social_incoming = load_social(wb, raw_variants)
    youtube_incoming = load_title_level(
        wb, "DEMANDGEN", title_idx=0, geo_idx=1, wk_idx=2, spend_idx=3, conv_idx=4,
        platform="YouTube", alias_map=build_reverse_alias_map(DEMAND_GEN_ALIASES),
        source_label="DEMANDGEN", known_markets=known_markets, raw_variants=raw_variants,
    )
    pmax_incoming = load_title_level(
        wb, "PMAX", title_idx=2, geo_idx=0, wk_idx=1, spend_idx=3, conv_idx=4,
        platform="PMax", alias_map=build_reverse_alias_map(PMAX_ALIASES),
        source_label="PMAX", known_markets=known_markets, raw_variants=raw_variants,
    )
    print("  SOCIAL    : %6d usable rows" % len(social_incoming))
    print("  DEMANDGEN : %6d usable rows" % len(youtube_incoming))
    print("  PMAX      : %6d usable rows" % len(pmax_incoming))

    groups = [
        ("Social (Meta + Snapchat + TikTok)", {"Meta", "Snapchat", "TikTok"}, social_incoming),
        ("YouTube", {"YouTube"}, youtube_incoming),
        ("PMax", {"PMax"}, pmax_incoming),
    ]
    touched_platforms = set()
    for _, plats, _ in groups:
        touched_platforms |= plats

    # Backfill the Creative content type onto older Social rows (history outside the sheet's rolling
    # window, or kept by the truncation guard) that predate the column. Only when the sheet itself
    # shows that title with exactly ONE content type; ambiguous / unseen titles stay untyped ('N/A').
    social_plats = {"Meta", "Snapchat", "TikTok"}
    title_types = defaultdict(set)
    for r in social_incoming:
        title_types[r[2]].add(r[8])
    title_names = defaultdict(set)
    for r in social_incoming:
        if len(r) > 9:
            title_names[r[2]].add(r[9])
    bf_done = bf_skipped = bf_names = 0
    for r in existing_rows:
        if r[1] in social_plats and len(r) == 8:
            ts = title_types.get(r[2], set())
            if len(ts) == 1:
                r.append(next(iter(ts)))
                bf_done += 1
            else:
                bf_skipped += 1
        # Influencer name backfill: only when the sheet shows exactly ONE influencer name for the title.
        if r[1] in social_plats and len(r) == 9 and is_influencer_ct(r[8]):
            ns = title_names.get(r[2], set())
            if len(ns) == 1:
                r.append(next(iter(ns)))
                bf_names += 1
    if bf_names:
        print("  SOCIAL    : influencer name backfilled on %d older row(s) (title has exactly one name in the sheet)" % bf_names)
    if bf_done or bf_skipped:
        print("  SOCIAL    : content type backfilled on %d older row(s); %d left untyped (title ambiguous or not in the sheet)"
              % (bf_done, bf_skipped))

    untouched = [r for r in existing_rows if r[1] not in touched_platforms]

    all_rows = list(untouched)
    reports = []
    for label, plats, incoming in groups:
        existing_group = [r for r in existing_rows if r[1] in plats]
        merged, report = merge_group(existing_group, incoming, label)
        reports.append(report)
        all_rows += merged

    print()
    print("Week-by-week comparison (per source)")
    for report in reports:
        print_group_report(report)

    data = rebuild(all_rows)

    print()
    print("Result")
    print("  rows        : %d  (%d untouched e.g. Display, %d from the 3 refreshed groups)"
          % (len(all_rows), len(untouched), len(all_rows) - len(untouched)))
    print("  weeks       : %d   range: %s -> %s" % (len(data["ALL_WEEKS"]), data["ALL_WEEKS"][0], data["ALL_WEEKS"][-1]))
    print("  platforms   : %s" % ", ".join(data["PLATFORMS"]))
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
