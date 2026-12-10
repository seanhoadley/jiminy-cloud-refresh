#!/usr/bin/env python3
"""
refresh_looker_topline.py - recurring refresh for Jiminy's Display + topline
(all-channel spend) data from the "Looker Report Jiminy" Google Sheet (replaces the
old manual one-off Looker CSV drop that ingest_channels.py originally took).

WHAT IT DOES
    Takes an .xlsx export of that Sheet (one tab, same schema as the original
    one-time Looker export: Channel Group, Vendor Name, Content Title (Creative),
    Content Title (Placement), Country, Week, Channel Name, Spend, Total
    Conversions) and refreshes three things:
      - TOPLINE_RAW / CHANNELS: all-channel spend/conversion totals (Search,
        YouTube, PMax, Display, Native, Video, CTV, Spotify, Affiliate, Social).
      - Display's and Native's title-level RAW_C rows (both ~100% title-covered
        within this same export - Display_Oath via "Content Title (Placement)",
        amazon_dsp via "Content Title (Creative)", confirmed per-vendor quirk
        unchanged). Native is Display_Oath's "ProgNativeDisplay" Channel Name rows,
        split out from "Display" (ProgDisplay) into its own platform/channel at
        Sean's request (2026-12) - same vendor (Yahoo Display), same title column,
        different Channel Name.
      - The "Prog CTV" platform (amazon_dsp's "ProgCTV" Channel Name; stored as platform
        "CTV" + vendor "Amazon DSP" until 2026-12-07, migrated automatically on first run;
        new 2026-12 - title-level via "Content Title (Creative)", same column
        amazon_dsp already uses for ProgDisplay). This is a SECOND, DIFFERENT
        vendor feeding the same "CTV" platform that refresh_ctv_sheet.py already
        populates from "CTV Jiminy.csv" (Amazon Fire TV / Samsung / LG / Roku) -
        see "WHY THE CTV MERGE IS VENDOR-SCOPED" below for why that matters.
      - The "Video" platform (amazon_dsp's "ProgVideo" Channel Name, title-level
        from 2026-12-07 via "Content Title (Creative)"; vendor "Amazon DSP", exec
        type "Video"). Vendor-scoped merge like CTV; the "Video" channel was
        topline-only before this.
    Social/YouTube/PMax's own title-level data is untouched here - that's
    refresh_from_smartly_sheet.py's job, from a different source.

WHY THE CTV MERGE IS VENDOR-SCOPED
    Unlike Display/Native (both sourced ENTIRELY from this one file), "CTV" is
    now fed by two independent scripts: this one (Amazon DSP only) and
    refresh_ctv_sheet.py (Fire TV/Samsung/LG/Roku, from a different Sheet). A
    platform-only merge (replace "existing CTV rows for week W" with "incoming
    CTV rows for week W") would silently delete the OTHER script's vendor data
    for any week both scripts cover. So both scripts' CTV merge/untouched logic
    is scoped by (platform AND vendor), not platform alone - this script only
    ever touches CTV rows where vendor == "Amazon DSP"; refresh_ctv_sheet.py was
    updated the same day (2026-12-04) to exclude vendor == "Amazon DSP" from what
    it touches, for the same reason, in the other direction.

HOW TO GET THE .xlsx INPUT
    Same as refresh_from_smartly_sheet.py: a Claude session with the Drive
    connector downloads the Sheet (download_file_content, exportMimeType=
    application/vnd.openxmlformats-officedocument.spreadsheetml.sheet) and hands
    this script the resulting local file.

WHY THIS ISN'T A BLIND "WIPE AND RELOAD"
    Same reason as the Smartly sheet: this Looker Sheet is also a ROLLING WINDOW
    (observed: ~14 weeks). Display's title-level history in the dashboard only ever
    came from this same export (no older history exists for it, unlike Social), but
    TOPLINE_RAW can still hold weeks from before this window if an earlier pull
    covered them, and the window's own oldest week carries the same under-reporting
    risk every other export from this pipeline has shown. So both TOPLINE_RAW and
    Display reuse the exact same per-week merge + oldest-week truncation guard as
    refresh_from_smartly_sheet.py, as ONE guard decision (TOPLINE_RAW and Display
    come from the very same file, so they share the same edge risk and timing).

VENDOR -> CHANNEL MAPPING, TITLE ALIASES, MARKET CODES
    All reused verbatim from the confirmed ingest_channels.py logic:
    VENDOR_CHANNEL_MAP, DISPLAY_ALIASES, ISO_TO_JIMINY_MARKET (AE->UAE, SA->KSA).
    A vendor not in the map is refused rather than guessed (die()).

NON-DATA ROW
    The export carries one grand-total row past the real data (every dimension
    blank, Spend/Conversions equal to the file's own totals) - dropped, same as
    the original one-time ingestion always did.

USAGE
    python3 refresh_looker_topline.py "Looker Report Jiminy.xlsx"

    Optional:
        --dashboard PATH   dashboard HTML (default: the dev build - see
                            DEFAULT_DASHBOARD below)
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

OUT_SEP = " - "

# ---------------------------------------------------------------- vendor -> channel

VENDOR_CHANNEL_MAP = {
    "SA360": "Search",
    "Demand_Gen": "YouTube",
    "Performance Max": "PMax",
    # Display_Oath is handled in channel_for() itself (splits to Display/Native by
    # its own Channel Name), same special-casing pattern as amazon_dsp.
    "Spotify": "Spotify",
    "Rokt": "Affiliate",
    "Impact": "Affiliate",
    "Reward Insights": "Affiliate",
}

ISO_TO_JIMINY_MARKET = {"AE": "UAE", "SA": "KSA"}


def channel_for(vendor, channel_name):
    vendor = (vendor or "").strip()
    if vendor == "amazon_dsp":
        cn = (channel_name or "").strip()
        if cn == "ProgDisplay":
            return "Display"
        if cn == "ProgCTV":
            return "CTV"
        return "Video"
    if vendor == "Display_Oath":
        # ProgNativeDisplay is its own channel ("Native"), confirmed per Sean's
        # request (2026-12) - ProgDisplay stays "Display". Both are still the same
        # vendor (Yahoo Display) for Airtable/VENDORS purposes.
        return "Native" if (channel_name or "").strip() == "ProgNativeDisplay" else "Display"
    if vendor in VENDOR_CHANNEL_MAP:
        return VENDOR_CHANNEL_MAP[vendor]
    die("unrecognised vendor in the Looker export: %r - add it to VENDOR_CHANNEL_MAP "
        "before ingesting, do not guess" % vendor)


# ---------------------------------------------------------------- title aliasing (Display)

DISPLAY_ALIASES = {
    "AllsFair": ["All's Fair"],
    "Moana2026": ["Moana 2026"],
    "The Remarried Empress": ["Remarried Empress"],
    "DaredevilBornAgain": ["Daredevil"],
    "OnlyMurdersITB": ["Only Murders In The Building"],
    "Zootopia2": ["Zootopia"],
    "TheKardashians": ["The Kardashians"],
}

# amazon_dsp/ProgCTV's 32 distinct raw titles confirmed directly against the
# dashboard's existing TITLES list (2026-12-04): 30 already match exactly
# (including "Moana 2026" and "Remarried Empress", which are themselves already
# CTV_ALIASES/DISPLAY_ALIASES targets elsewhere - exact-match pass-through, not
# re-aliased here). Only one needed an alias; "MoanaCatchUp" (the other
# non-match, $0 spend) passes through as its own new title rather than being
# guessed at.
CTV_ALIASES = {
    "DaredevilBornAgain": ["Daredevil"],
}


# Platform name for amazon_dsp/ProgCTV (separate from the "CTV" platform that
# refresh_ctv_sheet.py owns for Fire TV / Samsung / LG / Roku) - matches the Looker
# Channel Name, per Sean's channel-map guidance (2026-12-07).
CTV_AMAZON_PLATFORM = "Prog CTV"

# amazon_dsp/ProgVideo's 25 distinct raw titles checked against the dashboard's TITLES
# (2026-12-07): 24 already match exactly (incl. "Moana 2026", "The Kardashians" - same
# exact-match pass-through convention as CTV). Only "Daredevil" needs the same alias
# already confirmed for CTV (-> DaredevilBornAgain).
VIDEO_ALIASES = {
    "DaredevilBornAgain": ["Daredevil"],
}


def build_reverse_alias_map(aliases):
    rev = {}
    for canonical, raws in aliases.items():
        for raw in raws:
            rev[raw] = canonical
    return rev


def canonicalize(raw_title, alias_map, source_label, raw_variants):
    stripped = raw_title.strip()
    canonical = alias_map.get(stripped, stripped)
    if canonical != raw_title:
        raw_variants.setdefault(canonical, [])
        entry = {"raw": raw_title, "source": source_label}
        if entry not in raw_variants[canonical]:
            raw_variants[canonical].append(entry)
    return canonical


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


def looker_week_to_label(end_date):
    """Looker 'Week' is the week-ENDING Saturday. Accepts a datetime or a
    'YYYY-MM-DD' string. Converts to Jiminy's Sunday-start range. None if unparseable."""
    if isinstance(end_date, datetime):
        end = end_date
    else:
        try:
            end = datetime.strptime(str(end_date).strip(), "%Y-%m-%d")
        except (ValueError, AttributeError):
            return None
    start = end - timedelta(days=6)
    return OUT_SEP.join([start.strftime("%Y-%m-%d"), end.strftime("%Y-%m-%d")])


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


def js_topline(rows):
    body = ",".join(
        "[%s,%s,%s,%s,%s,%s]" % (
            json.dumps(ch), json.dumps(ve), json.dumps(mk), json.dumps(wk),
            js_num(s), js_num(c),
        )
        for ch, ve, mk, wk, s, c in rows
    )
    return "[" + body + "]"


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
    channels = extract_array(html, "CHANNELS", required=False)
    topline_raw = extract_array(html, "TOPLINE_RAW", required=False)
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
    return html, markets, rows, channels, topline_raw, raw_variants


# ------------------------------------------------------------------------- load the xlsx

def load_looker(path, known_markets, raw_variants):
    if not os.path.isfile(path):
        die("xlsx not found: %s" % path)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = list(ws.iter_rows(min_row=2, values_only=True))

    topline_agg = defaultdict(lambda: [0.0, 0.0])
    display_rows = []
    ctv_rows = []
    video_rows = []
    dropped_blank, unknown_markets_titlelevel = 0, set()

    for r in rows:
        if len(r) < 9:
            continue
        _, _chgrp, vendor, cc, cp, country, wk, chname, spend, conv = r[:10] if len(r) >= 10 else (r + (None,) * (10 - len(r)))
        if not vendor or not str(vendor).strip():
            dropped_blank += 1
            continue
        spend = float(spend or 0)
        conv = float(conv or 0)
        channel = channel_for(vendor, chname)
        country = (str(country).strip() if country is not None else "")
        market = ISO_TO_JIMINY_MARKET.get(country, country)
        week_label = looker_week_to_label(wk)
        if week_label is None:
            dropped_blank += 1
            continue

        topline_agg[(channel, str(vendor).strip(), market, week_label)][0] += spend
        topline_agg[(channel, str(vendor).strip(), market, week_label)][1] += conv

        # Display/Native and CTV (Amazon DSP only) also get title-level treatment -
        # per-vendor title column quirk.
        is_ctv_amazon = str(vendor).strip() == "amazon_dsp" and (chname or "").strip() == "ProgCTV"
        # amazon_dsp's remaining Channel Name (ProgVideo -> channel "Video") is title-level
        # too (2026-12-07): same "Content Title (Creative)" column as ProgDisplay/ProgCTV.
        is_video_amazon = str(vendor).strip() == "amazon_dsp" and channel == "Video"
        if str(vendor).strip() == "Display_Oath":
            raw_title = (str(cp).strip() if cp is not None else "")
        elif str(vendor).strip() == "amazon_dsp" and (chname or "").strip() == "ProgDisplay":
            raw_title = (str(cc).strip() if cc is not None else "")
        elif is_ctv_amazon or is_video_amazon:
            raw_title = (str(cc).strip() if cc is not None else "")
        else:
            raw_title = None

        if raw_title:
            if market not in known_markets:
                unknown_markets_titlelevel.add(market)
                continue
            if is_video_amazon:
                canonical = canonicalize(raw_title, build_reverse_alias_map(VIDEO_ALIASES),
                                          "Looker export (Video)", raw_variants)
                # exec type "Video" - ProgVideo inventory is inherently video (same
                # convention as the CTV rows above).
                video_rows.append([week_label, "Video", canonical, market, spend, conv, "Video", "Amazon DSP"])
            elif is_ctv_amazon:
                canonical = canonicalize(raw_title, build_reverse_alias_map(CTV_ALIASES),
                                          "Looker export (CTV)", raw_variants)
                # exec type "Video" matches the convention already used for every
                # other CTV row (refresh_ctv_sheet.py's EXECTYPE) - CTV inventory
                # is inherently video, not this file's usual Display "Unknown".
                ctv_rows.append([week_label, CTV_AMAZON_PLATFORM, canonical, market, spend, conv, "Video", "Amazon DSP"])
            else:
                canonical = canonicalize(raw_title, build_reverse_alias_map(DISPLAY_ALIASES),
                                          "Looker export (Display)", raw_variants)
                vendor_label = "Yahoo Display" if str(vendor).strip() == "Display_Oath" else "Amazon DSP"
                # platform is "Display" or "Native" (channel_for already split Display_Oath
                # by its ProgDisplay/ProgNativeDisplay Channel Name) - amazon_dsp/ProgDisplay
                # rows are always "Display".
                display_rows.append([week_label, channel, canonical, market, spend, conv, "Unknown", vendor_label])

    if unknown_markets_titlelevel:
        die("Looker title-level rows: unrecognised market(s) %s - add to the dashboard's "
            "MARKETS before ingesting" % ", ".join(sorted(unknown_markets_titlelevel)))

    topline_rows = [[ch, ve, mk, wk, round(s, 2), round(c, 2)]
                    for (ch, ve, mk, wk), (s, c) in topline_agg.items()]
    print("  Looker    : %6d topline rows, %6d Display title-level rows, %6d CTV (Amazon DSP) "
          "title-level rows, %6d Video (Amazon DSP) title-level rows "
          "(%d dropped: grand-total / unparseable)"
          % (len(topline_rows), len(display_rows), len(ctv_rows), len(video_rows), dropped_blank))
    return topline_rows, display_rows, ctv_rows, video_rows


# ----------------------------------------------------------------------------- merge

def week_totals(rows, week_idx, spend_idx):
    t = defaultdict(float)
    for r in rows:
        t[r[week_idx]] += r[spend_idx]
    return t


def merge_group(existing, incoming, group_label, week_idx, spend_idx):
    """Same per-week merge + oldest-week truncation guard as
    refresh_from_smartly_sheet.py's merge_group(), generalised to the row shape
    via week_idx/spend_idx so it works for both RAW_C-style (8-wide) rows and
    TOPLINE_RAW-style (6-wide) rows."""
    if not incoming:
        return existing, {"group": group_label, "skipped": True}

    ex_t = week_totals(existing, week_idx, spend_idx)
    in_t = week_totals(incoming, week_idx, spend_idx)
    in_weeks = sorted(in_t)
    oldest = in_weeks[0]
    guard_fired = oldest in ex_t
    replace = set(in_weeks) - ({oldest} if guard_fired else set())

    kept = [r for r in existing if r[week_idx] not in replace]
    taken = [r for r in incoming if r[week_idx] in replace]
    merged = kept + taken

    comparison = []
    for w in sorted(set(ex_t) | set(in_weeks)):
        e, n = ex_t.get(w), in_t.get(w)
        if e is not None and n is not None:
            delta = n - e
            pct = (delta / e * 100) if e else 0.0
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
            comparison.append((w, e, n, delta, pct, verdict))
        elif e is not None:
            comparison.append((w, e, None, None, None, "dashboard only (outside sheet's window) - retained"))
        else:
            comparison.append((w, None, n, None, None, "new week"))

    return merged, {
        "group": group_label, "skipped": False,
        "guard_fired": guard_fired, "guarded_week": oldest if guard_fired else None,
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

def rebuild_raw_c(all_rows):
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


def write_dashboard(html, data, topline_rows, raw_variants, path):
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

    # 'Social' never appears in TOPLINE_RAW itself (it's the Smartly feed, not part of
    # this Looker export) but the dashboard's own JS always treats it as a recognised
    # channel (injecting its title-level total at render time) - keep it listed here
    # too, even though nothing currently reads this CHANNELS const for enumeration.
    channels = sorted({r[0] for r in topline_rows} | {"Social"})
    channels_value = js_str_array(channels)
    html, n = re.subn(
        r"const CHANNELS = \[.*?\];\n",
        lambda _m, v=channels_value: "const CHANNELS = %s;\n" % v,
        html, count=1, flags=re.S,
    )
    if n != 1:
        die("failed to replace 'CHANNELS' (matched %d times) - has the dashboard structure changed?" % n)

    topline_value = js_topline(topline_rows)
    html, n = re.subn(
        r"const TOPLINE_RAW = \[.*?\];\n",
        lambda _m, v=topline_value: "const TOPLINE_RAW = %s;\n" % v,
        html, count=1, flags=re.S,
    )
    if n != 1:
        die("failed to replace 'TOPLINE_RAW' (matched %d times) - has the dashboard structure changed?" % n)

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
        if da and db and (db - da).days != 7:
            gaps.append((a, b, (db - da).days))
    return gaps


# ------------------------------------------------------------------------- verify

def verify(path, expected_raw_c_len, expected_raw_c_spend, expected_topline_len, expected_topline_spend):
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
        channels = extract_array(html, "CHANNELS")
        topline_raw = extract_array(html, "TOPLINE_RAW")
        extract_object(html, "TITLE_RAW_VARIANTS")
    except SystemExit:
        return ["the written file could not be re-parsed"]

    if len(raw_c) != expected_raw_c_len:
        problems.append("RAW_C row count is %d, expected %d" % (len(raw_c), expected_raw_c_len))
    got_spend = sum(r[4] for r in raw_c)
    if abs(got_spend - expected_raw_c_spend) > 1:
        problems.append("total RAW_C spend is %s, expected %s" % (money(got_spend), money(expected_raw_c_spend)))

    if len(topline_raw) != expected_topline_len:
        problems.append("TOPLINE_RAW row count is %d, expected %d" % (len(topline_raw), expected_topline_len))
    got_topline_spend = sum(r[4] for r in topline_raw)
    if abs(got_topline_spend - expected_topline_spend) > 1:
        problems.append("total TOPLINE_RAW spend is %s, expected %s"
                         % (money(got_topline_spend), money(expected_topline_spend)))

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
        description="Refresh Jiminy's Display + topline data from the Looker Report Jiminy Sheet export.")
    ap.add_argument("xlsx", help="the downloaded Looker Report Jiminy .xlsx")
    ap.add_argument("--dashboard", default=DEFAULT_DASHBOARD, help="path to the dashboard HTML")
    ap.add_argument("--dry-run", action="store_true", help="report changes without writing")
    ap.add_argument("--no-backup", action="store_true", help="skip creating a .bak file")
    args = ap.parse_args()

    print("Jiminy refresh - Looker Report Jiminy Sheet (Display + topline)")
    print("  dashboard : %s" % args.dashboard)
    print("  xlsx      : %s" % args.xlsx)
    print()

    html, dash_markets, existing_rows, existing_channels, existing_topline, raw_variants = load_dashboard(args.dashboard)
    known_markets = set(dash_markets)

    # One-time, idempotent migration (2026-12-07): Amazon DSP / ProgCTV used to be stored as
    # platform "CTV" + vendor "Amazon DSP"; it is now its own platform, "Prog CTV".
    migrated = 0
    for r in existing_rows:
        if r[1] == "CTV" and r[7] == "Amazon DSP":
            r[1] = CTV_AMAZON_PLATFORM
            migrated += 1
    if migrated:
        print("  migrated %d existing CTV/Amazon DSP rows -> platform '%s'" % (migrated, CTV_AMAZON_PLATFORM))

    print("Loading the sheet...")
    topline_incoming, display_incoming, ctv_incoming, video_incoming = load_looker(args.xlsx, known_markets, raw_variants)

    # Display and Native are both title-level platforms sourced from this same file
    # (Native = Display_Oath's ProgNativeDisplay rows, split out 2026-12 at Sean's
    # request - previously lumped into Display). Each gets its own merge/guard
    # decision since Native has no prior history to compare against on its first run.
    # CTV (Amazon DSP) is scoped by VENDOR as well as platform - see "WHY THE CTV
    # MERGE IS VENDOR-SCOPED" in the module docstring: refresh_ctv_sheet.py also
    # writes "CTV" platform rows (different vendors), and must never be clobbered.
    untouched = [r for r in existing_rows
                 if r[1] not in ("Display", "Native")
                 and r[1] != CTV_AMAZON_PLATFORM
                 and not (r[1] == "Video" and r[7] == "Amazon DSP")]
    merged_by_platform, reports = {}, []
    for platform in ("Display", "Native"):
        existing_p = [r for r in existing_rows if r[1] == platform]
        incoming_p = [r for r in display_incoming if r[1] == platform]
        merged_p, report = merge_group(existing_p, incoming_p, "%s (title-level)" % platform,
                                        week_idx=0, spend_idx=4)
        merged_by_platform[platform] = merged_p
        reports.append(report)

    existing_ctv = [r for r in existing_rows if r[1] == CTV_AMAZON_PLATFORM]
    merged_ctv, ctv_report = merge_group(existing_ctv, ctv_incoming, "CTV - Amazon DSP (title-level)",
                                         week_idx=0, spend_idx=4)
    reports.append(ctv_report)

    existing_video = [r for r in existing_rows if r[1] == "Video" and r[7] == "Amazon DSP"]
    merged_video, video_report = merge_group(existing_video, video_incoming, "Video - Amazon DSP (title-level)",
                                             week_idx=0, spend_idx=4)
    reports.append(video_report)

    merged_topline, topline_report = merge_group(
        existing_topline or [], topline_incoming, "Topline (all-channel)", week_idx=3, spend_idx=4)

    print()
    print("Week-by-week comparison")
    for report in reports:
        print_group_report(report)
    print_group_report(topline_report)

    merged_display_native = merged_by_platform["Display"] + merged_by_platform["Native"]
    all_raw_rows = untouched + merged_display_native + merged_ctv + merged_video
    data = rebuild_raw_c(all_raw_rows)

    print()
    print("Result")
    print("  RAW_C rows      : %d  (%d untouched, %d Display, %d Native, %d CTV-AmazonDSP, %d Video-AmazonDSP)"
          % (len(all_raw_rows), len(untouched), len(merged_by_platform["Display"]),
             len(merged_by_platform["Native"]), len(merged_ctv), len(merged_video)))
    print("  weeks           : %d   range: %s -> %s" % (len(data["ALL_WEEKS"]), data["ALL_WEEKS"][0], data["ALL_WEEKS"][-1]))
    print("  TOPLINE_RAW rows: %d   channels: %s" % (len(merged_topline), ", ".join(sorted({r[0] for r in merged_topline}))))
    print("  Display spend   : $%s" % money(sum(r[4] for r in merged_by_platform["Display"])))
    print("  Native spend    : $%s" % money(sum(r[4] for r in merged_by_platform["Native"])))
    print("  CTV-AmazonDSP   : $%s" % money(sum(r[4] for r in merged_ctv)))
    print("  Video-AmazonDSP : $%s" % money(sum(r[4] for r in merged_video)))
    print("  Topline spend   : $%s" % money(sum(r[4] for r in merged_topline)))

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

    expected_raw_c_spend = sum(r[4] for r in all_raw_rows)
    expected_topline_spend = sum(r[4] for r in merged_topline)
    write_dashboard(html, data, merged_topline, raw_variants, args.dashboard)
    problems = verify(args.dashboard, len(data["RAW_C"]), expected_raw_c_spend,
                       len(merged_topline), expected_topline_spend)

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
