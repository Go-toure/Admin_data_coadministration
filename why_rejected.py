#!/usr/bin/env python3
"""why_rejected.py - why was a submitted admin-data file blocked, held for review or partly left out, and what fixes it.

Reads what the Operations Center already wrote (ledger.json and Submissions_report.xlsx of the submissions folder), puts the reasons
in plain words, and - with --diagnose - opens the submitted file itself to show the cells behind the reason (the unreadable dates,
the Response names that are not in the lookup) and the fix the engine proposes. Read only: it never changes a ledger, a file or the
live data.

    python why_rejected.py                              # every file that is not simply "nothing new", newest first
    python why_rejected.py --country madagascar         # one country (part of the name, any case)
    python why_rejected.py --file Rnd2                  # part of a file name
    python why_rejected.py --status blocked             # blocked / review / nothing new (comma list)
    python why_rejected.py --since 2026-11-20           # files first seen on or after this date
    python why_rejected.py --country madagascar --trace # per scope round: where the data was lost, which file, why, what fixes it
    python why_rejected.py --diagnose                   # open each file: cells behind the reason + the engine's proposed fix
    python why_rejected.py --xlsx why_rejected.xlsx     # the same table, in a workbook
    python why_rejected.py --root PATH --lookup PATH --engine PATH --files PATH     # only if the defaults are not found

The engine (add_coadmin_columns.py, from Admin_data_coadministration) is used when it is found, so the proposals are the ones the
intake applies itself (dates written as a period, a Response that is not a lookup name). Without it the script still reads the
reasons; only the proposals are left out.
Author: Gorgui Ba Toure"""
import argparse
import json
import os
import re
import sys
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
REPOS = HERE.parent if (HERE.parent / "Admin_data_coadministration").is_dir() else HERE.parent.parent   # Gith_repositories
BASES = [HERE, HERE.parent]    # the repository folder, whether this script sits in it or in its tools folder


def first_existing(paths):
    for p in paths:
        if p and Path(p).exists():
            return Path(p)
    return None


def newest(paths):
    ok = [Path(p) for p in paths if p and Path(p).exists()]
    return max(ok, key=lambda p: p.stat().st_mtime) if ok else None


def find_root(arg):
    if arg:
        return Path(arg)
    cands = [b_ / sub for b_ in BASES for sub in ("ops_work/workspace/submissions", "workspace/submissions")] + [REPOS / "AFRO_admin_operations_center/ops_work/workspace/submissions",
             REPOS / "Admin_data_coadministration/workspace/submissions"]
    return newest([c / "ledger.json" for c in cands]).parent if newest([c / "ledger.json" for c in cands]) else None


def load_engine(arg):
    for d in ([Path(arg)] if arg else []) + [HERE, HERE.parent, HERE / "engine", HERE.parent / "engine", REPOS / "Admin_data_coadministration",
                                              REPOS / "AFRO_admin_operations_center/engine"]:
        if (d / "add_coadmin_columns.py").is_file():
            sys.path.insert(0, str(d))
            try:
                import add_coadmin_columns as b
                return b
            except Exception as e:                      # noqa: BLE001
                print("note: the engine in %s could not be imported (%s)" % (d, e))
    return None


# ---------------------------------------------------------------------------------------------- the reasons, in plain words
RULES = [
    (r"NOT ADMIN DATA", "not an admin-data file (LQAS, monitoring, tally ...)", "nothing to fix: move it out of the admin-data folder or leave it"),
    (r"no usable record", "every line was left out (see the reasons of the lines below)", "fix the cause of the lines below"),
    (r"key field empty or unreadable: (.+)", "a key field is empty or cannot be read: {0}",
     "SIA_date: write one date (YYYY-MM-DD); Province/District/Round/Vaccine/Response: fill them in the file or give them in campaign_hints.json"),
    (r"exact copy of another record", "the same line is in the file twice", "nothing to fix: the copy is dropped by the intake"),
    (r"a total line, not a record", "a total line, not a district", "nothing to fix: the intake ignores it"),
    (r"no new record|nothing new|already in the live file", "everything in the file is already in the live file", "nothing to fix: no action"),
    (r"health-facility lines", "health-facility lines whose district totals equal the live file", "nothing to fix: it is the detail of a round already live"),
    (r"record\(s\) with an Error", "records with an Error (a figure that cannot be right)", "open the Issues sheet of Submissions_report.xlsx; correct the figure or accept"),
    (r"more than 25% of the records have a warning", "many warnings (> 25% of the records)", "open the Issues sheet; usually one repeated check (coverage, co-administration)"),
    (r"coverage above the ceiling", "coverage above the ceiling (kept, for reference)", "check the target population of the district"),
    (r"INTEGRATED CAMPAIGN", "integrated campaign (other vaccines in the same round)", "information: the intake keeps the polio figures"),
    (r"campaign.*not in the lookup|not a campaign of the lookup", "the campaign is not in the lookup", "add the round to the lookup (lookup overrides) or correct the Response"),
]


def split_reasons(s):
    """The reasons are joined by '; ' - but a ';' inside brackets belongs to its reason."""
    parts, depth, cur = [], 0, ""
    for i, ch in enumerate(str(s or "")):
        depth += (ch == "(") - (ch == ")")
        if ch == ";" and depth <= 0:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
    parts.append(cur)
    return [p.strip() for p in parts if p.strip()]


def explain(why):
    out = []
    for part in split_reasons(why):
        for pat, cause, fix in RULES:
            m = re.search(pat, part, re.I)
            if m:
                out.append((cause.format(*m.groups()) if m.groups() else cause, fix.format(*m.groups()) if m.groups() else fix))
                break
        else:
            out.append((part[:200], "see Submissions_report.xlsx"))
    return out


# ---------------------------------------------------------------------------------------------- the submitted file
TOKENS = {"country": "Country", "ctryname": "Country", "province": "Province", "provname": "Province", "district": "District", "distname": "District",
          "siadate": "SIA_date", "datestart": "SIA_date", "startdate": "SIA_date", "campaignstartdate": "SIA_date", "datedebut": "SIA_date",
          "roundadd": "Round_Add", "roundnumber": "Round_Add", "round": "Round_Add", "vaccinetype": "Vaccine_type", "typeopvvaccine": "Vaccine_type",
          "response": "Response", "responsename": "Response", "responsecampaign": "Response"}


def cn(x):
    return re.sub(r"[^a-z0-9]", "", str(x).lower())


def read_keys(path):
    """The key columns of a submitted file (Country, Province, District, SIA_date, Round_Add, Vaccine_type, Response), as text."""
    try:
        xl = pd.ExcelFile(path)
    except Exception as e:                              # noqa: BLE001
        return None, "the file could not be opened here (%s)" % str(e)[:80]
    best = None
    for sh in xl.sheet_names:
        try:
            raw = xl.parse(sh, header=None, nrows=30, dtype=object)
        except Exception:                               # noqa: BLE001
            continue
        for r in range(min(25, len(raw))):
            hits = {TOKENS[cn(v)] for v in raw.iloc[r] if cn(v) in TOKENS}
            if len(hits) >= 3 and (best is None or len(hits) > best[0]):
                best = (len(hits), sh, r)
    if not best:
        return None, "no row with the column names of the template was found"
    df = xl.parse(best[1], header=best[2], dtype=object)
    cols = {}
    for c in df.columns:
        k = TOKENS.get(cn(c))
        if k and k not in cols:
            cols[k] = c
    out = pd.DataFrame({k: df[c] for k, c in cols.items()})
    return out.dropna(how="all"), "sheet %s, header on row %d" % (best[1], best[2] + 1)


def diagnose(path, b, lookup):
    """[(what we found, what the engine does / what to do)] for one submitted file."""
    K, note = read_keys(path)
    if K is None:
        return [("the file itself: " + note, "")]
    out = [("read %d line(s) (%s)" % (len(K), note), "")]
    if "SIA_date" in K.columns:
        vals = K["SIA_date"].dropna()
        txt = vals[vals.map(lambda v: isinstance(v, str))]
        bad = {}
        for v, n in txt.value_counts().items():
            t = b.parse_sia_text(v) if b else pd.NaT
            if re.fullmatch(r"\d{4}-\d{2}-\d{2}(\s+00:00:00)?", v.strip()):
                continue
            bad[v] = (n, t)
        for v, (n, t) in list(bad.items())[:5]:
            if b is None:
                out.append(("SIA_date written as text: '%s' (%d line(s))" % (v, n), "engine not found: cannot propose"))
            elif pd.isna(t):
                out.append(("SIA_date '%s' (%d line(s)) is not a date the engine can read" % (v, n),
                            "write one date YYYY-MM-DD in the file, or give it in campaign_hints.json"))
            else:
                out.append(("SIA_date '%s' (%d line(s)) is text" % (v, n), "the engine reads it as %s: read automatically, re-run the intake" % t.strftime("%Y-%m-%d")))
        if int(K["SIA_date"].isna().sum()):
            out.append(("%d line(s) have no SIA_date" % int(K["SIA_date"].isna().sum()), "the intake takes it from the lookup or the live file when the campaign is clear; else give it in campaign_hints.json"))
    elif "SIA_date" not in K.columns:
        out.append(("no SIA_date column found", "add the column (the start date of the round)"))
    if "Response" in K.columns and lookup is not None and b is not None:
        names = set(lookup["_rk"])
        K = K.copy()
        K["_d"] = K["SIA_date"].map(b.parse_sia_text) if "SIA_date" in K.columns else pd.NaT
        K["Country"] = K["Country"] if "Country" in K.columns else ""
        miss = K[K["Response"].notna() & ~K["Response"].astype(str).map(b._rk).isin(names)]
        if len(miss):
            props = b.align_response_names(miss[miss["_d"].notna()], lookup, None, loose=True)
            for r_, g in miss.groupby(miss["Response"].astype(str)):
                new = {props[i]["set"]["Response"] for i in g.index if i in props}
                if len(new) == 1:
                    out.append(("Response '%s' (%d line(s)) is not a campaign of the lookup" % (r_, len(g)),
                                "the engine renames it to %s (the only campaign of the country starting within 7 days of the date)" % next(iter(new))))
                else:
                    out.append(("Response '%s' (%d line(s)) is not a campaign of the lookup" % (r_, len(g)),
                                "no single campaign of the lookup fits: correct the name, or add the round to the lookup"))
    return out



# ---------------------------------------------------------------------------------------------- --trace: where was a round lost?
def rkey(x):
    return re.sub(r"[^a-z0-9]", "", str(x).lower())


def latest_build(root):
    runs = root.parent / "runs"
    best = None
    if runs.is_dir():
        for d in runs.iterdir():
            m = re.fullmatch(r"v(\d+)", d.name)
            f = d / ("AFRO_admin_data_%s.xlsx" % d.name)
            if m and f.is_file() and (best is None or int(m.group(1)) > best[0]):
                best = (int(m.group(1)), f)
    return best


def admin_keys(df, country):
    """Country rows of an admin frame, reduced to the columns of the trace."""
    df = df[df["Country"].astype(str).str.contains(country, case=False, na=False)].copy()
    df["_k"] = df["Response"].map(rkey)
    df["_d"] = pd.to_datetime(df["SIA_date"], errors="coerce")
    return df[["_k", "_d", "District", "Round_Add"]]


def hit(frame, k, start, win=10):
    if frame is None or frame.empty:
        return 0, 0
    f = frame[(frame["_k"] == k) & ((frame["_d"] - start).abs().dt.days <= win)]
    return len(f), f["District"].nunique()


def trace(country, root, files_dir, b, since, led, rep_sheets):
    today = pd.Timestamp.today().normalize()
    sp = first_existing([root.parent.parent / "inputs/scope_.csv", REPOS / "scope/data/scope_.csv", HERE / "scope_.csv"])
    if sp is None:
        print("trace: scope_.csv not found (give nothing: it is looked for in the Operations Center inputs and in the scope repository)")
        return
    S = pd.read_csv(sp, dtype=str, encoding="utf-8", encoding_errors="replace",
                    usecols=lambda c: c in ("country", "response", "roundNumber", "round_start_date", "round_on_hold", "campaign_on_hold", "district"))
    S = S[S["country"].astype(str).str.contains(country, case=False, na=False)].copy()
    S["_start"] = pd.to_datetime(S["round_start_date"], errors="coerce")
    S = S[S["_start"] >= pd.Timestamp(since)]
    if S.empty:
        print("trace: no scope round for '%s' from %s" % (country, since))
        return
    R = S.groupby(["response", "roundNumber", "_start"], dropna=False).agg(
        planned=("district", "nunique"), hold=("round_on_hold", lambda s: (s.astype(str).str.upper() == "TRUE").any())).reset_index().sort_values("_start")
    # the stages
    live = None
    bld = latest_build(root)
    if bld:
        try:
            live = admin_keys(pd.read_excel(bld[1], usecols=lambda c: c in ("Country", "Response", "Round_Add", "SIA_date", "District")), country)
        except Exception as e:                          # noqa: BLE001
            print("trace: the latest build could not be read (%s)" % str(e)[:80])
    dash = None
    dp = first_existing([REPOS / "AFRO-Dash/input/AFRO_admin_data.rds"])
    if dp is not None:
        try:
            import pyreadr
            dash = admin_keys(pyreadr.read_r(str(dp))[None], country)
        except Exception as e:                          # noqa: BLE001
            print("trace: AFRO-Dash input not read (%s)" % str(e)[:80])
    pend = {}
    pr = root / "pending_register.json"
    if pr.is_file():
        try:
            pend = json.loads(pr.read_text(encoding="utf-8")).get("rounds", {})
        except Exception:                               # noqa: BLE001
            pend = {}
    # the files received for the country, and the round each one is about
    fl = []
    for h, e in led.items():
        if not e.get("present", True) or e.get("superseded"):
            continue
        if country.lower() not in ((e.get("country_folder") or "") + " " + e.get("path", "") + " " + str(e.get("countries") or "")).lower():
            continue
        dates = []
        cvs = rep_sheets.get("Campaigns_vs_lookup")
        if cvs is not None and len(cvs):
            for d in cvs[cvs["File"] == e["name"]]["SIA_date"]:
                dd = pd.to_datetime(d, errors="coerce")
                if not pd.isna(dd):
                    dates.append(dd)
        if not dates and files_dir and (files_dir / e.get("path", "")).is_file():
            K, _ = read_keys(files_dir / e["path"])
            if K is not None and "SIA_date" in K.columns:
                for v in K["SIA_date"].dropna().unique():
                    t = b.parse_sia_text(v) if (b and isinstance(v, str)) else pd.to_datetime(v, errors="coerce")
                    if not pd.isna(t):
                        dates.append(pd.Timestamp(t))
        fl.append((e, dates))
    print("=" * 100)
    print("TRACE %s | scope rounds from %s | live = %s | dashboard input = %s\n" %
          (country.upper(), since, ("build v%d" % bld[0]) if bld else "not found", "read" if dash is not None else "not read (pip install pyreadr)"))
    print("%-28s %-6s %-11s %7s | %-13s | %-13s | %s" % ("campaign", "round", "start", "planned", "live rows/dist", "dash rows/dist", "verdict"))
    for _, r in R.iterrows():
        k, st = rkey(r["response"]), r["_start"]
        lr, ld = hit(live, k, st)
        dr, dd = hit(dash, k, st)
        mine = [(e, d) for e, d in fl if any(abs((x - st).days) <= 10 for x in d)]
        if st > today:
            v = "not started yet"
        elif lr and dr:
            v = "OK in the live file and in AFRO-Dash" + ("" if ld >= 0.9 * r["planned"] else "; PARTIAL: %d of %d planned districts" % (ld, r["planned"]))
        elif lr:
            v = "in the live file, NOT in AFRO-Dash/input: refresh the dashboard input"
        else:
            v = "NOT in the live file"
        if r["hold"]:
            v += " | round ON HOLD in the scope"
        print("%-28s %-6s %-11s %7s | %5d / %-5d | %5d / %-5d | %s" % (str(r["response"])[:28], r["roundNumber"], str(st)[:10], r["planned"], lr, ld, dr, dd, v))
        if not lr and st <= today:
            if mine:
                for e, d in mine:
                    cause = "; ".join("%s -> %s" % (c, f) for c, f in explain(e.get("why")))[:420]
                    print("     file received: %s (first seen %s, status %s, rows read %s used %s)\n       why: %s" %
                          (e["name"], str(e.get("first_seen", ""))[:10], e.get("status"), e.get("rows_read"), e.get("rows_used"), cause or "-"))
                    if (e.get("status") or "") == "blocked" and files_dir and (files_dir / e.get("path", "")).is_file():
                        for found, fix in diagnose(files_dir / e["path"], b, None if b is None else None):
                            if fix:
                                print("       found: %s\n         -> %s" % (found, fix))
            else:
                due = (today - st).days - 15
                pk = [p for p in pend if rkey(r["response"]) in rkey(p) and (str(r["roundNumber"]).lower() in p.lower() or ("round " + re.sub(r"\D", "", str(r["roundNumber"]))) in p.lower())]
                print("     no file received for this round (%s%s). Ask the country, or tell them if the round did not take place." %
                      ("%d day(s) after the due date (15 days after the start)" % due if due > 0 else "not yet due",
                       "; listed in the pending register since %s" % min(pend[p].get("first_flagged", "?") for p in pk) if pk else ""))
    print()


# ---------------------------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0], formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    ap.add_argument("--root", help="the submissions folder (ledger.json, Submissions_report.xlsx)")
    ap.add_argument("--files", help="the folder with the submitted files (default: submissions_in next to the root)")
    ap.add_argument("--lookup", help="lookup.xlsx")
    ap.add_argument("--engine", help="the folder of add_coadmin_columns.py")
    ap.add_argument("--country"), ap.add_argument("--file"), ap.add_argument("--since")
    ap.add_argument("--status", default="blocked,review")
    ap.add_argument("--diagnose", action="store_true")
    ap.add_argument("--trace", action="store_true", help="with --country: for each scope round, where the data was lost (live file, dashboard input, intake) and why")
    ap.add_argument("--from", dest="since_round", default="2026-01-01", help="--trace: first round start date (default 2026-01-01)")
    ap.add_argument("--xlsx")
    a = ap.parse_args()

    root = find_root(a.root)
    if not root or not (root / "ledger.json").is_file():
        sys.exit("ledger.json not found: give the submissions folder with --root")
    led = json.loads((root / "ledger.json").read_text(encoding="utf-8"))["files"]
    rep = root / "Submissions_report.xlsx"
    xl = pd.ExcelFile(rep) if rep.is_file() else None
    sh = (lambda n: xl.parse(n) if xl is not None and n in xl.sheet_names else pd.DataFrame())
    ov, lo, cv, ctl, dec = sh("Overview"), sh("Left_out"), sh("Campaigns_vs_lookup"), sh("Campaign_to_set"), sh("Decisions_needed")
    files_dir = Path(a.files) if a.files else first_existing([root.parent.parent / "submissions_in", root.parent / "submissions_in", root.parent.parent / "submissions"])

    b = load_engine(a.engine)
    lookup = None
    lp = Path(a.lookup) if a.lookup else first_existing([root.parent.parent / "inputs/lookup.xlsx", HERE / "lookup.xlsx", HERE.parent / "lookup.xlsx", REPOS / "Admin_data_coadministration/lookup.xlsx"])
    if b and lp:
        ov_p = lp.parent / "lookup_overrides.csv"
        try:
            lookup = b.load_lookup(str(lp), str(ov_p) if ov_p.is_file() else None)
        except Exception as e:                          # noqa: BLE001
            print("note: lookup not loaded (%s)" % str(e)[:80])

    if a.trace:
        if not a.country:
            sys.exit("--trace needs --country")
        trace(a.country, root, files_dir, b, a.since_round, led, {"Campaigns_vs_lookup": cv})
    want = {s.strip().lower() for s in a.status.split(",") if s.strip()}
    rows = []
    for h, e in led.items():
        if not e.get("present", True) or e.get("superseded"):
            continue
        st = (e.get("status") or "").lower()
        if want and st not in want:
            continue
        if a.file and a.file.lower() not in e.get("name", "").lower():
            continue
        c = (e.get("country_folder") or e.get("countries") or "")
        if a.country and a.country.lower() not in (c + " " + e.get("path", "")).lower():
            continue
        if a.since and str(e.get("first_seen", ""))[:10] < a.since:
            continue
        rows.append(e)
    rows.sort(key=lambda e: e.get("first_seen", ""), reverse=True)
    if not rows:
        print("no file matches (status %s)." % ",".join(sorted(want)))
        return

    table = []
    print("%d file(s)  |  submissions folder: %s\n" % (len(rows), root))
    for e in rows:
        nm = e["name"]
        print("=" * 100)
        print("%s\n  %s | first seen %s | status %s | rows read %s, used %s, left out %s | decision: %s" %
              (nm, e.get("country_folder", ""), e.get("first_seen", ""), e.get("status"), e.get("rows_read"), e.get("rows_used"), e.get("excluded"),
               e.get("decision") or "none yet"))
        why = e.get("why") or ""
        lines = explain(why)
        if not lines and e.get("status") == "blocked":
            lines = [("blocked without a stated reason", "see Submissions_report.xlsx")]
        for cause, fix in lines:
            print("  - why: %s\n      fix: %s" % (cause, fix))
            table.append({"File": nm, "Country": e.get("country_folder", ""), "First seen": e.get("first_seen", ""), "Status": e.get("status"),
                          "Why": cause, "Fix": fix})
        if len(lo):
            L = lo[lo["File"] == nm]
            if len(L):
                g = L["Reason"].astype(str).str.replace(r"\d+", "N", regex=True).value_counts()
                for rs, n in g.items():
                    print("  - lines left out: %d x %s" % (n, rs))
                    table.append({"File": nm, "Country": e.get("country_folder", ""), "First seen": e.get("first_seen", ""), "Status": e.get("status"),
                                  "Why": "%d line(s) left out: %s" % (n, rs), "Fix": ""})
        if len(cv):
            C = cv[(cv["File"] == nm) & (cv["Status"].astype(str).str.upper() != "OK")]
            for _, r in C.head(4).iterrows():
                print("  - campaign check: %s %s %s (%s lines): %s" % (r["Response"], r["Round_Add"], str(r["SIA_date"])[:10], r["Records"], r["Status"]))
        if len(dec):
            D = dec[dec["File"] == nm]
            for _, r in D.head(4).iterrows():
                print("  - needs a decision: %s -> proposed: %s" % (r["Question"], r["Proposed"]))
        if len(ctl):
            T = ctl[ctl["File"] == nm]
            for _, r in T.iterrows():
                print("  - campaign not found in the file (only if --diagnose below shows no automatic fix): lookup latest = %s\n      campaign_hints.json: %s" % (str(r["Latest_campaigns_in_lookup"])[:160], r["To_give"]))
        if a.diagnose:
            p = (files_dir / e.get("path", "")) if files_dir else None
            if p is None or not p.is_file():
                print("  - diagnose: file not found (%s)" % p)
            else:
                for found, fix in diagnose(p, b, lookup):
                    print("  * found: %s%s" % (found, ("\n      -> " + fix) if fix else ""))
                    table.append({"File": nm, "Country": e.get("country_folder", ""), "First seen": e.get("first_seen", ""), "Status": e.get("status"),
                                  "Why": "found: " + found, "Fix": fix})
        print()
    if a.xlsx:
        pd.DataFrame(table).to_excel(a.xlsx, index=False)
        print("written:", a.xlsx)


if __name__ == "__main__":
    main()
