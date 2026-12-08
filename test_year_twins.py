"""Test of the rule year-twins (find_year_typo_twins) on small synthetic data.   python test_year_twins.py"""
import sys, pandas as pd, numpy as np
sys.path.insert(0, ".")
import add_coadmin_columns as m

FAILS = []


def ok(c, label):
    print(("PASS " if c else "FAIL ") + label)
    if not c:
        FAILS.append(label)


def row(dist, date, tot, pop=1000, resp="NIE-2026-01-SNID_bOPV-nOPV", rnd="Rnd1", vt="nOPV2 & bOPV", prov="KANO"):
    return {"Country": "NIGERIA", "Province": prov, "District": dist, "Response": resp, "Round_Add": rnd, "Vaccine_type": vt,
            "SIA_date": pd.Timestamp(date), "TotalNbrVaccPolio": tot, "PopPolio": pop}


rows = [row("A", "2025-03-01", 100), row("A", "2026-03-07", 100),            # twin: 0 is removed
        row("B", "2025-03-01", 100), row("B", "2026-03-07", 150),            # other figure: kept
        row("C", "2025-03-01", 100),                                         # no twin: kept
        row("D", "2025-03-01", 100, pop=1000), row("D", "2026-03-07", 100, pop=2000),   # other population: kept
        row("E", "2025-03-01", 100), row("E", "2026-03-07", 100, rnd="Rnd2"),           # other round: kept
        row("F", "2022-11-25", 50, resp="BFA-2023-05-01_nOPV"),             # early without twin (the Burkina case): kept
        row("G", "2025-03-01", 100), row("G", "2026-03-07", 100), row("G", "2026-03-08", 100),   # two twins: not certain, kept
        row("H", "2026-03-07", 80), row("H", "2026-03-07", 80),             # same year: never touched here
        row("I", "2025-03-01", 0), row("I", "2026-03-07", 0)]               # zero figures: kept
df = pd.DataFrame(rows)
df["_row"] = df.index + 2
drop, log = m.find_year_typo_twins(df)
ok(list(df.index[drop]) == [0], "only the earlier-dated record that has exactly one twin with the same figures is removed")
ok(len(log) == 1 and "year typo" in log["Reason"].iloc[0] and log["SIA_date"].iloc[0] == "2025-03-01", "one line in the log, with the reason and the date")
ok(set(log.columns) >= {"Original_row", "Country", "Province", "District", "SIA_date", "Round_Add", "Response", "TotalNbrVaccPolio", "Reason"}, "the log has the columns of Removed_copies")
d2, l2 = m.find_year_typo_twins(df.iloc[0:0])
ok(not d2.any() and l2.empty, "an empty frame gives nothing")
d3, _ = m.find_year_typo_twins(df.drop(columns=["PopPolio"]))
ok(list(df.index[d3]) == [0, 5], "a frame without PopPolio does not crash: the population is then not compared (rows 0 and 5)")
print("\nALL PASSED" if not FAILS else "FAILED %d" % len(FAILS))
sys.exit(1 if FAILS else 0)
