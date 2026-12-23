"""Read NIC Ghana's quarterly market report workbooks into reference/figures.csv.  Run: python tools/build_figures.py

Each workbook (life, non-life) has one sheet per quarter since Q1 2013: insurers down the rows, items across, year to
date. The columns change over time, so they are found by their headings (COLS below), not by position. From 2020 each
sheet starts with a one-company lookup above the real table; the last heading row on the sheet is the real one.
"""
import os
import re
import sys

import openpyxl

import kitlib as K

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
B = K.Book()
REPORT = 2026
SKIP = "ratio|share|cover|inflow|net income|provision|margin|receivable|cash|ppe|equipment|payable|liabilit|contract asset|result|inv(estment)?s?\\.? ?(assets)?$|attributable|finance|other income|risk premium"
LIFE = [("universal|(unit|investment).linked", "individual_life", "P"), ("group (life|polic)", "group_life", "P"), ("^term|term assur", "individual_life", "P"), ("credit life", "credit_life", "P"),
        ("whole life|endowment", "individual_life", "P"), ("dread|critical", "individual_life", "P"), ("annuit", "annuities", "P"),
        ("disability", "individual_life", "P"), ("other approved|microinsurance|other prod", "other_life", "P"), ("funeral", "funeral", "P")]
NL = [("motor", "nl_motor", "P"), ("fire", "nl_property", "P"), ("engineering", "nl_engineering", "P"), ("marine (&|and) aviation", "nl_marine_aviation", "P"),
      ("marine", "nl_marine_aviation", "P"), ("aviation", "nl_marine_aviation", "P"), ("bond|guarantee", "nl_bonds", "P"), ("liability|indemnity", "nl_liability", "P"),
      ("travel", "nl_accident", "P"), ("work", "nl_liability", "P"), ("accident", "nl_accident", "P"), ("agric", "nl_agriculture", "P"), ("others?$|microinsurance", "nl_other", "P")]
ITEMS = [("insurance (service )?revenue", "insurance_revenue"), ("insurance services? expenses", "insurance_service_expenses"),
         ("^insurance service results?$", "insurance_service_result"),
         ("total incurred claims", "claims"), ("acquisition cash", "commission"), ("^non-attributable expenses", "management_expenses"),
         ("^gross claims incurred|gross policyholder", "gross_claims"),
         ("net claims|^claims expense|incurred claims|policy ?holders? ?benefits? ?(paid|payment)", "claims"),
         ("net (written )?premiums?( written)?|net risk", "net_premium"), ("net earned", "net_earned_premium"), ("gross ?(written )?premium|total premium", "gross_premium"),
         ("management exp", "management_expenses"), ("commission income", ""), ("comm\\w*sions? exp|commission exp|gross commissions", "commission"),
         ("investment income", "investment_income"), ("profit", "profit_after_tax"), ("total *assets", "total_assets")]


def ids(name, seg):
    n = re.sub(r"\(.*?\)", " ", name)
    n = re.sub(r"[^a-z ]", " ", n.lower())
    n = re.sub(r"\b(company|limited|ltd|gh|ghana|the|insurance|assurance|life|iife|international|co)\b", " ", n)
    n = re.sub(r"\s+", "_", n.strip())
    n = ALIAS.get((seg, n), ALIAS.get(("", n), n))
    return f"{n}_{'life' if seg == 'life' else 'general'}_gh"


ALIAS = {("", "wapic"): "coronation", ("", "sic_plc"): "sic", ("", "sanlam"): "sanlamallianz", ("", "saham"): "sanlamallianz", ("", "sanlam_allainz"): "sanlamallianz",
         ("", "sanlam_allianz_general"): "sanlamallianz", ("", "sunu_assurances"): "sunu", ("", "equity"): "sunu",
         ("life", ""): "ghanalife", ("life", "exceedlife"): "exceed", ("life", "mi"): "milife", ("life", "ut"): "milife", ("life", "gn"): "aster",
         ("life", "donewell"): "pinnacle", ("life", "metropolitan"): "emple", ("life", "union"): "ghana_union", ("non_life", "union"): "ghana_union",
         ("life", "capital_express"): "exceed", ("non_life", "glico_general"): "glico", ("non_life", "imperial_general"): "imperial", ("non_life", "industrial_general"): "igi"}
SEEN, DROPPED, BLANK, LAST = {}, [], [], (20263, [])


def column(h, seg):
    h = re.sub(r"\s+", " ", str(h)).strip()
    t = h.lower()
    for rx, m in ITEMS:
        if re.search(rx, t):
            if m == "commission" and "income" in t or re.search(r"ratio|results? from|attributable expense ratio|share", t):
                return None
            return ("Total", "TOTAL", m) if m else None
    for rx, line, _ in (LIFE if seg == "life" else NL):
        if re.search(rx, t) and not re.search("ratio|provision", t):
            return (h, line, "P")
    return None


for kind, seg, TL in (("life", "life", "total"), ("nonlife", "non_life", "nl_total")):
    path = os.path.join(ROOT, "data", "raw", f"{kind}_{REPORT}_Q3.xlsx")
    wb = openpyxl.load_workbook(path, data_only=True)
    for ws in wb:
        m = re.search(r"Q ?(\d)[, ]*(20\d\d)", ws.title)
        if not m:
            continue
        q, y = int(m[1]), int(m[2])
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        head = max(i for i, r in enumerate(rows) if sum(isinstance(c, str) and len(c.strip()) > 2 for c in r) >= 5)
        name = next(j for j in range(4) if sum(isinstance(r[j], str) and len(str(r[j])) > 8 for r in rows[head + 1:]) >= 5)
        cols = {j: column(c, seg) for j, c in enumerate(rows[head]) if j != name and isinstance(c, str) and c.strip()}
        cols = {j: c for j, c in cols.items() if c}
        if seg == "life":  # 2019-20 "net" premium is risk premium only for many insurers
            cols = {j: c for j, c in cols.items() if not c or c[2] != "net_premium"}
        if (seg, y, q) == ("life", 2021, 4):  # NIC's commission column on this sheet does not match its total or the other quarters
            cols = {j: c for j, c in cols.items() if c[2] != "commission"}
        ifrs = any(c[2] == "insurance_revenue" for c in cols.values())
        used, data, total = set(), {}, None
        for j in sorted(cols):  # one column per total item: the first wins
            k = cols[j][2]
            if k != "P" and k in used:
                cols[j] = None
            used.add(k)
        for r in rows[head + 1:]:
            nm = r[name]
            if not isinstance(nm, str) or len(nm.strip()) < 3:
                continue
            nm = re.sub(r"\s+", " ", nm).strip()
            vals = {j: float(r[j]) for j, c in cols.items() if c and j < len(r) and isinstance(r[j], (int, float)) and not isinstance(r[j], bool)}
            if re.match("total", nm, re.I):
                total = vals
                break
            data[nm] = vals
        SEEN.setdefault((seg, "cols"), {}).setdefault(tuple(sorted({(str(rows[head][j]).strip()[:40], c[1], c[2]) for j, c in cols.items() if c})), []).append(ws.title)
        pcols = [j for j, c in cols.items() if c and c[2] == "P"]
        tcol = next((j for j, c in cols.items() if c and c[2] in ("gross_premium", "insurance_revenue")), None)
        broken = False
        for nm, vals in data.items():  # classes that miss the insurer's own total by more than 5% are left out
            t, cl = vals.get(tcol), sum(vals.get(j, 0) for j in pcols)
            if pcols and t and abs(cl - t) > 0.05 * abs(t):
                DROPPED.append([seg, y, q, nm, round(cl), round(t)])
                broken = True
                for j in pcols:
                    vals.pop(j, None)
            if y * 10 + q == LAST[0] and not t:
                LAST[1].append(nm)
            if q == 4 and not t:
                BLANK.append([seg, y, nm])
        if broken and total:
            for j in pcols:
                total.pop(j, None)
        dup = [n for n in data if sum(ids(n, seg) == ids(m, seg) and any(v.values()) for m, v in data.items()) > 1 and any(data[n].values())]
        if dup:
            print("  two rows for one insurer:", ws.title, dup)
        for nm, vals in list(data.items()) + [("", total or {})]:
            cid = ids(nm, seg) if nm else "_market"
            if nm:
                SEEN.setdefault((seg, cid), {}).setdefault(nm, []).append(y * 10 + q)
            if not nm or any(vals.values()):
                for j, v in vals.items():
                    p, line, meas = cols[j]
                    if nm and v == 0 and meas != "P":
                        continue  # an empty return
                    meas = ("insurance_revenue" if ifrs else "gross_premium") if meas == "P" else meas
                    B.add(y, y, seg, cid, nm, p, TL if line == "TOTAL" else line, meas, v, f"data/raw/{kind}_{REPORT}_Q3.xlsx", ws.title,
                          f"{'Life' if seg == 'life' else 'Non-life'} market report, company data", q)
        if total:
            for j, c in cols.items():
                if c and j in total:
                    B.check(f"{seg} {y}Q{q} {c[0]} {c[2]}", sum(v.get(j, 0) for v in data.values()), total[j], 0.005)
        for nm, vals in data.items():  # classes against the insurer's own total
            t = next((vals.get(j) for j, c in cols.items() if c and c[1] == "TOTAL" and c[2] in ("gross_premium", "insurance_revenue")), None)
            cl = [vals.get(j, 0) for j, c in cols.items() if c and c[2] == "P"]
            if t and cl:
                B.check(f"{seg} {y}Q{q} {nm} classes", sum(cl), t, 0.01)

if "-v" in sys.argv:
    for k, v in SEEN.items():
        if k[1] == "cols":
            for c, s in v.items():
                print(k[0], s[0], "to", s[-1], len(s), c)
        else:
            print(k, {n: (min(q), max(q), len(q)) for n, q in v.items()})

# NIC's annual report for 2020: market premium 2010-2012 (table 2) and profit after tax by insurer 2016-2020 (tables 14, 15)
ANN = "data/raw/annual_report_2020.pdf"
for y, l, g in ((2010, 187, 271), (2011, 270, 358), (2012, 356, 495)):
    B.add(2020, y, "life", "_market", "", "Life", "total", "gross_premium", l * 1e6, ANN, 6, "Table 2 gross premium of the insurance industry")
    B.add(2020, y, "non_life", "_market", "", "Non-life", "nl_total", "gross_premium", g * 1e6, ANN, 6, "Table 2 gross premium of the insurance industry")
import subprocess
AID = {"life": {"african": "africa", "donewell": "pinnacle", "gua": "ghana_union", "gn": "aster", "metropolitan": "emple", "saham": "sanlamallianz", "exceed": "exceed", "ghana": "ghanalife",
                "beige assure": "beige_assure", "first insurance": "first", "old mutual": "old_mutual"},
       "non_life": {"gua": "ghana_union", "glico general": "glico", "nsia ghana": "nsia", "saham": "sanlamallianz"}}
AUDIT = []
for seg, page, m, tl in (("non_life", 62, "gross_premium", "nl_total"), ("life", 63, "gross_premium", "total"), ("non_life", 64, "profit_after_tax", "nl_total"), ("life", 65, "profit_after_tax", "total")):
    txt = subprocess.run(["pdftotext", "-layout", "-f", str(page), "-l", str(page), os.path.join(ROOT, ANN), "-"], capture_output=True, text=True).stdout
    rows = {}
    for l in txt.split("\n"):
        g = re.match(r"\s*(?:\d+\s+)?([A-Za-z][A-Za-z ]+?)\s+((?:(?:N-?[AS]|-?[\d,.]+)\*?\s*){5})$", l)
        if g and not re.search("grand|gogip|company|insurers|from", g[1], re.I):
            rows[g[1].strip()] = [None if v.startswith("N") else float(v.replace(",", "").strip("*")) for v in g[2].split()]
        elif re.search("reinsurers", l, re.I):
            break
    tot = next(v for k, v in rows.items() if k.lower().startswith("total"))
    rows = {k: v for k, v in rows.items() if not k.lower().startswith("total")}
    for k, y in enumerate(range(2016, 2021)):
        B.check(f"annual report 2020 {seg} {m} {y}", sum(v[k] or 0 for v in rows.values()), tot[k], 0.02, unit=2)
        for nm, v in list(rows.items()) + [("", tot)]:
            if v[k] is None:
                continue
            n = re.sub(r" life$", "", nm.lower())
            cid = "_market" if not nm else f"{AID[seg].get(n, n.replace(' ', '_'))}_{'life' if seg == 'life' else 'general'}_gh"
            if m == "profit_after_tax":
                B.add(2020, y, seg, cid, nm, "Profit after tax", tl, m, v[k] * 1e6, ANN, page, f"Table {14 if seg == 'non_life' else 15} profit after tax")
            else:
                q = next((r["value"] for r in B.rows if (r["company_id"], r["year"], r["quarter"], r["line"], r["measure"]) == (cid, y, 4, tl, m)), None)
                AUDIT.append([seg, y, cid, v[k], "" if q is None else round(q / 1e6, 1)])
import csv
for f, h, rows in (("dropped_classes", ["segment", "year", "quarter", "insurer", "sum_of_classes", "printed_total"], DROPPED), ("no_year_end_return", ["segment", "year", "insurer"], BLANK),
                   ("audited_vs_quarterly_premium_ghs_m", ["segment", "year", "company_id", "annual_report_2020", "quarterly_workbook"], AUDIT)):
    with open(os.path.join(ROOT, "reference", f + ".csv"), "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(h)
        w.writerows(rows)
B.save(os.path.join(ROOT, "reference", "figures.csv"))
