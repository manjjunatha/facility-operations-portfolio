"""Ground-truth tests for SLA Report Bot v2. Run: python test_bot.py"""
import datetime as dt
import json
import os
import random
import subprocess
import sys
import time

import numpy as np
import pandas as pd
from openpyxl import Workbook

HERE = os.path.dirname(os.path.abspath(__file__))
BOT = os.path.join(HERE, "..")
sys.path.insert(0, BOT)
import sla_bot  # noqa: E402

OUT = os.path.join(HERE, "out")
os.makedirs(OUT, exist_ok=True)
AS_OF = pd.Timestamp("2026-11-25 23:59:59")
results = []
SEED = int(os.environ.get("SEED", "0"))


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS " if cond else "FAIL ") + name + (f"  [{detail}]" if detail else ""))


def rules(name="sla_rules.json"):
    return json.load(open(os.path.join(BOT, name), encoding="utf-8"))


def pbip_errors(kit):
    import csv, re
    bim = json.load(open(os.path.join(kit, "SLA_Dashboard.SemanticModel", "model.bim")))
    rep = json.load(open(os.path.join(kit, "SLA_Dashboard.Report", "report.json")))
    for f in ("SLA_Dashboard.pbip", "SLA_Dashboard.Report/definition.pbir", "SLA_Dashboard.SemanticModel/definition.pbism"):
        json.load(open(os.path.join(kit, f)))
    tables = {t["name"]: t for t in bim["model"]["tables"]}
    cols = {(t, c["name"]) for t, d in tables.items() for c in d["columns"]}
    meas = {(t, x["name"]) for t, d in tables.items() for x in d.get("measures", [])}
    mn = {n for _, n in meas}
    errs = []
    for t, d in tables.items():
        if next(csv.reader(open(os.path.join(kit, f"{t}.csv"), encoding="utf-8-sig"))) != [c["name"] for c in d["columns"]]:
            errs.append(f"{t} CSV header")
        for c in d["columns"]:
            if "sortByColumn" in c and (t, c["sortByColumn"]) not in cols:
                errs.append(f"{t}.{c['name']} sort")
        for x in d.get("measures", []):
            errs += [f"{x['name']}: {a}[{b}]" for a, b in re.findall(r"(\w+)\[([^\]]+)\]", x["expression"]) if (a, b) not in cols]
            errs += [f"{x['name']}: [{r}]" for r in re.findall(r"(?<![\w\]])\[([^\]]+)\]", x["expression"]) if r not in mn]
    for r in bim["model"]["relationships"]:
        errs += [f"rel {a}.{b}" for a, b in ((r["fromTable"], r["fromColumn"]), (r["toTable"], r["toColumn"])) if (a, b) not in cols]
    for s in rep["sections"]:
        for vc in s["visualContainers"]:
            sv = json.loads(vc["config"])["singleVisual"]
            q = sv.get("prototypeQuery")
            if not q:
                continue
            al = {f["Name"]: f["Entity"] for f in q["From"]}
            names = set()
            for sel in q["Select"]:
                k = "Measure" if "Measure" in sel else "Column"
                key = (al[sel[k]["Expression"]["SourceRef"]["Source"]], sel[k]["Property"])
                if key not in (meas if k == "Measure" else cols):
                    errs.append(f"visual field {key}")
                names.add(sel["Name"])
            errs += [f"queryRef {i['queryRef']}" for items in sv["projections"].values() for i in items if i["queryRef"] not in names]
    return errs


# =============================================================== TEST A: messy facilities Excel
def make_messy_excel(path, n=600, seed=1):
    rnd = random.Random(seed)
    cats = ["Plumbing", "Electrical", "Carpentry", "Housekeeping", "AC Not Cooling", "Lift Stuck", "Painting", "Network Down"]
    blocks = ["Block A", "Block B", "Admin Block", "Hostel 1", "Library"]
    staff = ["Ravi", "Suresh", "Anita", "Vendor - CoolAir", "Vendor - LiftCo"]
    pri_true = ["Critical", "High", "Medium", "Low"]
    pri_text = {"Critical": ["P1 - Critical", "1", "Critical", "URGENT", "Sev 1"],
                "High": ["P2", "High", "HIGH ", "2 - High", "Major"],
                "Medium": ["P3", "Medium", "normal", "Sev 3", "3"],
                "Low": ["P4", "low", "Minor", "4 - Low", "Lowest"]}
    tdays = {"Critical": 2, "High": 7, "Medium": 14, "Low": 21}
    truth = []
    for k in range(n):
        p = rnd.choice(pri_true)
        cr = pd.Timestamp("2026-06-01") + pd.Timedelta(minutes=rnd.randint(0, 175 * 24 * 60))
        cr = cr.floor("min")
        state = rnd.choices(["closed", "open", "hold", "cancel"], [0.78, 0.15, 0.04, 0.03])[0]
        cl = None
        if state == "closed":
            cl = (cr + pd.Timedelta(hours=rnd.expovariate(1 / (tdays[p] * 24 * 0.8)))).floor("min")
            if cl > AS_OF:
                cl = None; state = "open"
        truth.append(dict(id=f"{1001 + k}", p=p, cr=cr, cl=cl, state=state, cat=rnd.choice(cats),
                          loc=rnd.choice(blocks), who=rnd.choice(staff)))
    truth.sort(key=lambda t: (t["loc"], t["cr"]))  # groups same block together so we can merge cells

    def date_repr(ts):
        f = rnd.randint(0, 5)
        if f == 0:
            return ts.to_pydatetime()                                    # real Excel date
        if f == 1:
            return (ts - pd.Timestamp("1899-12-30")) / pd.Timedelta(days=1)  # Excel serial number
        if f == 2:
            return ts.strftime("%d/%m/%Y %H:%M")
        if f == 3:
            d = ts.day
            suf = "th" if 11 <= d <= 13 else {1: "st", 2: "nd", 3: "rd"}.get(d % 10, "th")
            return f"{d}{suf} {ts:%b %Y} at {ts:%I.%M %p}".replace("AM", "am").replace("PM", "pm")
        if f == 4:
            return ts.strftime("%Y-%m-%d %H:%M")
        return ts.strftime("%d.%m.%Y %H:%M")

    def status_repr(t):
        return {"closed": rnd.choice(["Closed", "closed ", "CLOSED - Fixed", "Resolved", "Completed"]),
                "open": rnd.choice(["Open", "In Progress", "Assigned", "open"]),
                "hold": rnd.choice(["On Hold", "On hold - awaiting parts", "Pending Vendor"]),
                "cancel": rnd.choice(["Cancelled", "Duplicate"])}[t["state"]]

    def cat_repr(c):
        return rnd.choice([c, c.upper(), c.lower(), f"  {c} ", c + ".", c.replace(" ", "  "), c + "​"])

    wb = Workbook(); ws = wb.active; ws.title = "Register"
    ws2 = wb.create_sheet("Instructions"); ws2["A1"] = "Fill one row per complaint."
    ws.append(["Facility Complaint Register - Nov 2026"]); ws.merge_cells("A1:J1")
    ws.append(["Prepared by Estates Office"]); ws.append([])
    hdr = ["Complaint No", "Date Raised", "Closed On", "Current Status", "Priority", "Nature of Complaint", "Block",
           "Attended By", "Remarks", None, "Cost (Rs)"]
    ws.append(hdr)
    rows = []
    for t in truth:
        idv = float(t["id"]) if rnd.random() < 0.3 else t["id"]
        closed_v = date_repr(t["cl"]) if t["cl"] is not None else rnd.choice([None, "N/A", "-", ""])
        rows.append([idv, date_repr(t["cr"]), closed_v, status_repr(t), rnd.choice(pri_text[t["p"]]), cat_repr(t["cat"]),
                     t["loc"], t["who"], rnd.choice(["", "ok", "#VALUE!", "NA", "replaced part"]), None, rnd.randint(0, 5000)])
    # planted problems -------------------------------------------------------
    planted = {}
    base = dict(p="Medium", cat="Plumbing", loc="Block A", who="Ravi")
    def plant(key, row, expect):
        rows.append(row); planted[key] = expect
    plant("closed_before_created", ["9001", "10/11/2026 10:00", "05/11/2026 10:00", "Closed", "P3", "Plumbing", "Block A", "Ravi", "", None, 1], "Data issue")
    plant("closed_no_date", ["9002", "10/11/2026 10:00", None, "Closed", "P3", "Plumbing", "Block A", "Ravi", "", None, 1], "Data issue")
    plant("bad_created", ["9003", "abc", None, "Open", "P3", "Plumbing", "Block A", "Ravi", "", None, 1], "Data issue")
    plant("missing_created", ["9004", None, "12/11/2026 10:00", "Closed", "P3", "Plumbing", "Block A", "Ravi", "", None, 1], "Data issue")
    plant("dup_id_diff", ["1001", "01/09/2026 10:00", "02/09/2026 10:00", "Closed", "P4", "Painting", "Library", "Anita", "", None, 1], "Excluded")
    plant("future", ["9005", "20/12/2026 10:00", None, "Open", "P3", "Plumbing", "Block A", "Ravi", "", None, 1], "Open - On Track")
    plant("unknown_prio", ["9006", "20/11/2026 10:00", "21/11/2026 10:00", "Closed", "whenever", "Plumbing", "Block A", "Ravi", "", None, 1], "Met")
    exact_dup = list(rows[5])
    # write rows with junk in between
    out_rows = []
    for i, r in enumerate(rows):
        out_rows.append(r)
        if i == 40:
            out_rows.append([None] * 11)
        if i == 200:
            out_rows.append(hdr)          # repeated header
        if i == 300:
            out_rows.append(exact_dup)    # exact duplicate row
    out_rows += [[None] * 11, ["Total", None, None, None, None, None, None, None, None, None, 999999],
                 ["Note: data extracted from CAFM on 26-Nov-2026"]]
    start = ws.max_row + 1
    for r in out_rows:
        ws.append(r)
    # merge consecutive identical Block cells (vertical merges, like hand-made registers)
    col = 7; r = start; last = ws.max_row
    while r <= last:
        v = ws.cell(r, col).value; e = r
        while e + 1 <= last and ws.cell(e + 1, col).value == v and v is not None and isinstance(ws.cell(e + 1, 2).value, (str, float, dt.datetime)) \
                and ws.cell(e + 1, 1).value not in (None, "Complaint No", "Total"):
            e += 1
        if e > r and v and v != "Block":
            for rr in range(r + 1, e + 1):
                ws.cell(rr, col).value = None
            ws.merge_cells(start_row=r, start_column=col, end_row=e, end_column=col)
        r = e + 1
    wb.save(path)
    return truth, planted, tdays


def expected_status(cr, cl, state, tgt_h, elapsed):
    if state == "cancel":
        return "Excluded", None
    if cl is not None:
        e = elapsed(cr, cl)
        return ("Met" if e <= tgt_h else "Breached"), e
    e = elapsed(cr, AS_OF)
    if state == "hold":
        return "Open - On Hold", None
    if e > tgt_h:
        return "Open - Overdue", None
    return ("Open - At Risk" if e >= 0.75 * tgt_h else "Open - On Track"), None


def test_a():
    print("\n=== TEST A: messy facilities Excel ===")
    path = os.path.join(OUT, "A_messy_register.xlsx")
    truth, planted, tdays = make_messy_excel(path, seed=1 + SEED)
    res = sla_bot.run(path, rules(), as_of_cli="2026-11-25", out_path=os.path.join(OUT, "A_report.xlsx"))
    df = res["df"].set_index("Ticket ID")
    cal = lambda a, b: (b - a).total_seconds() / 3600
    bad_status = bad_tat = bad_prio = 0
    exp_counts = {}
    for t in truth:
        es, ee = expected_status(t["cr"], t["cl"], t["state"], tdays[t["p"]] * 24, cal)
        exp_counts[es] = exp_counts.get(es, 0) + 1
        row = df.loc[t["id"]]
        if isinstance(row, pd.DataFrame):
            row = row.iloc[0]
        if row["SLA Status"] != es:
            bad_status += 1
            if bad_status <= 5:
                print("   mismatch", t["id"], es, row["SLA Status"], t, row["Created"], row["Closed"], row["Status"])
        if ee is not None and abs(row["TAT (days)"] - ee / 24) > 1e-4:
            bad_tat += 1
        if row["Priority"] != t["p"]:
            bad_prio += 1
            if bad_prio <= 5:
                print("   prio mismatch", t["id"], t["p"], row["Priority"], row["Priority (source)"])
    check("A1 every ticket's SLA status matches ground truth", bad_status == 0, f"{len(truth)} tickets, {bad_status} wrong")
    check("A2 every TAT matches to the second", bad_tat == 0, f"{bad_tat} wrong")
    check("A3 every priority decoded correctly (P1 - Critical, Sev 3, HIGH , 4 - Low ...)", bad_prio == 0, f"{bad_prio} wrong")
    for key, exp in planted.items():
        idmap = {"closed_before_created": "9001", "closed_no_date": "9002", "bad_created": "9003", "missing_created": "9004",
                 "future": "9005", "unknown_prio": "9006"}
        if key == "dup_id_diff":
            got = res["df"][res["df"]["Ticket ID"] == "1001"]["SLA Status"].tolist()
            check("A4 duplicate ID with different data -> later copy excluded", len(got) == 2 and got[1] == "Excluded", str(got))
            continue
        got = df.loc[idmap[key], "SLA Status"]
        check(f"A4 planted '{key}' -> {exp}", got == exp, got)
    issues = " | ".join(x[2] for x in res["dq"])
    for txt in ("Closed date is before created", "Status says closed but closed date is missing", "Created date unreadable",
                "Created date missing", "Duplicate ticket ID", "after the as-of date", "not recognised"):
        check(f"A5 data-quality check reported: {txt}", txt in issues)
    actions = {a: c for _, a, c, _ in res["clog"]}
    check("A6 title rows skipped", any("Title" in a for a in actions), str([a for a in actions if "Title" in a]))
    check("A6 merged cells un-merged", any("Merged" in a for a in actions))
    check("A6 blank rows removed", actions.get("Blank rows removed", 0) >= 2, str(actions.get("Blank rows removed")))
    check("A6 repeated header removed", actions.get("Repeated header rows removed", 0) == 1)
    check("A6 total row removed", actions.get("Total / summary rows removed", 0) == 1)
    check("A6 note row removed", actions.get("Stray note rows removed (only one cell filled)", 0) == 1)
    check("A6 exact duplicate removed", actions.get("Exact duplicate rows removed (identical in every column)", 0) == 1)
    check("A6 correct sheet chosen (not 'Instructions')", res["meta"]["sheet"] == "Register")
    cats = set(res["df"]["Category"].dropna())
    check("A7 category variants merged to 8 clean values", len(cats) == 8, str(sorted(cats)))
    check("A7 location filled from merged cells (no blanks)", res["df"]["Location"].isna().sum() == 0,
          str(res["df"]["Location"].isna().sum()))
    check("A8 dates read day-first", "day-first" in res["meta"]["day_first_how"], res["meta"]["day_first_how"])
    ov = res["overall"]
    met = exp_counts.get("Met", 0) + 1  # +1 planted unknown_prio Met
    br = exp_counts.get("Breached", 0)
    check("A9 overall compliance = independent calculation", abs(ov["Compliance %"] - met / (met + br)) < 1e-12,
          f"bot {ov['Compliance %']:.4%} vs truth {met / (met + br):.4%}")
    return res


# =============================================================== TEST B: ITIL CSV, business hours
def busy_hours_bruteforce(a, b, holidays):
    if b <= a:
        return 0.0
    rng = pd.date_range(a, b, freq="min", inclusive="left")
    mask = (rng.dayofweek < 5) & (rng.hour >= 9) & (rng.hour < 18) & ~rng.normalize().isin(pd.to_datetime(holidays))
    return mask.sum() / 60.0


def test_b():
    print("\n=== TEST B: ITIL CSV (semicolon, cp1252, US dates, impact x urgency, business hours) ===")
    rnd = random.Random(7 + SEED)
    hol = ["2026-10-02", "2026-11-12"]
    r = rules("sla_rules_it_servicedesk.json")
    r["clock"]["holidays"] = hol
    rp = os.path.join(OUT, "B_rules.json"); json.dump(r, open(rp, "w"), indent=2)
    tgt = {k: v for k, v in r["sla_targets_hours"].items() if not k.startswith("_")}
    rtg = {k: v for k, v in r["response_targets_hours"].items() if not k.startswith("_")}
    M = {"High|High": "Critical", "High|Medium": "High", "Medium|High": "High", "High|Low": "Medium", "Medium|Medium": "Medium",
         "Low|High": "Medium", "Medium|Low": "Low", "Low|Medium": "Low", "Low|Low": "Low"}
    lv_txt = {"High": ["1 - High", "High"], "Medium": ["2 - Medium", "Medium"], "Low": ["3 - Low", "Low"]}
    rows, truth = [], []
    for k in range(400):
        im, ur = rnd.choice(["High", "Medium", "Low"]), rnd.choice(["High", "Medium", "Low"])
        p = M[f"{im}|{ur}"]
        cr = (pd.Timestamp("2026-09-01") + pd.Timedelta(minutes=rnd.randint(0, 85 * 24 * 60))).floor("min")
        state = rnd.choices(["closed", "open", "hold"], [0.8, 0.15, 0.05])[0]
        cl = (cr + pd.Timedelta(hours=rnd.expovariate(1 / (tgt[p] * 2.2)))).floor("min") if state == "closed" else None
        if cl is not None and cl > AS_OF:
            cl, state = None, "open"
        rs = (cr + pd.Timedelta(minutes=rnd.randint(1, int(rtg[p] * 60 * 3) + 30))).floor("min")
        if cl is not None and rs > cl:
            rs = cl
        if cl is None and rs > AS_OF:
            rs = None
        st = {"closed": rnd.choice(["Resolved", "Closed"]), "open": rnd.choice(["New", "In Progress", "Assigned"]),
              "hold": rnd.choice(["Pending Customer", "On Hold"])}[state]
        fmt = lambda x: "" if x is None else x.strftime("%m/%d/%Y %I:%M %p")
        rows.append([f"INC{100000 + k}", fmt(cr), fmt(rs), fmt(cl), st, rnd.choice(lv_txt[im]), rnd.choice(lv_txt[ur]),
                     rnd.choice(["Network", "Email", "Hardware", "Software", "Access"]), rnd.choice(["Bengaluru", "Café Mysuru", "Pune"]),
                     rnd.choice(["Service Desk L1", "Network Team", "Müller Desktop Support"]), "user reported issue"])
        truth.append(dict(id=f"INC{100000 + k}", p=p, cr=cr, cl=cl, rs=rs, state=state))
    path = os.path.join(OUT, "B_itsm_export.csv")
    with open(path, "w", encoding="cp1252", newline="") as fh:
        fh.write("Number;Opened;First Response;Resolved;State;Impact;Urgency;Category;Location;Assignment group;Short description\r\n")
        for rr in rows:
            fh.write(";".join(rr) + "\r\n")
    res = sla_bot.run(path, r, as_of_cli="2026-11-25", out_path=os.path.join(OUT, "B_report.xlsx"))
    df = res["df"].set_index("Ticket ID")
    bh = lambda a, b: busy_hours_bruteforce(a, b, hol)
    bad = bad_t = bad_p = bad_r = 0
    for t in truth:
        es, ee = expected_status(t["cr"], t["cl"], t["state"], tgt[t["p"]], bh)
        row = df.loc[t["id"]]
        if row["SLA Status"] != es:
            bad += 1
            if bad <= 5:
                print("   mismatch", t, es, row["SLA Status"])
        if ee is not None and abs(row["TAT (days)"] * 9 - ee) > 1e-6:
            bad_t += 1
            if bad_t <= 3:
                print("   tat", t, ee, row["TAT (days)"] * 9)
        if row["Priority"] != t["p"]:
            bad_p += 1
        if t["rs"] is not None:
            e = bh(t["cr"], t["rs"])
            ers = "Met" if e <= rtg[t["p"]] else "Breached"
            if row["Response SLA"] != ers or abs(row["Response (hours)"] - e) > 1e-6:
                bad_r += 1
    check("B1 SLA status vs brute-force business-hours clock", bad == 0, f"{len(truth)} tickets, {bad} wrong")
    check("B2 business-hours TAT exact (minute-by-minute check)", bad_t == 0, f"{bad_t} wrong")
    check("B3 priority from impact x urgency matrix", bad_p == 0, f"{bad_p} wrong")
    check("B4 response SLA status and hours", bad_r == 0, f"{bad_r} wrong")
    check("B5 US month-first dates detected", "month-first" in res["meta"]["day_first_how"], res["meta"]["day_first_how"])
    check("B6 semicolon + cp1252 read (accents intact)", "Café Mysuru" in set(res["df"]["Location"]))
    check("B7 no data-quality errors on a clean export", sum(1 for x in res["dq"] if x[1] == "Error") == 0,
          str([x for x in res["dq"]][:3]))
    # due dates: business-hours due date must sit exactly target hours after created
    smp = res["df"].dropna(subset=["Created"]).sample(50, random_state=1)
    ok = all(abs(bh(rw["Created"], rw["Due Date"]) - rw["SLA Target (hours)"]) < 1e-6 for _, rw in smp.iterrows())
    check("B8 due dates land exactly on target business hours", ok)
    return res


# =============================================================== TEST C: regression vs v1 on a clean file
def test_c():
    print("\n=== TEST C: regression vs v1 on a clean NYC-311-shaped file ===")
    rnd = random.Random(3 + SEED)
    types = ["HEAT/HOT WATER", "PLUMBING", "PAINT/PLASTER", "ELECTRIC", "WATER LEAK", "DOOR/WINDOW", "GENERAL", "ELEVATOR"]
    rows = []
    for k in range(3000):
        cr = pd.Timestamp("2026-01-01") + pd.Timedelta(seconds=rnd.randint(0, 300 * 86400))
        cl = cr + pd.Timedelta(hours=rnd.expovariate(1 / 200)) if rnd.random() < 0.85 else None
        if cl is not None and cl > AS_OF:
            cl = None
        rows.append({"Unique Key": 60000000 + k, "Created Date": cr.strftime("%m/%d/%Y %I:%M:%S %p"),
                     "Closed Date": cl.strftime("%m/%d/%Y %I:%M:%S %p") if cl is not None else "",
                     "Agency Name": "HPD", "Complaint Type": rnd.choice(types), "Descriptor": "x",
                     "Incident Address": f"{rnd.randint(1, 60)} MAIN ST", "Borough": rnd.choice(["BRONX", "BROOKLYN", "QUEENS"]),
                     "Status": "Closed" if cl is not None else rnd.choice(["Open", "In Progress", "Assigned"]),
                     "Location": f"({40 + rnd.random():.6f}, {-73 - rnd.random():.6f})"})
    path = os.path.join(OUT, "C_nyc_shaped.csv")
    pd.DataFrame(rows).to_csv(path, index=False)
    v1 = os.path.join(HERE, "sla_bot_v1.py")
    o1 = os.path.join(OUT, "C_v1.xlsx")
    subprocess.run([sys.executable, v1, path, "--rules", os.path.join(HERE, "sla_rules_v1.json"), "--as-of", "2026-11-25",
                    "--out", o1], check=True, capture_output=True)
    d1 = pd.read_excel(o1, sheet_name="Ticket Detail", header=3)
    res = sla_bot.run(path, rules(), as_of_cli="2026-11-25", out_path=os.path.join(OUT, "C_v2.xlsx"))
    d2 = res["df"]
    a = d1.set_index(d1["Ticket ID"].astype(str))["SLA Status"]
    b = d2.set_index("Ticket ID")["SLA Status"]
    diff = (a != b.reindex(a.index)).sum()
    check("C1 v2 gives the same SLA status as v1 for every ticket", diff == 0, f"{len(a)} tickets, {diff} differ")
    p1 = d1.set_index(d1["Ticket ID"].astype(str))["Priority"]
    check("C2 same priorities as v1", (p1 != d2.set_index("Ticket ID")["Priority"].reindex(p1.index)).sum() == 0)
    check("C3 same column picks (location = Incident Address, not coordinates)",
          res["meta"]["cols"].get("location") == "Incident Address", str(res["meta"]["cols"]))


# =============================================================== TEST D: edge cases
def test_d():
    print("\n=== TEST D: edge cases ===")
    p = os.path.join(OUT, "D_tiny.csv")
    open(p, "w").write("Date,Issue,Building\n2026-11-20,Leak in washroom,Block A\n2026-11-24,Fan not working,Block B\n"
                       "2026-11-05,Fire alarm faulty,Block A\n")
    res = sla_bot.run(p, rules(), as_of_cli="2026-11-25", out_path=os.path.join(OUT, "D_tiny.xlsx"))
    s = res["df"].set_index("Category")["SLA Status"].to_dict()
    check("D1 file with only a date column: all open, scored by keyword priority",
          s == {"Leak in washroom": "Open - At Risk", "Fan not working": "Open - On Track", "Fire alarm faulty": "Open - Overdue"}, str(s))
    check("D1 ISO dates not flipped by day-first (2026-11-05 stays 5 Nov)",
          res["df"]["Created"].min() == pd.Timestamp("2026-11-05"), str(res["df"]["Created"].min()))
    p = os.path.join(OUT, "D_nodate.csv"); open(p, "w").write("Name,Issue\nA,B\nC,D\n")
    try:
        sla_bot.run(p, rules(), out_path=os.path.join(OUT, "D_nodate.xlsx")); ok = False
    except SystemExit as e:
        ok = "created" in str(e)
    check("D2 no date column -> clear message, no crash", ok)
    p = os.path.join(OUT, "D_empty.csv"); open(p, "w").write("")
    try:
        sla_bot.run(p, rules(), out_path=os.path.join(OUT, "D_empty.xlsx")); ok = False
    except SystemExit:
        ok = True
    check("D3 empty file -> clear message, no crash", ok)
    p = os.path.join(OUT, "D_ambiguous.csv")
    open(p, "w").write("Ticket,Raised On,Closed On,Status,Priority\nT1,03/04/2026,05/04/2026,Closed,High\nT2,01/02/2026,10/02/2026,Closed,P4\n")
    res = sla_bot.run(p, rules(), as_of_cli="2026-11-25", out_path=os.path.join(OUT, "D_amb.xlsx"))
    check("D4 fully ambiguous dates use ambiguous_default (day-first)",
          res["df"]["Created"].iloc[0] == pd.Timestamp("2026-04-03"), str(res["df"]["Created"].iloc[0]))
    p = os.path.join(OUT, "D_times.csv")
    open(p, "w").write("ID,Created Date,Created Time,Closed Date,Closed Time,Status,Priority\n"
                       "1,25/11/2026,09:15,25/11/2026,11:45 AM,Closed,P1\n2,24/11/2026,22:00,26/11/2026,08:00,Closed,P1\n")
    res = sla_bot.run(p, rules(), as_of_cli="2026-11-27", out_path=os.path.join(OUT, "D_times.xlsx"))
    t = res["df"]["TAT (days)"].round(6).tolist()
    check("D5 separate date + time columns combined", t == [round(2.5 / 24, 6), round(34 / 24, 6)], str(t))
    check("D5 34 h on a 48 h Critical target = Met", res["df"]["SLA Status"].tolist() == ["Met", "Met"])


# =============================================================== TEST E: workbook integrity + speed
def test_e(res_a):
    print("\n=== TEST E: workbook formulas, Power BI kit, speed ===")
    rc = subprocess.run([sys.executable, "/root/.claude/skills/synced/012d41ad-c383-4c08-bb30-21c524a27807_463e4c4b-a68d-4b6a-9065-d4cf1914a8f9/xlsx/scripts/recalc.py",
                         res_a["out"], "90"], capture_output=True, text=True)
    try:
        j = json.loads(rc.stdout)
    except ValueError:
        j = {"error": rc.stdout + rc.stderr}
    check("E1 dashboard formulas recalculate with zero errors", j.get("status") == "success", str(j)[:300])
    from openpyxl import load_workbook
    wb = load_workbook(res_a["out"], data_only=True)
    d = wb["Dashboard"]
    ov = res_a["overall"]
    check("E2 dashboard compliance formula = engine value", abs(d["B5"].value - ov["Compliance %"]) < 1e-12, f"{d['B5'].value} vs {ov['Compliance %']}")
    check("E2 dashboard Breached formula = engine value", d["J5"].value == ov["Breached"], f"{d['J5'].value} vs {ov['Breached']}")
    check("E2 dashboard RAG formula = engine RAG", d["D5"].value == res_a["rag"], f"{d['D5'].value} vs {res_a['rag']}")
    check("E3 sheet order", wb.sheetnames[:2] == ["Dashboard", "Insights"] and wb.sheetnames[-1] == "Chart Data", str(wb.sheetnames))
    check("E3 dashboard has 6 charts", len(load_workbook(res_a["out"])["Dashboard"]._charts) == 6)
    kit = res_a["powerbi"]
    need = ["Fact_Tickets.csv", "Dim_Date.csv", "Dim_Priority.csv", "Measures.dax", "PowerQuery.m", "SLA_Theme.json",
            "BUILD_DASHBOARD.md", "Insights.csv", "Drivers.csv", "Data_Quality.csv"]
    check("E4 Power BI kit complete", all(os.path.exists(os.path.join(kit, f)) for f in need), str(os.listdir(kit)))
    fact = pd.read_csv(os.path.join(kit, "Fact_Tickets.csv"))
    check("E4 Power BI fact table reproduces compliance",
          abs(fact["IsMet"].sum() / (fact["IsMet"].sum() + fact["IsBreached"].sum()) - ov["Compliance %"]) < 1e-12)
    dd = pd.read_csv(os.path.join(kit, "Dim_Date.csv"))
    created = pd.to_datetime(fact["CreatedDate"].dropna())
    check("E4 date table covers every ticket date with no gaps",
          created.min() >= pd.Timestamp(dd["Date"].min()) and created.max() <= pd.Timestamp(dd["Date"].max())
          and len(dd) == (pd.Timestamp(dd["Date"].max()) - pd.Timestamp(dd["Date"].min())).days + 1)
    json.load(open(os.path.join(kit, "SLA_Theme.json")))
    check("E4 theme JSON valid", True)
    check("E6 Power BI project: every report field, DAX reference and CSV column matches the model", not pbip_errors(kit), str(pbip_errors(kit))[:300])
    # speed
    n = 100000
    rnd = np.random.default_rng(0)
    cr = pd.Timestamp("2025-01-01") + pd.to_timedelta(rnd.integers(0, 600 * 86400, n), unit="s")
    cl = cr + pd.to_timedelta(rnd.exponential(150, n), unit="h")
    big = pd.DataFrame({"Ticket ID": np.arange(n), "Created": cr.strftime("%d/%m/%Y %H:%M"),
                        "Closed": np.where(cl < AS_OF, cl.strftime("%d/%m/%Y %H:%M"), ""),
                        "Status": np.where(cl < AS_OF, "Closed", "Open"),
                        "Priority": rnd.choice(["P1", "P2", "P3", "P4"], n), "Category": rnd.choice(list("ABCDEFGH"), n),
                        "Site": rnd.choice([f"Site {i}" for i in range(40)], n), "Engineer": rnd.choice([f"E{i}" for i in range(60)], n)})
    p = os.path.join(OUT, "E_big.csv"); big.to_csv(p, index=False)
    t0 = time.time()
    res = sla_bot.run(p, rules(), as_of_cli="2026-11-25", out_path=os.path.join(OUT, "E_big.xlsx"))
    sec = time.time() - t0
    exp = ((pd.to_datetime(big["Closed"], format="%d/%m/%Y %H:%M") - pd.to_datetime(big["Created"], format="%d/%m/%Y %H:%M"))
           .dt.total_seconds() / 86400 <= big["Priority"].map({"P1": 2, "P2": 7, "P3": 14, "P4": 21}))
    closed = big["Closed"] != ""
    truth = exp[closed].mean()
    check("E5 100,000-row file: compliance matches pandas one-liner", abs(res["overall"]["Compliance %"] - truth) < 1e-12,
          f"{res['overall']['Compliance %']:.4%} vs {truth:.4%}")
    check("E5 100,000 rows processed in under 3 minutes", sec < 180, f"{sec:.0f} s")


if __name__ == "__main__":
    ra = test_a()
    test_b()
    test_c()
    test_d()
    test_e(ra)
    n_fail = sum(1 for _, ok, _ in results if not ok)
    print(f"\n{len(results) - n_fail}/{len(results)} checks passed")
    json.dump([dict(check=a, passed=b, detail=c) for a, b, c in results], open(os.path.join(OUT, "results.json"), "w"), indent=1)
