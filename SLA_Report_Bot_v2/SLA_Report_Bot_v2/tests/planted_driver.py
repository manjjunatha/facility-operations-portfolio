# A REAL driver (vendor 'SlowFix' breaches 70%, others 15%) must be found; random data must name none.
import sys, os, random, json, pandas as pd
HERE = os.path.dirname(os.path.abspath(__file__)); BOT = os.path.join(HERE, "..", "bot") if os.path.isdir(os.path.join(HERE, "..", "bot")) else os.path.join(HERE, "..")
sys.path.insert(0, BOT); import sla_bot
r = json.load(open(os.path.join(BOT, "sla_rules.json"))); os.makedirs(os.path.join(HERE, "out"), exist_ok=True)
rnd = random.Random(5); rows = []
for k in range(1500):
    who = rnd.choice(["SlowFix", "A", "B", "C", "D"]); cr = pd.Timestamp("2026-05-01") + pd.Timedelta(hours=rnd.randint(0, 4000))
    late = rnd.random() < (0.70 if who == "SlowFix" else 0.15); cl = cr + pd.Timedelta(hours=(14 * 24 + 30) if late else 24)
    rows.append({"ID": k, "Created": cr.strftime("%d/%m/%Y %H:%M"), "Closed": cl.strftime("%d/%m/%Y %H:%M"), "Status": "Closed",
                 "Priority": "P3", "Category": rnd.choice(["X", "Y", "Z"]), "Vendor": who})
p = os.path.join(HERE, "out", "F_driver.csv"); pd.DataFrame(rows).to_csv(p, index=False)
res = sla_bot.run(p, r, as_of_cli="2026-11-25", out_path=p.replace(".csv", ".xlsx"), powerbi=False)
why = [f["Finding"] for f in res["findings"] if f["Type"] == "Why"]
print("PASS real driver found" if any("SlowFix" in w for w in why) else "FAIL real driver missed")
noise = [w for w in why if "drives breaches" in w and "SlowFix" not in w]
print("PASS no false drivers" if not noise else f"FAIL false drivers: {noise}")
