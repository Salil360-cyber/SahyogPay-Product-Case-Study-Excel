"""Generate the raw (messy) workbook for the Sahyog Pay product case study.
All data is synthetic. Seeded so numbers are reproducible."""
import random, datetime as dt
import numpy as np, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

rng = np.random.default_rng(42); random.seed(42)

# ---------------- Users ----------------
cities = {  # clean name -> (tier, messy variants)
    "Mumbai": ("Tier 1", ["Mumbai", "mumbai", "MUMBAI", "Bombay"]),
    "Delhi": ("Tier 1", ["Delhi", "New Delhi", "delhi"]),
    "Bengaluru": ("Tier 1", ["Bengaluru", "Bangalore", "bangalore"]),
    "Pune": ("Tier 2", ["Pune", "pune", "PUNE"]),
    "Nagpur": ("Tier 2", ["Nagpur", "nagpur"]),
    "Jaipur": ("Tier 2", ["Jaipur", "jaipur "]),
    "Indore": ("Tier 2", ["Indore"]),
    "Gondia": ("Tier 3", ["Gondia", "gondia"]),
    "Nashik": ("Tier 3", ["Nashik", "Nasik"]),
    "Bhopal": ("Tier 3", ["Bhopal", "bhopal"]),
}
city_names = list(cities); city_w = np.array([16, 14, 14, 11, 8, 8, 7, 7, 8, 7], float); city_w /= city_w.sum()
first = ["Aarav","Vivaan","Aditya","Rohan","Ishaan","Kabir","Arjun","Sai","Rahul","Amit","Priya","Ananya","Diya","Sneha","Pooja","Kavya","Neha","Riya","Meera","Isha","Sanjay","Vikram","Nikhil","Tanvi","Shreya"]
last = ["Sharma","Patil","Iyer","Gupta","Deshmukh","Reddy","Khan","Joshi","Nair","Singh","Kulkarni","Mehta","Das","Rao","Verma","Pawar","Shah","Bose"]
signup_counts = {1: 700, 2: 750, 3: 800, 4: 750}
users = []; uid = 1001
for m, n in signup_counts.items():
    for _ in range(n):
        day = int(rng.integers(1, 29))
        d = dt.date(2026, m, day)
        city = rng.choice(city_names, p=city_w)
        age = int(np.clip(rng.normal(31, 8), 18, 64))
        channel = rng.choice(["Android", "iOS", "Website"], p=[0.68, 0.22, 0.10])
        # onboarding funnel: 1 Downloaded .. 5 First payment
        tier = cities[city][0]
        p = [0.88, 0.815 if tier != "Tier 3" else 0.76, 0.91, 0.875]
        step = 1
        for q in p:
            if rng.random() < q: step += 1
            else: break
        users.append(dict(user_id=f"SP{uid}", name=f"{random.choice(first)} {random.choice(last)}",
                          city=city, tier=tier, age=age, channel=channel, signup=d, step=step))
        uid += 1
U = pd.DataFrame(users)

# ---------------- Activity (only users who made a first payment) ----------------
act = []
for r in U[U.step == 5].itertuples():
    bill_first = rng.random() < 0.38           # paid a bill in first month?
    base = 0.70 if bill_first else 0.42        # retention driver
    sm = r.signup.month
    for m in range(sm, 7):
        k = m - sm
        if k == 0: active = True
        else: active = rng.random() < base * (0.80 ** (k - 1))
        if not active: continue
        tx = int(rng.integers(3, 25)) if k else int(rng.integers(1, 12))
        bills = (int(rng.integers(1, 4)) if (bill_first and (k == 0 or rng.random() < 0.8))
                 else (int(rng.integers(1, 3)) if rng.random() < 0.15 else 0))
        amt = round(float(tx * rng.uniform(180, 900)), 0)
        act.append(dict(user_id=r.user_id, month=dt.date(2026, m, 1), transactions=tx, bills_paid=bills, amount_inr=amt))
A = pd.DataFrame(act)

# ---------------- Survey ----------------
pains = ["Forgot bill due dates", "Payment failed", "Rewards not useful", "App is slow", "Hard to find features", "Too many notifications"]
pw = [0.28, 0.22, 0.15, 0.15, 0.12, 0.08]
S = []
paid_users = U[U.step == 5].user_id.tolist()
for i, u in enumerate(rng.choice(paid_users, 600, replace=False)):
    pain = rng.choice(pains, p=pw)
    base = {"Forgot bill due dates": 8.0, "Payment failed": 6.4, "Rewards not useful": 8.2,
            "App is slow": 7.0, "Hard to find features": 7.8, "Too many notifications": 8.4}[pain]
    nps = int(np.clip(round(rng.normal(base, 2.0)), 0, 10))
    S.append(dict(response_id=f"R{i+1:03d}", user_id=u, nps_score=nps, biggest_pain=pain,
                  would_use_reminders=rng.choice(["Yes", "Maybe", "No"], p=[0.58, 0.27, 0.15])))
SV = pd.DataFrame(S)

# ---------------- Feature ideas (RICE inputs) ----------------
ideas = [
    ("F1", "Bill reminders & AutoPay", 1900, 2, 0.8, 3),
    ("F2", "Smart retry for failed payments", 1500, 2, 0.7, 4),
    ("F3", "Cashback on first 3 bills", 2200, 1, 0.5, 2),
    ("F4", "Faster app start (performance)", 2600, 0.5, 0.8, 3),
    ("F5", "Spending insights page", 1200, 1, 0.5, 5),
    ("F6", "Split bills with friends", 900, 1, 0.5, 4),
    ("F7", "Redesigned home screen", 2600, 0.5, 0.5, 6),
    ("F8", "Notification settings centre", 800, 0.5, 0.8, 1),
]
FI = pd.DataFrame(ideas, columns=["idea_id", "feature", "reach_users_per_qtr", "impact_0_25_to_3", "confidence_pct", "effort_person_months"])

# ---------------- A/B test ----------------
ab = []
for i in range(4000):
    grp = "Control" if i % 2 == 0 else "Variant"
    pconv = 0.18 if grp == "Control" else 0.245
    conv = int(rng.random() < pconv)
    ab.append(dict(user_id=f"SP{9001+i}", group=grp, paid_bill_in_4_weeks=conv,
                   bills_paid=int(rng.integers(1, 4)) if conv else 0))
AB = pd.DataFrame(ab)

# ---------------- Launch tasks ----------------
T = [
 ("T01","Discovery","Analyse retention and funnel data","Salil (Analyst)","2026-04-01",5,1.0),
 ("T02","Discovery","Run user survey (600 responses)","Research","2026-04-06",8,1.0),
 ("T03","Discovery","Score feature ideas with RICE","Product Manager","2026-04-16",3,1.0),
 ("T04","Discovery","Business case and sign-off","Product Manager","2026-04-21",5,1.0),
 ("T05","Design","Write PRD for reminders & AutoPay","Product Manager","2026-04-28",5,1.0),
 ("T06","Design","Wireframes and user flow","Design","2026-05-05",6,1.0),
 ("T07","Design","Compliance review (RBI e-mandate rules)","Compliance","2026-05-11",5,0.8),
 ("T08","Build","Reminder service (backend)","Engineering","2026-05-13",12,0.7),
 ("T09","Build","AutoPay mandate integration","Engineering","2026-05-18",15,0.45),
 ("T10","Build","App screens (Android & iOS)","Engineering","2026-05-20",12,0.5),
 ("T11","Build","Analytics events and dashboard","Salil (Analyst)","2026-05-25",6,0.6),
 ("T12","Test","Pilot A/B test (4,000 users)","Product Manager","2026-05-04",20,1.0),
 ("T13","Test","UAT test cases","QA","2026-06-08",4,0.25),
 ("T14","Test","UAT execution","QA","2026-06-12",6,0.0),
 ("T15","Test","Security testing","Security","2026-06-15",5,0.0),
 ("T16","Launch","Customer support FAQ and training","Operations","2026-06-17",4,0.0),
 ("T17","Launch","Go/No-go meeting","Product Manager","2026-06-24",1,0.0),
 ("T18","Launch","Release to 10% of users","Engineering","2026-06-25",3,0.0),
 ("T19","Launch","Release to all users","Engineering","2026-06-30",2,0.0),
 ("T20","Launch","Post-launch review (30 days)","Product Manager","2026-07-31",2,0.0),
]
TK = pd.DataFrame(T, columns=["task_id","phase","task","owner","start_date","work_days","pct_complete"])
TK["start_date"] = pd.to_datetime(TK.start_date).dt.date

R = [
 ("R01","AutoPay mandate approval from partner bank is delayed","Engineering",4,4),
 ("R02","Users find reminders annoying and turn off notifications","Product Manager",3,3),
 ("R03","Compliance asks for changes to the consent screen","Compliance",3,4),
 ("R04","Reminder service fails on high-volume due dates","Engineering",2,5),
 ("R05","Not enough QA testers in June","QA",4,3),
 ("R06","Pilot result does not hold for Tier 3 users","Salil (Analyst)",2,3),
 ("R07","Support team not trained before launch","Operations",2,2),
 ("R08","Vendor cost higher than estimate","Finance",3,2),
]
RK = pd.DataFrame(R, columns=["risk_id","risk","owner","probability_1_5","impact_1_5"])

AS = [
 ("Users who see reminders (month 1)", 250000, "users", "Monthly active app users at launch (the Activity sheet is a sample of new users only)"),
 ("Monthly growth in eligible users", 0.03, "%", "Growth per month"),
 ("Extra bill payers from reminders", 0.043, "%", "Lift from the A/B test: 23.4% vs 19.05%, rounded"),
 ("Bills per payer per month", 2, "bills", "Average from the pilot"),
 ("Bank earning per bill paid", 10, "INR", "Fees + float, simple assumption"),
 ("One-time build cost", 1200000, "INR", "Engineering, design, testing"),
 ("Monthly running cost", 60000, "INR", "SMS/push, servers, support"),
 ("Annual discount rate", 0.12, "%", "For NPV"),
]
ASM = pd.DataFrame(AS, columns=["assumption","value","unit","note"])

# ---------------- Messy-up the Users table ----------------
M = U.copy()
def messy_id(s):
    r = rng.random()
    if r < 0.06: return s.lower()
    if r < 0.10: return s[:2] + "-" + s[2:]
    if r < 0.14: return " " + s + " "
    return s
M["user_id"] = M.user_id.map(messy_id)
M["name"] = [n.upper() if rng.random() < 0.08 else (n.lower() if rng.random() < 0.08 else n) for n in M.name]
M["city"] = [random.choice(cities[c][1]) for c in M.city]
def messy_date(d):
    r = rng.random()
    if r < 0.12: return d.strftime("%d-%m-%Y")       # text
    if r < 0.20: return d.strftime("%Y/%m/%d")       # text
    return d
M["signup_date"] = M.signup.map(messy_date)
M["age"] = [("" if rng.random() < 0.03 else a) for a in M.age]
M["channel"] = [c.upper() if rng.random() < 0.05 else c for c in M.channel]
stage_names = {1: "Downloaded", 2: "Registered", 3: "Bank linked", 4: "UPI PIN set", 5: "First payment"}
M["last_step_reached"] = M.step.map(stage_names)
M = M[["user_id","name","city","age","channel","signup_date","last_step_reached"]]
dups = M.sample(50, random_state=7)
M = pd.concat([M, dups]).sample(frac=1, random_state=11).reset_index(drop=True)

# ---------------- Write workbook ----------------
wb = Workbook(); hdr = Font(bold=True, color="FFFFFF"); fill = PatternFill("solid", fgColor="1F3864")
def sheet(name, df, widths=None):
    ws = wb.create_sheet(name)
    ws.append(list(df.columns))
    for c in ws[1]: c.font = hdr; c.fill = fill
    for row in df.itertuples(index=False): ws.append(list(row))
    for i, col in enumerate(df.columns, 1):
        ws.column_dimensions[get_column_letter(i)].width = max(12, min(45, len(str(col)) + 4))
    ws.freeze_panes = "A2"
    return ws
st = wb.active; st.title = "Start_Here"
lines = [
 "SAHYOG PAY: PRODUCT CASE STUDY (synthetic data for practice)",
 "",
 "Sahyog Bank's UPI app 'Sahyog Pay' gets new users, but many stop using it after the first month.",
 "Your job as product analyst / associate product manager:",
 "  1. Find where and why users drop (funnel, retention, research).",
 "  2. Pick the best feature to build (RICE prioritisation).",
 "  3. Prove it works (A/B test) and that it pays back (business case).",
 "  4. Plan and track the launch (project plan, Gantt, risks).",
 "  5. Show it all on one dashboard.",
 "",
 "SHEETS",
 "  Users_Raw      3,050 rows of messy sign-up data (Jan-Apr 2026)",
 "  City_Map       messy city spellings -> clean city and tier",
 "  Activity       monthly usage per user (Jan-Jun 2026)",
 "  Survey         600 user survey responses",
 "  Feature_Ideas  8 feature ideas with RICE inputs",
 "  AB_Test        4,000-user pilot of bill reminders",
 "  Assumptions    inputs for the business case",
 "  Tasks          launch plan tasks",
 "  Risks          launch risks",
 "",
 "Do not edit the raw sheets. Build your work in new sheets, as the guide says.",
 "All names, IDs and numbers are made up.",
]
for i, l in enumerate(lines, 1): st.cell(i, 1, l)
st["A1"].font = Font(bold=True, size=14); st.column_dimensions["A"].width = 100
ws = sheet("Users_Raw", M)
for row in ws.iter_rows(min_row=2, min_col=6, max_col=6):
    for c in row:
        if isinstance(c.value, dt.date): c.number_format = "dd-mmm-yyyy"
cm = []
for clean, (tier, vars_) in cities.items():
    for v in sorted(set(x.strip().upper() for x in vars_)): cm.append((v, clean, tier))
sheet("City_Map", pd.DataFrame(cm, columns=["city_upper","clean_city","tier"]))
ws = sheet("Activity", A)
for row in ws.iter_rows(min_row=2, min_col=2, max_col=2):
    for c in row: c.number_format = "mmm-yyyy"
sheet("Survey", SV); sheet("Feature_Ideas", FI); sheet("AB_Test", AB); sheet("Assumptions", ASM)
ws = sheet("Tasks", TK)
for row in ws.iter_rows(min_row=2, min_col=5, max_col=5):
    for c in row: c.number_format = "dd-mmm-yyyy"
for row in ws.iter_rows(min_row=2, min_col=7, max_col=7):
    for c in row: c.number_format = "0%"
sheet("Risks", RK)
wb.save("./SahyogPay_Raw_Data.xlsx")

# save clean truth for the answer key
U.to_pickle("./U.pkl"); A.to_pickle("./A.pkl")
SV.to_pickle("./SV.pkl"); FI.to_pickle("./FI.pkl")
AB.to_pickle("./AB.pkl"); TK.to_pickle("./TK.pkl")
RK.to_pickle("./RK.pkl"); ASM.to_pickle("./ASM.pkl")
M.to_pickle("./M.pkl")
print(len(M), len(U), len(A), len(SV))
