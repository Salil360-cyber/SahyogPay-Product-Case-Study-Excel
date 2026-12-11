"""Answer key: redo every step the way the guide tells the learner, starting from the MESSY file."""
import pandas as pd, numpy as np, datetime as dt, math, json
raw = pd.read_excel("SahyogPay_Raw_Data.xlsx", sheet_name=None)
U0 = pd.read_pickle("U.pkl")
K = {}

# ---- Part 1: cleaning (mirrors the Excel formulas) ----
M = raw["Users_Raw"].copy()
K["raw_rows"] = len(M)
M["clean_id"] = M.user_id.astype(str).str.strip().str.replace("-", "", regex=False).str.upper()
K["ids_needing_fix"] = int((M.user_id.astype(str) != M.clean_id).sum())
cmap = raw["City_Map"].set_index("city_upper")
M["city_key"] = M.city.astype(str).str.strip().str.upper()
M["clean_city"] = M.city_key.map(cmap.clean_city); M["tier"] = M.city_key.map(cmap.tier)
K["city_not_found"] = int(M.clean_city.isna().sum())
K["city_changed"] = int((M.city != M.clean_city).sum())
def pdate(v):
    if isinstance(v, (dt.datetime, pd.Timestamp)): return pd.Timestamp(v).date()
    s = str(v)
    if s[4] == "/": return dt.date(int(s[:4]), int(s[5:7]), int(s[8:10]))
    return dt.date(int(s[6:10]), int(s[3:5]), int(s[:2]))
M["text_date"] = M.signup_date.map(lambda v: not isinstance(v, (dt.datetime, pd.Timestamp)))
K["text_dates"] = int(M.text_date.sum())
M["clean_date"] = M.signup_date.map(pdate)
K["blank_age"] = int(M.age.isna().sum() + (M.age.astype(str).str.strip() == "").sum())
M["dup_count"] = M.groupby("clean_id").cumcount() + 1
K["duplicate_rows"] = int((M.dup_count > 1).sum())
C = M[M.dup_count == 1].copy()
K["clean_rows"] = len(C)
# verify against truth
T = U0.set_index("user_id")
C = C.set_index("clean_id")
assert (C.clean_city == T.loc[C.index, "city"]).all()
assert (C.clean_date == T.loc[C.index, "signup"]).all()
C["month"] = C.clean_date.map(lambda d: d.month)
K["signups_by_month"] = C.month.value_counts().sort_index().to_dict()
steps = {"Downloaded":1,"Registered":2,"Bank linked":3,"UPI PIN set":4,"First payment":5}
C["step_no"] = C.last_step_reached.map(steps)
K["funnel"] = {n: int((C.step_no >= i).sum()) for n, i in steps.items()}
K["funnel_pct_of_start"] = {n: round(v / K["funnel"]["Downloaded"] * 100, 1) for n, v in K["funnel"].items()}
K["completion_rate"] = round(K["funnel"]["First payment"] / len(C) * 100, 1)
K["tier_completion"] = {t: round((g.step_no == 5).mean() * 100, 1) for t, g in C.groupby("tier")}
K["tier_counts"] = C.tier.value_counts().to_dict()
def band(a):
    if pd.isna(a) or str(a).strip() == "": return "Unknown"
    a = int(a)
    return "18-24" if a < 25 else "25-34" if a < 35 else "35-44" if a < 45 else "45+"
C["age_band"] = C.age.map(band)
K["age_band_counts"] = C.age_band.value_counts().to_dict()

# ---- Part 2: activity, MAU, retention ----
A = raw["Activity"].copy(); A["month"] = pd.to_datetime(A.month)
K["activity_rows"] = len(A)
K["mau"] = {d.strftime("%b"): int(n) for d, n in A.groupby("month").user_id.nunique().items()}
A["cohort"] = A.user_id.map(C.clean_date).map(lambda d: d.month)
A["offset"] = A.month.dt.month - A.cohort
cs = C[C.step_no == 5].groupby("month").size()
K["cohort_size_paid"] = cs.to_dict()
ret = {}
for c in [1,2,3,4]:
    row = {}
    for k in range(0, 7 - c):
        row[f"M{k}"] = round(A[(A.cohort == c) & (A.offset == k)].shape[0] / cs[c] * 100, 1)
    ret[c] = row
K["retention"] = ret
# overall M1, M2 over cohorts that have them
def overall(k):
    num = sum(A[(A.cohort == c) & (A.offset == k)].shape[0] for c in range(1, 7 - k) if c <= 4)
    den = sum(cs[c] for c in range(1, 7 - k) if c <= 4)
    return round(num / den * 100, 1)
K["overall_M1"] = overall(1); K["overall_M2"] = overall(2); K["overall_M3"] = overall(3)
first_bill = A[A.offset == 0].set_index("user_id").bills_paid > 0
paid_users = C[C.step_no == 5].index
fb = pd.Series(first_bill.reindex(paid_users).fillna(False).values, index=paid_users)
act_m1 = set(A[A.offset == 1].user_id)
eligible = [u for u in paid_users if C.loc[u, "month"] <= 5]
g = pd.DataFrame({"fb": fb.loc[eligible], "m1": [u in act_m1 for u in eligible]})
K["m1_ret_bill_payers"] = round(g[g.fb].m1.mean() * 100, 1)
K["m1_ret_non_bill"] = round(g[~g.fb].m1.mean() * 100, 1)
K["n_bill_payers_m0"] = int(g.fb.sum()); K["n_non_bill_m0"] = int((~g.fb).sum())
K["total_amount_cr"] = round(A.amount_inr.sum() / 1e7, 2)
K["avg_txn_value"] = round(A.amount_inr.sum() / A.transactions.sum(), 0)
K["amount_by_tier_avg_per_active_month"] = {t: round(v, 0) for t, v in A.assign(tier=A.user_id.map(C.tier)).groupby("tier").amount_inr.mean().items()}

# ---- Part 3: survey ----
S = raw["Survey"]
prom = (S.nps_score >= 9).sum(); det = (S.nps_score <= 6).sum(); pas = len(S) - prom - det
K["nps"] = dict(promoters=int(prom), passives=int(pas), detractors=int(det),
               pct_prom=round(prom/len(S)*100,1), pct_det=round(det/len(S)*100,1),
               nps=round((prom-det)/len(S)*100,1))
K["pain_counts"] = S.biggest_pain.value_counts().to_dict()
K["pain_avg_nps"] = {k: round(v, 2) for k, v in S.groupby("biggest_pain").nps_score.mean().items()}
K["would_use"] = S.would_use_reminders.value_counts().to_dict()

# ---- Part 4: RICE ----
F = raw["Feature_Ideas"].copy()
F["rice"] = F.reach_users_per_qtr * F.impact_0_25_to_3 * F.confidence_pct / F.effort_person_months
F["rank"] = F.rice.rank(ascending=False, method="min").astype(int)
F["moscow"] = np.select([F.rice >= 800, F.rice >= 400, F.rice >= 200], ["Must", "Should", "Could"], "Won't")
K["rice"] = F[["feature","rice","rank","moscow"]].round(1).to_dict("records")

# ---- Part 5: A/B ----
AB = raw["AB_Test"]
grp = AB.groupby("group").paid_bill_in_4_weeks.agg(["count","sum","mean"])
pc, pv = grp.loc["Control","mean"], grp.loc["Variant","mean"]
nc, nv = grp.loc["Control","count"], grp.loc["Variant","count"]
pp = (grp["sum"].sum()) / (nc + nv)
se = math.sqrt(pp*(1-pp)*(1/nc+1/nv)); z = (pv-pc)/se
p = 2*(1 - 0.5*(1+math.erf(abs(z)/math.sqrt(2))))
K["ab"] = dict(n_control=int(nc), n_variant=int(nv), conv_control=int(grp.loc["Control","sum"]),
              conv_variant=int(grp.loc["Variant","sum"]), rate_control=round(pc*100,2), rate_variant=round(pv*100,2),
              abs_lift_pts=round((pv-pc)*100,2), rel_lift_pct=round((pv/pc-1)*100,1),
              pooled=round(pp,4), z=round(z,2), p_value=float(f"{p:.2g}"))
K["ab_bills"] = {g_: int(v) for g_, v in AB.groupby("group").bills_paid.sum().items()}

# ---- Part 6: business case ----
asm = raw["Assumptions"].set_index("assumption").value
users0 = asm["Users who see reminders (month 1)"]; gr = asm["Monthly growth in eligible users"]
lift = asm["Extra bill payers from reminders"]; bpp = asm["Bills per payer per month"]
earn = asm["Bank earning per bill paid"]; build = asm["One-time build cost"]; run = asm["Monthly running cost"]
rate = asm["Annual discount rate"]
rows = []; cum = -build
for m in range(1, 13):
    elig = users0 * (1 + gr) ** (m - 1)
    extra = elig * lift
    rev = extra * bpp * earn
    net = rev - run
    cum += net
    rows.append(dict(month=m, eligible=round(elig), extra_payers=round(extra), revenue=round(rev), cost=run, net=round(net), cumulative=round(cum)))
BC = pd.DataFrame(rows)
K["bc_month1"] = rows[0]; K["bc_month12"] = rows[-1]
K["bc_total_revenue"] = int(round(sum(r["revenue"] for r in rows)))  # rounded per month vs exact may differ slightly
exact_rev = sum(users0*(1+gr)**(m-1)*lift*bpp*earn for m in range(1,13))
K["bc_total_revenue_exact"] = round(exact_rev)
K["bc_total_cost"] = int(build + run*12)
K["bc_profit_12m"] = round(exact_rev - build - run*12)
K["bc_roi_pct"] = round((exact_rev - build - run*12) / (build + run*12) * 100, 1)
cum = -build; pay = None
for m in range(1, 13):
    cum += users0*(1+gr)**(m-1)*lift*bpp*earn - run
    if pay is None and cum >= 0: pay = m
K["bc_payback_month"] = pay
mr = rate/12
npv = -build + sum((users0*(1+gr)**(m-1)*lift*bpp*earn - run)/(1+mr)**m for m in range(1,13))
K["bc_npv"] = round(npv)
K["bc_table"] = rows

# ---- Part 7: tasks ----
TK = raw["Tasks"].copy(); TK["start_date"] = pd.to_datetime(TK.start_date)
status_date = pd.Timestamp("2026-06-15")
def workday(start, n):  # Excel WORKDAY(start, n) for n>=1 from a weekday start
    d = start; c = 0
    while c < n:
        d += pd.Timedelta(days=1)
        if d.weekday() < 5: c += 1
    return d
TK["end_date"] = [workday(s, n - 1) for s, n in zip(TK.start_date, TK.work_days)]
def nwd(a, b):
    if b < a: return 0
    return int(np.busday_count(a.date(), (b + pd.Timedelta(days=1)).date()))
TK["expected"] = [min(1, max(0, nwd(s, status_date) / n)) for s, n in zip(TK.start_date, TK.work_days)]
def stat(r):
    if r.pct_complete >= 1: return "Done"
    if r.end_date < status_date: return "Late"
    if r.start_date > status_date: return "Not started"
    return "In progress"
TK["status"] = TK.apply(stat, axis=1)
def rag(r):
    if r.status == "Done": return "Green"
    if r.status == "Late": return "Red"
    if r.pct_complete < r.expected - 0.2: return "Red"
    if r.pct_complete < r.expected: return "Amber"
    return "Green"
TK["rag"] = TK.apply(rag, axis=1)
K["tasks"] = TK.assign(start_date=TK.start_date.dt.strftime("%d-%b"), end_date=TK.end_date.dt.strftime("%d-%b"), expected=TK.expected.round(2))[["task_id","task","start_date","work_days","end_date","pct_complete","expected","status","rag"]].to_dict("records")
K["status_counts"] = TK.status.value_counts().to_dict(); K["rag_counts"] = TK.rag.value_counts().to_dict()
K["project_end"] = TK.end_date.max().strftime("%d-%b-%Y")
K["overall_pct_weighted"] = round((TK.pct_complete*TK.work_days).sum()/TK.work_days.sum()*100,1)

# ---- Part 8: risks ----
RK = raw["Risks"].copy(); RK["score"] = RK.probability_1_5 * RK.impact_1_5
RK["level"] = np.select([RK.score >= 15, RK.score >= 8], ["High", "Medium"], "Low")
RK["rank"] = RK.score.rank(ascending=False, method="min").astype(int)
K["risks"] = RK[["risk_id","score","level","rank"]].to_dict("records")

json.dump(K, open("key.json","w"), indent=1, default=str)
for k, v in K.items():
    if k not in ("bc_table","tasks","risks","rice","retention"): print(k, ":", v)
print("RICE", K["rice"]); print("RET", K["retention"]); print("RISKS", K["risks"])
for t in K["tasks"]: print(t)
for r in K["bc_table"]: print(r)
