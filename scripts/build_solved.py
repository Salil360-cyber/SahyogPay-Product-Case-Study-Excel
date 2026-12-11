"""Solved reference workbook: every result is an Excel formula on the raw sheets."""
import shutil, datetime as dt
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.chart import BarChart, LineChart, Reference

SRC = "./SahyogPay_Raw_Data.xlsx"
OUT = "./SahyogPay_Solved_Reference.xlsx"
wb = load_workbook(SRC)
B = Font(bold=True); H = Font(bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor="1F3864")
IN = Font(color="0000FF")
def head(ws, row, vals):
    for i, v in enumerate(vals, 1):
        c = ws.cell(row, i, v); c.font = H; c.fill = HF
n_raw = wb["Users_Raw"].max_row      # incl header
n_act = wb["Activity"].max_row

# ---------- Users_Clean ----------
ws = wb.create_sheet("Users_Clean")
head(ws, 1, ["clean_id","clean_name","clean_city","tier","age","age_band","clean_channel","signup_date","signup_month","step_no","dup_count","keep","paid_bill_m0","active_m1"])
for r in range(2, n_raw + 1):
    R = f"Users_Raw!"
    ws[f"A{r}"] = f'=UPPER(SUBSTITUTE(TRIM(Users_Raw!A{r}),"-",""))'
    ws[f"B{r}"] = f'=PROPER(TRIM(Users_Raw!B{r}))'
    ws[f"C{r}"] = f'=IFERROR(INDEX(City_Map!$B:$B,MATCH(UPPER(TRIM(Users_Raw!C{r})),City_Map!$A:$A,0)),"CHECK")'
    ws[f"D{r}"] = f'=IFERROR(INDEX(City_Map!$C:$C,MATCH(UPPER(TRIM(Users_Raw!C{r})),City_Map!$A:$A,0)),"CHECK")'
    ws[f"E{r}"] = f'=IF(Users_Raw!D{r}="","",Users_Raw!D{r})'
    ws[f"F{r}"] = f'=IF(E{r}="","Unknown",IF(E{r}<25,"18-24",IF(E{r}<35,"25-34",IF(E{r}<45,"35-44","45+"))))'
    ws[f"G{r}"] = f'=IF(UPPER(TRIM(Users_Raw!E{r}))="IOS","iOS",PROPER(TRIM(Users_Raw!E{r})))'
    ws[f"H{r}"] = (f'=IF(ISNUMBER(Users_Raw!F{r}),Users_Raw!F{r},IF(MID(Users_Raw!F{r},5,1)="/",'
                   f'DATE(LEFT(Users_Raw!F{r},4),MID(Users_Raw!F{r},6,2),RIGHT(Users_Raw!F{r},2)),'
                   f'DATE(RIGHT(Users_Raw!F{r},4),MID(Users_Raw!F{r},4,2),LEFT(Users_Raw!F{r},2))))')
    ws[f"H{r}"].number_format = "dd-mmm-yyyy"
    ws[f"I{r}"] = f'=DATE(YEAR(H{r}),MONTH(H{r}),1)'; ws[f"I{r}"].number_format = "mmm-yyyy"
    ws[f"J{r}"] = f'=MATCH(Users_Raw!G{r},Steps!$A$2:$A$6,0)'
    ws[f"K{r}"] = f'=COUNTIF($A$2:A{r},A{r})'
    ws[f"L{r}"] = f'=IF(K{r}=1,1,0)'
    ws[f"M{r}"] = f'=IF(COUNTIFS(Activity_Work!$A:$A,A{r},Activity_Work!$G:$G,0,Activity_Work!$D:$D,">0")>0,1,0)'
    ws[f"N{r}"] = f'=IF(COUNTIFS(Activity_Work!$A:$A,A{r},Activity_Work!$G:$G,1)>0,1,0)'
st = wb.create_sheet("Steps")
head(st, 1, ["step_name","step_no"])
for i, s in enumerate(["Downloaded","Registered","Bank linked","UPI PIN set","First payment"], 2):
    st[f"A{i}"] = s; st[f"B{i}"] = i - 1

# ---------- Activity_Work ----------
aw = wb.create_sheet("Activity_Work")
head(aw, 1, ["user_id","month","transactions","bills_paid","amount_inr","cohort_month","months_since_signup"])
for r in range(2, n_act + 1):
    for col, src in zip("ABCDE", "ABCDE"):
        aw[f"{col}{r}"] = f"=Activity!{src}{r}"
    aw[f"B{r}"].number_format = "mmm-yyyy"
    aw[f"F{r}"] = f'=INDEX(Users_Clean!$I:$I,MATCH(A{r},Users_Clean!$A:$A,0))'; aw[f"F{r}"].number_format = "mmm-yyyy"
    aw[f"G{r}"] = f'=(YEAR(B{r})-YEAR(F{r}))*12+MONTH(B{r})-MONTH(F{r})'

# ---------- Analysis ----------
an = wb.create_sheet("Analysis")
an["A1"] = "1. Data cleaning checks"; an["A1"].font = B
rows = [("Raw rows", f"=COUNTA(Users_Raw!A2:A{n_raw})"),
        ("IDs that needed fixing", f'=SUMPRODUCT(--NOT(EXACT(Users_Raw!A2:A{n_raw},Users_Clean!A2:A{n_raw})))'),
        ("Text dates fixed", f'=SUMPRODUCT(--ISTEXT(Users_Raw!F2:F{n_raw}))'),
        ("Blank ages", f'=COUNTBLANK(Users_Raw!D2:D{n_raw})'),
        ("Duplicate rows", f'=COUNTIF(Users_Clean!K2:K{n_raw},">1")'),
        ("Unique users", f'=SUM(Users_Clean!L2:L{n_raw})'),
        ("City not found", f'=COUNTIF(Users_Clean!C2:C{n_raw},"CHECK")')]
for i, (k, f) in enumerate(rows, 2): an[f"A{i}"] = k; an[f"B{i}"] = f
an["A11"] = "2. Onboarding funnel"; an["A11"].font = B
head(an, 12, ["Step","Users","% of start","% of previous","Lost here"])
for i, s in enumerate(["Downloaded","Registered","Bank linked","UPI PIN set","First payment"]):
    r = 13 + i
    an[f"A{r}"] = s
    an[f"B{r}"] = f'=COUNTIFS(Users_Clean!$J:$J,">="&{i+1},Users_Clean!$L:$L,1)'
    an[f"C{r}"] = f"=B{r}/$B$13"; an[f"C{r}"].number_format = "0.0%"
    an[f"D{r}"] = "=1" if i == 0 else f"=B{r}/B{r-1}"; an[f"D{r}"].number_format = "0.0%"
    an[f"E{r}"] = 0 if i == 0 else f"=B{r-1}-B{r}"
an["A20"] = "3. Monthly active users (MAU)"; an["A20"].font = B
head(an, 21, ["Month","MAU","Transactions","Amount (INR)"])
for i in range(6):
    r = 22 + i
    an[f"A{r}"] = dt.date(2026, i + 1, 1); an[f"A{r}"].number_format = "mmm-yyyy"
    an[f"B{r}"] = f"=COUNTIFS(Activity_Work!$B:$B,A{r})"
    an[f"C{r}"] = f"=SUMIFS(Activity_Work!$C:$C,Activity_Work!$B:$B,A{r})"
    an[f"D{r}"] = f"=SUMIFS(Activity_Work!$E:$E,Activity_Work!$B:$B,A{r})"
an["A29"] = "4. Retention by sign-up cohort (% of first-payment users still active)"; an["A29"].font = B
head(an, 30, ["Cohort","Paid users","M0","M1","M2","M3","M4","M5"])
for i in range(4):
    r = 31 + i
    an[f"A{r}"] = dt.date(2026, i + 1, 1); an[f"A{r}"].number_format = "mmm-yyyy"
    an[f"B{r}"] = f"=COUNTIFS(Users_Clean!$I:$I,A{r},Users_Clean!$J:$J,5,Users_Clean!$L:$L,1)"
    for k in range(6):
        col = "CDEFGH"[k]
        an[f"{col}{r}"] = f'=IF({k}>5-{i},"",COUNTIFS(Activity_Work!$F:$F,$A{r},Activity_Work!$G:$G,{k})/$B{r})'
        an[f"{col}{r}"].number_format = "0.0%"
an["A35"] = "All cohorts"
an["C35"] = "=1"
for k, col in [(1,"D"),(2,"E"),(3,"F")]:
    last = 34 - (k - 1) if k > 2 else 34
    last = 31 + (4 - 1) - max(0, k - 2)
    an[f"{col}35"] = f'=COUNTIFS(Activity_Work!$G:$G,{k},Activity_Work!$F:$F,"<="&$A${last})/SUM($B$31:$B${last})'
    an[f"{col}35"].number_format = "0.0%"
an["A37"] = "5. Does paying a bill in month 0 keep users?"; an["A37"].font = B
head(an, 38, ["Group","Users","Active in M1","M1 retention"])
for i, (lab, v) in enumerate([("Paid a bill in M0", 1), ("No bill in M0", 0)]):
    r = 39 + i
    an[f"A{r}"] = lab
    an[f"B{r}"] = f'=COUNTIFS(Users_Clean!$J:$J,5,Users_Clean!$L:$L,1,Users_Clean!$M:$M,{v},Users_Clean!$I:$I,"<="&DATE(2026,5,1))'
    an[f"C{r}"] = f'=COUNTIFS(Users_Clean!$J:$J,5,Users_Clean!$L:$L,1,Users_Clean!$M:$M,{v},Users_Clean!$I:$I,"<="&DATE(2026,5,1),Users_Clean!$N:$N,1)'
    an[f"D{r}"] = f"=C{r}/B{r}"; an[f"D{r}"].number_format = "0.0%"
an["A42"] = "6. Survey"; an["A42"].font = B
sv = [("Responses","=COUNTA(Survey!A:A)-1"),("Promoters (9-10)",'=COUNTIF(Survey!C:C,">=9")'),
      ("Passives (7-8)",'=COUNTIFS(Survey!C:C,">=7",Survey!C:C,"<=8")'),("Detractors (0-6)",'=COUNTIF(Survey!C:C,"<=6")'),
      ("NPS","=(B44-B46)/B43*100"),("Would use reminders: Yes",'=COUNTIF(Survey!E:E,"Yes")/B43')]
for i, (k, f) in enumerate(sv, 43): an[f"A{i}"] = k; an[f"B{i}"] = f
an["B48"].number_format = "0.0%"
head(an, 50, ["Biggest pain","Responses","Share","Avg NPS score"])
pains = ["Forgot bill due dates","Payment failed","App is slow","Hard to find features","Rewards not useful","Too many notifications"]
for i, p in enumerate(pains):
    r = 51 + i
    an[f"A{r}"] = p; an[f"B{r}"] = f"=COUNTIF(Survey!D:D,A{r})"; an[f"C{r}"] = f"=B{r}/$B$43"; an[f"C{r}"].number_format = "0.0%"
    an[f"D{r}"] = f"=AVERAGEIF(Survey!D:D,A{r},Survey!C:C)"; an[f"D{r}"].number_format = "0.00"

# ---------- Prioritisation ----------
pr = wb.create_sheet("Prioritisation")
head(pr, 1, ["idea_id","feature","reach","impact","confidence","effort","RICE score","rank","MoSCoW"])
for r in range(2, 10):
    for col, src in zip("ABCDEF", "ABCDEF"): pr[f"{col}{r}"] = f"=Feature_Ideas!{src}{r}"
    pr[f"E{r}"].number_format = "0%"
    pr[f"G{r}"] = f"=C{r}*D{r}*E{r}/F{r}"; pr[f"G{r}"].number_format = "0.0"
    pr[f"H{r}"] = f"=RANK(G{r},$G$2:$G$9,0)"
    pr[f"I{r}"] = f'=IF(G{r}>=800,"Must",IF(G{r}>=400,"Should",IF(G{r}>=200,"Could","Won\'t")))'
pr["A11"] = "Top feature"; pr["B11"] = "=INDEX(B2:B9,MATCH(MAX(G2:G9),G2:G9,0))"

# ---------- AB test ----------
ab = wb.create_sheet("AB_Result")
head(ab, 1, ["Measure","Control","Variant"])
items = [("Users",'=COUNTIF(AB_Test!B:B,"Control")','=COUNTIF(AB_Test!B:B,"Variant")'),
         ("Paid a bill",'=SUMIFS(AB_Test!C:C,AB_Test!B:B,"Control")','=SUMIFS(AB_Test!C:C,AB_Test!B:B,"Variant")'),
         ("Conversion","=B3/B2","=C3/C2"),
         ("Bills paid",'=SUMIFS(AB_Test!D:D,AB_Test!B:B,"Control")','=SUMIFS(AB_Test!D:D,AB_Test!B:B,"Variant")')]
for i, (k, a, b) in enumerate(items, 2): ab[f"A{i}"] = k; ab[f"B{i}"] = a; ab[f"C{i}"] = b
ab["B4"].number_format = ab["C4"].number_format = "0.00%"
more = [("Lift (percentage points)","=(C4-B4)*100"),("Lift (relative)","=C4/B4-1"),
        ("Pooled rate","=(B3+C3)/(B2+C2)"),("z score","=(C4-B4)/SQRT(B9*(1-B9)*(1/B2+1/C2))"),
        ("p-value","=2*(1-NORMSDIST(ABS(B10)))"),("Significant at 95%?",'=IF(B11<0.05,"Yes","No")')]
for i, (k, f) in enumerate(more, 7): ab[f"A{i}"] = k; ab[f"B{i}"] = f
ab["B8"].number_format = "0.0%"; ab["B11"].number_format = "0.0000"

# ---------- Business case ----------
bc = wb.create_sheet("Business_Case")
head(bc, 1, ["Month","Eligible users","Extra bill payers","Revenue (INR)","Running cost (INR)","Net (INR)","Cumulative (INR)"])
for m in range(1, 13):
    r = m + 1
    bc[f"A{r}"] = m
    bc[f"B{r}"] = f"=Assumptions!$B$2*(1+Assumptions!$B$3)^(A{r}-1)"
    bc[f"C{r}"] = f"=B{r}*Assumptions!$B$4"
    bc[f"D{r}"] = f"=C{r}*Assumptions!$B$5*Assumptions!$B$6"
    bc[f"E{r}"] = "=Assumptions!$B$8"
    bc[f"F{r}"] = f"=D{r}-E{r}"
    bc[f"G{r}"] = "=-Assumptions!$B$7+F2" if m == 1 else f"=G{r-1}+F{r}"
    for c in "BCDEFG": bc[f"{c}{r}"].number_format = "#,##0"
summ = [("Total revenue","=SUM(D2:D13)"),("Total cost","=Assumptions!B7+SUM(E2:E13)"),
        ("12-month profit","=B15-B16"),("ROI","=B17/B16"),
        ("Payback month",'=IFERROR(MATCH(TRUE,INDEX(G2:G13>=0,0),0),"Not in 12 months")'),
        ("NPV","=NPV(Assumptions!B9/12,F2:F13)-Assumptions!B7")]
for i, (k, f) in enumerate(summ, 15): bc[f"A{i}"] = k; bc[f"B{i}"] = f
for c in ["B15","B16","B17","B20"]: bc[c].number_format = "#,##0"
bc["B18"].number_format = "0.0%"

# ---------- Launch plan ----------
lp = wb.create_sheet("Launch_Plan")
lp["A1"] = "Status date"; lp["B1"] = dt.date(2026, 6, 15); lp["B1"].number_format = "dd-mmm-yyyy"; lp["B1"].font = IN
head(lp, 3, ["task_id","phase","task","owner","start","days","end","% done","expected %","status","RAG"])
nt = wb["Tasks"].max_row
for i in range(2, nt + 1):
    r = i + 2
    for col, src in zip("ABCDEF", "ABCDEF"): lp[f"{col}{r}"] = f"=Tasks!{src}{i}"
    lp[f"E{r}"].number_format = "dd-mmm"
    lp[f"G{r}"] = f"=WORKDAY(E{r},F{r}-1)"; lp[f"G{r}"].number_format = "dd-mmm"
    lp[f"H{r}"] = f"=Tasks!G{i}"; lp[f"H{r}"].number_format = "0%"
    lp[f"I{r}"] = f"=MIN(1,MAX(0,NETWORKDAYS(E{r},$B$1)/F{r}))"; lp[f"I{r}"].number_format = "0%"
    lp[f"J{r}"] = f'=IF(H{r}>=1,"Done",IF(G{r}<$B$1,"Late",IF(E{r}>$B$1,"Not started","In progress")))'
    lp[f"K{r}"] = f'=IF(J{r}="Done","Green",IF(J{r}="Late","Red",IF(H{r}<I{r}-0.2,"Red",IF(H{r}<I{r},"Amber","Green"))))'
last = nt + 2
lp["M3"] = "Status"; lp["N3"] = "Tasks"
for i, s in enumerate(["Done","In progress","Late","Not started"], 4):
    lp[f"M{i}"] = s; lp[f"N{i}"] = f'=COUNTIF($J$4:$J${last},M{i})'
lp["M9"] = "Project end"; lp["N9"] = f"=MAX(G4:G{last})"; lp["N9"].number_format = "dd-mmm-yyyy"
lp["M10"] = "Overall % done (by days)"; lp["N10"] = f"=SUMPRODUCT(F4:F{last},H4:H{last})/SUM(F4:F{last})"; lp["N10"].number_format = "0.0%"
green = PatternFill("solid", fgColor="C6EFCE"); amber = PatternFill("solid", fgColor="FFEB9C"); red = PatternFill("solid", fgColor="FFC7CE")
rng_ = f"K4:K{last}"
lp.conditional_formatting.add(rng_, CellIsRule(operator="equal", formula=['"Green"'], fill=green))
lp.conditional_formatting.add(rng_, CellIsRule(operator="equal", formula=['"Amber"'], fill=amber))
lp.conditional_formatting.add(rng_, CellIsRule(operator="equal", formula=['"Red"'], fill=red))
# Gantt: weekly columns from P
start = dt.date(2026, 3, 30)
for w in range(19):
    c = lp.cell(3, 16 + w, start + dt.timedelta(weeks=w)); c.number_format = "dd-mmm"; c.font = H; c.fill = HF
from openpyxl.utils import get_column_letter as gl
grng = f"P4:{gl(16+18)}{last}"
lp.conditional_formatting.add(grng, FormulaRule(formula=[f"AND(P$3+6>=$E4,P$3<=$G4)"], fill=PatternFill("solid", fgColor="4472C4")))

# ---------- Risks ----------
rk = wb.create_sheet("Risk_Register")
head(rk, 1, ["risk_id","risk","owner","probability","impact","score","level","rank"])
for r in range(2, 10):
    for col, src in zip("ABCDE", "ABCDE"): rk[f"{col}{r}"] = f"=Risks!{src}{r}"
    rk[f"F{r}"] = f"=D{r}*E{r}"
    rk[f"G{r}"] = f'=IF(F{r}>=15,"High",IF(F{r}>=8,"Medium","Low"))'
    rk[f"H{r}"] = f"=RANK(F{r},$F$2:$F$9,0)"

# ---------- Dashboard ----------
db = wb.create_sheet("Dashboard", 1)
db["A1"] = "Sahyog Pay: Bill Reminders & AutoPay — product dashboard"; db["A1"].font = Font(bold=True, size=14)
kpis = [("Sign-up to first payment","=Analysis!C17","0.0%"),("Month-1 retention","=Analysis!D35","0.0%"),
        ("M1 retention, bill payers","=Analysis!D39","0.0%"),("M1 retention, others","=Analysis!D40","0.0%"),
        ("NPS","=Analysis!B47","0"),("Top feature (RICE)","=Prioritisation!B11","@"),
        ("A/B lift (pts)","=AB_Result!B7","0.00"),("A/B p-value","=AB_Result!B11","0.0000"),
        ("12-month ROI","=Business_Case!B18","0.0%"),("Payback month","=Business_Case!B19","0"),
        ("Tasks late","=Launch_Plan!N6","0"),("Top risk","=INDEX(Risk_Register!B2:B9,MATCH(1,Risk_Register!H2:H9,0))","@")]
for i, (k, f, fmt) in enumerate(kpis, 3):
    db[f"A{i}"] = k; db[f"B{i}"] = f; db[f"B{i}"].number_format = fmt; db[f"B{i}"].font = B
db.column_dimensions["A"].width = 32; db.column_dimensions["B"].width = 40
ch = BarChart(); ch.title = "Onboarding funnel"; ch.y_axis.title = "Users"
ch.add_data(Reference(an, min_col=2, min_row=12, max_row=17), titles_from_data=True)
ch.set_categories(Reference(an, min_col=1, min_row=13, max_row=17)); ch.legend = None
ch.roundedCorners = False; ch.x_axis.delete = False; ch.y_axis.delete = False
db.add_chart(ch, "D3")
lc = LineChart(); lc.title = "MAU by month"
lc.add_data(Reference(an, min_col=2, min_row=21, max_row=27), titles_from_data=True)
lc.set_categories(Reference(an, min_col=1, min_row=22, max_row=27)); lc.legend = None
lc.roundedCorners = False; lc.x_axis.delete = False; lc.y_axis.delete = False
db.add_chart(lc, "D20")
bc2 = BarChart(); bc2.title = "RICE score by feature"
bc2.add_data(Reference(pr, min_col=7, min_row=1, max_row=9), titles_from_data=True)
bc2.set_categories(Reference(pr, min_col=2, min_row=2, max_row=9)); bc2.type = "bar"; bc2.legend = None
bc2.roundedCorners = False; bc2.x_axis.delete = False; bc2.y_axis.delete = False
db.add_chart(bc2, "M3")
for w in [ws, aw, an, pr, ab, bc, lp, rk]:
    w.column_dimensions["A"].width = max(w.column_dimensions["A"].width or 10, 24)
wb.save(OUT); print("saved")
