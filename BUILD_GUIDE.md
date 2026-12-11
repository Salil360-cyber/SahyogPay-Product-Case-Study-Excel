# Build guide: Sahyog Pay product case study

Work in a copy of `data/SahyogPay_Raw_Data.xlsx`. Never edit the raw sheets; add new sheets and columns. After each part, match the **Check** numbers.

## Part 1: Clean the user data (`Users_Clean` sheet)

Add a `Steps` sheet: A2:A6 = Downloaded, Registered, Bank linked, UPI PIN set, First payment; B2:B6 = 1–5.

| Col | Header | Formula (row 2) |
| --- | --- | --- |
| A | clean_id | `=UPPER(SUBSTITUTE(TRIM(Users_Raw!A2),"-",""))` |
| B | clean_name | `=PROPER(TRIM(Users_Raw!B2))` |
| C | clean_city | `=XLOOKUP(UPPER(TRIM(Users_Raw!C2)),City_Map!A:A,City_Map!B:B,"CHECK")` |
| D | tier | `=XLOOKUP(UPPER(TRIM(Users_Raw!C2)),City_Map!A:A,City_Map!C:C,"CHECK")` |
| E | age | `=IF(Users_Raw!D2="","",Users_Raw!D2)` |
| F | age_band | `=IF(E2="","Unknown",IF(E2<25,"18-24",IF(E2<35,"25-34",IF(E2<45,"35-44","45+"))))` |
| G | clean_channel | `=IF(UPPER(TRIM(Users_Raw!E2))="IOS","iOS",PROPER(TRIM(Users_Raw!E2)))` |
| H | signup_date | `=IF(ISNUMBER(Users_Raw!F2),Users_Raw!F2,IF(MID(Users_Raw!F2,5,1)="/",DATE(LEFT(Users_Raw!F2,4),MID(Users_Raw!F2,6,2),RIGHT(Users_Raw!F2,2)),DATE(RIGHT(Users_Raw!F2,4),MID(Users_Raw!F2,4,2),LEFT(Users_Raw!F2,2))))` |
| I | signup_month | `=DATE(YEAR(H2),MONTH(H2),1)` |
| J | step_no | `=MATCH(Users_Raw!G2,Steps!$A$2:$A$6,0)` |
| K | dup_count | `=COUNTIF($A$2:A2,A2)` |
| L | keep | `=IF(K2=1,1,0)` |

**Check:** raw rows 3,050 · IDs fixed 403 (`=SUMPRODUCT(--NOT(EXACT(Users_Raw!A2:A3051,Users_Clean!A2:A3051)))`) · text dates 636 · blank ages 83 · duplicates 50 · unique users 3,000 · city not found 0.

## Part 2: Funnel

Users at step n: `=COUNTIFS(Users_Clean!$J:$J,">="&n,Users_Clean!$L:$L,1)`

**Check:** 3,000 · 2,652 · 2,118 · 1,906 · 1,641 (54.7%). Biggest loss: bank linking, 534. Tier 1/2/3 completion 54.2% / 55.9% / 53.9%. PivotTable by channel: Android 2,066 · iOS 629 · Website 305.

## Part 3: MAU and retention

`Activity_Work` (copy of Activity): F `=XLOOKUP(A2,Users_Clean!A:A,Users_Clean!I:I)`, G `=(YEAR(B2)-YEAR(F2))*12+MONTH(B2)-MONTH(F2)`.

- MAU: `=COUNTIFS(Activity_Work!$B:$B,A22)` → Jan 385 · Feb 597 · Mar 804 · Apr 927 · May 667 · Jun 509
- Cohort size: `=COUNTIFS(Users_Clean!$I:$I,A31,Users_Clean!$J:$J,5,Users_Clean!$L:$L,1)` → 385 · 411 · 441 · 404
- Retention cell: `=COUNTIFS(Activity_Work!$F:$F,$A31,Activity_Work!$G:$G,C$30)/$B31`
- Bill payers: Users_Clean M `=IF(COUNTIFS(Activity_Work!$A:$A,A2,Activity_Work!$G:$G,0,Activity_Work!$D:$D,">0")>0,1,0)`, N `=IF(COUNTIFS(Activity_Work!$A:$A,A2,Activity_Work!$G:$G,1)>0,1,0)`

**Check:** all cohorts M1 50.6% · M2 42.4% · M3 34.8%. Bill payers 736 users, 61.5% active in M1; others 905, 41.7%.

## Part 4: Survey and NPS

Promoters `=COUNTIF(Survey!C:C,">=9")`, detractors `=COUNTIF(Survey!C:C,"<=6")`, NPS `=(promoters-detractors)/600*100`.

**Check:** 198 promoters · 210 passives · 192 detractors · NPS +1 · would use reminders 58.2%. Top pain: forgot bill due dates 165 (27.5%); payment failed has the lowest average score (6.50).

## Part 5: RICE prioritisation

RICE `=C2*D2*E2/F2` · rank `=RANK.EQ(G2,$G$2:$G$9,0)` · MoSCoW `=IFS(G2>=800,"Must",G2>=400,"Should",G2>=200,"Could",TRUE,"Won't")` · top `=XLOOKUP(MAX(G2:G9),G2:G9,B2:B9)`

**Check:** Bill reminders & AutoPay 1,013.3 (Must) · Cashback 550.0 · Smart retry 525.0 · Faster app start 346.7.

## Part 6: A/B test

Conversion `=AVERAGEIFS(AB_Test!C:C,AB_Test!B:B,"Control")`; pooled `=(B3+C3)/(B2+C2)`; z `=(C4-B4)/SQRT(p*(1-p)*(1/B2+1/C2))`; p-value `=2*(1-NORM.S.DIST(ABS(z),TRUE))`.

**Check:** 381/2,000 = 19.05% vs 468/2,000 = 23.40% · lift 4.35 pts (22.8% relative) · z 3.36 · p 0.0008.

## Part 7: Business case

Month m: eligible `=Assumptions!$B$2*(1+Assumptions!$B$3)^(m-1)`, extra payers `×$B$4`, revenue `×$B$5×$B$6`, net `−$B$8`, cumulative starts at `−$B$7`. Payback `=COUNTIF(G2:G13,"<0")+1`, NPV `=NPV(Assumptions!B9/12,F2:F13)-Assumptions!B7`.

**Check:** month 1 revenue 2,15,000, cumulative −10,45,000 · payback month 7 · revenue 30,51,286 · cost 19,20,000 · ROI 58.9% · NPV 9,76,567.

## Part 8: Launch plan and risks

Status date `15-Jun-2026` in B1. End `=WORKDAY(E4,F4-1)` · expected `=MIN(1,MAX(0,NETWORKDAYS(E4,$B$1)/F4))` · status `=IF(G4>=1,"Done",IF(H4<$B$1,"Late",IF(E4>$B$1,"Not started","In progress")))` · RAG `=IF(J4="Done","Green",IF(J4="Late","Red",IF(G4<I4-0.2,"Red",IF(G4<I4,"Amber","Green"))))` · Gantt rule `=AND(P$3+6>=$E4,P$3<=$H4)`.

**Check:** 7 done · 2 in progress · 6 late · 5 not started · RAG 12 green / 7 red / 1 amber · project end 03-Aug-2026 · 63.4% done by days. Risk score `=D2*E2`: R01 AutoPay approval 16 (High, rank 1).

## Part 9: Dashboard

Link 12 KPI cells to the analysis sheets, paste the charts, add a slicer from the survey PivotTable, set landscape A4 on one page, export to PDF.
