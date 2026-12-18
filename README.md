# Sahyog Pay: Product Case Study in Excel

**From a retention problem to a launch plan, in one Excel workbook.** Sahyog Pay, a bank's UPI app, gets new users but loses them. This project finds where and why they leave, picks the feature to build, proves it works, shows it pays back, and tracks the launch.

> **All data is synthetic** (made up for practice). Company, users and numbers are fictional.

![Onboarding funnel](images/01_funnel.png)

> **How this was built:** with AI assistance. AI tools (such as Claude, ChatGPT or Gemini) helped with the code, formulas, data and documentation. Author: Salil Gokhale.

## The answer in one paragraph

Only **54.7%** of 3,000 sign-ups make a first payment, and about **half of paying users leave after month one**. Users who pay a bill in their first month stay at **61.5% vs 41.7%**, and the top survey complaint is forgetting bill due dates (27.5%). Of 8 ideas, **bill reminders & AutoPay** scores highest on RICE (1,013 vs 550 next). A 4,000-user pilot lifted bill payment from **19.05% to 23.40%** (p = 0.0008). The business case pays back in **month 7** with a **58.9%** first-year ROI. The launch is behind: **6 of 20 tasks are late**, led by AutoPay integration, so the plan is to launch reminders first if partner-bank approval slips.

## What each part answers

| Part | Business question | Result | Excel skills |
| --- | --- | --- | --- |
| 1. Cleaning | Can we trust the data? | 3,050 rows → 3,000 users; 403 IDs, 636 text dates, 50 duplicates fixed | TRIM, UPPER, PROPER, SUBSTITUTE, XLOOKUP, DATE, MID, EXACT, SUMPRODUCT |
| 2. Funnel | Where do new users drop? | 54.7% reach first payment; bank linking loses 534 | COUNTIFS with `">="`, % of previous step, bar chart, PivotTable |
| 3. Retention | Who stays? | M1 50.6%, M2 42.4%, M3 34.8%; bill payers 61.5% vs 41.7% | Cohort table with COUNTIFS, date maths, colour scales |
| 4. Survey | What do users say? | NPS +1; top pain "forgot bill due dates" 27.5% | COUNTIF, AVERAGEIF, UNIQUE, SORT, PivotTable % of total |
| 5. Prioritisation | What should we build? | Bill reminders & AutoPay, RICE 1,013 (Must) | RICE formula, RANK.EQ, IFS, XLOOKUP + MAX, data bars |
| 6. A/B test | Does it work? | 19.05% → 23.40%, +4.35 pts, z = 3.36, p = 0.0008 | AVERAGEIFS, SQRT, NORM.S.DIST |
| 7. Business case | Does it pay back? | Payback month 7, ROI 58.9%, NPV ₹9.77 lakh | Inputs sheet, `$` references, growth, NPV, scenario test |
| 8. Launch plan | Are we on track? | 7 done, 6 late, 2 in progress, 5 not started; ends 03-Aug-2026 | WORKDAY, NETWORKDAYS, nested IF, Gantt with conditional formatting, Data Validation, risk heat map |
| 9. Dashboard | One page for leadership | 12 KPIs + charts + slicer | Linked KPI cards, charts, slicer, optional VBA refresh-and-PDF button |

## Charts

| | |
| --- | --- |
| ![Cohort retention](images/02_cohort_retention.png) | ![Bill payers retention](images/03_bill_payers_retention.png) |
| ![RICE](images/04_rice.png) | ![A/B test](images/05_ab_test.png) |
| ![Payback](images/06_payback.png) | ![Gantt](images/07_gantt.png) |

## Key numbers

**Retention by sign-up month** (share of first-payment users still active)

| Cohort | Users | M1 | M2 | M3 |
| --- | --- | --- | --- | --- |
| Jan-2026 | 385 | 48.3% | 39.5% | 35.3% |
| Feb-2026 | 411 | 51.3% | 39.4% | 34.3% |
| Mar-2026 | 441 | 51.0% | 45.4% | 34.9% |
| Apr-2026 | 404 | 51.5% | 44.8% | |
| **All** | | **50.6%** | **42.4%** | **34.8%** |

**Business case** (inputs in the `Assumptions` sheet)

| Item | Value |
| --- | --- |
| Eligible users at launch | 2,50,000, growing 3% a month |
| Extra bill payers (A/B lift) | 4.3% |
| Earning per bill / bills per payer | ₹10 / 2 a month |
| Build cost / running cost | ₹12,00,000 / ₹60,000 a month |
| 12-month revenue / cost / profit | ₹30,51,286 / ₹19,20,000 / ₹11,31,286 |
| ROI / payback / NPV (12% a year) | 58.9% / month 7 / ₹9,76,567 |

**Sensitivity:** at a 3.0% lift payback moves to month 11 (ROI 10.9%); at 2.0% it doesn't pay back within 12 months (ROI −26.1%). So the success metric after launch is a lift above 3%.

## Recommendation

1. **Build bill reminders & AutoPay first**: three sources agree (retention data, survey, RICE) and the pilot proves the lift.
2. **Protect the launch date**: escalate AutoPay mandate approval with the partner bank (top risk, score 16/25). If it slips, release reminders on 24 June and AutoPay in phase 2.
3. **Next feature: smart retry for failed payments**: payment-failure users are the unhappiest (average score 6.5/10).
4. **Track after launch**: lift above 3%, month-1 retention, NPS.

## Files

```
data/SahyogPay_Raw_Data.xlsx          raw, messy input (10 sheets)
excel/SahyogPay_Solved_Reference.xlsx all analysis as formulas (70,000+ formulas, zero errors)
images/                               charts used above
scripts/                              Python used to generate the synthetic data and check every number
BUILD_GUIDE.md                        step-by-step build, part by part
```

## How to use

1. Open `data/SahyogPay_Raw_Data.xlsx` and save a copy.
2. Follow [BUILD_GUIDE.md](BUILD_GUIDE.md) part by part and compare each result with the checks.
3. Open `excel/SahyogPay_Solved_Reference.xlsx` only to compare formulas. The PivotTables, slicer and VBA button named above are steps in BUILD_GUIDE.md that you build yourself in Excel; the reference file has the formulas and charts only. It was built with INDEX-MATCH so it also works in older Excel; XLOOKUP gives the same results.

## Tools

Excel (XLOOKUP, INDEX-MATCH, SUMIFS, COUNTIFS, AVERAGEIF(S), IFS, TRIM, PROPER, SUBSTITUTE, DATE, EXACT, SUMPRODUCT, RANK.EQ, UNIQUE, SORT, WORKDAY, NETWORKDAYS, NPV, NORM.S.DIST, PivotTables, conditional formatting, Data Validation, charts, slicers, VBA). Python was used only to generate the synthetic data and cross-check results.

**Author:** [Salil Gokhale](https://www.linkedin.com/in/salil-gokhale-analytics) · [GitHub](https://github.com/Salil360-cyber)
