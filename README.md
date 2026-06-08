# TeleClinic Platform — Month 3 Learning Review

Candidate assessment for the **Monitoring & Evaluation Associate (Data Analyst)** role, Irembo Digital Health.
Analysis of a 3-month (Feb–Apr 2026) operational dataset from a national telemedicine platform, prepared for a Clinical Governance Committee review and a Gates Foundation reporting call.

## Repository contents

| File | What it is |
|------|------------|
| `analysis.py` | Reproducible pandas pipeline. Recomputes every figure in the report and writes `results_summary.json`. |
| `results_summary.json` | Machine-readable output of the pipeline (all metrics, equity measures, data-quality counts). |
| `dashboard.html` | One-page Clinical Governance dashboard (self-contained HTML/CSS). |
| `TeleClinic_Dashboard.png` | Screenshot of the dashboard (the Part 4 deliverable). |

## How to run

```bash
pip install pandas openpyxl
# place TeleClinic_Candidate_Dataset_Month3.xlsx in this folder
python analysis.py        # prints all metrics, writes results_summary.json
```

To regenerate the dashboard screenshot, open `dashboard.html` in a browser and capture it, or render headless with Playwright/wkhtmltoimage.

## Headline findings

- **Access is gated.** 1,200 register → 987 (82.2%) pass insurance validation → and *only validated patients can book*. The 213 who fall out are overwhelmingly uninsured (uninsured validate at 18.5% vs ~92% for insured schemes).
- **Two silent safety loops, both at ~18%.** 17.7% of uploaded lab results (62) are never reviewed by the requesting clinician; 17.6% of referrals (18) have no recorded outcome. Both fail invisibly.
- **The "join problem" is the referral open-loop**, not a broken key — all foreign keys join cleanly. 18 referrals have no authorisation outcome, spanning weeks 6–13.
- **Equity is a front-door problem, not a service problem.** Rural residents are 60% of registrants vs 83% of population (representation index 0.72); but once enrolled, rural and urban utilisation is identical (0.67 completed consults/patient).
- **Musanze** shows 6 consultations from 21 registrants, all from week 9 onward — a late-onboarding / pipeline-gap signature.

## Method notes

- All foreign keys were reconciled before any metric was computed.
- 307 null clinical fields were identified as *missing by design* (no-shows + cancellations) and excluded from quality denominators rather than treated as defects.
- Open-outcome referrals are excluded from rate/timing numerators and reported separately as a risk list.

*Dataset is synthetic, provided for assessment purposes.*
