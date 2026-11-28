# Keeping Company A's Customers — GCI World 2026 Final Assignment

> **A data-driven, profit-ranked customer retention proposal for an anonymous U.S. wireless telecom operator ("Company A"), built for the GCI World 2026 Winter Final Assignment.**

---

## Project Overview

This repository contains the end-to-end data analysis, machine learning pipeline, financial impact modeling, and 15-slide executive proposal for **Company A** (100,000 customer records across `Client.csv` and `Record.csv`).

Rather than targeting customers purely by raw churn probability — which wastes retention offers on low-value accounts and loyal stayers — this proposal:

1. **Corrects for 50/50 case-control oversampling** in the study dataset (`49.6%` sample churn) by reweighting to an explicitly **assumed `1.8%` monthly churn benchmark** (Duke/Teradata Churn Modeling Tournament Overview), stress-tested across `1.0%–3.0%` monthly base rates.
2. **Predicts 31–60 day departure risk** using a leakage-free 5-fold stratified cross-validation **XGBoost** classifier (`ROC-AUC = 0.7019`), identifying actionable behavioral levers via average gain feature importance.
3. **Ranks active customers by expected retention profit** (risk × margin-adjusted revenue minus offer/contact costs and stayer uptake), excluding `2,870` nearly inactive lines (≤ 5 mins/month).
4. **Designs a three-track monthly retention campaign** targeting the **Top 2,000 high-value active customers/month** with renewal-conditional `$25` offers, de-risked through a **controlled 50/50 90-day pilot** (`$89,300` budget cap).

---

## Key Results at a Glance

| Metric | Result |
| :--- | :--- |
| **Dataset Size** | `100,000` unique customers × `100` joined columns (`Client.csv` + `Record.csv`) |
| **Sample vs. Assumed Monthly Loss Rate** | `49.6%` study sample → `1.8%` assumed monthly benchmark (`~1,800` leavers/mo, `$15.1M/yr` revenue at risk) |
| **Selected Model & Score** | **XGBoost** — 5-fold CV **ROC-AUC = `0.7019`** (`70.2%`, fold range `0.6984–0.7057`) |
| **Risk Quintile Separation** | Highest-risk 20% leaves **8.5x** faster than lowest-risk (`4.04%` vs. `0.47%/mo`), capturing `~45%` of departures |
| **Monthly Target Segment** | **Top 2,000 active customers/month** (avg. bill `$184.85`, `~108` expected leavers/mo, `5.38%` precision, `6.0%` recall) |
| **Projected Annual Campaign Profit (before fee)** | **+\$114k/yr** (12-month value) to **+\$279k/yr** (18-month value) at 25% retention success |
| **Year-1 Net Profit (after `$85k` fee)** | **+\$29k** (12-month value) to **+\$194k** (18-month value); Year 2+ fee drops to `$30k/yr` |
| **Break-Even Retention Rate (at `1.8%` loss)** | **`16.1%`** (12-month value) / **`10.6%`** (18-month value) |
| **Proposed Pilot** | 90-day **50/50** test (`1,000` offered vs. `1,000` control/mo, `~161` leavers/arm), **`$89,300` max budget cap** |

---

## Visual Highlights

| Top Actionable XGBoost Drivers (Average Gain) | Actual Monthly Departure Rate by Risk Group |
| :---: | :---: |
| ![XGBoost Feature Importance](v2/charts/notebook_plot_05.png) | ![Monthly Departure Rate by Risk Group](v2/charts/notebook_plot_07.png) |

| First-Year Contract Anniversary Cliff (Months 6–24) | Expected Annual Campaign Profit by Success Rate |
| :---: | :---: |
| ![First Contract Anniversary Cliff](v2/charts/notebook_plot_03.png) | ![Expected Annual Campaign Profit](v2/charts/notebook_plot_08.png) |

---

## Repository Structure

```text
GCIFinalAssignment/
├── README.md                                        # Project documentation (this file)
├── .gitignore                                       # Ignores Office lock files, Python caches, OS metadata
├── Sample1.pptx                                     # Course reference sample deck (HomeCredit)
├── Sample2.pptx                                     # Course reference sample deck (HomeCredit)
├── Final Assignment/                                # Original course materials & earlier v1 draft
│   ├── README.docx                                  # Official GCI World 2026 assignment brief & rubric
│   ├── ENG_Company _A_ Dataset Overview.docx        # Official column dictionary for Company A
│   ├── tutorial.ipynb                               # Official GCI tutorial walkthrough
│   ├── telecom/
│   │   ├── Client.csv                               # Customer account, demographic & handset info (100k x 50)
│   │   └── Record.csv                               # Usage, billing, call quality & churn target (100k x 51)
│   ├── company_a_value_retention_poc.ipynb          # Earlier v1 PoC analysis notebook
│   └── Company_A_Smart_Retain_Executive_Deck.pptx   # Earlier v1 presentation draft
└── v2/                                              # Final v2 deliverables (submission-ready)
    ├── Company_A_Churn_Analysis_v2.ipynb            # Fully executed reproducible analysis notebook (40 cells)
    ├── Company_A_Churn_Proposal_v2.pptx             # Final 15-slide executive presentation
    ├── References_and_Checklist_v2.md               # Copy-paste Omnicampus reference list & submission checklist
    ├── charts/                                      # 8 exact PNG plots extracted from executed v2 notebook
    │   └── notebook_plot_01.png ... notebook_plot_08.png
    ├── _previews/                                   # Rendered PDF export & slide-by-slide PNG previews
    │   ├── Company_A_Churn_Proposal_v2.pdf
    │   └── slide_01.png ... slide_15.png
    └── _build/                                      # Reproducible deck-generation & audit scripts
        ├── create_v2_notebook.py                    # Programmatically generates Company_A_Churn_Analysis_v2.ipynb
        ├── build_v2_deck.py                         # Builds Company_A_Churn_Proposal_v2.pptx from notebook outputs
        ├── audit_and_render_v2.py                   # Audits slide quality/text and exports PDF + PNG previews
        ├── v2_deck_spec.json                        # Deck structure & layout specification
        └── v2_metrics.json                          # Saved modeling and financial audit metrics
```

---

## Dataset & Data Quality Findings

The two raw tables in `Final Assignment/telecom/` join 1:1 on `Customer_ID` (`100,000` rows, `100` columns):

- **`Client.csv` (`100,000 × 50`):** Customer demographics, household subscriber counts (`uniqsubs`, `actvsubs`), geographic `area`, handset price/type (`hnd_price`, `refurb_new`, `eqpdays`), and lifetime revenue/usage summaries.
- **`Record.csv` (`100,000 × 51`):** Mean monthly revenue (`rev_Mean`, `totmrc_Mean`, `ovrrev_Mean`), usage (`mou_Mean`, `change_mou`), call quality (`drop_vce_Mean`, `blck_vce_Mean`), customer tenure (`months`), and the binary `churn` target (*instance of churn between 31–60 days after observation date*).

### Key Data Audit Observations
- **No duplicates:** `0` duplicate `Customer_ID`s or rows.
- **Missingness:** 9 demographic columns have `>20%` missing values (`numbcars` `49.4%`, `dwllsize` `38.3%`, `HHstatin` `37.9%`, `ownrent` `33.7%`, `dwlltype` `31.9%`, `lor` `30.2%`, `income` `25.4%`, `adults` `23.0%`, `infobase` `22.1%`).
- **Anomalies cleaned:** `133` impossible negative phone ages (`eqpdays < 0`) set to `NaN` for in-fold median imputation; `357` missing and `5` negative monthly bills (`rev_Mean`) cleaned using `avgrev` and clipped at `0`.
- **Inactive lines filtered from outreach:** `2,870` nearly inactive lines (`mou_Mean <= 5` mins/month) identified and excluded from paid retention offers.
- **Oversampling correction:** The raw dataset contains `49,562` churners (`49.56%`) and `50,438` stayers (`50.44%`). Because Company A's true live monthly churn rate is not disclosed in the course files, we reweight the sample to an assumed **`1.8%`** monthly base rate (with Bayes prior-odds probability calibration), test **`1.0%`** and **`3.0%`** sensitivity, and verify Company A's live rate in Month 1.

---

## Methodology & Modeling Results

### 1. Behavioral EDA Insights
- **First-year contract cliff:** Sample churn jumps ~`2.3x` from **Month 9 (`28.8%`)** to **Month 11 (`65.1%`)** (`3.37%/month` adjusted), motivating proactive outreach before Month 10.
- **Device & usage warning signs:** Departing customers have older handsets (`421.5` vs. `363.9` days), sharper usage declines (`-22.8` vs. `-5.3` mins/mo), and higher departure rates when overage charges exceed `50%` of the bill (`55.3%` vs. `47.5%` at `1–15%` overage).
- **Revenue concentration:** The highest-spending `30%` of customers generate **`54.4%`** of total revenue (top `10%` alone brings `26.7%`), while monthly departure rates remain roughly flat (`~1.8%`) across spending deciles.

### 2. Feature Engineering & Model Comparison
Ten domain features are engineered strictly from pre-cutoff customer history (`eqp_tenure_ratio`, `in_anniversary_window`, `phone_near_1yr`, `usage_drop_pct`, `usage_3m_vs_6m`, `overage_share`, `bill_above_plan`, `failed_call_rate`, `dropped_family_lines`, `is_inactive_line`), yielding `108` total model features. All imputers, scalers, and one-hot encoders (`min_frequency=50`) are fit **strictly inside each fold** of 5-fold `StratifiedKFold(random_state=42)`:

| Method | 5-Fold CV ROC-AUC | Notes |
| :--- | :---: | :--- |
| Random Selection | `50.0%` (`0.5000`) | Baseline chance ranking |
| Logistic Regression (`StandardScaler` + OHE) | `65.7%` | Linear baseline |
| Random Forest (`200` trees, `max_depth=14`) | `68.3%` | Non-linear tree ensemble |
| **XGBoost (Selected)** (`400` trees, `max_depth=6`, `lr=0.05`) | **`70.2%` (`0.7019`)** | Best & most stable (`0.6984–0.7057` across folds) |

*Why ROC-AUC instead of accuracy?* At a `1.8%` monthly departure rate, predicting "everyone stays" achieves `98.2%` accuracy while catching `0%` of departing customers.

### 3. Profit-Driven Cutoff & Base-Rate Sensitivity
Customers are ranked by expected 12-month retention profit (`65%` gross margin, `$25` one-time conditional credit, `$1.50` contact cost, `30%` stayer credit uptake, `25%` expected retention success):

#### Cutoff Comparison (`1.8%` Assumed Monthly Loss, `25%` Retention Success, Before Consulting Fee)
| Monthly List Strategy | Avg. Monthly Bill | 12-Month Profit / yr | 18-Month Profit / yr |
| :--- | :---: | :---: | :---: |
| Top `1,000` active (profit-ranked) | `$212` | `+$98,663` | `+$201,551` |
| **Top `2,000` active (profit-ranked — Recommended)** | **`$185`** | **`+$114,355`** | **`+$278,727`** |
| Top `3,000` active (profit-ranked) | `$169` | `+$96,135` | `+$305,103` |
| Broad `15,000` active (profit-ranked) | `$112` | `-$516,210` | `+$31,817` |
| Pure-risk Top `2,000` (probability only) | `$50` | `-$7,625` | — |

#### Base-Rate Sensitivity at Top `2,000`/mo (`25%` Retention Success, Before `$85k` Year-1 Fee)
| Assumed Monthly Loss Rate | Expected At-Risk / mo | 12-Month Profit / yr | 18-Month Profit / yr | 12-Month Break-Even |
| :--- | :---: | :---: | :---: | :---: |
| `1.0%` (low / major-carrier) | `61.9` | `-$29,496` | `+$63,291` | `29.1%` |
| **`1.8%` (base case)** | **`107.5`** | **`+$114,355`** | **`+$278,727`** | **`16.1%`** |
| `3.0%` (higher loss) | `170.0` | `+$322,404` | `+$590,331` | `9.6%` |

### 4. Three-Track Retention Campaign & 90-Day Pilot
- **Customers with high bills (`1,608/mo`):** Help control extra overage charges + `$25` allowance increase.
- **Customers approaching contract renewal (`346/mo`):** Early outreach (days `210–299`) + `$25` renewal credit.
- **Customers with family or service issues (`46/mo`):** Service review + `$25` family credit.
- **Safeguards & 50/50 Pilot:** All offers require a 12-month renewal. Before full rollout, Company A runs a **90-day 50/50 controlled test** (`1,000` offered vs. `1,000` no-offer per month for 3 waves = `3,000` per arm, `~161` expected departures/arm) capped at **`$89,300`** (`$55,000` setup + `$7,500` 3-month analysis + `$26,800` offers/contacts) to confirm the live monthly loss rate, voluntary vs. involuntary churn split, retention lift, and absence of overage-fee cannibalization.

---

## Presentation Outline (`v2/Company_A_Churn_Proposal_v2.pptx`)

| Slide | Section | Key Focus |
| :---: | :--- | :--- |
| **1** | Title | Keeping Company A's Customers |
| **2** | Executive Summary | `$15.1M` problem, `2,000`/mo approach, `+$114k–$279k` profit, 4-step plan |
| **3** | Market Context | Saturated U.S. mobile market (`603M` connections, `98%` ownership) & `1.8%` assumed baseline |
| **4** | Sample Weighting | `49.6%` balanced study file vs. `1.8%` assumed real monthly departure rate |
| **5** | Customer Behaviour | First-year Month-11 churn cliff (`65.1%` vs. `28.8%`), handset age, data cleaning |
| **6** | Customer Value | Revenue concentration (`54.4%` from top `30%`) vs. flat churn across deciles |
| **7** | Objective & Workflow | Predict 31–60 day departures + literal sample customer rows |
| **8** | Key Churn Drivers | XGBoost 5-fold average gain feature importance tagged by actionability |
| **9** | Model Comparison | XGBoost (`70.2%` / `0.7019` ROC-AUC) vs. RF, Logistic Regression & Random; why ROC-AUC beats accuracy |
| **10** | Risk Separation | Five equal risk groups (`0.47%` to `4.04%/mo` — `8.5x` lift, `~45%` capture in top 20%) |
| **11** | Financial Impact | Unit economics funnel, base-rate sensitivity (`1.0%–3.0%`), success-rate chart (`15%–35%`), break-even |
| **12** | Campaign & Fees | Three `$25` offer tracks (`1,608` / `346` / `46`), cutoff proof, consulting fee (`$85k` Yr 1, `$30k` Yr 2+) |
| **13** | Risks & Safeguards | Stayer credits & fee cannibalization, offer refusal, involuntary churn, seasonality & drift |
| **14** | Implementation Plan | 4-step roadmap, 90-day 50/50 controlled pilot (`$89,300` cap), Month-4 go/no-go gate |
| **15** | References | Full dataset, industry reports, and peer-reviewed citations with URLs & DOIs |

---

## How to Reproduce

### Prerequisites
- **Python 3.10+**
- Core analysis libraries: `numpy`, `pandas`, `matplotlib`, `scikit-learn`, `xgboost`, `jupyter`
- Presentation build/audit libraries (optional, only if regenerating the `.pptx` / `.pdf` / slide PNGs): `python-pptx`, `Pillow`, `PyMuPDF` (`fitz`), and LibreOffice (`soffice`)

```bash
pip install numpy pandas matplotlib scikit-learn xgboost jupyter python-pptx pillow pymupdf
```

### Run the Analysis Notebook
Open and execute [`v2/Company_A_Churn_Analysis_v2.ipynb`](v2/Company_A_Churn_Analysis_v2.ipynb) top-to-bottom (it loads `../Final Assignment/telecom/Client.csv` and `Record.csv` automatically):

```bash
jupyter nbconvert --to notebook --execute --inplace v2/Company_A_Churn_Analysis_v2.ipynb
```

### Rebuild & Audit the v2 Deck (Optional)
> Note: The scripts in `v2/_build/` currently use absolute Windows paths (`V2_DIR`); update `V2_DIR` if running from another directory.

```bash
python v2/_build/create_v2_notebook.py
jupyter nbconvert --to notebook --execute --inplace v2/Company_A_Churn_Analysis_v2.ipynb
python v2/_build/build_v2_deck.py
python v2/_build/audit_and_render_v2.py
```

---

## References

1. **Company A Customer Data:** `Client.csv` (`100,000 × 50`), `Record.csv` (`100,000 × 51`), and `ENG_Company _A_ Dataset Overview.docx` (GCI World 2026 Winter course materials).
2. **Duke University / Teradata Center — Churn Modeling Tournament Overview:** Assumed `1.8%` monthly departure benchmark & 50/50 dataset sampling design — https://www.scribd.com/document/433910105/Tournament-Overview-pdf
3. **GSMA Intelligence (2025/2026):** *The Mobile Economy* — https://www.gsma.com/solutions-and-impact/connectivity-for-good/mobile-economy/
4. **CTIA (2024–2026):** *Annual Wireless Industry Survey Highlights* — https://www.ctia.org/news/2026-annual-survey-highlights
5. **Pew Research Center (2024–2026):** *Mobile Fact Sheet* — https://www.pewresearch.org/internet/fact-sheet/mobile/
6. **Federal Communications Commission (2024) & Carrier IR Filings:** *2024 Communications Marketplace Report* (https://docs.fcc.gov/public/attachments/FCC-24-136A1.pdf), AT&T IR, Verizon IR, T-Mobile IR.
7. **Neslin, S. A., Gupta, S., Kamakura, W. A., Lu, J., & Mason, C. H. (2006):** *Defection Detection: Measuring and Understanding the Predictive Accuracy of Customer Churn Models*, Journal of Marketing Research, 43(2), 204–211 — https://doi.org/10.1509/jmkr.43.2.204
8. **Ascarza, E., Iyengar, R., & Schleicher, M. (2016):** *The Perils of Proactive Churn Prevention Using Plan Recommendations: Evidence from a Field Experiment*, Journal of Marketing Research, 53(1), 46–60 — https://doi.org/10.1509/jmr.13.0483
9. **Verbeke, W., Dejaeger, K., Martens, D., Hur, J., & Baesens, B. (2012):** *New insights into churn prediction in the telecommunication sector: A profit-driven data mining approach*, European Journal of Operational Research, 218(1), 211–229 — https://doi.org/10.1016/j.ejor.2011.09.031
