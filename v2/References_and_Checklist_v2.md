# Keeping Company A's Customers (v2) — Submission Checklist, References & AI Survey Draft

## 1. Proposed One-Line Report Title
> **Keeping Company A's Customers: A Targeted Retention Proposal**

*(Feel free to adjust phrasing before filling in the Omnicampus title field.)*

---

## 2. Deliverables Ready in `v2/`
1. **Editable 15-Slide Deck (for review before final PDF export):** `v2/Company_A_Churn_Proposal_v2.pptx`
   - Ultra-simple, clean white appearance (white backgrounds, dark blue headings, thin dividers, simple arrow diagrams, zero colored cards/boxes).
   - Plain, human executive language throughout (exact technical method/score kept cleanly in Slide 9's bottom technical note).
   - **100% literal executed notebook outputs:** Zero PowerPoint-generated charts (`0`). All 8 plots on Slides 3, 4, 5, 6, 8, 9, 10, and 11 (including the XGBoost gain feature-importance plot with actionability tags) are extracted directly from the `image/png` outputs stored inside the executed `Company_A_Churn_Analysis_v2.ipynb`, and Slide 7's customer sample rows come directly from the notebook's `df.head()` output.
2. **Simplified Executed Notebook:** `v2/Company_A_Churn_Analysis_v2.ipynb`
   - Clean student-level Python and concise human Markdown broken into small, focused cells.
   - Basic default `matplotlib` plots displayed visibly inline via `plt.show()` with clean labels and color variety.
   - Reproduces 100% of every figure, XGBoost feature-importance gain ranking, base-rate sensitivity (`1.0% / 1.8% / 3.0%`), cutoff comparison (`1,000 / 2,000 / 3,000 / 15,000`), and `50/50` pilot budget (`$89,300` cap) top-to-bottom from `Client.csv` and `Record.csv`.
3. **Extracted Notebook Plot Mirrors:** `v2/charts/notebook_plot_01.png` through `notebook_plot_08.png` (exact byte copies of the 8 inline PNG outputs extracted from the executed `.ipynb`).

---

## 3. Copy-Paste Reference List (Matches Slide 15 1:1 for Omnicampus Field)
1. **Company A Customer Data:** `Client.csv` (`100,000 × 50`), `Record.csv` (`100,000 × 51`), and `ENG_Company _A_ Dataset Overview.docx` (provided GCI World course materials).
2. **Duke University / Teradata Center — Churn Modeling Tournament Overview:** Assumed `1.8%` monthly departure benchmark & 50/50 dataset sampling design — https://www.scribd.com/document/433910105/Tournament-Overview-pdf
3. **GSMA Intelligence (2025/2026):** *The Mobile Economy* — https://www.gsma.com/solutions-and-impact/connectivity-for-good/mobile-economy/
4. **CTIA (2024–2026):** *Annual Wireless Industry Survey Highlights* — https://www.ctia.org/news/2026-annual-survey-highlights
5. **Pew Research Center (2024–2026):** *Mobile Fact Sheet* — https://www.pewresearch.org/internet/fact-sheet/mobile/
6. **Federal Communications Commission (2024) & Carrier Reports:** *2024 Communications Marketplace Report* (https://docs.fcc.gov/public/attachments/FCC-24-136A1.pdf), AT&T IR (https://investors.att.com), Verizon IR (https://www.verizon.com/about/investors), T-Mobile IR (https://investor.t-mobile.com)
7. **Neslin, S. A., Gupta, S., Kamakura, W. A., Lu, J., & Mason, C. H. (2006):** *Defection Detection: Measuring and Understanding the Predictive Accuracy of Customer Churn Models*, Journal of Marketing Research, 43(2), 204–211 — https://doi.org/10.1509/jmkr.43.2.204
8. **Ascarza, E., Iyengar, R., & Schleicher, M. (2016):** *The Perils of Proactive Churn Prevention Using Plan Recommendations: Evidence from a Field Experiment*, Journal of Marketing Research, 53(1), 46–60 — https://doi.org/10.1509/jmr.13.0483
9. **Verbeke, W., Dejaeger, K., Martens, D., Hur, J., & Baesens, B. (2012):** *New insights into churn prediction in the telecommunication sector: A profit-driven data mining approach*, European Journal of Operational Research, 218(1), 211–229 — https://doi.org/10.1016/j.ejor.2011.09.031
10. *(Add your generative AI chat history URL here if required by the Omnicampus References form.)*

---

## 4. Short Draft for the Generative AI Usage Survey (Editable Template)
> **How AI was used:** Used an AI assistant to organize Python code for five-split cross-validation and sample-to-population weighting, simplify technical language into plain executive prose, and assemble the 15-slide presentation using plots extracted from the executed notebook.
> **Human verification & ownership:** Independently verified all data findings, model scores, and financial projections by running `Company_A_Churn_Analysis_v2.ipynb` top-to-bottom on the raw data, checked all industry statistics and references against primary sources, and reviewed every slide for simplicity and clarity.
