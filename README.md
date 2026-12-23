# ODK / SurveyCTO Bilingual Instrument & Validation Package (`odk-child-lang-survey`)

A production-ready **ODK / SurveyCTO XLSForm** in **English and Kiswahili** for early childhood language development screening (ages 4–6), modeled on the **SomaPlay** pretest/posttest research framework.

Designed to demonstrate full-cycle quantitative and field-data management practices aligned with **Kenya Data Protection Act, 2019 (DPA 2019)** standards and rigorous High-Frequency Check (HFC) monitoring.

---

## Repository Contents

| File | Description |
| :--- | :--- |
| `generate_odk_package.py` | Python script that programmatically generates the validated `.xlsx` XLSForm and a 20-record synthetic CSV export. |
| `soma_play_child_lang_xlsform.xlsx` | Standard 3-sheet XLSForm (`survey`, `choices`, `settings`) ready for upload to ODK Central, SurveyCTO, or KoboToolbox. |
| `sample_export_synthetic.csv` | Anonymized synthetic export matching the exact form schema for testing data pipelines and dashboards. |
| `ENUMERATOR_MANUAL.md` | Short field enumerator training manual (exportable to PDF). |

---

## Key Technical Features

1. **Bilingual Switching (`English (en)` / `Kiswahili (sw)`)**
   * Enumerators can toggle languages mid-interview without losing entered values.
2. **Data Quality & Constraints**
   * Strict regex ID validation: `EN[0-9]{2}` (enumerators), `SCH[0-9]{3}` (schools), `CH-[0-9]{3}` (de-identified child IDs).
   * Age eligibility guardrails: `48 <= child_age_months <= 83`.
3. **Consent Branching (Kenya DPA 2019)**
   * If `consent_given = '0'`, all child demographic and screening groups are automatically skipped (`relevant = "${consent_given} = '1'"`), recording only the non-personal decline reason.
   * Zero PII collected: no names, phone numbers, or audio recordings stored on device.
4. **Automated Calculations & Referral Routing**
   * `total_score`: Real-time sum of 5 binary language items (0–5).
   * `risk_flag`: Auto-classifies children into `ON_TRACK` (4–5), `MONITOR` (3), or `HIGH_RISK_REFERRAL` (0–2).
   * Triggers a mandatory caregiver referral guidance check for `HIGH_RISK_REFERRAL` cases.

---

## Field Protocols & Quality Assurance

### 1. Enumerator Training Protocol
* **Day 1 — Ethics & DPA 2019:** Informed consent script delivery, de-identification rules, and child safeguarding.
* **Day 2 — Tool Calibration:** Role-play interviews in both English and Kiswahili; inter-rater reliability checks targeting $\ge 90\%$ agreement on binary scoring items.
* **Day 3 — Pilot & Sync:** Mock data collection using Android tablets in ODK Collect, checking form load times, offline caching, and encrypted server submission.

### 2. Back-Check Sampling Rules
* **Sampling Rate:** **10%** of completed interviews are randomly selected each week for supervisor back-checks.
* **Audit Mode:** Re-verification of immutable variables (`school_code`, `child_age_months`, `primary_home_lang`) and spot-checks on consent logs.
* **Duration Flagging:** Any completed interview lasting under **6 minutes** is automatically flagged by the companion `Survey-Data-Quality-Monitor` script for supervisor review.

---

## Quick Start

```bash
pip install pandas openpyxl
python generate_odk_package.py
```

Upload `soma_play_child_lang_xlsform.xlsx` directly to [ODK Central](https://getodk.org/), [SurveyCTO](https://www.surveycto.com/), or [KoboToolbox](https://www.kobotoolbox.org/).
