"""
Generator for odk-child-lang-survey:
1. soma_play_child_lang_xlsform.xlsx  -> Ready to upload to ODK Central / SurveyCTO / KoboToolbox
2. sample_export_synthetic.csv        -> Realistic mock dataset matching the XLSForm schema

Requirements:
    pip install pandas openpyxl
Run:
    python generate_odk_package.py
"""

import pandas as pd
import numpy as np
from datetime import datetime, timedelta

# =============================================================================
# 1. XLSFORM: SURVEY SHEET
# =============================================================================
survey_rows = [
    # --- Metadata & Audit ---
    {"type": "start", "name": "start_time"},
    {"type": "end", "name": "end_time"},
    {"type": "today", "name": "interview_date"},
    {"type": "deviceid", "name": "device_id"},

    # --- Section 1: Enumerator & Site Metadata ---
    {"type": "begin_group", "name": "grp_meta", "label::English (en)": "Section 1: Enumerator & Site Details", "label::Kiswahili (sw)": "Sehemu ya 1: Taarifa za Mkusanya Data na Eneo"},
    {
        "type": "text", "name": "enum_id",
        "label::English (en)": "Enumerator ID (e.g., EN01)",
        "label::Kiswahili (sw)": "Kitambulisho cha Mkusanya Data (mf. EN01)",
        "required": "yes",
        "constraint": "regex(., '^EN[0-9]{2}$')",
        "constraint_message::English (en)": "Format must be EN followed by 2 digits (e.g., EN01).",
        "constraint_message::Kiswahili (sw)": "Muundo lazima uwe EN ikifuatiwa na tarakimu 2 (mf. EN01)."
    },
    {
        "type": "select_one county", "name": "county",
        "label::English (en)": "County",
        "label::Kiswahili (sw)": "Kaunti",
        "required": "yes"
    },
    {
        "type": "text", "name": "school_code",
        "label::English (en)": "School / Site Code (e.g., SCH104)",
        "label::Kiswahili (sw)": "Nambari ya Shule / Kituo (mf. SCH104)",
        "required": "yes",
        "constraint": "regex(., '^SCH[0-9]{3}$')",
        "constraint_message::English (en)": "Format must be SCH followed by 3 digits.",
        "constraint_message::Kiswahili (sw)": "Muundo lazima uwe SCH ikifuatiwa na tarakimu 3."
    },
    {
        "type": "select_one survey_round", "name": "survey_round",
        "label::English (en)": "Assessment Round",
        "label::Kiswahili (sw)": "Awamu ya Tathmini",
        "required": "yes"
    },
    {
        "type": "text", "name": "child_uid",
        "label::English (en)": "De-identified Child Study ID (e.g., CH-001)",
        "label::Kiswahili (sw)": "Nambari ya Siri ya Mtoto (mf. CH-001)",
        "hint::English (en)": "Do NOT enter the child's name (Kenya DPA 2019).",
        "hint::Kiswahili (sw)": "USIANDIKE jina la mtoto (Sheria ya Ulinzi wa Data 2019).",
        "required": "yes",
        "constraint": "regex(., '^CH-[0-9]{3}$')",
        "constraint_message::English (en)": "Format must be CH- followed by 3 digits.",
        "constraint_message::Kiswahili (sw)": "Muundo lazima uwe CH- ikifuatiwa na tarakimu 3."
    },
    {"type": "end_group", "name": "grp_meta"},

    # --- Section 2: Informed Consent (Kenya DPA 2019) ---
    {"type": "begin_group", "name": "grp_consent", "label::English (en)": "Section 2: Guardian Informed Consent", "label::Kiswahili (sw)": "Sehemu ya 2: Ridhaa ya Mzazi/Mlezi"},
    {
        "type": "note", "name": "consent_script",
        "label::English (en)": "Read aloud: This study assesses early Kiswahili and English language development among children aged 4-6. Participation is voluntary. No names or voice recordings are stored, and data is processed in accordance with the Kenya Data Protection Act, 2019.",
        "label::Kiswahili (sw)": "Soma kwa sauti: Utafiti huu unatathmini ukuaji wa lugha ya Kiswahili na Kiingereza kwa watoto wa miaka 4-6. Ushiriki ni wa hiari. Hakuna majina au rekodi za sauti zinazohifadhiwa, na data inashughulikiwa kwa mujibu wa Sheria ya Ulinzi wa Data ya Kenya, 2019."
    },
    {
        "type": "select_one yes_no", "name": "consent_given",
        "label::English (en)": "Does the parent/guardian give informed consent to proceed?",
        "label::Kiswahili (sw)": "Je, mzazi/mlezi ametoa ridhaa kuendelea?",
        "required": "yes"
    },
    {
        "type": "select_one decline_reason", "name": "decline_reason",
        "label::English (en)": "Reason for declining (if applicable)",
        "label::Kiswahili (sw)": "Sababu ya kukataa (kama inahusika)",
        "relevant": "${consent_given} = '0'",
        "required": "yes"
    },
    {"type": "end_group", "name": "grp_consent"},

    # --- Section 3: Child Demographics (Only if Consented) ---
    {
        "type": "begin_group", "name": "grp_child",
        "label::English (en)": "Section 3: Child Profile",
        "label::Kiswahili (sw)": "Sehemu ya 3: Wasifu wa Mtoto",
        "relevant": "${consent_given} = '1'"
    },
    {
        "type": "integer", "name": "child_age_months",
        "label::English (en)": "Child's age in completed months (48 to 83)",
        "label::Kiswahili (sw)": "Umri wa mtoto kwa miezi kamili (48 hadi 83)",
        "required": "yes",
        "constraint": ". >= 48 and . <= 83",
        "constraint_message::English (en)": "Eligible children must be between 48 and 83 months (4–6 years old).",
        "constraint_message::Kiswahili (sw)": "Watoto wanaostahiki lazima wawe na miezi 48 hadi 83 (miaka 4–6)."
    },
    {
        "type": "select_one sex", "name": "child_sex",
        "label::English (en)": "Child's sex",
        "label::Kiswahili (sw)": "Jinsia ya mtoto",
        "required": "yes"
    },
    {
        "type": "select_one home_lang", "name": "primary_home_lang",
        "label::English (en)": "Primary language spoken at home",
        "label::Kiswahili (sw)": "Lugha kuu inayozungumzwa nyumbani",
        "required": "yes"
    },
    {"type": "end_group", "name": "grp_child"},

    # --- Section 4: Early Language & Phonological Screening (Pre/Post Core) ---
    {
        "type": "begin_group", "name": "grp_screening",
        "label::English (en)": "Section 4: Early Language Screening (5 Items)",
        "label::Kiswahili (sw)": "Sehemu ya 4: Tathmini ya Awali ya Lugha (Maswali 5)",
        "relevant": "${consent_given} = '1'"
    },
    {
        "type": "select_one score_01", "name": "q1_syllable_blend",
        "label::English (en)": "Item 1 (Phonological): Can the child blend two Kiswahili syllables (e.g., ma-ma -> mama)?",
        "label::Kiswahili (sw)": "Swali 1: Je, mtoto anaweza kuunganisha silabi mbili za Kiswahili (mf. ma-ma -> mama)?",
        "required": "yes"
    },
    {
        "type": "select_one score_01", "name": "q2_vocab_match",
        "label::English (en)": "Item 2 (Vocabulary): Correctly identifies 3 out of 4 everyday objects in Kiswahili?",
        "label::Kiswahili (sw)": "Swali 2: Anatambua kwa usahihi vitu 3 kati ya 4 vya kila siku kwa Kiswahili?",
        "required": "yes"
    },
    {
        "type": "select_one score_01", "name": "q3_receptive_cmd",
        "label::English (en)": "Item 3 (Receptive): Follows a 2-step oral instruction without gestures?",
        "label::Kiswahili (sw)": "Swali 3: Anafuata maelekezo ya hatua 2 bila ishara za mikono?",
        "required": "yes"
    },
    {
        "type": "select_one score_01", "name": "q4_expressive_phrase",
        "label::English (en)": "Item 4 (Expressive): Uses at least a 3-word phrase to describe a picture?",
        "label::Kiswahili (sw)": "Swali 4: Anatumia angalau maneno 3 kuelezea picha?",
        "required": "yes"
    },
    {
        "type": "select_one score_01", "name": "q5_eng_vocab",
        "label::English (en)": "Item 5 (Bilingual Transfer): Names at least 2 basic colors or objects in English?",
        "label::Kiswahili (sw)": "Swali 5: Anataja angalau rangi 2 au vitu 2 vya msingi kwa Kiingereza?",
        "required": "yes"
    },
    {"type": "end_group", "name": "grp_screening"},

    # --- Calculated Fields & Risk Flagging ---
    {
        "type": "calculate", "name": "total_score",
        "calculation": "if(${consent_given}='1', number(${q1_syllable_blend}) + number(${q2_vocab_match}) + number(${q3_receptive_cmd}) + number(${q4_expressive_phrase}) + number(${q5_eng_vocab}), '')"
    },
    {
        "type": "calculate", "name": "risk_flag",
        "calculation": "if(${consent_given}='1', if(${total_score} <= 2, 'HIGH_RISK_REFERRAL', if(${total_score} = 3, 'MONITOR', 'ON_TRACK')), 'NO_CONSENT')"
    },
    {
        "type": "note", "name": "score_summary_note",
        "label::English (en)": "Summary: Child ${child_uid} scored ${total_score}/5. Status: ${risk_flag}.",
        "label::Kiswahili (sw)": "Muhtasari: Mtoto ${child_uid} amepata ${total_score}/5. Hali: ${risk_flag}.",
        "relevant": "${consent_given} = '1'"
    },

    # --- Section 5: Back-Check & Referral Note ---
    {
        "type": "select_one yes_no", "name": "referral_note_issued",
        "label::English (en)": "Was a caregiver referral guidance note issued for follow-up screening?",
        "label::Kiswahili (sw)": "Je, mzazi alipewa maelekezo ya ufuatiliaji wa kitaalamu?",
        "relevant": "${consent_given} = '1' and ${risk_flag} = 'HIGH_RISK_REFERRAL'",
        "required": "yes"
    },
    {
        "type": "text", "name": "enum_notes",
        "label::English (en)": "Enumerator observations (e.g., background noise, child shyness, interruptions)",
        "label::Kiswahili (sw)": "Maoni ya mkusanya data (mf. kelele, aibu ya mtoto, usumbufu)",
        "required": "no"
    }
]

# =============================================================================
# 2. XLSFORM: CHOICES SHEET
# =============================================================================
choices_rows = [
    {"list_name": "county", "name": "nairobi", "label::English (en)": "Nairobi", "label::Kiswahili (sw)": "Nairobi"},
    {"list_name": "county", "name": "kilifi", "label::English (en)": "Kilifi", "label::Kiswahili (sw)": "Kilifi"},
    {"list_name": "county", "name": "kiambu", "label::English (en)": "Kiambu", "label::Kiswahili (sw)": "Kiambu"},
    {"list_name": "survey_round", "name": "baseline", "label::English (en)": "Baseline (Pretest)", "label::Kiswahili (sw)": "Mwanzo (Pretest)"},
    {"list_name": "survey_round", "name": "endline", "label::English (en)": "Endline (Posttest)", "label::Kiswahili (sw)": "Mwisho (Posttest)"},
    {"list_name": "yes_no", "name": "1", "label::English (en)": "Yes", "label::Kiswahili (sw)": "Ndiyo"},
    {"list_name": "yes_no", "name": "0", "label::English (en)": "No", "label::Kiswahili (sw)": "Hapana"},
    {"list_name": "decline_reason", "name": "privacy", "label::English (en)": "Privacy concerns", "label::Kiswahili (sw)": "Wasiwasi wa faragha"},
    {"list_name": "decline_reason", "name": "time", "label::English (en)": "No time available", "label::Kiswahili (sw)": "Hana muda"},
    {"list_name": "decline_reason", "name": "other", "label::English (en)": "Other reason", "label::Kiswahili (sw)": "Sababu nyingine"},
    {"list_name": "sex", "name": "female", "label::English (en)": "Female", "label::Kiswahili (sw)": "Msichana"},
    {"list_name": "sex", "name": "male", "label::English (en)": "Male", "label::Kiswahili (sw)": "Mvulana"},
    {"list_name": "home_lang", "name": "kiswahili", "label::English (en)": "Kiswahili", "label::Kiswahili (sw)": "Kiswahili"},
    {"list_name": "home_lang", "name": "english", "label::English (en)": "English", "label::Kiswahili (sw)": "Kiingereza"},
    {"list_name": "home_lang", "name": "other_kenyan", "label::English (en)": "Other Kenyan language", "label::Kiswahili (sw)": "Lugha nyingine ya Kenya"},
    {"list_name": "score_01", "name": "1", "label::English (en)": "Correct / Achieved (1)", "label::Kiswahili (sw)": "Sahihi / Amefikia (1)"},
    {"list_name": "score_01", "name": "0", "label::English (en)": "Incorrect / Not yet (0)", "label::Kiswahili (sw)": "Si sahihi / Bado (0)"},
]

# =============================================================================
# 3. XLSFORM: SETTINGS SHEET
# =============================================================================
settings_rows = [{
    "form_title": "SomaPlay Child Language Screening (EN/SW)",
    "form_id": "somaplay_child_lang_v1",
    "version": "20261201",
    "default_language": "English (en)",
    "style": "pages"
}]

# Save XLSForm
excel_path = "soma_play_child_lang_xlsform.xlsx"
with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
    pd.DataFrame(survey_rows).to_excel(writer, sheet_name="survey", index=False)
    pd.DataFrame(choices_rows).to_excel(writer, sheet_name="choices", index=False)
    pd.DataFrame(settings_rows).to_excel(writer, sheet_name="settings", index=False)

print(f"Saved XLSForm to: {excel_path}")

# =============================================================================
# 4. GENERATE SYNTHETIC SAMPLE CSV EXPORT (20 RECORDS)
# =============================================================================
np.random.seed(42)
records = []
base_date = datetime(2026, 11, 10, 9, 0, 0)

for i in range(1, 21):
    start_t = base_date + timedelta(hours=i * 2)
    dur_mins = np.random.randint(8, 19)
    end_t = start_t + timedelta(minutes=dur_mins)
    consented = 0 if i in (6, 15) else 1

    q1 = int(np.random.choice([0, 1], p=[0.25, 0.75])) if consented else ""
    q2 = int(np.random.choice([0, 1], p=[0.20, 0.80])) if consented else ""
    q3 = int(np.random.choice([0, 1], p=[0.30, 0.70])) if consented else ""
    q4 = int(np.random.choice([0, 1], p=[0.35, 0.65])) if consented else ""
    q5 = int(np.random.choice([0, 1], p=[0.45, 0.55])) if consented else ""

    if consented:
        total = q1 + q2 + q3 + q4 + q5
        risk = "HIGH_RISK_REFERRAL" if total <= 2 else ("MONITOR" if total == 3 else "ON_TRACK")
        ref_issued = 1 if risk == "HIGH_RISK_REFERRAL" else ""
    else:
        total, risk, ref_issued = "", "NO_CONSENT", ""

    records.append({
        "start_time": start_t.isoformat(),
        "end_time": end_t.isoformat(),
        "interview_date": start_t.strftime("%Y-%m-%d"),
        "device_id": f"collect:android-{np.random.randint(100, 105)}",
        "enum_id": f"EN0{np.random.randint(1, 4)}",
        "county": np.random.choice(["nairobi", "kilifi"]),
        "school_code": f"SCH{np.random.randint(101, 105)}",
        "survey_round": "baseline",
        "child_uid": f"CH-{i:03d}",
        "consent_given": consented,
        "decline_reason": "privacy" if consented == 0 else "",
        "child_age_months": np.random.randint(48, 84) if consented else "",
        "child_sex": np.random.choice(["female", "male"]) if consented else "",
        "primary_home_lang": np.random.choice(["kiswahili", "english", "other_kenyan"]) if consented else "",
        "q1_syllable_blend": q1,
        "q2_vocab_match": q2,
        "q3_receptive_cmd": q3,
        "q4_expressive_phrase": q4,
        "q5_eng_vocab": q5,
        "total_score": total,
        "risk_flag": risk,
        "referral_note_issued": ref_issued,
        "enum_notes": "Quiet classroom" if consented else "Guardian declined politely"
    })

csv_path = "sample_export_synthetic.csv"
pd.DataFrame(records).to_csv(csv_path, index=False)
print(f"Saved synthetic sample CSV to: {csv_path}")
