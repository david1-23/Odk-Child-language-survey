# Enumerator Field Manual
**Study:** SomaPlay Early Childhood Language Screening (Kenya)  
**Instrument Version:** `somaplay_child_lang_v1` (English / Kiswahili)  
**Data Protection Standard:** Kenya Data Protection Act, 2019

---

## 1. Purpose of This Manual
This guide outlines standard operating procedures (SOPs) for field enumerators administering the bilingual ODK/SurveyCTO child language screening tool in primary schools and community sites.

---

## 2. Pre-Fieldwork Checklist
- [ ] Tablet charged to $\ge 80\%$ and power bank packed.
- [ ] Latest form (`somaplay_child_lang_v1`) downloaded in **ODK Collect / SurveyCTO Collect**.
- [ ] Screen lock / PIN enabled on device for data security.
- [ ] Assigned school codes (`SCH###`) and de-identified study ID roster (`CH-###`) verified with Field Supervisor.

---

## 3. Consent & Privacy Rules (Kenya DPA 2019)
1. **Read the consent script verbatim** in the caregiver's preferred language (English or Kiswahili).
2. **Never record PII:** Do not enter the child's name, parent's phone number, or home address in any text field, including `enum_notes`.
3. **Respect refusals:** If the guardian selects **No**, thank them politely, record the general decline reason, and end the session immediately. Do not pressure participants.
4. **No audio/photos:** No voice recordings or photographs of children are permitted under this protocol.

---

## 4. Administering the 5 Screening Items
Administer items in a quiet corner free from classroom distractions. Give gentle encouragement without hinting at the right answer:

| Item | Domain | Scoring Rule (`1` = Achieved, `0` = Not Yet) |
| :--- | :--- | :--- |
| **Q1** | Phonological | Child blends two Kiswahili syllables (*ma-ma* $\rightarrow$ *mama*) on first or second try. |
| **Q2** | Vocabulary | Correctly identifies at least 3 of 4 everyday objects in Kiswahili. |
| **Q3** | Receptive | Follows a 2-step oral command without enumerator gestures. |
| **Q4** | Expressive | Uses a phrase of at least 3 words to describe a simple picture. |
| **Q5** | Bilingual Transfer | Names at least 2 basic colors or objects in English. |

---

## 5. Post-Interview Protocol & Syncing
* Check the auto-calculated `risk_flag` screen before closing the form.
* If `HIGH_RISK_REFERRAL` appears (`total_score` $\le 2$), calmly provide the approved caregiver referral guidance note without diagnosing the child.
* Connect to Wi-Fi/mobile data daily before 6:00 PM EAT to upload finalized forms to the encrypted server. Delete sent forms from the device only after supervisor confirmation.
