"""
TeleClinic Platform — Month 3 Learning Review
MEL Associate (Data Analyst) Assessment — analysis pipeline

Author: IRAKOZE Obed (candidate)
Reproduces every figure cited in the written report and the dashboard.

Run:  python analysis.py
Outputs: prints all metrics to stdout and writes results_summary.json + figures/
Data:   TeleClinic_Candidate_Dataset_Month3.xlsx (place in same folder)
"""

import json
import pandas as pd
import numpy as np

F = "TeleClinic_Candidate_Dataset_Month3.xlsx"
RWANDA_RURAL_SHARE = 0.83  # national population, per assignment brief

# ----------------------------------------------------------------------------
# 1. LOAD
# ----------------------------------------------------------------------------
def load():
    sheets = {
        "patients":      "👥 Patients",
        "consultations": "📅 Consultations",
        "followups":     "🔁 Follow-Ups",
        "labs":          "🧪 Lab Tests",
        "prescriptions": "💊 Prescriptions",
        "referrals":     "↗️ Referrals",
        "insurance":     "🔐 Insurance Log",
    }
    data = {k: pd.read_excel(F, sheet_name=v) for k, v in sheets.items()}
    # parse datetimes
    data["patients"]["registration_date"] = pd.to_datetime(data["patients"]["registration_date"])
    data["consultations"]["booked_datetime"] = pd.to_datetime(data["consultations"]["booked_datetime"])
    data["referrals"]["initiated_datetime"] = pd.to_datetime(data["referrals"]["initiated_datetime"])
    return data

# ----------------------------------------------------------------------------
# 2. DATA QUALITY AUDIT (Part 1)
# ----------------------------------------------------------------------------
def data_quality(d):
    pat, con, ref, lab, rx, fup, ins = (
        d["patients"], d["consultations"], d["referrals"], d["labs"],
        d["prescriptions"], d["followups"], d["insurance"])
    out = {}

    # --- Foreign-key integrity: confirm keys actually join (they all do) ---
    con_ids = set(con.consultation_id)
    comp_ids = set(con[con.status == "Completed"].consultation_id)
    pat_ids = set(pat.patient_id)
    out["fk_lab_consult_unmatched"]  = int((~lab.consultation_id.isin(con_ids)).sum())
    out["fk_rx_consult_unmatched"]   = int((~rx.consultation_id.isin(con_ids)).sum())
    out["fk_ref_consult_unmatched"]  = int((~ref.consultation_id.isin(con_ids)).sum())
    out["fk_fup_consult_unmatched"]  = int((~fup.original_consult_id.isin(con_ids)).sum())

    # --- "Missing by design" check: nulls on completed-only fields ---
    nc = con[con.status != "Completed"]
    out["noncompleted_rows"] = int(len(nc))
    out["noncompleted_with_diagnosis"] = int(nc.diagnosis_category.notna().sum())  # expect 0
    comp = con[con.status == "Completed"]
    out["completed_missing_notes_pct"] = round((comp.notes_entered == "No").mean() * 100, 1)
    out["completed_missing_notes_n"]   = int((comp.notes_entered == "No").sum())
    out["completed_missing_icd_pct"]   = round((comp.icd_code_entered == "No").mean() * 100, 1)
    out["completed_missing_icd_n"]     = int((comp.icd_code_entered == "No").sum())

    # --- redundant column: registration_complete == insurance_validated ? ---
    out["reg_complete_equals_validated"] = bool((pat.registration_complete == pat.insurance_validated).all())

    # --- THE JOIN/LIFECYCLE PROBLEM: referral open-loop ---
    out["referrals_total"] = int(len(ref))
    out["referrals_authorised"] = int((ref.authorised == "Yes").sum())
    out["referrals_denied"]     = int((ref.authorised == "No").sum())
    out["referrals_no_outcome"] = int(ref.authorised.isna().sum())
    out["referrals_no_outcome_pct"] = round(ref.authorised.isna().mean() * 100, 1)
    # verify these 18 truly have no lifecycle data
    nullauth = ref[ref.authorised.isna()]
    out["open_referrals_have_datetime"] = int(nullauth.authorisation_datetime.notna().sum())  # expect 0
    out["open_referrals_oldest_week"]   = int(nullauth.week_number.min())

    # --- Musanze anomaly ---
    out["musanze_patients"] = int((pat.district == "Musanze").sum())
    out["musanze_consults"] = int((con.district == "Musanze").sum())
    mus = con[con.district == "Musanze"]
    out["musanze_first_week"] = int(mus.week_number.min())

    # --- Lab + Rx completion gaps ---
    out["labs_total"] = int(len(lab))
    out["labs_not_uploaded_n"] = int((lab.result_uploaded == "No").sum())
    up = lab[lab.result_uploaded == "Yes"]
    out["lab_results_unviewed_n"]   = int((up.clinician_viewed == "No").sum())
    out["lab_results_unviewed_pct"] = round((up.clinician_viewed == "No").mean() * 100, 1)
    out["rx_not_dispensed_n"]   = int((rx.dispensed == "No").sum())
    out["rx_not_dispensed_pct"] = round((rx.dispensed == "No").mean() * 100, 1)

    # --- Timeline integrity: consult before registration? ---
    m = con.merge(pat[["patient_id", "registration_date"]], on="patient_id")
    out["consults_before_registration"] = int((m.booked_datetime < m.registration_date).sum())  # expect 0
    # --- Can unvalidated patients consult? ---
    notval = set(pat[pat.insurance_validated == "No"].patient_id)
    out["consults_by_unvalidated_patients"] = int(con.patient_id.isin(notval).sum())  # expect 0
    return out

# ----------------------------------------------------------------------------
# 3. CORE METRICS (Part 2)
# ----------------------------------------------------------------------------
def core_metrics(d):
    pat, con, lab, rx, ref, fup = (
        d["patients"], d["consultations"], d["labs"],
        d["prescriptions"], d["referrals"], d["followups"])
    comp = con[con.status == "Completed"]
    up = lab[lab.result_uploaded == "Yes"]
    ref_known = ref[ref.authorised.notna()]
    m = {}

    # M1 Access: insurance validation pass-through
    m["M1_validation_passthrough_pct"] = round((pat.insurance_validated == "Yes").mean() * 100, 1)
    m["M1_registered"] = int(len(pat))
    m["M1_validated"]  = int((pat.insurance_validated == "Yes").sum())

    # M2 Engagement: consultation completion rate
    m["M2_completion_rate_pct"] = round((con.status == "Completed").mean() * 100, 1)
    m["M2_noshow_pct"]   = round((con.status == "No-Show").mean() * 100, 1)
    m["M2_cancel_pct"]   = round((con.status == "Cancelled").mean() * 100, 1)
    m["M2_booked"] = int(len(con)); m["M2_completed"] = int(len(comp))

    # M3 Quality: documentation completeness (notes + ICD), completed only
    m["M3_notes_pct"] = round((comp.notes_entered == "Yes").mean() * 100, 1)
    m["M3_icd_pct"]   = round((comp.icd_code_entered == "Yes").mean() * 100, 1)

    # M4 Safety: diagnostic loop closure (lab result review rate)
    m["M4_lab_review_rate_pct"] = round((up.clinician_viewed == "Yes").mean() * 100, 1)
    m["M4_unviewed_n"] = int((up.clinician_viewed == "No").sum())
    m["M4_median_tat_h"] = round(lab.tat_hours.median(), 1)

    # M5 Escalation safety: referral resolution rate (excl. open-loop from numerator)
    m["M5_referral_resolution_pct"] = round((ref.authorised.notna()).mean() * 100, 1)
    m["M5_open_referrals_n"] = int(ref.authorised.isna().sum())
    m["M5_auth_rate_of_known_pct"] = round((ref_known.authorised == "Yes").mean() * 100, 1)
    m["M5_median_processing_h"] = round(ref.processing_hours.median(), 1)

    # Supporting
    m["dispensing_rate_pct"] = round((rx.dispensed == "Yes").mean() * 100, 1)
    m["median_rx_lag_h"] = round(rx.lag_hours.median(), 1)
    m["followup_rate_pct"] = round(len(fup) / len(comp) * 100, 1)
    m["active_clinicians"] = int(con.clinician_id.nunique())
    return m

# ----------------------------------------------------------------------------
# 4. EQUITY (Part 3)
# ----------------------------------------------------------------------------
def equity(d):
    pat, con = d["patients"], d["consultations"]
    e = {}
    rural_share = (pat.urban_rural == "Rural").mean()
    e["rural_share_registrants_pct"] = round(rural_share * 100, 1)
    e["urban_share_registrants_pct"] = round((1 - rural_share) * 100, 1)
    # Equity measure 1: rural representation index (reach vs fair share)
    e["rural_representation_index"] = round(rural_share / RWANDA_RURAL_SHARE, 2)
    # urban over-representation factor
    e["urban_overrep_factor"] = round((1 - rural_share) / (1 - RWANDA_RURAL_SHARE), 1)

    # Equity measure 2: validation completion gap by insurance scheme
    val_by_scheme = (pat.groupby("insurance_scheme").insurance_validated
                     .apply(lambda s: (s == "Yes").mean()) * 100).round(1)
    e["validation_by_scheme"] = val_by_scheme.to_dict()
    e["uninsured_validation_pct"] = round(val_by_scheme.get("Uninsured", np.nan), 1)
    e["insured_avg_validation_pct"] = round(
        val_by_scheme.drop("Uninsured").mean(), 1)
    e["insurance_completion_gap_pp"] = round(
        e["insured_avg_validation_pct"] - e["uninsured_validation_pct"], 1)

    # Service-side: utilisation & completion once enrolled (the nuance)
    comp = con[con.status == "Completed"]
    reg = pat.groupby("urban_rural").size()
    cc = comp.groupby("urban_rural").size()
    util = (cc / reg).round(2)
    e["util_per_patient"] = util.to_dict()
    e["completion_rate_by_settlement"] = (
        con.assign(c=con.status == "Completed").groupby("urban_rural").c.mean().mul(100).round(1).to_dict())
    e["channel_by_settlement"] = (
        pd.crosstab(pat.urban_rural, pat.channel, normalize="index").mul(100).round(1).to_dict())
    return e

# ----------------------------------------------------------------------------
# 5. TIME TREND (for dashboard adoption curve)
# ----------------------------------------------------------------------------
def trends(d):
    con = d["consultations"]
    wk = con.groupby("week_number").size()
    return {"weekly_consults": wk.to_dict()}

# ----------------------------------------------------------------------------
def main():
    d = load()
    results = {
        "data_quality": data_quality(d),
        "metrics":      core_metrics(d),
        "equity":       equity(d),
        "trends":       trends(d),
    }
    print(json.dumps(results, indent=2, default=str))
    with open("results_summary.json", "w") as fh:
        json.dump(results, fh, indent=2, default=str)
    print("\nWrote results_summary.json")

if __name__ == "__main__":
    main()
