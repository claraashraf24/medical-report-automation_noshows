import pandas as pd
import hashlib
from pathlib import Path

# ----------------------------
# Config 
# ----------------------------
PROJECT_ROOT = Path(__file__).resolve().parents[1]
DATA_PATH = PROJECT_ROOT / "data" / "appointments_raw.csv"

SIM_TODAY = pd.Timestamp("2016-06-01")  # from Phase 1 doc
HASH_SALT = "healthcare-report-automation-v1"  # can move to config later


def hash_patient_id(patient_id: str) -> str:
    """
    Make a stable pseudonym for each patient (no raw PatientId leaves the system).
    """
    raw = f"{HASH_SALT}:{patient_id}".encode("utf-8")
    return hashlib.sha256(raw).hexdigest()[:12]  # short but stable


def main():
    # ----------------------------
    # 1) Load CSV
    # ----------------------------
    if not DATA_PATH.exists():
        raise FileNotFoundError(f"CSV not found at: {DATA_PATH}")

    df = pd.read_csv(DATA_PATH)

    # ----------------------------
    # 2) Basic column sanity check
    # ----------------------------
    required_cols = [
        "PatientId",
        "AppointmentID",
        "ScheduledDay",
        "AppointmentDay",
        "SMS_received",
        "No-show",
    ]
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")

    # ----------------------------
    # 3) Parse dates (ISO strings like 2016-04-29T18:38:08Z)
    # ----------------------------
    df["ScheduledDay"] = pd.to_datetime(df["ScheduledDay"], errors="coerce", utc=True)
    df["AppointmentDay"] = pd.to_datetime(df["AppointmentDay"], errors="coerce", utc=True)

    # Some rows might fail parsing -> check
    bad_sched = df["ScheduledDay"].isna().sum()
    bad_appt = df["AppointmentDay"].isna().sum()

    # For our use, we mainly care about date (not time) for AppointmentDay
    df["visit_date"] = df["AppointmentDay"].dt.date

    # ----------------------------
    # 4) Normalize fields
    # ----------------------------
    # No-show is "Yes"/"No" ->  consistent: Completed / No-Show
    df["visit_status"] = df["No-show"].map({"Yes": "No-Show", "No": "Completed"})

    # SMS_received is 0/1 -> boolean
    df["sms_reminder_sent"] = df["SMS_received"].astype(int).eq(1)

    # ----------------------------
    # 5) De-identify patient id (hash)
    # ----------------------------
    # Keep raw PatientId only internally (we’ll drop it later from outputs)
    df["patient_key"] = df["PatientId"].astype(str).apply(hash_patient_id)

    # ----------------------------
    # 6) Drop sensitive columns (we keep dataset "cleaned" for the rest of the pipeline)
    # ----------------------------
    drop_cols = [
        "Gender",
        "Age",
        "Neighbourhood",
        "Scholarship",
        "Hipertension",
        "Diabetes",
        "Alcoholism",
        "Handcap",
    ]
    # Drop only if they exist (some versions of the dataset differ)
    df = df.drop(columns=[c for c in drop_cols if c in df.columns])

    # ----------------------------
    # 7) Print an operational summary 
    # ----------------------------
    total = len(df)
    no_show_count = (df["visit_status"] == "No-Show").sum()
    completed_count = (df["visit_status"] == "Completed").sum()

    sms_rate = df["sms_reminder_sent"].mean() * 100
    no_show_rate = (no_show_count / total) * 100 if total else 0

    # No-show rate split by SMS
    no_show_sms = df[df["sms_reminder_sent"]]["visit_status"].eq("No-Show").mean() * 100
    no_show_no_sms = df[~df["sms_reminder_sent"]]["visit_status"].eq("No-Show").mean() * 100

    # Date range
    min_day = df["AppointmentDay"].min()
    max_day = df["AppointmentDay"].max()

    print("\n=== Phase 2 Step 1: Ingestion Summary ===")
    print(f"Rows: {total:,}")
    print(f"Completed: {completed_count:,}")
    print(f"No-Shows: {no_show_count:,} ({no_show_rate:.2f}%)")
    print(f"SMS Reminder Sent Rate: {sms_rate:.2f}%")
    print(f"No-Show Rate (SMS sent): {no_show_sms:.2f}%")
    print(f"No-Show Rate (No SMS): {no_show_no_sms:.2f}%")
    print(f"AppointmentDay range: {min_day} -> {max_day}")
    print(f"Bad date parses - ScheduledDay: {bad_sched:,}, AppointmentDay: {bad_appt:,}")

    # Quick peek (safe columns only)
    safe_preview_cols = ["patient_key", "AppointmentID", "visit_date", "visit_status", "sms_reminder_sent"]
    print("\nPreview (safe columns):")
    print(df[safe_preview_cols].head(10).to_string(index=False))


if __name__ == "__main__":
    main()
