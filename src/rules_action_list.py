import pandas as pd
import hashlib
from pathlib import Path

# ----------------------------
# Paths / config
# ----------------------------
PROJECT_ROOT = Path(__file__).resolve().parents[1]
DATA_PATH = PROJECT_ROOT / "data" / "appointments_raw.csv"

SIM_TODAY = pd.Timestamp("2016-06-15", tz="UTC")  # a bit after your dataset end
HASH_SALT = "healthcare-report-automation-v1"


def hash_patient_id(patient_id: str) -> str:
    raw = f"{HASH_SALT}:{patient_id}".encode("utf-8")
    return hashlib.sha256(raw).hexdigest()[:12]


def load_and_clean():
    df = pd.read_csv(DATA_PATH)

    # Parse dates
    df["ScheduledDay"] = pd.to_datetime(df["ScheduledDay"], errors="coerce", utc=True)
    df["AppointmentDay"] = pd.to_datetime(df["AppointmentDay"], errors="coerce", utc=True)

    # Normalize
    df["visit_status"] = df["No-show"].map({"Yes": "No-Show", "No": "Completed"})
    df["sms_reminder_sent"] = df["SMS_received"].astype(int).eq(1)

    # De-identify
    df["patient_key"] = df["PatientId"].astype(str).apply(hash_patient_id)

    # Drop sensitive columns (not needed for automation outputs)
    drop_cols = [
        "Gender", "Age", "Neighbourhood", "Scholarship",
        "Hipertension", "Diabetes", "Alcoholism", "Handcap"
    ]
    df = df.drop(columns=[c for c in drop_cols if c in df.columns])

    # Keeping only what we actually use going forward (+ raw ids kept internal)
    keep_cols = [
        "PatientId", "patient_key", "AppointmentID",
        "ScheduledDay", "AppointmentDay",
        "visit_status", "sms_reminder_sent"
    ]
    df = df[keep_cols]

    return df


def derive_operational_fields(df: pd.DataFrame) -> pd.DataFrame:
    """
    Add follow-up and lab logic.
    This is 'ops simulation' logic (not clinical).
    """
    # 1) Follow-up due days (rule-based)
    # No-Show -> follow-up quickly; Completed -> routine follow-up later
    df["followup_due_days"] = df["visit_status"].map({
        "No-Show": 7,
        "Completed": 30
    }).fillna(30).astype(int)

    df["followup_due_date"] = df["AppointmentDay"] + pd.to_timedelta(df["followup_due_days"], unit="D")
    df["followup_overdue"] = SIM_TODAY > df["followup_due_date"]

    # 2) Lab logic (simulated)
    # Assume a lab was ordered on the appointment day; due in 90 days
    df["lab_due_days"] = 90
    df["lab_due_date"] = df["AppointmentDay"] + pd.to_timedelta(df["lab_due_days"], unit="D")
    df["lab_overdue"] = SIM_TODAY > df["lab_due_date"]

    # 3) Provider assignment (deterministic, for workflow simulation)
    # This lets you produce provider-based rollups later.
    providers = ["Provider A", "Provider B", "Provider C"]
    df["provider"] = df["AppointmentID"].astype(int).mod(len(providers)).map(lambda i: providers[i])

    # 4) Department assignment (deterministic, for aggregation)
    departments = ["Family Medicine", "Internal Medicine", "Pediatrics", "Dermatology"]
    df["department"] = df["AppointmentID"].astype(int).mod(len(departments)).map(lambda i: departments[i])

    return df


def build_action_list(df: pd.DataFrame) -> pd.DataFrame:
    """
    Clinician-facing action list (PHI-safe):
    - patient_key (hashed)
    - appointment id / date
    - provider/department
    - issues + urgency
    """
    # Issues text (only if true)
    def make_issues(row):
        issues = []
        if row["visit_status"] == "No-Show":
            issues.append("No-show")
        if row["followup_overdue"]:
            issues.append("Follow-up overdue")
        if row["lab_overdue"]:
            issues.append("Lab overdue")
        return "; ".join(issues)

    df["issues"] = df.apply(make_issues, axis=1)

    # Only kept rows that actually need action
    action_df = df[df["issues"] != ""].copy()

    # Simple urgency scoring
    # Rule can be changed later
    action_df["urgency_score"] = 0
    action_df.loc[action_df["visit_status"] == "No-Show", "urgency_score"] += 2
    action_df.loc[action_df["followup_overdue"], "urgency_score"] += 2
    action_df.loc[action_df["lab_overdue"], "urgency_score"] += 1

    # Sort highest urgency first
    action_df = action_df.sort_values(["urgency_score", "AppointmentDay"], ascending=[False, False])

    # Final clinician-safe columns
    out_cols = [
        "patient_key",
        "AppointmentID",
        "AppointmentDay",
        "provider",
        "department",
        "visit_status",
        "sms_reminder_sent",
        "followup_due_date",
        "lab_due_date",
        "issues",
        "urgency_score",
    ]
    return action_df[out_cols]


def main():
    df = load_and_clean()
    df = derive_operational_fields(df)
    action_list = build_action_list(df)

    # ----------------------------
    # Summary counts (checkpoint)
    # ----------------------------
    total = len(df)
    action_total = len(action_list)

    no_show = (df["visit_status"] == "No-Show").sum()
    followup_overdue = df["followup_overdue"].sum()
    lab_overdue = df["lab_overdue"].sum()

    print("\n=== Phase 2 Step 2: Rules + Action List ===")
    print(f"SIM_TODAY: {SIM_TODAY}")
    print(f"Total rows: {total:,}")
    print(f"No-shows: {no_show:,}")
    print(f"Follow-up overdue: {followup_overdue:,}")
    print(f"Lab overdue: {lab_overdue:,}")
    print(f"Action list rows (needs action): {action_total:,}")

    print("\nTop 10 actions (clinician-safe preview):")
    preview_cols = ["patient_key", "AppointmentID", "AppointmentDay", "provider", "issues", "urgency_score"]
    print(action_list[preview_cols].head(10).to_string(index=False))

    # save a CSV of the action list for debugging (not the final reports)
    debug_path = PROJECT_ROOT / "reports" / "clinician" / "action_list_debug.csv"
    action_list.to_csv(debug_path, index=False)
    print(f"\nSaved debug action list to: {debug_path}")


if __name__ == "__main__":
    main()
