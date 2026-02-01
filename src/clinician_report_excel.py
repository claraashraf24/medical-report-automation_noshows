import pandas as pd
import hashlib
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import CellIsRule
import sys

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
from config.settings import DATA_PATH, SIM_TODAY, RUNS_DIR, HASH_SALT

import bootstrap


# ----------------------------
# Paths / config
# ----------------------------
OUT_DIR = RUNS_DIR / str(SIM_TODAY.date()) / "clinician"


def hash_patient_id(patient_id: str) -> str:
    raw = f"{HASH_SALT}:{patient_id}".encode("utf-8")
    return hashlib.sha256(raw).hexdigest()[:12]


def load_and_prepare_action_list() -> pd.DataFrame:
    # Load
    df = pd.read_csv(DATA_PATH)

    # Parse dates
    df["ScheduledDay"] = pd.to_datetime(df["ScheduledDay"], errors="coerce", utc=True)
    df["AppointmentDay"] = pd.to_datetime(df["AppointmentDay"], errors="coerce", utc=True)

    # Normalize
    df["visit_status"] = df["No-show"].map({"Yes": "No-Show", "No": "Completed"})
    df["sms_reminder_sent"] = df["SMS_received"].astype(int).eq(1)

    # De-identify
    df["patient_key"] = df["PatientId"].astype(str).apply(hash_patient_id)

    # Follow-up rules
    df["followup_due_days"] = df["visit_status"].map({"No-Show": 7, "Completed": 30}).fillna(30).astype(int)
    df["followup_due_date"] = df["AppointmentDay"] + pd.to_timedelta(df["followup_due_days"], unit="D")
    df["followup_overdue"] = SIM_TODAY > df["followup_due_date"]

    # Lab rules (simulated)
    df["lab_due_days"] = 90
    df["lab_due_date"] = df["AppointmentDay"] + pd.to_timedelta(df["lab_due_days"], unit="D")
    df["lab_overdue"] = SIM_TODAY > df["lab_due_date"]

    # Provider + dept assignment (deterministic)
    providers = ["Provider A", "Provider B", "Provider C"]
    df["provider"] = df["AppointmentID"].astype(int).mod(len(providers)).map(lambda i: providers[i])

    departments = ["Family Medicine", "Internal Medicine", "Pediatrics", "Dermatology"]
    df["department"] = df["AppointmentID"].astype(int).mod(len(departments)).map(lambda i: departments[i])

    # Issues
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
    action_df = df[df["issues"] != ""].copy()

    # Urgency score
    action_df["urgency_score"] = 0
    action_df.loc[action_df["visit_status"] == "No-Show", "urgency_score"] += 2
    action_df.loc[action_df["followup_overdue"], "urgency_score"] += 2
    action_df.loc[action_df["lab_overdue"], "urgency_score"] += 1

    action_df = action_df.sort_values(["urgency_score", "AppointmentDay"], ascending=[False, False])

    # Dates Excel-friendly (naive datetime)
    # Because excel doesn’t love tz-aware datetimes.
    action_df["AppointmentDay"] = action_df["AppointmentDay"].dt.tz_convert(None)
    action_df["followup_due_date"] = action_df["followup_due_date"].dt.tz_convert(None)
    action_df["lab_due_date"] = action_df["lab_due_date"].dt.tz_convert(None)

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


def autosize_columns(ws, max_width=45):
    """
    Simple autosize: checks cell values and sets column width.
    """
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            if cell.value is None:
                continue
            max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max_len + 2, max_width)


def style_header_row(ws, header_fill="1F4E79"):
    header_font = Font(bold=True, color="FFFFFF")
    fill = PatternFill("solid", fgColor=header_fill)
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for cell in ws[1]:
        cell.font = header_font
        cell.fill = fill
        cell.alignment = align

    ws.freeze_panes = "A2"


def add_table(ws, table_name="ActionTable"):
    last_row = ws.max_row
    last_col = ws.max_column
    ref = f"A1:{get_column_letter(last_col)}{last_row}"

    table = Table(displayName=table_name, ref=ref)
    style = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    table.tableStyleInfo = style
    ws.add_table(table)


def add_urgency_conditional_format(ws, urgency_col_name="urgency_score"):
    # Find the urgency column index by header text
    headers = [c.value for c in ws[1]]
    if urgency_col_name not in headers:
        return

    col_idx = headers.index(urgency_col_name) + 1
    col_letter = get_column_letter(col_idx)

    # Apply rules for urgency score
    # >=4 (highest): highlight
    ws.conditional_formatting.add(
        f"{col_letter}2:{col_letter}{ws.max_row}",
        CellIsRule(operator="greaterThanOrEqual", formula=["4"],
                   fill=PatternFill("solid", fgColor="FFC7CE"))
    )
    # =3: medium highlight
    ws.conditional_formatting.add(
        f"{col_letter}2:{col_letter}{ws.max_row}",
        CellIsRule(operator="equal", formula=["3"],
                   fill=PatternFill("solid", fgColor="FFEB9C"))
    )
    # <=2: light highlight
    ws.conditional_formatting.add(
        f"{col_letter}2:{col_letter}{ws.max_row}",
        CellIsRule(operator="lessThanOrEqual", formula=["2"],
                   fill=PatternFill("solid", fgColor="C6EFCE"))
    )


def write_dataframe_to_sheet(ws, df: pd.DataFrame):
    ws.append(list(df.columns))
    for row in df.itertuples(index=False):
        ws.append(list(row))


def build_provider_summary(action_df: pd.DataFrame) -> pd.DataFrame:
    summary = (
        action_df.groupby(["provider", "department"], as_index=False)
        .agg(
            total_actions=("patient_key", "count"),
            no_shows=("visit_status", lambda s: (s == "No-Show").sum()),
            followup_overdue=("issues", lambda s: s.str.contains("Follow-up overdue").sum()),
        )
        .sort_values(["total_actions"], ascending=False)
    )
    return summary


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    action_df = load_and_prepare_action_list()
    provider_df = build_provider_summary(action_df)

    out_path = OUT_DIR / f"Clinician_Report_{SIM_TODAY.date()}.xlsx"

    wb = Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # ----------------------------
    # Sheet 1: Action_List
    # ----------------------------
    ws1 = wb.create_sheet("Action_List")
    write_dataframe_to_sheet(ws1, action_df)

    style_header_row(ws1)
    add_table(ws1, table_name="ActionListTable")
    autosize_columns(ws1)
    ws1.auto_filter.ref = ws1.dimensions
    add_urgency_conditional_format(ws1)

    # Make date columns look like dates
    # AppointmentDay, followup_due_date, lab_due_date = columns 3,8,9 (based on our out_cols)
    date_cols = [3, 8, 9]
    for r in range(2, ws1.max_row + 1):
        for c in date_cols:
            ws1.cell(row=r, column=c).number_format = "yyyy-mm-dd"

    # ----------------------------
    # Sheet 2: By_Provider
    # ----------------------------
    ws2 = wb.create_sheet("By_Provider")
    write_dataframe_to_sheet(ws2, provider_df)

    style_header_row(ws2, header_fill="2F5597")
    add_table(ws2, table_name="ProviderSummaryTable")
    autosize_columns(ws2)
    ws2.auto_filter.ref = ws2.dimensions

    # Totals row (simple)
    last = ws2.max_row + 1
    ws2.cell(row=last, column=1, value="TOTAL").font = Font(bold=True)
    ws2.cell(row=last, column=3, value=f"=SUM(C2:C{last-1})").font = Font(bold=True)

    wb.save(out_path)

    print("\n=== Phase 2 Step 3: Clinician Excel Report Generated ===")
    print(f"Saved: {out_path}")
    print(f"Rows in Action_List: {len(action_df):,}")
    print(f"Rows in By_Provider: {len(provider_df):,}")


if __name__ == "__main__":
    main()
