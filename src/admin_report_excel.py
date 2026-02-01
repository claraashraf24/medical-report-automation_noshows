import pandas as pd
from pathlib import Path
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
from config.settings import DATA_PATH, SIM_TODAY, RUNS_DIR
import bootstrap


# ----------------------------
# Paths / config
# ----------------------------
OUT_DIR = RUNS_DIR / str(SIM_TODAY.date()) / "admin"



def load_admin_view() -> pd.DataFrame:
    df = pd.read_csv(DATA_PATH)

    # Parse dates
    df["ScheduledDay"] = pd.to_datetime(df["ScheduledDay"], errors="coerce", utc=True)
    df["AppointmentDay"] = pd.to_datetime(df["AppointmentDay"], errors="coerce", utc=True)

    # Normalize
    df["visit_status"] = df["No-show"].map({"Yes": "No-Show", "No": "Completed"})
    df["sms_reminder_sent"] = df["SMS_received"].astype(int).eq(1)

    # Deterministic department assignment (same as clinician report)
    departments = ["Family Medicine", "Internal Medicine", "Pediatrics", "Dermatology"]
    df["department"] = df["AppointmentID"].astype(int).mod(len(departments)).map(lambda i: departments[i])

    # Useful time columns
    df["visit_date"] = df["AppointmentDay"].dt.date
    appt_naive = df["AppointmentDay"].dt.tz_convert(None)
    df["visit_week"] = appt_naive.dt.to_period("W").astype(str)


    return df


def autosize_columns(ws, max_width=40):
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





def write_df(ws, df: pd.DataFrame):
    ws.append(list(df.columns))
    for row in df.itertuples(index=False):
        ws.append(list(row))


def build_kpis(df: pd.DataFrame) -> pd.DataFrame:
    total = len(df)
    no_shows = (df["visit_status"] == "No-Show").sum()
    completed = (df["visit_status"] == "Completed").sum()

    sms_rate = df["sms_reminder_sent"].mean() * 100
    no_show_rate = (no_shows / total) * 100 if total else 0

    # No-show split by SMS
    no_show_sms = df[df["sms_reminder_sent"]]["visit_status"].eq("No-Show").mean() * 100
    no_show_no_sms = df[~df["sms_reminder_sent"]]["visit_status"].eq("No-Show").mean() * 100

    # Lead time: days between scheduled and appointment
    lead_days = (df["AppointmentDay"] - df["ScheduledDay"]).dt.total_seconds() / (3600 * 24)
    lead_days = lead_days.clip(lower=0)  # sometimes weird negatives in datasets
    avg_lead = lead_days.mean()

    kpi_rows = [
        ("Report date (simulated)", str(SIM_TODAY.date())),
        ("Total appointments", total),
        ("Completed", completed),
        ("No-shows", no_shows),
        ("No-show rate (%)", round(no_show_rate, 2)),
        ("SMS reminder sent rate (%)", round(sms_rate, 2)),
        ("No-show rate when SMS sent (%)", round(no_show_sms, 2)),
        ("No-show rate when no SMS (%)", round(no_show_no_sms, 2)),
        ("Avg scheduling lead time (days)", round(avg_lead, 2)),
    ]
    return pd.DataFrame(kpi_rows, columns=["metric", "value"])


def build_by_department(df: pd.DataFrame) -> pd.DataFrame:
    g = df.groupby("department", as_index=False).agg(
        total_appointments=("AppointmentID", "count"),
        no_shows=("visit_status", lambda s: (s == "No-Show").sum()),
        sms_sent=("sms_reminder_sent", "sum"),
    )
    g["no_show_rate_pct"] = (g["no_shows"] / g["total_appointments"] * 100).round(2)
    g["sms_rate_pct"] = (g["sms_sent"] / g["total_appointments"] * 100).round(2)
    g = g.sort_values("no_show_rate_pct", ascending=False)
    return g


def build_sms_impact(df: pd.DataFrame) -> pd.DataFrame:
    impact = (
        df.groupby("sms_reminder_sent", as_index=False)
        .agg(
            total=("AppointmentID", "count"),
            no_shows=("visit_status", lambda s: (s == "No-Show").sum()),
        )
    )
    impact["no_show_rate_pct"] = (impact["no_shows"] / impact["total"] * 100).round(2)
    impact["sms_reminder_sent"] = impact["sms_reminder_sent"].map({True: "SMS Sent", False: "No SMS"})
    return impact


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    df = load_admin_view()

    kpis = build_kpis(df)
    by_dept = build_by_department(df)
    sms_impact = build_sms_impact(df)

    out_path = OUT_DIR / f"Admin_Report_{SIM_TODAY.date()}.xlsx"

    wb = Workbook()
    wb.remove(wb.active)

    # Sheet 1: KPI Summary
    ws1 = wb.create_sheet("KPI_Summary")
    write_df(ws1, kpis)
    style_header_row(ws1)
    autosize_columns(ws1)
    ws1.auto_filter.ref = f"A1:{get_column_letter(ws1.max_column)}{ws1.max_row}"

    # Make the "value" column look nice
    ws1.column_dimensions["A"].width = 32
    ws1.column_dimensions["B"].width = 24

    # Sheet 2: By Department
    ws2 = wb.create_sheet("By_Department")
    write_df(ws2, by_dept)
    style_header_row(ws2, header_fill="2F5597")
    autosize_columns(ws2)
    ws2.auto_filter.ref = f"A1:{get_column_letter(ws2.max_column)}{ws2.max_row}"

    # Sheet 3: SMS Impact
    ws3 = wb.create_sheet("SMS_Impact")
    write_df(ws3, sms_impact)
    style_header_row(ws3, header_fill="3B6E22")
    autosize_columns(ws3)
    ws3.auto_filter.ref = f"A1:{get_column_letter(ws3.max_column)}{ws3.max_row}"

    wb.save(out_path)

    print("\n=== Phase 2 Step 4: Admin Excel Report Generated ===")
    print(f"Saved: {out_path}")
    print(f"KPI rows: {len(kpis)}")
    print(f"Departments: {len(by_dept)}")
    print(f"SMS impact rows: {len(sms_impact)}")


if __name__ == "__main__":
    main()
