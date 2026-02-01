import pandas as pd
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, Reference
import sys

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
from config.settings import DATA_PATH, SIM_TODAY, RUNS_DIR
import bootstrap



# ----------------------------
# Paths / config
# ----------------------------
OUT_DIR = RUNS_DIR / str(SIM_TODAY.date()) / "quality"



def load_quality_view() -> pd.DataFrame:
    df = pd.read_csv(DATA_PATH)

    # Parse datetimes
    df["ScheduledDay"] = pd.to_datetime(df["ScheduledDay"], errors="coerce", utc=True)
    df["AppointmentDay"] = pd.to_datetime(df["AppointmentDay"], errors="coerce", utc=True)

    # Normalize fields
    df["visit_status"] = df["No-show"].map({"Yes": "No-Show", "No": "Completed"})
    df["is_no_show"] = df["visit_status"].eq("No-Show")
    df["sms_reminder_sent"] = df["SMS_received"].astype(int).eq(1)

    # Create a week bucket using tz-naive timestamps (so no timezone warnings/weirdness)
    appt_naive = df["AppointmentDay"].dt.tz_convert(None)
    df["week_start"] = appt_naive.dt.to_period("W-SUN").apply(lambda p: p.start_time.date())

    return df


def autosize_columns(ws, max_width=45):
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


def apply_filter(ws):
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"


def write_df(ws, df: pd.DataFrame):
    ws.append(list(df.columns))
    for row in df.itertuples(index=False):
        ws.append(list(row))


def build_weekly_trends(df: pd.DataFrame) -> pd.DataFrame:
    weekly = (
        df.groupby("week_start", as_index=False)
        .agg(
            total_appointments=("is_no_show", "count"),
            no_shows=("is_no_show", "sum"),
            sms_sent=("sms_reminder_sent", "sum"),
        )
        .sort_values("week_start")
    )

    weekly["no_show_rate_pct"] = (weekly["no_shows"] / weekly["total_appointments"] * 100).round(2)
    weekly["sms_rate_pct"] = (weekly["sms_sent"] / weekly["total_appointments"] * 100).round(2)

    # FIX: create a readable label column for chart categories
    weekly["week_label"] = weekly["week_start"].astype(str)

    # Put label first so charts are stable and readable
    weekly = weekly[
        [
            "week_label",
            "week_start",
            "total_appointments",
            "no_shows",
            "sms_sent",
            "no_show_rate_pct",
            "sms_rate_pct",
        ]
    ]
    return weekly


def build_weekly_sms_impact(df: pd.DataFrame) -> pd.DataFrame:
    # For each week, split by sms_sent True/False and compute rates
    pivot = (
        df.groupby(["week_start", "sms_reminder_sent"], as_index=False)
        .agg(
            total=("is_no_show", "count"),
            no_shows=("is_no_show", "sum"),
        )
    )
    pivot["no_show_rate_pct"] = (pivot["no_shows"] / pivot["total"] * 100).round(2)
    pivot["sms_group"] = pivot["sms_reminder_sent"].map({True: "SMS Sent", False: "No SMS"})

    # Make it wide (one row per week)
    wide = pivot.pivot(index="week_start", columns="sms_group", values="no_show_rate_pct").reset_index()
    wide = wide.sort_values("week_start")

    # FIX: readable label column
    wide["week_label"] = wide["week_start"].astype(str)

    # Put label first
    cols = ["week_label", "week_start"] + [c for c in wide.columns if c not in ["week_label", "week_start"]]
    wide = wide[cols]

    return wide


def add_line_chart(ws, title, y_cols, x_col=1, header_row=1, chart_cell="H2"):
    """
    Adds a line chart for specific columns in the worksheet.
    Uses a text label column for categories (x_col).
    Also forces tick labels to show (rotation + interval).
    """
    chart = LineChart()
    chart.title = title
    chart.y_axis.title = "Rate (%)"
    chart.x_axis.title = "Week Start"

    max_row = ws.max_row

    # Categories (X axis): label column (text)
    cats = Reference(ws, min_col=x_col, min_row=header_row + 1, max_row=max_row)

    for col in y_cols:
        data = Reference(ws, min_col=col, min_row=header_row, max_row=max_row)  # include header
        chart.add_data(data, titles_from_data=True)

    chart.set_categories(cats)

    # ---- FORCE LABELS TO SHOW ----
    # show every label (interval=1)
    chart.x_axis.tickLblSkip = 1
    chart.x_axis.tickMarkSkip = 1

    # rotate labels so they fit
    chart.x_axis.txPr = None  # ensure it's not locked by viewer defaults
    chart.x_axis.textRotation = 45

    # some viewers need these flags
    chart.x_axis.tickLblPos = "low"
    chart.x_axis.majorTickMark = "out"

    chart.height = 10
    chart.width = 22

    ws.add_chart(chart, chart_cell)



def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    df = load_quality_view()
    weekly = build_weekly_trends(df)
    sms_weekly = build_weekly_sms_impact(df)

    out_path = OUT_DIR / f"Quality_Report_{SIM_TODAY.date()}.xlsx"

    wb = Workbook()
    wb.remove(wb.active)

    # ----------------------------
    # Sheet 1: Weekly Trends
    # ----------------------------
    ws1 = wb.create_sheet("Weekly_Trends")
    write_df(ws1, weekly)

    style_header_row(ws1)
    autosize_columns(ws1)
    apply_filter(ws1)

    # weekly columns:
    # 1 week_label, 2 week_start, 3 total, 4 no_shows, 5 sms_sent, 6 no_show_rate_pct, 7 sms_rate_pct
    add_line_chart(
        ws1,
        title="Weekly No-Show Rate vs SMS Rate",
        y_cols=[6, 7],
        x_col=1,
        chart_cell="I2",
    )

    # ----------------------------
    # Sheet 2: Weekly SMS Impact
    # ----------------------------
    ws2 = wb.create_sheet("Weekly_SMS_Impact")
    write_df(ws2, sms_weekly)

    style_header_row(ws2, header_fill="2F5597")
    autosize_columns(ws2)
    apply_filter(ws2)

    headers = [c.value for c in ws2[1]]
    y_cols = []
    if "No SMS" in headers:
        y_cols.append(headers.index("No SMS") + 1)
    if "SMS Sent" in headers:
        y_cols.append(headers.index("SMS Sent") + 1)

    if y_cols:
        add_line_chart(
            ws2,
            title="No-Show Rate by SMS Group (Weekly)",
            y_cols=y_cols,
            x_col=1,
            chart_cell="I2",
        )

    # ----------------------------
    # Sheet 3: Notes
    # ----------------------------
    ws3 = wb.create_sheet("Notes")
    ws3["A1"] = "Quality Report Notes"
    ws3["A1"].font = Font(bold=True, size=14)

    notes = [
        "1) This report tracks weekly no-show rates and SMS reminder rates.",
        "2) If 'No-show rate when SMS sent' is higher, it doesn't mean SMS causes no-shows.",
        "   It usually means SMS was sent more often to higher-risk appointments (confounding).",
        "3) This project follows data minimization: no PHI fields are included in quality outputs.",
        f"4) Simulated report date used for overdue logic: {SIM_TODAY.date()}",
        "5) Educational prototype — not for medical decisions.",
    ]
    for i, line in enumerate(notes, start=3):
        ws3[f"A{i}"] = line

    ws3.column_dimensions["A"].width = 110

    wb.save(out_path)

    print("\n=== Phase 2 Step 5: Quality Excel Report Generated ===")
    print(f"Saved: {out_path}")
    print(f"Weeks in Weekly_Trends: {len(weekly)}")
    print(f"Weeks in Weekly_SMS_Impact: {len(sms_weekly)}")


if __name__ == "__main__":
    main()
