---

# 📊 Appointment Reporting Pipeline  
Automated Daily Report Generation for Clinician, Admin, and Quality Teams

This project simulates a real operational analytics pipeline:  
- Ingest raw appointment data  
- Process and clean it  
- Generate multiple stakeholder‑specific reports  
- Store each run in a date‑stamped folder  
- Allow configurable run dates for reproducibility  

---

## 📁 Project Structure

```
data/
  appointments_raw.csv

src/
  run_all_reports.py
  ...

reports/
  runs/
    <SIM_TODAY>/
      clinician/
      admin/
      quality/
```

---

## 🚀 Step 2 — Add the Dataset

Place your raw dataset here:

```
data/appointments_raw.csv
```

---

## 🧾 Step 3 — Generate All Reports (One Command)

Run the full reporting pipeline:

```bash
python src/run_all_reports.py
```

---

## 📦 Outputs

Each run is stored under:

```
reports/runs/<SIM_TODAY>/
```

### Example Output

```
reports/runs/2016-06-15/
  clinician/Clinician_Report_2016-06-15.xlsx
  admin/Admin_Report_2016-06-15.xlsx
  quality/Quality_Report_2016-06-15.xlsx
```

---
