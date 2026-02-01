import pandas as pd
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[1]
DATA_PATH = PROJECT_ROOT / "data" / "appointments_raw.csv"

SIM_TODAY = pd.Timestamp("2016-06-15", tz="UTC")
HASH_SALT = "healthcare-report-automation-v1"

RUNS_DIR = PROJECT_ROOT / "reports" / "runs"
