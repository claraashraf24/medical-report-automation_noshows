import sys
from pathlib import Path
import bootstrap
from config.settings import SIM_TODAY, RUNS_DIR



PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.append(str(PROJECT_ROOT))

import subprocess
from config.settings import SIM_TODAY, RUNS_DIR


def run(cmd):
    print(f"\n>>> Running: {' '.join(cmd)}")
    result = subprocess.run(cmd, cwd=PROJECT_ROOT)
    if result.returncode != 0:
        print("Stopped because a step failed.")
        sys.exit(result.returncode)

def main():
    run_dir = RUNS_DIR / str(SIM_TODAY.date())
    run_dir.mkdir(parents=True, exist_ok=True)

    run([sys.executable, "src/clinician_report_excel.py"])
    run([sys.executable, "src/admin_report_excel.py"])
    run([sys.executable, "src/quality_report_excel.py"])

    print("\n✅ Done.")
    print(f"All outputs are in: {run_dir}")

if __name__ == "__main__":
    main()
