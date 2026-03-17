"""
schedule_task.py
Registers generate_report.py as a Windows Scheduled Task.
Runs every Thursday at 09:00, non-interactively.

Run once to set up (re-run to update the schedule).

Usage:
    python schedule_task.py
"""

import subprocess
import sys
from pathlib import Path

TASK_NAME = "3P Auto - ESP HANDY REWARD Report"
BATCH     = Path(__file__).parent / "run_scheduled.bat"

print(f"Registering scheduled task: {TASK_NAME}")
print(f"  Batch:    {BATCH}")
print(f"  Schedule: Every Thursday at 09:00\n")

result = subprocess.run(
    [
        "schtasks", "/create",
        "/tn", TASK_NAME,
        "/tr", f'"{BATCH}"',
        "/sc", "WEEKLY",
        "/d",  "THU",
        "/st", "09:00",
        "/f",                 # overwrite if task already exists
    ],
    capture_output=True,
    text=True,
)

if result.returncode == 0:
    print("Task created successfully.")
    print("To verify: open Task Scheduler and search for:")
    print(f"  '{TASK_NAME}'")
else:
    print(f"ERROR: {result.stderr or result.stdout}")
    sys.exit(1)
