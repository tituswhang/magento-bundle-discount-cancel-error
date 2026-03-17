"""
schedule_task.py
Registers generate_report.py as a Windows Scheduled Task.
Runs every weekday (Mon–Fri) at 08:34, non-interactively.

Run once to set up (re-run to update the schedule).

Usage:
    python schedule_task.py
"""

import subprocess
import sys  # for sys.exit
from pathlib import Path

TASK_NAME = "Magento Cancel Error Bundle Discount Auto"
BATCH     = Path(__file__).parent / "run_scheduled.bat"

print(f"Registering scheduled task: {TASK_NAME}")
print(f"  Batch:    {BATCH}")
print(f"  Schedule: Every weekday (Mon–Fri) at 08:34\n")

result = subprocess.run(
    [
        "schtasks", "/create",
        "/tn", TASK_NAME,
        "/tr", f'"{BATCH}"',
        "/sc", "WEEKLY",
        "/d",  "MON,TUE,WED,THU,FRI",
        "/st", "08:34",
        "/f",  # overwrite if task already exists
    ],
    capture_output=True,
    text=True,
)

if result.returncode == 0:
    print("Task created successfully.")
    print(f"To verify: open Task Scheduler and search for '{TASK_NAME}'")
else:
    print(f"ERROR: {result.stderr or result.stdout}")
    sys.exit(1)
