#!/usr/bin/env python3
"""Run all transition tracker generators."""
import subprocess
import sys
import os
from pathlib import Path

SCRIPTS_DIR = Path(__file__).parent
PROJECT_DIR = SCRIPTS_DIR.parent

GENERATORS = [
    "gen_master_tracker.py",
    "gen_kt_assessment.py",
    "gen_shadow_raid.py",
    "gen_operational_dashboards.py",
    "gen_word_docs.py",
]

def main():
    os.makedirs(PROJECT_DIR / "output" / "excel", exist_ok=True)
    os.makedirs(PROJECT_DIR / "output" / "word", exist_ok=True)
    os.makedirs(PROJECT_DIR / "output" / "research", exist_ok=True)

    failed = []
    for script in GENERATORS:
        path = SCRIPTS_DIR / script
        if not path.exists():
            print(f"  SKIP  {script} (not found)")
            continue
        print(f"\n{'='*60}")
        print(f"  Running {script}...")
        print(f"{'='*60}")
        result = subprocess.run(
            [sys.executable, str(path)],
            cwd=str(PROJECT_DIR),
            capture_output=False,
        )
        if result.returncode != 0:
            print(f"  FAIL  {script} (exit code {result.returncode})")
            failed.append(script)
        else:
            print(f"  OK    {script}")

    print(f"\n{'='*60}")
    if failed:
        print(f"  {len(failed)} script(s) failed: {', '.join(failed)}")
        sys.exit(1)
    else:
        print(f"  All {len(GENERATORS)} generators completed successfully.")
        print(f"  Output: {PROJECT_DIR / 'output'}/")
    print(f"{'='*60}")

if __name__ == "__main__":
    main()
