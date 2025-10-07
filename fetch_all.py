import os
import subprocess
import datetime

# -------------------------------
# BidSense Fetch Aggregator Script
# -------------------------------
# This script pulls new RFP data from all Phase-1 scrapers (DAS, POTS, etc.)
# and logs the fetch activity for scheduled runs.

LOG_FILE = "fetch_log.txt"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

def log(msg):
    timestamp = datetime.datetime.now().strftime("[%Y-%m-%d %H:%M:%S]")
    with open(os.path.join(BASE_DIR, LOG_FILE), "a", encoding="utf-8") as f:
        f.write(f"{timestamp} {msg}\n")
    print(f"{timestamp} {msg}")

def run_script(script_name):
    path = os.path.join(BASE_DIR, script_name)
    if not os.path.exists(path):
        log(f"❌ Missing: {script_name}")
        return False

    result = subprocess.run(["python", path], capture_output=True, text=True)
    if result.returncode == 0:
        log(f"✅ Success: {script_name}")
    else:
        log(f"⚠️ Error running {script_name}: {result.stderr}")
    return result.returncode == 0

def main():
    log("Starting full RFP fetch cycle...")

    scripts = [
        "seed_mb_das.py",
        "seed_mb_pots.py",
        "seed_master_all.py"
    ]

    for s in scripts:
        run_script(s)

    log("Fetch cycle complete.\n")

if __name__ == "__main__":
    main()
