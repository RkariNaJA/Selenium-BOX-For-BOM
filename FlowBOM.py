# Run the whole BOM flow end to end: main.py (download from BOX) -> adjustFile.py (format + SSIS import)
import os
import subprocess
import sys
from datetime import datetime

from dotenv import load_dotenv

# ========================================
#               LOAD ENV
# ========================================
load_dotenv()

# Keep emoji / Thai output from blowing up on legacy Windows code pages
try:
    # line_buffering keeps our messages in order with the child scripts' output
    sys.stdout.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)
except Exception:
    pass

def env_or(name, default):
    """os.getenv, but a blank value in .env also falls back to the default."""
    value = os.getenv(name, "").strip()
    return value if value else default


# Folder that holds the scripts — defaults to this file's own folder
base_path = env_or("FLOWBOM_BASE_PATH", os.path.dirname(os.path.abspath(__file__)))

# ---------------- LOG PATH ----------------
desktop_path = env_or("DESKTOP_PATH", os.path.join(os.path.expanduser("~"), "Desktop"))

log_filename = env_or("FLOWBOM_LOG_FILE", "FlowBOM_Log.txt")
log_file = os.path.join(desktop_path, log_filename)

RUN_ID = env_or("FLOWBOM_RUN_ID", "FLOWBOM_NIKE")

# adjustFile.py reads the workbooks main.py downloads, so a failed download
# means the rest of the chain has nothing to work with. true -> stop early.
stop_on_fail = env_or("FLOWBOM_STOP_ON_FAIL", "true").lower() == "true"

# -------- MULTILINE PARSING --------
scripts_env = env_or("FLOWBOM_SCRIPTS", "main.py, adjustFile.py")
scripts_env = scripts_env.strip().strip('"').strip("'")
scripts_env = scripts_env.replace("\n", " ").replace("\t", " ")
scripts_env = scripts_env.replace("  ", " ")

scripts_to_run = [s.strip() for s in scripts_env.split(",") if s.strip()]

if not scripts_to_run:
    raise Exception("❌ ไม่มีรายการ FLOWBOM_SCRIPTS ในไฟล์ .env")


# ========================================
#           START EXECUTION
# ========================================
start_time = datetime.now()
success = 0
fail = 0
results = []      # (script, "SUCCESS" | "FAILED" | "SKIPPED" | "NOT FOUND")
stopped_early = False

print(f"🚀 เริ่มรัน FLOW BOM (Process: {RUN_ID})")
print(f"📂 Script folder: {base_path}")
print("=" * 80)

for script in scripts_to_run:
    if stopped_early:
        print(f"⏭️ ข้าม: {script} (หยุดเพราะขั้นก่อนหน้าล้มเหลว)")
        results.append((script, "SKIPPED"))
        continue

    script_path = os.path.join(base_path, script)

    if not os.path.exists(script_path):
        print(f"⚠️ ไม่พบไฟล์: {script_path}")
        fail += 1
        results.append((script, "NOT FOUND"))
        if stop_on_fail:
            stopped_early = True
        continue

    print(f"➡️ รันไฟล์: {script}")
    step_start = datetime.now()

    try:
        # sys.executable keeps the child on the same interpreter / venv as this runner
        subprocess.run([sys.executable, script_path], check=True, cwd=base_path)
        elapsed = datetime.now() - step_start
        print(f"✅ เสร็จสิ้น: {script} ({elapsed})")
        success += 1
        results.append((script, "SUCCESS"))
    except subprocess.CalledProcessError as e:
        print(f"❌ Error ในไฟล์ {script}: {e}")
        fail += 1
        results.append((script, "FAILED"))
        if stop_on_fail:
            stopped_early = True

    print("-" * 80)


# ========================================
#       SAVE SUMMARY LOG
# ========================================
end_time = datetime.now()
status_text = "SUCCESS" if fail == 0 else "FAILED"

os.makedirs(os.path.dirname(log_file), exist_ok=True)
with open(log_file, "a", encoding="utf-8") as log:
    log.write("\n=============================================\n")
    log.write(f"Process: {RUN_ID}\n")
    log.write(f"Start Time: {start_time.strftime('%Y-%m-%d %H:%M:%S')}\n")
    log.write(f"DateTime:   {end_time.strftime('%Y-%m-%d %H:%M:%S')}\n")
    log.write(f"Duration: {end_time - start_time}\n")
    log.write(f"Status: {status_text}\n")
    log.write(f"Success Count: {success}\n")
    log.write(f"Failed Count: {fail}\n")
    for script, step_status in results:
        log.write(f"  - {script}: {step_status}\n")
    log.write("=============================================\n")

print(f"\n📊 สรุป: SUCCESS={success} / FAILED={fail} → {status_text}")
print(f"📄 Log saved to: {log_file}")

# Non-zero exit so Task Scheduler / SSIS sees the failure
sys.exit(0 if fail == 0 else 1)
