import os
import json
import random
import time
import socket
import subprocess
import shutil
import requests
import pandas as pd
from collections import OrderedDict
from openpyxl.styles import Alignment
from openpyxl import load_workbook
from requests.exceptions import Timeout

# =================================================
# CONFIGURATION
# =================================================

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

INPUT_FOLDER = os.path.join(BASE_DIR, "input")
OUTPUT_FOLDER = os.path.join(BASE_DIR, "output")
SKIPPED_FOLDER = os.path.join(BASE_DIR, "skipped")
PROCESSED_FOLDER = os.path.join(BASE_DIR, "processed")
WORKING_FOLDER = os.path.join(BASE_DIR, "working")

OUTPUT_EXCEL = os.path.join(OUTPUT_FOLDER, "Prep_Accessibility_Report_v1.2.xlsx")

JAR_PATH = r"C:\Users\leela\Desktop\pdfremediation-0.0.1-SNAPSHOT_v1.1.jar"
PORT = 8181
API_URL = f"http://localhost:{PORT}/pdfremediation/checker"
TOKEN = "YOUR_TOKEN"

for folder in [INPUT_FOLDER, OUTPUT_FOLDER, SKIPPED_FOLDER, PROCESSED_FOLDER, WORKING_FOLDER]:
    os.makedirs(folder, exist_ok=True)

headers = {
    "Authorization": f"Token {TOKEN}",
    "Content-Type": "application/json"
}

jar_process = None

# =================================================
# SERVER CONTROL
# =================================================

def wait_for_server(port, timeout=20):
    start = time.time()
    while True:
        try:
            with socket.create_connection(("localhost", port), timeout=2):
                return True
        except OSError:
            if time.time() - start > timeout:
                return False
            time.sleep(2)

def start_jar():
    global jar_process
    print(":rocket: Starting JAR server...")
    jar_process = subprocess.Popen(
        ["java", "-jar", JAR_PATH, f"--server.port={PORT}"],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL
    )
    if not wait_for_server(PORT):
        print(":x: Server failed to start.")
        return False
    print(":white_check_mark: JAR server ready.\n")
    return True

def stop_jar():
    global jar_process
    if jar_process:
        print(":octagonal_sign: Stopping JAR server...")
        jar_process.terminate()
        jar_process.wait()
        time.sleep(2)

# =================================================
# CHECK EXTRACTION
# =================================================

PRIORITY = {
    "Failed": 5,
    "Warning": 4,
    "Manual": 3,
    "Skipped": 2,
    "Passed": 1,
    "Info": 0
}

def map_status(status):
    if status == "Success":
        return "Passed"
    return status

def update_with_priority(checks, check_type, status):
    status = map_status(status)
    if status not in PRIORITY:
        return
    if check_type not in checks or PRIORITY[status] > PRIORITY[checks[check_type]]:
        checks[check_type] = status

def extract_checks(data, checks):
    """
    Recursively extracts accessibility checks from the JSON report.
    Skips granular 'Structure' and 'Parsing' errors that clutter the report.
    """
    blacklist = ["structure", "element", "root", "part", "parsing", "possibly", "status messages"]
    
    if isinstance(data, dict):
        if (
            "type" in data and
            "status" in data and
            "checker_Standards" in data
        ):
            check_type = str(data["type"]).strip().lower()
            
            # BLACKLIST FILTER: Skip granular/unnecessary items identified in user screenshot
            if not any(word in check_type for word in blacklist) and len(check_type) < 60:
                check_type = " ".join(check_type.split())
                status = data["status"]
                update_with_priority(checks, check_type, status)

        for key, value in data.items():
            if key.lower() == "error":
                continue
            if isinstance(value, (dict, list)):
                extract_checks(value, checks)

    elif isinstance(data, list):
        for item in data:
            extract_checks(item, checks)

# =================================================
# EXCEL
# =================================================

def rebuild_excel(current_session_rows=None):
    """
    Rebuilds the entire Excel report by reading ALL JSON files in the output folder.
    This ensures that old 'ghost' columns are removed and the report is always clean.
    """
    print(":gear: Consolidating report from all JSON data...")
    
    all_json_rows = []
    
    # Scan output folder for all JSON reports
    if os.path.exists(OUTPUT_FOLDER):
        json_files = [f for f in os.listdir(OUTPUT_FOLDER) if f.endswith("_v1.1.json")]
        
        for json_file in json_files:
            try:
                # Approximate PDF name from JSON name
                pdf_name = json_file.replace("_v1.1.json", ".pdf")
                
                with open(os.path.join(OUTPUT_FOLDER, json_file), "r", encoding="utf-8") as f:
                    report_data = json.load(f)
                
                checks = OrderedDict()
                extract_checks(report_data, checks)
                
                # Try to preserve Source ID if it was in the current session
                source_id = "N/A"
                if current_session_rows:
                    for r in current_session_rows:
                        if r["File Name"] == pdf_name:
                            source_id = r["Source ID"]
                            break
                
                row = {"File Name": pdf_name, "Source ID": source_id, **checks}
                all_json_rows.append(row)
            except Exception as e:
                print(f":warning: Error reading {json_file}: {e}")

    if not all_json_rows:
        print(":warning: No JSON data found to build report.")
        return

    df = pd.DataFrame(all_json_rows)

    # REMOVE KNOWN UNNECESSARY COLUMNS
    columns_to_remove = ["1.2 time-based media", "logical reading order", "colour contrast"]
    for col in columns_to_remove:
        if col in df.columns:
            df = df.drop(columns=[col])

    # Reorder columns to ensure File Name and Source ID are first
    cols = df.columns.tolist()
    primary_cols = ['File Name', 'Source ID']
    for p in reversed(primary_cols):
        if p in cols:
            cols.insert(0, cols.pop(cols.index(p)))
    df = df[cols]

    # Save to Excel (v1.2 as requested by user's screenshot context)
    report_path = os.path.join(OUTPUT_FOLDER, "Prep_Accessibility_Report_v1.2.xlsx")
    df.to_excel(report_path, index=False, sheet_name="Prep Accessibility Report")

    # Styling
    wb = load_workbook(report_path)
    ws = wb.active
    for col in ws.columns:
        max_len = max(len(str(cell.value)) if cell.value else 0 for cell in col)
        ws.column_dimensions[col[0].column_letter].width = max_len + 5
        for cell in col:
            cell.alignment = Alignment(horizontal="center", vertical="center")

    wb.save(report_path)
    print(f":bar_chart: Final Consolidated Excel Built: {report_path}\n")

# =================================================
# MAIN
# =================================================

if not start_jar():
    exit()

already_processed = set()

# 1. From existing Excel
if os.path.exists(OUTPUT_EXCEL):
    try:
        df_existing = pd.read_excel(OUTPUT_EXCEL, sheet_name="Prep Accessibility Report")
        if "File Name" in df_existing.columns:
            already_processed.update(df_existing["File Name"].astype(str).tolist())
    except Exception as e:
        print(f":warning: Could not read existing Excel file: {e}")

# 2. From Processed Folder
if os.path.exists(PROCESSED_FOLDER):
    already_processed.update(os.listdir(PROCESSED_FOLDER))

# 3. From Skipped Folder
if os.path.exists(SKIPPED_FOLDER):
    already_processed.update(os.listdir(SKIPPED_FOLDER))

# 4. From Output Folder (JSON files)
if os.path.exists(OUTPUT_FOLDER):
    for f in os.listdir(OUTPUT_FOLDER):
        if f.endswith(".json") and not f.endswith("_v1.1.json"): # Fallback for strictly .json
            already_processed.add(f.replace(".json", ".pdf"))
        elif f.endswith("_v1.1.json"):
            already_processed.add(f.replace("_v1.1.json", ".pdf"))

pdf_files = sorted([f for f in os.listdir(INPUT_FOLDER) if f.lower().endswith(".pdf")])

print(f":page_facing_up: Total PDFs Found: {len(pdf_files)}\n")

all_rows = []

for pdf_file in pdf_files:
    if pdf_file in already_processed:
        print(f":fast_forward: Skipping already processed file: {pdf_file}")
        continue

    print(f":page_facing_up: Processing: {pdf_file}")

    input_path = os.path.join(INPUT_FOLDER, pdf_file)
    working_path = os.path.join(WORKING_FOLDER, pdf_file)
    processed_path = os.path.join(PROCESSED_FOLDER, pdf_file)
    skipped_path = os.path.join(SKIPPED_FOLDER, pdf_file)

    source_id = random.randint(10000, 99999)

    shutil.copy2(input_path, working_path)

    payload = {
        "inputpdf": working_path.replace("\\", "/"),
        "password": "",
        "level": "null",
        "source_id": source_id
    }

    try:
        print(":hourglass_flowing_sand: Waiting for JAR response (max 20 seconds)...")
        response = requests.post(API_URL, headers=headers, json=payload, timeout=20)
        response.raise_for_status()
        report = response.json()
        print(":white_check_mark: Response received!")

    except Timeout:
        print(":alarm_clock: Timeout! Copying file to skipped folder.")
        shutil.copy2(input_path, skipped_path)
        all_rows.append({"File Name": pdf_file, "Source ID": source_id})
        stop_jar()
        start_jar()
        continue

    except Exception as e:
        print(f":x: Error: {e}")
        shutil.copy2(input_path, skipped_path)
        all_rows.append({"File Name": pdf_file, "Source ID": source_id})
        stop_jar()
        start_jar()
        continue

    # Success
    shutil.copy2(input_path, processed_path)

    json_path = os.path.join(OUTPUT_FOLDER, os.path.splitext(pdf_file)[0] + "_v1.1.json")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(report, f, indent=2)

    checks = OrderedDict()
    extract_checks(report, checks)

    row = {"File Name": pdf_file, "Source ID": source_id, **checks}
    all_rows.append(row)

stop_jar()
rebuild_excel(all_rows)

# Clean working folder
print(":broom: Cleaning working folder...")
for file in os.listdir(WORKING_FOLDER):
    try:
        os.remove(os.path.join(WORKING_FOLDER, file))
    except:
        pass
print(":white_check_mark: Working folder cleaned.")

print(":tada: ALL FILES COMPLETED")
print(":open_file_folder: Original files remain in input folder.")
print(":file_folder: Processed files copied to processed folder.")
print(":file_folder: Skipped files copied to skipped folder.")
print(f":bar_chart: Final Excel: {OUTPUT_EXCEL}")