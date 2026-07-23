# excel_daily_refresh
# This can be implemented using Windows Task Scheduler for daily report updates, featuring a built-in search for new files.
import os
import sys
import logging
from datetime import datetime
import win32com.client as win32

# ==================== CONFIGURATION (ENVIRONMENT VARIABLES / PATHS) ====================
# Disguised internal corporate paths for NDA compliance
WATCH_FOLDER = r"C:\Data\Cloud_Share\Input_Directory_2026"
TARGET_FILE = r"G:\Departments\Analytics\Reports\Shipments_And_Shortages_2026.xlsx"
LOG_DIR = r"G:\Departments\Analytics\Scripts\Logs"
LOG_FILE = os.path.join(LOG_DIR, "report_refresh_log.txt")
MARKER_FILE = os.path.join(LOG_DIR, "daily_execution_marker.txt")
# =======================================================================================

try:
    if not os.path.exists(LOG_DIR):
        os.makedirs(LOG_DIR)
except Exception as e:
    print(f"Failed to create directory for log files: {e}")
    sys.exit(1)

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S',
    handlers=[
        logging.FileHandler(LOG_FILE, encoding='utf-8'),
        logging.StreamHandler(sys.stdout)
    ]
)

def check_and_refresh():
    logging.info("=== Starting Update Check ===")
    today = datetime.today().date()
    
    # CHECK 1: Verify if the report has already been refreshed today
    if os.path.exists(MARKER_FILE):
        with open(MARKER_FILE, "r") as f:
            last_date_str = f.read().strip()
            if last_date_str == str(today):
                logging.info(f"Report was already successfully refreshed today ({today}). Skipping task.")
                logging.info("=== Execution Completed ===\n")
                sys.exit(0)

    # CHECK 2: Validate source folder availability
    if not os.path.exists(WATCH_FOLDER):
        logging.error(f"Source folder not found: {WATCH_FOLDER}")
        sys.exit(1)
        
    has_new_files = False
    
    # CHECK 3: Detect new incoming files based on timestamp
    for filename in os.listdir(WATCH_FOLDER):
        if filename.startswith('~$') or not filename.lower().endswith(('.xlsx', '.xls', '.xlsm', '.xlsb')):
            continue
            
        file_path = os.path.join(WATCH_FOLDER, filename)
        file_mtime = datetime.fromtimestamp(os.path.getmtime(file_path)).date()
        
        if file_mtime == today:
            logging.info(f"New data file detected: {filename} (Modified: {file_mtime})")
            has_new_files = True
            break
            
    if not has_new_files:
        logging.info("No new files found for today. Awaiting next trigger interval.")
        logging.info("=== Verification Completed ===\n")
        sys.exit(0)
        
    if not os.path.exists(TARGET_FILE):
        logging.error(f"Target Excel file not found: {TARGET_FILE}")
        sys.exit(1)
        
    logging.info(f"Launching Excel Instance for: {TARGET_FILE}")
    excel = None
    workbook = None
    
    try:
        excel = win32.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False  # Disable screen rendering for performance
        
        workbook = excel.Workbooks.Open(TARGET_FILE)
        
        # Disable background querying to force sequential execution in Power Query
        for conn in workbook.Connections:
            try:
                if conn.Type == 1:
                    conn.OLEDBConnection.BackgroundQuery = False
                elif conn.Type == 2:
                    conn.ODBCConnection.BackgroundQuery = False
            except Exception:
                pass
        
        logging.info("Executing 'Refresh All' for internal Power Query models...")
        workbook.RefreshAll()
        excel.CalculateUntilAsyncQueriesDone()
        
        # Ensure Excel remains hidden if Power Query background threads reset the visibility flag
        if excel.Visible:
            excel.Visible = False            
      
        workbook.Save()
        
        # Write daily execution marker to prevent redundant API calls / server hits
        with open(MARKER_FILE, "w") as f:
            f.write(str(today))
            
        logging.info("Success! Data refresh complete. Daily execution marker updated.")
        
    except Exception as e:
        logging.error(f"Critical error during Excel refresh automation: {e}", exc_info=True)
        
    finally:
        if workbook:
            try: workbook.Close(SaveChanges=True)
            except Exception: pass
        if excel:
            try: excel.Quit()
            except Exception: pass
                
        del workbook
        del excel
        logging.info("Excel instance successfully terminated.")
        logging.info("=== Script Execution Completed ===\n")
        sys.exit(0)

if __name__ == "__main__":
    check_and_refresh()
