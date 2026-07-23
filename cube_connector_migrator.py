import os
import zipfile
import shutil
import re

# ==================== CONFIGURATION (ENVIRONMENT VARIABLES / PATHS) ====================
# Disguised internal corporate paths for NDA compliance
TARGET_FOLDER = r"C:\Data\Corporate_Cubes\Connection_Migration_Batch"

# Endpoint parameters for the new analytical server infrastructure
NEW_URL = "http://enterprise-domain.com"
NEW_NAME = "://enterprise-domain.com"
OLD_PROVIDER = "Provider=MSOLAP.5"
NEW_PROVIDER = "Provider=MSOLAP.8"

# Arrays tracking legacy connection strings and endpoints to match and replace
OLD_URLS = [
    "http://legacy-cubes-internal.com",
    "http://81.0.0"
]
OLD_NAMES = [
    "http___legacy-cubes-internal.com_33155_olap_msmdpump.dll",
    "http___81.00.000.000_33155_olap_msmdpump.dll"
]

# Temporary directory allocated for decompiling XML structures within Excel open-xml archives
TEMP_DIR = os.path.join(TARGET_FOLDER, "temp_xml_extraction")
# =======================================================================================

print("Initializing bulk XML-level connection migration pipeline...")
success_count = 0
file_count = 0

if not os.path.exists(TARGET_FOLDER):
    print(f"Error: Target directory does not exist: {TARGET_FOLDER}")
    exit(1)

# Iterate through files in the target directory
for filename in os.listdir(TARGET_FOLDER):
    # Target only modern open-xml workbook formats (.xlsx and .xlsm)
    if filename.endswith((".xlsx", ".xlsm")) and not filename.startswith("~$"):
        file_count += 1
        file_path = os.path.join(TARGET_FOLDER, filename)
        
        # Flush the sandbox environment before processing each archive
        if os.path.exists(TEMP_DIR):
            shutil.rmtree(TEMP_DIR)
        os.makedirs(TEMP_DIR)
        
        try:
            # Extract Excel workbook file structure as a standard ZIP archive
            with zipfile.ZipFile(file_path, 'r') as zip_ref:
                zip_ref.extractall(TEMP_DIR)
            
            modified_any_file = False
            
            # Perform deep inspection across all configuration XML elements
            for root, dirs, files in os.walk(TEMP_DIR):
                for file in files:
                    if file.endswith(".xml"):
                        xml_file_path = os.path.join(root, file)
                        
                        # Fallback encoding management to bypass binary read errors safely
                        try:
                            with open(xml_file_path, 'r', encoding='utf-8', errors='ignore') as f:
                                content = f.read()
                        except Exception:
                            continue
                        
                        # Conditional flag validation to determine if replacement operations are required
                        need_update = False
                        if OLD_PROVIDER in content: need_update = True
                        for ou in OLD_URLS:
                            if ou in content: need_update = True
                        for on in OLD_NAMES:
                            if on in content: need_update = True
                        if "odcFile=" in content: need_update = True
                        
                        if need_update:
                            # A. DRIVER INFRASTRUCTURE UPDATE: Migrate legacy drivers to MSOLAP.8
                            if OLD_PROVIDER in content:
                                content = content.replace(OLD_PROVIDER, NEW_PROVIDER)
                                content = re.sub(re.escape(OLD_PROVIDER), NEW_PROVIDER, content, flags=re.IGNORECASE)

                            # B. ENDPOINT RE-MAPPING: Swap out decommissioned server URLs
                            for ou in OLD_URLS:
                                content = content.replace(ou, NEW_URL)
                            
                            # C. CONNECTION METADATA SYNC: Update internal tracking labels
                            for on in OLD_NAMES:
                                content = content.replace(on, NEW_NAME)
                            
                            # D. ODC BINDING STRIPPING: Remove tight external file dependencies
                            if "odcFile=" in content:
                                content = re.sub(r'odcFile="[^"]*"', '', content)
                                content = re.sub(r'sourceFile="[^"]*"', '', content)
                            
                            # Standardize back the modified configurations
                            with open(xml_file_path, 'w', encoding='utf-8', errors='ignore') as f:
                                f.write(content)
                            
                            modified_any_file = True
            
            # Recompile the binary archive structure if structural internal modifications occurred
            if modified_any_file:
                os.remove(file_path)  # Evict legacy spreadsheet instance
                
                with zipfile.ZipFile(file_path, 'w', zipfile.ZIP_DEFLATED) as zip_encode:
                    for root, dirs, files in os.walk(TEMP_DIR):
                        for file in files:
                            full_p = os.path.join(root, file)
                            rel_p = os.path.relpath(full_p, TEMP_DIR)
                            zip_encode.write(full_p, rel_p)
                            
                print(f"Successfully migrated connections in: {filename}")
                success_count += 1
            else:
                print(f"Workbook connections already fully compliant: {filename}")
                
        except Exception as e:
            print(f"Critical error processing asset {filename}: {e}")

# Housekeeping: Ensure sandbox environment is destroyed
if os.path.exists(TEMP_DIR):
    shutil.rmtree(TEMP_DIR)

print("\n=== FINAL MIGRATION SUMMARY ===")
print(f"Total files audited: {file_count}")
print(f"Successfully refactored (Target Endpoint Compliance & MSOLAP.8 Integration): {success_count}")
