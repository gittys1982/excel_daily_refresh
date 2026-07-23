# Retail Analytics & Workflow Automation Kit

## Project Overview
An enterprise-grade automation toolkit developed to optimize corporate data pipelines, maintain infrastructure compliance, and eliminate manual overhead across retail networks. This repository features production-grade Python scripts that handle asynchronous reporting tasks and automate internal metadata re-mapping for large-scale enterprise reporting systems.

---

## Repository Contents

### 1. Daily Report Refresh Pipeline (`refresh_code.py`)
* **Core Function:** Monitors corporate shared cloud storage networks, automates application-layer spreadsheet refreshes, and manages local runtime execution states.
* **Key Features:**
  * **Directory Monitoring:** Scans dedicated folders for incoming raw sheets, preventing redundant system updates if source tables remain unchanged.
  * **Idempotency Controls:** Implements tracking markers to restrict heavy data transformations (Power Query/OLAP execution) to exactly once per day.
  * **Headless Execution:** Programmatically controls `win32com` instances to hide Excel UI elements, disable background asynchronous polling, and force linear sequential execution.

### 2. OLAP Cube Connection Migrator (`cube_connection_migrator.py`)
* **Core Function:** Executes zero-downtime structural modifications inside corporate Open-XML spreadsheets (`.xlsx`/`.xlsm`) during enterprise data architecture and server migrations.
* **Key Features:**
  * **Low-Level XML Parsing:** Decompiles standard workbooks using `zipfile` libraries to inject server connectivity properties directly into configuration elements without launching GUI software.
  * **Bulk Connection Re-mapping:** Mass replaces outdated OLAP connection strings, decommissioned internal IP addresses, and legacy metadata tags.
  * **Driver Upgrades & Asset Decoupling:** Upgrades driver configurations (e.g., migrating `MSOLAP.5` to `MSOLAP.8`) and strips brittle absolute path dependencies (`odcFile`), preserving broken cross-channel network reporting structures.

---

## Technical Architecture & Tools
* **Development Environment:** Python 3.x
* **Core Libraries:** `os`, `sys`, `zipfile`, `shutil`, `re`, `logging`, `datetime`, `win32com.client`
* **Target Infrastructures:** Microsoft Excel Data Models, Power Query Pipelines, SQL Server Analysis Services (SSAS) OLAP / Tabular Cubes.
