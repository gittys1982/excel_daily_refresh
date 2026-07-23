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

### 3. Automated SKU Registry Form Generator (`sku_form_generator.vba`)
* **Core Function:** Generates clean, hardcoded monthly reporting templates out of live internal enterprise sheets, eliminating background data query dependencies.
* **Key Features:**
  * **Dynamic Naming & Versioning:** Automatically computes historical reporting intervals and interacts with host `FileSystemObject` engines to handle clean incremental versioning (`v1`, `v2`, `v3`).
  * **Layout Stabilization:** Programmatically transfers structural boundaries (column widths, conditional formatting, values) into sandboxed data packages.

### 4. Direct SMTP CDO Report Dispatcher (`automated_email_sender.vba`)
* **Core Function:** Implements a headless email transfer protocol to sweep data repositories and route newly modified ingestion sheets directly to external partners.
* **Key Features:**
  * **Algorithmic File Matching:** Uses dynamic directory loops to locate and validate the most contemporary file package within shared networks.
  * **MIME Overriding:** Bypasses Outlook local security layer bottlenecks by constructing direct CDO transport configurations over encrypted SSL/SMTP endpoints.
