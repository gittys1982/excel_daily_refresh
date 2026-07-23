# Automated Enterprise Report Refresh Pipeline

## Project Overview
An enterprise-grade Python automation script designed to optimize daily corporate reporting pipelines. The script dynamically monitors shared cloud directories (e.g., Yandex.Disk/OneDrive) for incoming supply chain data, triggers headless MS Excel instances (`win32com`), executes background Power Query model updates, and manages error logging and daily task execution limits.

## Key Features
* **Smart Directory Watcher:** Scans specific network paths for newly modified source sheets, avoiding unnecessary computational overhead if data hasn't changed.
* **Idempotency Control:** Implements a localized tracking marker to guarantee the script executes heavy Power Query updates exactly once per day.
* **Headless ETL Execution:** Disables UI interaction (`ScreenUpdating`, `Visible`, `DisplayAlerts`) and force-kills asynchronous querying to lock sequential data data loads via Python.
* **Production-Grade Logging:** Includes multi-handler logging to monitor system behavior and debug network dropouts instantly.

## Tech Stack
* **Language:** Python
* **Libraries:** `os`, `sys`, `win32com.client`, `logging`, `datetime`
* **Target Environment:** MS Excel, Power Query Data Models
