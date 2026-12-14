# Excel Merger & Data Cleaner (GUI)

A lightweight Windows desktop utility built with **Python**, **CustomTkinter**, and **Pandas** to automate merging and cleaning multiple Excel spreadsheets in a single click.

![App Screenshot](screenshot.png)

## Key Features
* **Multi-File Merging:** Select and combine multiple `.xlsx` or `.xls` spreadsheets simultaneously.
* **Smart Deduplication:** Automatically drops completely empty rows and removes duplicate records.
* **Text Formatting Cleanup:** Optional one-click whitespace stripping across all text columns.
* **User-Friendly Interface:** Clean dark-mode GUI designed for non-technical users (can be packaged as a standalone `.exe` via PyInstaller).

## Tech Stack
* **Python 3**
* **CustomTkinter** (Modern GUI)
* **Pandas & OpenPyXL** (Data processing & Excel I/O)
