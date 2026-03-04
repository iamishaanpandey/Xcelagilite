# XcelAgilite: Enterprise Excel Automation Engine

![Python](https://img.shields.io/badge/Python-3.10%2B-blue?logo=python&logoColor=white)
![PyQt6](https://img.shields.io/badge/PyQt6-GUI-41CD52?logo=qt&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-Data%2BProcessing-150458?logo=pandas&logoColor=white)
![Windows COM](https://img.shields.io/badge/win32com-Excel%20Interop-0078D4?logo=microsoft&logoColor=white)

## 📌 Project Overview
XcelAgilite is a high-performance, multi-threaded desktop application designed to automate complex, large-scale Excel data consolidation tasks. Engineered to replace fragile VBA scripts and manual VLOOKUPs, this tool drastically reduces reporting turnaround time from days to minutes while generating comprehensive audit logs for every cell modified.

## 🚀 Key Features
* **Multi-Threaded Processing:** Utilizes PyQt6 `QThread` workers to maintain a responsive GUI while executing heavy COM-based Excel operations in the background.
* **Self-Healing COM Engine:** Includes advanced error handling to catch Windows RPC server crashes and SharePoint sync file-locks, automatically restarting the Excel background process without failing the batch job.
* **Dynamic Data Mapping:** Matches multi-variable composite keys across hundreds of files to instantly update targeted datasets.
* **Intelligent Insertion & Formatting:** * Injects new columns dynamically based on relative anchor positions.
  * Normalizes messy date strings into strict Excel formatting.
  * Programmatically injects Data Validation (dropdowns) across thousands of rows.
* **Granular Audit Logging:** Automatically generates a comprehensive `.xlsx` transaction log detailing every cell changed, the old/new values, and operation success states.

## 🛠️ Technical Architecture
* **Frontend:** PyQt6 (Custom styled widgets, dynamic routing, real-time progress bars)
* **Backend:** Python, `pandas` (for fast memory lookups and data manipulation)
* **Excel Interop:** `win32com.client` (Directly interfaces with the native Windows Excel application for formatting preservation)
* **Packaging:** PyInstaller (Compiled as a standalone Windows `.exe`)

## 💻 Installation & Usage

### Prerequisites
* Windows OS (Required for `win32com` Excel interop)
* Microsoft Excel installed locally
* Python 3.10+

### Setup
1. Clone the repository:
   ```bash
   git clone [https://github.com/your-username/XcelAgilite.git](https://github.com/your-username/XcelAgilite.git)
   cd XcelAgilite
