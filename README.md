# 🧾 Excel Application Data Parser

This Python script automates the extraction and consolidation of application-specific data from multiple Excel workbooks. It supports one or many application identifiers (with optional names), generates individual summary files, and builds consolidated reports for easy analysis.

---

## ✅ Features

- ✅ Supports **single or multiple application IDs** (with optional names)
- ✅ Prioritizes and renames output from `main.xlsx` to **Workstream #2b Applications**
- ✅ Creates **one Excel file per application** under a structured folder:
  - Format: `app_summary_<app_name>_<app_id>.xlsx`
  - Output location: `output/<timestamp>/app_summary/`
- ✅ Creates **consolidated files per source workbook** (excluding `main.xlsx`):
  - Format: `source_summary_<source_filename>.xlsx`
  - Output location: `output/<timestamp>/`
- ✅ Creates a **consolidated Workstream report**:
  - File: `Workstream #2b Applications.xlsx`
  - Tab: `Workstream #2b Applications`
- ✅ Automatically sanitizes filenames for compatibility
- ✅ Saves all output into a **timestamped folder** inside `output/`

---

## 📂 Folder Structure

Example output structure:

```
output/
└── 2025-08-05_1745/
    ├── app_summary/
    │   ├── app_summary_FinanceApp_10023.xlsx
    │   └── app_summary_HRPortal_12345.xlsx
    ├── source_summary_app_interfaces.xlsx
    ├── source_summary_app_servers.xlsx
    └── Workstream #2b Applications.xlsx
```

---

## 📥 Input Formats

### 🔹 Multiple Application IDs (CSV format)

Must include headers:

```csv
app_id,app_name
10023,FinanceApp
12345,HRPortal
```

### 🔹 Single Application ID (Interactive)

The script will prompt:

```
Enter the Application ID to search for:
Enter the Application Name:
```

---

## 🛠 Requirements

- Python 3.8+
- Install dependencies:

```bash
pip install pandas openpyxl
```

---

## 🚀 How to Run

1. Place your source Excel files in the `input_workbooks/` folder.
2. Run the script:

```bash
python main.py
```

3. Follow the prompts to choose between single or multiple IDs.

---

## 📦 File Naming Notes

- `app_name` values are automatically sanitized for safe filenames.
- Tabs are named after the source file (or `"Workstream #2b Applications"` for `main.xlsx`).

---

## 🧹 Output Management

All generated files are stored inside a timestamped folder like:

```
output/2025-08-05_1745/
```

You can safely delete these folders after processing.

---

## 📌 License

MIT License. Use freely, modify, and share.

---

## 👨‍💻 Author

**Erick Perales**  
IT Architect | Cloud Migration Specialist
[https://github.com/peralese](https://github.com/peralese)