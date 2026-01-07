# Fabric Capacity Metrics – Excel Cleaner & Aggregator

This repo processes **multiple exported Fabric Capacity Metrics usage tables** (Excel files) and produces a single consolidated workbook.

It:
- Keeps only the required columns
- Removes the last “footer” rows commonly present in exports (e.g., `Total`, blank row, `Applied filters: ...`)
- Sorts by **Total CU (s)** (descending) and keeps **Top 30** rows
- Groups by `(Workspace, Item kind, Item name, Operation, User)` and **sums** numeric columns
- Writes one output workbook: `combined_results.xlsx`
- Adds a cross-file summary sheet: **User Frequency** (counts how often each `(Workspace, Item name, User)` appears across all processed sheets)

## How to export the data from Fabric
1. Open **Fabric Capacity Metrics**.
2. Select the **capacity** you want to analyze.
3. Drill down to a specific **timepoint** to see detailed CU usage.
4. Export both tables:
   - **Interactive usage table**
   - **Background usage table**

Important: choose **“Export data with current layout”**.

## Put the exports in this folder
- Put all exported Excel files in the same folder as `process_excels.py`.
- Excel files are intentionally ignored by git via `.gitignore`, so you can publish this repo without uploading usage data.

## Setup
### Prerequisites
- Python 3.10+ (works with newer versions too)

### Create a venv + install packages (Windows PowerShell)
```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install pandas openpyxl
```

## Run
```powershell
python .\process_excels.py
```

## Output
- The script creates: `combined_results.xlsx`
- Each input Excel file becomes its own sheet (with the grouped + summed results)
- A sheet named **User Frequency** is added with columns:
  - `Workspace`, `Item name`, `User`, `Frequency` (sorted descending)

## Notes
- The script skips temporary Excel lock files like `~$*.xlsx`.
- The script skips `combined_results.xlsx` if it already exists.
