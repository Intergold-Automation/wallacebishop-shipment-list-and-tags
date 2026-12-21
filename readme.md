# WallaceBishop Shipment List and Tags

A simple web tool that automates updating and checking **Shipment List** Excel files against **PO Confirmation** files on your network drive. Instead of manually looking up SKU numbers, descriptions, and prices row by row, you upload one file and get back an updated Shipment List, a Labels file, and a full check report.

---

## What It Does

When you upload a Shipment List (`.xlsx` or `.xlsm`), the tool automatically:

1. **Fills in `Order Type`** using the lookup rules in `mappings.xlsx`.


2. **Finds the matching PO Confirmation file** inside your network folder (and all subfolders).


3. **Pulls in `Sku#` and `Description`** for each matching `Style#`.


4. **Checks the numbers** (Quantity, Unit Cost, and Total Cost) against the PO Confirmation and marks each row as `True` (match) or `False` (mismatch).


5. **Creates a downloadable ZIP** containing both the updated Shipment List and a formatted Labels Excel file.



---

## Project Folder Structure

Keep all of these files together in the same folder:

```text
├── start.bat                  # Double-click this to launch the app on Windows
├── app.py                     # The web interface (Streamlit)
├── extractor.py               # The core logic that reads, matches, checks, and builds files
├── mappings.xlsx              # Lookup table mapping Order Characters -> Order Type
├── 10283-910283 Labels.xlsx   # Style template used for the output Labels file
└── python-embed/              # Portable Python folder (must contain required packages)
```

---

## How Information Flows

```text
  [Uploaded Shipment List]        [mappings.xlsx]         [PO Confirmation Folder]
       (.xlsx / .xlsm)       (Order Character -> Type)      (.xls / .xlsx / .xlsm)
              │                          │                           │
              └──────────────────────────┼───────────────────────────┘
                                         ▼
                           [extractor.py Processing]
                    1. Finds header rows (first 50 rows)
                    2. Resolves Order Type from Order#
                    3. Searches subfolders by Customer PO#
                    4. Matches Style# (and Ring Size if duplicated)
                    5. Fills Sku#, Description, and Order Type
                    6. Compares Qty, Unit Cost, Total Cost (True/False)
                                         │
                   ┌─────────────────────┴─────────────────────┐
                   ▼                                           ▼
        [On-Screen Dashboard]                          [Downloadable ZIP]
     • Summary metric counts                 • <name>_Updated.xlsx/.xlsm
     • Error & warning log                   • <prefix> Labels.xlsx
     • Row-by-row True/False table
```

---

## How to Use It

1. **Start the app:** Double-click the `.bat` launcher file. It uses `python-embed\python.exe` to open the tool in your web browser.
2. **Check the sidebar:**
   - Confirm the **PO Confirmation Root Folder** path is correct (default: `\\192.168.6.152\ignetmain\F-Drive\P-SALES\P-SALES-Vinod\Wallacebishop\PO Confirmation\2026`).
   - Make sure the sidebar shows green checkmarks for `mappings.xlsx` and your `*Labels*.xlsx` template.
3. **Upload your file:** Click to upload your Shipment List (`.xlsx` or `.xlsm`).
4. **Run it:** Click **Process Shipment List**.
5. **Review results:**
   - Look at the top cards for total rows, passed (`True`), failed (`False`), and errors logged.
   - Click **Download Output ZIP** to save your processed files.
   - Check the **Error & Warning Log** and the color-coded **Row-by-Row Validation Report** (green = `True`, red = `False`) for any mismatches.

---

## Output Files (Inside the ZIP)

- **`<original_name>_Updated.xlsx` (or `.xlsm`):** Your uploaded Shipment List with `Order Type`, `Sku#`, and `Description` filled in (existing macros are kept for `.xlsm` files).
- **`<prefix> Labels.xlsx`:** Formatted using your `*Labels*.xlsx` template with columns: `Design No`, `Description`, `Customer PO NO`, `SKU#`, and `Qty Pcs`.

---

## Required Excel Headers

Headers can appear anywhere in the **first 50 rows** of a sheet (spacing and upper/lower case do not matter):

- **Shipment List:** `order#`, `order type`, `qty`, `unit cost`, `total cost`, `customer po#`, `style#`, `sku#`, `description`, `size`
- **PO Confirmation:** `style#`, `sku#`, `description`, `qty`, `fob usd`, `remarks`, plus `toal value usd` or `total value usd`
- **`mappings.xlsx`:** `Order Character`, `Order Type`

---

## Good-to-Know Matching Rules

- **Order Type:** The tool splits `Order#` on `/`, `-`, `_`, or spaces and checks for an exact token match first (longest code first), then falls back to checking if the code appears anywhere inside `Order#`.
- **Duplicate `Style#` in a PO file:** If a style appears more than once, the tool looks for `Ring Size: <Size>` inside the PO file's `Remarks` column to pick the right row.
- **Number checks:** Values are considered equal if the difference is `0.001` or less.
- **Speed:** Once a PO folder is searched or a PO file is read, it is cached for the rest of that run so repeated PO numbers don't slow things down.
- **Temporary files:** Files starting with `~$` are automatically ignored.

---

## Requirements & Troubleshooting

**Required Python packages** (inside `python-embed`):
- `streamlit`, `pandas`, `openpyxl`, `xlrd` (needed for older `.xls` PO files) 3]

**Common issues:**
- **"`python-embed\python.exe` not found":** Make sure the `python-embed` folder is in the same directory as the `.bat` file.
- **"`mappings.xlsx` missing":** Place `mappings.xlsx` in the project folder.
- **PO folder inaccessible:** Verify your computer is connected to the office network and can open the path shown in the sidebar.
- **No `*Labels*.xlsx` template found:** The app still works, but falls back to simple default header styling for the Labels file.
