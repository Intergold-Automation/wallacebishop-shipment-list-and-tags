import io
import os
import re
import zipfile
from copy import copy
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
import pandas as pd


DEFAULT_PO_ROOT = r"\\192.168.6.152\ignetmain\F-Drive\P-SALES\P-SALES-Vinod\Wallacebishop\PO Confirmation\2026"

REQUIRED_FILE_A_HEADERS = [
    "order#",
    "order type",
    "qty",
    "unit cost",
    "total cost",
    "customer po#",
    "style#",
    "sku#",
    "description",
    "size",
]

REQUIRED_PO_HEADERS = [
    "style#",
    "sku#",
    "description",
    "qty",
    "fob usd",
    "remarks",
]


def _norm_header(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val).strip().lower())


def _norm_str(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def _to_float(val: Any) -> Optional[float]:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    cleaned = str(val).replace(",", "").replace("$", "").strip()
    if not cleaned:
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def _numbers_match(a: Optional[float], b: Optional[float], tol: float = 1e-3) -> bool:
    if a is None or b is None:
        return False
    return abs(a - b) <= tol


def find_header_row_openpyxl(ws, required_headers: List[str], max_rows: int = 50) -> Tuple[Optional[int], Dict[str, int]]:
    """
    Search the first `max_rows` rows of an openpyxl worksheet for the header row.
    Returns (1-based header_row_index, {normalized_header_name: 1-based_col_index}).
    """
    limit = min(max_rows, ws.max_row or 0)
    for r in range(1, limit + 1):
        col_map: Dict[str, int] = {}
        for c in range(1, (ws.max_column or 0) + 1):
            norm = _norm_header(ws.cell(r, c).value)
            if norm and norm not in col_map:
                col_map[norm] = c
        if all(req in col_map for req in required_headers):
            return r, col_map
    return None, {}


def find_header_row_df(df_raw: pd.DataFrame, required_headers: List[str], max_rows: int = 50) -> Tuple[Optional[int], Dict[str, int]]:
    """
    Search the first `max_rows` rows of a headerless DataFrame for the header row.
    Returns (0-based row_index, {normalized_header_name: 0-based_col_index}).
    """
    limit = min(max_rows, len(df_raw))
    for r in range(limit):
        col_map: Dict[str, int] = {}
        for c in range(df_raw.shape[1]):
            norm = _norm_header(df_raw.iat[r, c])
            if norm and norm not in col_map:
                col_map[norm] = c
        if all(req in col_map for req in required_headers):
            return r, col_map
    return None, {}


def load_order_type_mappings(mappings_path: Path) -> Tuple[List[Tuple[str, str]], List[str]]:
    """
    Reads mappings.xlsx and returns sorted (Order Character, Order Type) pairs + any errors.
    """
    errors: List[str] = []
    if not mappings_path.exists():
        errors.append(f"Reference mappings file not found at: {mappings_path}")
        return [], errors

    try:
        df_raw = pd.read_excel(mappings_path, header=None)
    except Exception as exc:
        errors.append(f"Failed to read mappings file '{mappings_path.name}': {exc}")
        return [], errors

    hdr_idx, col_map = find_header_row_df(df_raw, ["order character", "order type"], max_rows=50)
    if hdr_idx is None:
        errors.append(f"Headers 'Order Character' and 'Order Type' not found in first 50 rows of '{mappings_path.name}'.")
        return [], errors

    pairs: List[Tuple[str, str]] = []
    for r in range(hdr_idx + 1, len(df_raw)):
        char_val = _norm_str(df_raw.iat[r, col_map["order character"]])
        type_val = _norm_str(df_raw.iat[r, col_map["order type"]])
        if char_val and type_val:
            pairs.append((char_val, type_val))

    # Sort longest Order Character first to avoid partial substring collisions
    pairs.sort(key=lambda x: len(x[0]), reverse=True)
    return pairs, errors


def resolve_order_type(order_no: str, mappings: List[Tuple[str, str]]) -> Optional[str]:
    if not order_no:
        return None
    upper_order = order_no.upper()
    tokens = [t.strip() for t in re.split(r"[/\-_\s]+", upper_order) if t.strip()]

    # First check exact token match (e.g., 'LCM' in 'SO/26/LCM/933/4')
    for char_code, order_type in mappings:
        if char_code.upper() in tokens:
            return order_type

    # Fallback: substring containment check
    for char_code, order_type in mappings:
        if char_code.upper() in upper_order:
            return order_type

    return None


def find_po_confirmation_files(root_dir: str, customer_po: str) -> Tuple[List[Path], Optional[str]]:
    """
    Recursively searches `root_dir` and all nested subfolders for Excel files
    containing 'PO Confirmation - <customer_po>' anywhere in the filename,
    ignoring all whitespace and casing differences.
    """
    if not os.path.exists(root_dir):
        return [], f"PO Confirmation directory is inaccessible or does not exist: '{root_dir}'"

    po_clean = re.sub(r"\s+", "", customer_po).lower()
    target = f"poconfirmation-{po_clean}"
    pattern = re.compile(rf"{re.escape(target)}(?!\d)")

    valid_exts = {".xlsx", ".xlsm", ".xls"}
    matches: List[Path] = []

    try:
        for dirpath, _, filenames in os.walk(root_dir):
            for fname in filenames:
                if fname.startswith("~$"):
                    continue
                stem, ext = os.path.splitext(fname)
                if ext.lower() not in valid_exts:
                    continue
                clean_stem = re.sub(r"\s+", "", stem).lower()
                if pattern.search(clean_stem):
                    matches.append(Path(dirpath) / fname)
    except Exception as exc:
        return [], f"Error while searching PO directory '{root_dir}' for PO '{customer_po}': {exc}"

    return matches, None


def parse_po_confirmation_file(po_file: Path) -> Tuple[Optional[pd.DataFrame], Optional[Dict[str, int]], Optional[str]]:
    """
    Loads a PO Confirmation Excel file (.xls, .xlsx, .xlsm), finds its header row,
    and returns (data_rows_df, column_index_map, error_message).
    """
    try:
        ext = po_file.suffix.lower()
        if ext == ".xls":
            df_raw = pd.read_excel(po_file, header=None, engine="xlrd")
        else:
            df_raw = pd.read_excel(po_file, header=None, engine="openpyxl")
    except Exception as exc:
        return None, None, f"Failed to open PO file '{po_file.name}': {exc}"

    hdr_idx, col_map = find_header_row_df(df_raw, REQUIRED_PO_HEADERS, max_rows=50)
    if hdr_idx is None:
        return (
            None,
            None,
            f"Required headers (Style#, SKU#, Description, Qty, FOB USD, Remarks) not found in first 50 rows of '{po_file.name}'.",
        )

    # Handle spelling variation in PO files: 'Toal Value USD' vs 'Total Value USD'
    total_col = col_map.get("toal value usd")
    if total_col is None:
        total_col = col_map.get("total value usd")
    if total_col is None:
        return (
            None,
            None,
            f"Total value column ('Toal Value USD' or 'Total Value USD') not found in '{po_file.name}'.",
        )
    col_map["_total_usd"] = total_col

    data_df = df_raw.iloc[hdr_idx + 1 :].reset_index(drop=True)
    return data_df, col_map, None


def match_style_in_po(
    data_df: pd.DataFrame,
    col_map: Dict[str, int],
    style_no: str,
    size_val: str,
    po_filename: str,
    row_num: int,
) -> Tuple[Optional[pd.Series], Optional[str]]:
    """
    Matches `style_no` in the PO DataFrame. If multiple rows match, disambiguates
    using `Ring Size: <size_val>` inside the `Remarks` column.
    """
    style_col = col_map["style#"]
    remarks_col = col_map["remarks"]

    matched_rows: List[pd.Series] = []
    target_style = style_no.strip().upper()

    for _, row in data_df.iterrows():
        cell_style = _norm_str(row.iat[style_col]).upper()
        if cell_style == target_style:
            matched_rows.append(row)

    if len(matched_rows) == 0:
        return None, f"Row {row_num}: Style# '{style_no}' was not found in '{po_filename}'."

    if len(matched_rows) == 1:
        return matched_rows[0], None

    # Multiple rows found for this Style# -> disambiguate via Size vs Remarks ("Ring Size: <Size>")
    if not size_val:
        return (
            None,
            f"Row {row_num}: Multiple rows ({len(matched_rows)}) found for Style# '{style_no}' in '{po_filename}', "
            f"and Size is blank in the Shipment List so ring size could not be matched.",
        )

    size_pattern = re.compile(rf"ring\s*size\s*:\s*{re.escape(size_val.strip())}(?:\b|\s|$)", re.IGNORECASE)
    size_matched: List[pd.Series] = []
    for row in matched_rows:
        remarks_text = _norm_str(row.iat[remarks_col])
        if size_pattern.search(remarks_text):
            size_matched.append(row)

    if len(size_matched) == 0:
        return (
            None,
            f"Row {row_num}: Multiple rows ({len(matched_rows)}) found for Style# '{style_no}' in '{po_filename}', "
            f"but none contained 'Ring Size: {size_val}' in Remarks.",
        )

    if len(size_matched) > 1:
        return (
            None,
            f"Row {row_num}: Ambiguous match — {len(size_matched)} rows in '{po_filename}' matched both "
            f"Style# '{style_no}' and 'Ring Size: {size_val}'.",
        )

    return size_matched[0], None


def build_labels_workbook(
    label_rows: List[Dict[str, Any]],
    template_path: Optional[Path] = None,
) -> bytes:
    """
    Creates Output File B formatted like `10283-910283 Labels.xlsx`.
    Columns: Design No | Description | Customer PO NO | SKU# | Qty Pcs
    """
    headers = ["Design No", "Description", "Customer PO NO", "SKU#", "Qty Pcs"]
    header_styles = []
    data_styles = []

    if template_path and template_path.exists():
        tpl_wb = openpyxl.load_workbook(template_path)
        tpl_ws = tpl_wb.active
        for c in range(1, 6):
            h_cell = tpl_ws.cell(1, c)
            header_styles.append(
                {
                    "font": copy(h_cell.font),
                    "fill": copy(h_cell.fill),
                    "border": copy(h_cell.border),
                    "alignment": copy(h_cell.alignment),
                    "number_format": h_cell.number_format,
                }
            )
            d_cell = tpl_ws.cell(2, c)
            data_styles.append(
                {
                    "font": copy(d_cell.font),
                    "fill": copy(d_cell.fill),
                    "border": copy(d_cell.border),
                    "alignment": copy(d_cell.alignment),
                    "number_format": d_cell.number_format,
                }
            )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    for c_idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(1, c_idx, h_text)
        if header_styles:
            st = header_styles[c_idx - 1]
            cell.font = st["font"]
            cell.fill = st["fill"]
            cell.border = st["border"]
            cell.alignment = st["alignment"]
            cell.number_format = st["number_format"]
        else:
            cell.font = openpyxl.styles.Font(name="Calibri", size=11, bold=True)

    for r_offset, item in enumerate(label_rows, start=2):
        # Convert numeric Customer PO# back to int when purely digits so it matches template formatting
        po_val: Any = item["Customer PO#"]
        if isinstance(po_val, str) and po_val.isdigit():
            po_val = int(po_val)

        qty_val: Any = item["Qty"]
        if isinstance(qty_val, float) and qty_val.is_integer():
            qty_val = int(qty_val)

        row_vals = [
            item["Style#"],
            item["Description"],
            po_val,
            item["Sku#"],
            qty_val,
        ]
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(r_offset, c_idx, val)
            if data_styles:
                st = data_styles[c_idx - 1]
                cell.font = st["font"]
                cell.fill = st["fill"]
                cell.border = st["border"]
                cell.alignment = st["alignment"]
                cell.number_format = st["number_format"]
            else:
                cell.font = openpyxl.styles.Font(name="Calibri Light", size=11)

    # Auto-fit column widths with comfortable padding
    for col in ws.columns:
        max_len = 0
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        for cell in col:
            val_len = len(str(cell.value or ""))
            if val_len > max_len:
                max_len = val_len
        ws.column_dimensions[col_letter].width = max(max_len + 4, 14)

    out_buf = io.BytesIO()
    wb.save(out_buf)
    return out_buf.getvalue()


def process_shipment_file(
    uploaded_bytes: bytes,
    original_filename: str,
    po_root_dir: str = DEFAULT_PO_ROOT,
    project_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    """
    Main processing pipeline:
    1. Loads File A (xlsx/xlsm), finds headers within first 50 rows.
    2. Maps Order Type from `mappings.xlsx`.
    3. Searches `po_root_dir` recursively for `Summary PO Confirmation-<Customer PO#>`.
    4. Matches Style# (and Ring Size in Remarks if multiple Style# rows exist).
    5. Populates Sku#, Description, and Order Type in File A.
    6. Compares Qty, Unit Cost, Total Cost against PO Qty, FOB USD, Toal Value USD -> True/False.
    7. Packages Updated File A and Labels File B into a single ZIP archive.
    """
    if project_dir is None:
        project_dir = Path(__file__).resolve().parent

    logs: List[Dict[str, str]] = []
    report_rows: List[Dict[str, Any]] = []
    label_rows: List[Dict[str, Any]] = []

    def add_log(level: str, message: str):
        logs.append({"Level": level, "Message": message})

    # Load reference files (File D: mappings.xlsx, File E: Labels template)
    mappings_path = project_dir / "mappings.xlsx"
    mappings, map_errors = load_order_type_mappings(mappings_path)
    for err in map_errors:
        add_log("ERROR", err)

    labels_template_path: Optional[Path] = None
    for candidate in project_dir.glob("*Labels*.xlsx"):
        if not candidate.name.startswith("~$"):
            labels_template_path = candidate
            break

    is_xlsm = original_filename.lower().endswith(".xlsm")

    try:
        wb_edit = openpyxl.load_workbook(io.BytesIO(uploaded_bytes), keep_vba=is_xlsm, data_only=False)
        wb_eval = openpyxl.load_workbook(io.BytesIO(uploaded_bytes), keep_vba=False, data_only=True)
    except Exception as exc:
        add_log("ERROR", f"Unable to open uploaded Excel file '{original_filename}': {exc}")
        return {"success": False, "logs": logs, "report": [], "zip_bytes": None, "zip_filename": None}

    # Locate target worksheet and header row within first 50 rows
    target_sheet_name: Optional[str] = None
    header_row_idx: Optional[int] = None
    col_map: Dict[str, int] = {}

    for sname in wb_edit.sheetnames:
        r_idx, c_map = find_header_row_openpyxl(wb_edit[sname], REQUIRED_FILE_A_HEADERS, max_rows=50)
        if r_idx is not None:
            target_sheet_name = sname
            header_row_idx = r_idx
            col_map = c_map
            break

    if target_sheet_name is None or header_row_idx is None:
        add_log(
            "ERROR",
            f"Could not find required headers ({', '.join(REQUIRED_FILE_A_HEADERS)}) within the first 50 rows of '{original_filename}'.",
        )
        return {"success": False, "logs": logs, "report": [], "zip_bytes": None, "zip_filename": None}

    ws_edit = wb_edit[target_sheet_name]
    ws_eval = wb_eval[target_sheet_name]

    # Cache PO searches and parsed PO files so repeated Customer PO# values don't re-scan network folders
    po_search_cache: Dict[str, Tuple[List[Path], Optional[str]]] = {}
    po_parsed_cache: Dict[Path, Tuple[Optional[pd.DataFrame], Optional[Dict[str, int]], Optional[str]]] = {}

    for r in range(header_row_idx + 1, (ws_edit.max_row or 0) + 1):
        # Skip completely empty separator rows
        row_values = [ws_eval.cell(r, c).value for c in range(1, (ws_eval.max_column or 0) + 1)]
        if all(v is None or str(v).strip() == "" for v in row_values):
            continue

        order_no = _norm_str(ws_eval.cell(r, col_map["order#"]).value)
        cust_po = _norm_str(ws_eval.cell(r, col_map["customer po#"]).value)
        style_no = _norm_str(ws_eval.cell(r, col_map["style#"]).value)
        size_val = _norm_str(ws_eval.cell(r, col_map["size"]).value)

        qty_a = _to_float(ws_eval.cell(r, col_map["qty"]).value)
        unit_cost_a = _to_float(ws_eval.cell(r, col_map["unit cost"]).value)
        total_cost_a = _to_float(ws_eval.cell(r, col_map["total cost"]).value)

        # Skip summary/total rows at the bottom that have no Order#, Customer PO#, and Style#
        if not order_no and not cust_po and not style_no:
            continue

        row_errors: List[str] = []

        # 1. Populate Order Type via mappings.xlsx
        mapped_order_type = resolve_order_type(order_no, mappings)
        if mapped_order_type:
            ws_edit.cell(r, col_map["order type"]).value = mapped_order_type
        else:
            msg = f"Row {r}: No matching Order Character found in mappings.xlsx for Order# '{order_no}'."
            row_errors.append(msg)
            add_log("WARNING", msg)

        # 2. Search PO Confirmation file and extract SKU#, Description & validate numbers
        matched_sku = _norm_str(ws_eval.cell(r, col_map["sku#"]).value)
        matched_desc = _norm_str(ws_eval.cell(r, col_map["description"]).value)
        po_qty: Optional[float] = None
        po_fob: Optional[float] = None
        po_total: Optional[float] = None
        all_match = False
        matched_po_filename = ""

        if not cust_po:
            msg = f"Row {r}: Customer PO# is blank; skipped PO lookup."
            row_errors.append(msg)
            add_log("ERROR", msg)
        elif not style_no:
            msg = f"Row {r}: Style# is blank for Customer PO# '{cust_po}'; skipped PO lookup."
            row_errors.append(msg)
            add_log("ERROR", msg)
        else:
            if cust_po not in po_search_cache:
                po_search_cache[cust_po] = find_po_confirmation_files(po_root_dir, cust_po)
            po_files, search_err = po_search_cache[cust_po]

            if search_err:
                row_errors.append(f"Row {r}: {search_err}")
                add_log("ERROR", f"Row {r}: {search_err}")
            elif len(po_files) == 0:
                msg = f"Row {r}: No PO Confirmation file found matching 'Summary PO Confirmation-{cust_po}' in '{po_root_dir}'."
                row_errors.append(msg)
                add_log("ERROR", msg)
            else:
                if len(po_files) > 1:
                    found_names = ", ".join(p.name for p in po_files)
                    warn_msg = (
                        f"Row {r}: Multiple PO Confirmation files found for PO '{cust_po}' ({found_names}). "
                        f"Using '{po_files[0].name}'."
                    )
                    add_log("WARNING", warn_msg)

                target_po_file = po_files[0]
                matched_po_filename = target_po_file.name

                if target_po_file not in po_parsed_cache:
                    po_parsed_cache[target_po_file] = parse_po_confirmation_file(target_po_file)
                po_df, po_col_map, parse_err = po_parsed_cache[target_po_file]

                if parse_err or po_df is None or po_col_map is None:
                    err_text = f"Row {r}: {parse_err}"
                    row_errors.append(err_text)
                    add_log("ERROR", err_text)
                else:
                    matched_row, match_err = match_style_in_po(
                        po_df, po_col_map, style_no, size_val, target_po_file.name, r
                    )
                    if match_err or matched_row is None:
                        row_errors.append(match_err or f"Row {r}: Style# '{style_no}' match failed.")
                        add_log("ERROR", match_err or f"Row {r}: Style# '{style_no}' match failed.")
                    else:
                        matched_sku = _norm_str(matched_row.iat[po_col_map["sku#"]])
                        matched_desc = _norm_str(matched_row.iat[po_col_map["description"]])

                        ws_edit.cell(r, col_map["sku#"]).value = matched_sku
                        ws_edit.cell(r, col_map["description"]).value = matched_desc

                        po_qty = _to_float(matched_row.iat[po_col_map["qty"]])
                        po_fob = _to_float(matched_row.iat[po_col_map["fob usd"]])
                        po_total = _to_float(matched_row.iat[po_col_map["_total_usd"]])

                        qty_ok = _numbers_match(qty_a, po_qty)
                        unit_ok = _numbers_match(unit_cost_a, po_fob)
                        total_ok = _numbers_match(total_cost_a, po_total)
                        all_match = qty_ok and unit_ok and total_ok

                        if not all_match:
                            mismatches = []
                            if not qty_ok:
                                mismatches.append(f"Qty (File A={qty_a} vs PO={po_qty})")
                            if not unit_ok:
                                mismatches.append(f"Unit Cost (File A={unit_cost_a} vs FOB USD={po_fob})")
                            if not total_ok:
                                mismatches.append(f"Total Cost (File A={total_cost_a} vs Total Value USD={po_total})")
                            mismatch_msg = (
                                f"Row {r} [PO {cust_po} | Style {style_no}]: Value mismatch -> " + "; ".join(mismatches)
                            )
                            row_errors.append(mismatch_msg)
                            add_log("ERROR", mismatch_msg)

        report_rows.append(
            {
                "Row": r,
                "Order#": order_no,
                "Order Type": mapped_order_type or "",
                "Customer PO#": cust_po,
                "Style#": style_no,
                "Size": size_val,
                "Sku#": matched_sku,
                "Description": matched_desc,
                "File A Qty": qty_a,
                "PO Qty": po_qty,
                "File A Unit Cost": unit_cost_a,
                "PO FOB USD": po_fob,
                "File A Total Cost": total_cost_a,
                "PO Total USD": po_total,
                "Match Status": all_match,
                "PO File": matched_po_filename,
                "Notes / Errors": " | ".join(row_errors) if row_errors else "OK",
            }
        )

        label_rows.append(
            {
                "Style#": style_no,
                "Description": matched_desc,
                "Customer PO#": cust_po,
                "Sku#": matched_sku,
                "Qty": qty_a if qty_a is not None else "",
            }
        )

    # Save Updated File A to memory
    updated_a_buf = io.BytesIO()
    wb_edit.save(updated_a_buf)
    updated_a_bytes = updated_a_buf.getvalue()

    # Build Output File B (Labels Excel)
    labels_b_bytes = build_labels_workbook(label_rows, template_path=labels_template_path)

    # Derive clean output filenames
    stem = Path(original_filename).stem
    ext_a = Path(original_filename).suffix
    out_a_name = f"{stem}_Updated{ext_a}"

    prefix_match = re.match(r"^(\d+(?:-\d+)*)", stem)
    labels_prefix = prefix_match.group(1) if prefix_match else stem
    out_b_name = f"{labels_prefix} Labels.xlsx"
    zip_name = f"{labels_prefix}_Processed_Output.zip"

    # Package both Excel files into a single ZIP
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(out_a_name, updated_a_bytes)
        zf.writestr(out_b_name, labels_b_bytes)

    return {
        "success": True,
        "logs": logs,
        "report": report_rows,
        "zip_bytes": zip_buf.getvalue(),
        "zip_filename": zip_name,
        "out_a_name": out_a_name,
        "out_b_name": out_b_name,
    }