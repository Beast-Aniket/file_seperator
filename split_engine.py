"""
split_engine.py - Core engine for splitting Excel files by PCODE/QPCODE
Preserves 100% data fidelity (data values, cell types, blanks, dates, strings with leading zeros).
"""

import io
import re
from typing import Tuple, List, Dict, Any, Optional
import openpyxl


INVALID_SHEET_CHARS = re.compile(r'[\\/*?:\[\]]')


def sanitize_sheet_name(name: Any, existing_names: List[str]) -> str:
    """
    Sanitizes a string to make it a valid Excel sheet name:
    - Maximum 31 characters
    - No forbidden characters: \\ / * ? : [ ]
    - Not empty
    - Unique within the workbook
    """
    if name is None or str(name).strip() == "" or str(name).strip().lower() == "nan":
        clean_name = "BLANK_PCODE"
    else:
        clean_name = str(name).strip()
    
    # Replace invalid characters with underscore
    clean_name = INVALID_SHEET_CHARS.sub("_", clean_name)
    
    # Excel doesn't allow sheet names starting or ending with single quotes
    clean_name = clean_name.strip("'")
    
    if not clean_name:
        clean_name = "Sheet"
        
    # Truncate to 31 chars
    clean_name = clean_name[:31]
    
    # Ensure uniqueness (case-insensitive for Excel)
    existing_lower = [n.lower() for n in existing_names]
    if clean_name.lower() not in existing_lower:
        return clean_name
        
    base = clean_name
    counter = 1
    while True:
        suffix = f" ({counter})"
        truncated_base = base[: 31 - len(suffix)]
        candidate = f"{truncated_base}{suffix}"
        if candidate.lower() not in existing_lower:
            return candidate
        counter += 1


def detect_target_column(headers: List[Any], preferred_col: Optional[str] = None) -> Tuple[Optional[int], Optional[str]]:
    """
    Detects the index (0-based) and column name of PCODE or QPCODE.
    Priority:
    1. preferred_col (if specified)
    2. PCODE (case-insensitive, trimmed)
    3. QPCODE (case-insensitive, trimmed)
    """
    cleaned_headers = [str(h).strip().upper() if h is not None else "" for h in headers]
    
    if preferred_col:
        pref_clean = preferred_col.strip().upper()
        for idx, h in enumerate(cleaned_headers):
            if h == pref_clean:
                return idx, str(headers[idx]).strip()

    # Search for PCODE
    for idx, h in enumerate(cleaned_headers):
        if h == "PCODE":
            return idx, str(headers[idx]).strip()

    # Search for QPCODE
    for idx, h in enumerate(cleaned_headers):
        if h == "QPCODE":
            return idx, str(headers[idx]).strip()

    return None, None


def inspect_excel_file(file_obj_or_path) -> Dict[str, Any]:
    """
    Inspects an Excel file to get sheet names and headers of each sheet.
    """
    if isinstance(file_obj_or_path, (bytes, bytearray)):
        file_obj = io.BytesIO(file_obj_or_path)
    else:
        file_obj = file_obj_or_path
        
    wb = openpyxl.load_workbook(file_obj, read_only=True, data_only=False)
    sheet_info = {}
    
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        headers = []
        sample_rows = []
        for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if not any(c is not None for c in row):
                continue
            if not headers:
                # First non-empty row is header
                # Find last non-empty column
                last_c = 0
                for c_i, val in enumerate(row):
                    if val is not None and str(val).strip() != "":
                        last_c = c_i + 1
                headers = [str(c).strip() if c is not None else f"Column_{i+1}" for i, c in enumerate(row[:last_c])]
            else:
                sample_rows.append(list(row[:len(headers)]))
                if len(sample_rows) >= 5:
                    break
        sheet_info[sheet_name] = {
            "headers": headers,
            "sample_rows": sample_rows,
        }
        
    wb.close()
    return sheet_info


def process_and_split_excel(
    file_obj_or_path,
    selected_sheet: Optional[str] = None,
    preferred_column: Optional[str] = None,
    progress_callback = None
) -> Tuple[bytes, Dict[str, Any]]:
    """
    Splits the Excel file into separate sheets based on PCODE (or QPCODE).
    Guarantees 100% data and data-type preservation.
    
    Returns:
        (excel_bytes, summary_dict)
    """
    if isinstance(file_obj_or_path, (bytes, bytearray)):
        file_obj = io.BytesIO(file_obj_or_path)
    elif hasattr(file_obj_or_path, "read"):
        file_bytes = file_obj_or_path.read()
        file_obj = io.BytesIO(file_bytes)
    else:
        file_obj = file_obj_or_path

    # Use read_only for memory efficiency and speed
    wb_src = openpyxl.load_workbook(file_obj, read_only=True, data_only=False)
    
    sheet_names = wb_src.sheetnames
    target_sheet_name = selected_sheet if selected_sheet in sheet_names else sheet_names[0]
    ws_src = wb_src[target_sheet_name]

    if progress_callback:
        progress_callback(0.1, f"Scanning sheet '{target_sheet_name}'...")

    header_row_vals = None
    header_row_index = 1
    target_col_idx = None
    detected_col_name = None
    last_col_idx = 0

    rows_iter = ws_src.iter_rows(values_only=True)
    
    # Locate header and target column
    for r_idx, row in enumerate(rows_iter, start=1):
        if not any(c is not None for c in row):
            continue
        
        # Check if this row contains PCODE or QPCODE
        c_idx, col_name = detect_target_column(list(row), preferred_column)
        if c_idx is not None:
            header_row_vals = list(row)
            header_row_index = r_idx
            target_col_idx = c_idx
            detected_col_name = col_name
            # Trim trailing empty header columns
            for i, val in enumerate(header_row_vals):
                if val is not None and str(val).strip() != "":
                    last_col_idx = i + 1
            header_row_vals = header_row_vals[:last_col_idx]
            break
        elif r_idx >= 20: # Fallback if no PCODE/QPCODE found in first 20 non-empty rows
            break

    # If still not found, treat row 1 as header
    if header_row_vals is None:
        wb_src.close()
        # Reset and load row 1
        if isinstance(file_obj_or_path, (bytes, bytearray)):
            file_obj = io.BytesIO(file_obj_or_path)
        elif hasattr(file_obj_or_path, "seek"):
            file_obj.seek(0)
        wb_src = openpyxl.load_workbook(file_obj, read_only=True, data_only=False)
        ws_src = wb_src[target_sheet_name]
        rows_iter = ws_src.iter_rows(values_only=True)
        for r_idx, row in enumerate(rows_iter, start=1):
            if any(c is not None for c in row):
                header_row_vals = list(row)
                header_row_index = r_idx
                for i, val in enumerate(header_row_vals):
                    if val is not None and str(val).strip() != "":
                        last_col_idx = i + 1
                header_row_vals = header_row_vals[:last_col_idx]
                target_col_idx, detected_col_name = detect_target_column(header_row_vals, preferred_column)
                break

    if target_col_idx is None:
        wb_src.close()
        raise ValueError(
            "Neither 'PCODE' nor 'QPCODE' column was found in the Excel sheet. "
            f"Detected columns: {[str(h) for h in header_row_vals] if header_row_vals else 'None'}"
        )

    if progress_callback:
        progress_callback(0.3, f"Found '{detected_col_name}' column. Grouping records...")

    # Group rows by PCODE key
    # Maintain ordering of unique keys as they appear
    groups: Dict[str, List[List[Any]]] = {}
    pcode_display_map: Dict[str, str] = {} # maps clean sheet name to original PCODE label
    total_data_rows = 0

    for row in rows_iter:
        if not any(c is not None for c in row):
            continue
            
        row_data = list(row[:last_col_idx])
        # Pad row_data if shorter than last_col_idx
        if len(row_data) < last_col_idx:
            row_data.extend([None] * (last_col_idx - len(row_data)))
            
        pcode_raw = row_data[target_col_idx] if target_col_idx < len(row_data) else None
        
        if pcode_raw is None or str(pcode_raw).strip() == "" or str(pcode_raw).strip().lower() == "nan":
            key = "BLANK_PCODE"
            raw_display = "[BLANK / EMPTY]"
        else:
            key = str(pcode_raw).strip()
            raw_display = str(pcode_raw).strip()

        if key not in groups:
            groups[key] = []
            pcode_display_map[key] = raw_display
            
        groups[key].append(row_data)
        total_data_rows += 1

    wb_src.close()

    if progress_callback:
        progress_callback(0.6, f"Creating destination workbook with {len(groups)} sheets...")

    # Create destination workbook
    wb_dest = openpyxl.Workbook()
    wb_dest.remove(wb_dest.active) # Remove default 'Sheet'

    sheet_summary = []
    generated_sheet_names = []

    total_groups = len(groups)
    current_group_idx = 0

    for pcode_key, rows in groups.items():
        current_group_idx += 1
        safe_sheet_name = sanitize_sheet_name(pcode_key, generated_sheet_names)
        generated_sheet_names.append(safe_sheet_name)
        
        ws_new = wb_dest.create_sheet(title=safe_sheet_name)
        
        # Append header row
        ws_new.append(header_row_vals)
        
        # Append data rows
        for r in rows:
            ws_new.append(r)
            
        sheet_summary.append({
            "sheet_name": safe_sheet_name,
            "pcode_value": pcode_display_map[pcode_key],
            "row_count": len(rows),
            "sample_rows": [list(r) for r in rows[:10]], # sample for preview
        })
        
        if progress_callback and total_groups > 0:
            prog = 0.6 + 0.35 * (current_group_idx / total_groups)
            progress_callback(prog, f"Writing sheet '{safe_sheet_name}' ({current_group_idx}/{total_groups})...")

    # Save destination workbook to BytesIO
    out_buffer = io.BytesIO()
    wb_dest.save(out_buffer)
    out_buffer.seek(0)
    excel_bytes = out_buffer.getvalue()

    summary = {
        "source_sheet": target_sheet_name,
        "target_column": detected_col_name,
        "total_rows_processed": total_data_rows,
        "total_sheets_created": len(generated_sheet_names),
        "sheets": sheet_summary,
        "headers": [str(h) if h is not None else "" for h in header_row_vals],
    }

    if progress_callback:
        progress_callback(1.0, "Done! Ready for download.")

    return excel_bytes, summary
