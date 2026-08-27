# 📊 Excel PCODE / QPCODE Sheet Separator (Streamlit)

A high-performance, easy-to-use Python Streamlit web application that splits any uploaded Excel or CSV file into separate worksheets based on the **`PCODE`** (or **`QPCODE`**) column, with **100% data type and value preservation**.

---

## 🌟 Key Features

1. **Automatic Column Detection**:
   - Primary: Automatically searches for **`PCODE`** (case-insensitive & trimmed).
   - Secondary: If `PCODE` is not found, automatically falls back to **`QPCODE`**.
   - Manual Override: Allows choosing any other grouping column if desired.

2. **100% Data Value & Data Type Preservation**:
   - Preserves string formats and leading zeros (e.g. `00123`, `UMMSIV63N`).
   - Retains exact numbers, integers, floats, dates, and boolean flags without truncation or formatting changes.
   - Empty/blank cells remain empty (no `#NaN` or string `'nan'` corruption).

3. **Full Excel Compatibility**:
   - Automatically sanitizes sheet names to comply with Microsoft Excel constraints (max 31 characters, removes invalid characters like `\ / ? * : [ ]`).
   - Safely groups all matching rows into their respective sheets.

4. **Interactive Web Interface**:
   - Real-time file upload supporting `.xlsx`, `.xls`, `.xlsm`, and `.csv`.
   - Live progress indicator and processing metrics.
   - Summary table with row counts per PCODE.
   - Interactive sheet preview and inspector.
   - One-click `.xlsx` download button with descriptive naming.

---

## 🚀 Quick Start

### Method 1: Using the Batch File (Windows)
Double-click [`run_app.bat`](file:///h:/mohit/run_app.bat).

### Method 2: Using the Command Line
```bash
streamlit run app.py
```
Or with python module runner:
```bash
python -m streamlit run app.py
```

Then open your browser at `http://localhost:8501`.

---

## 📁 File Structure

- [`app.py`](file:///h:/mohit/app.py): Streamlit web application frontend and interactive UI.
- [`split_engine.py`](file:///h:/mohit/split_engine.py): Core high-performance engine for parsing, detecting columns, and writing separate sheets.
- [`run_app.bat`](file:///h:/mohit/run_app.bat): One-click Windows runner.
- [`test_split.py`](file:///h:/mohit/test_split.py): Automated test script verifying full dataset integrity.
- [`test_qpcode.py`](file:///h:/mohit/test_qpcode.py): Test script verifying QPCODE fallback and data type preservation.
