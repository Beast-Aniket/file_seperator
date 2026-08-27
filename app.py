import os
import io
import time
import pandas as pd
import streamlit as st
from split_engine import process_and_split_excel, inspect_excel_file, detect_target_column

# Set page config
st.set_page_config(
    page_title="Excel PCODE Sheet Separator",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for modern premium UI
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap');
    
    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
    }
    
    .main-header {
        background: linear-gradient(135deg, #1e3c72 0%, #2a5298 100%);
        padding: 2rem;
        border-radius: 16px;
        color: white;
        margin-bottom: 2rem;
        box-shadow: 0 10px 25px rgba(30, 60, 114, 0.15);
    }
    
    .main-header h1 {
        font-size: 2.2rem;
        font-weight: 700;
        margin-bottom: 0.5rem;
        color: #ffffff !important;
    }
    
    .main-header p {
        font-size: 1.05rem;
        color: #e0e7ff;
        margin-bottom: 0;
    }
    
    .metric-card {
        background: #f8fafc;
        border: 1px solid #e2e8f0;
        border-radius: 12px;
        padding: 1.25rem;
        text-align: center;
        transition: transform 0.2s ease, box-shadow 0.2s ease;
    }
    
    .metric-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 15px rgba(0, 0, 0, 0.05);
    }
    
    .metric-value {
        font-size: 1.8rem;
        font-weight: 700;
        color: #1e3c72;
    }
    
    .metric-label {
        font-size: 0.85rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        color: #64748b;
    }
    
    .badge-pill {
        display: inline-block;
        padding: 0.35rem 0.85rem;
        border-radius: 9999px;
        font-size: 0.85rem;
        font-weight: 600;
        margin-right: 0.5rem;
    }
    
    .badge-pcode {
        background-color: #dbeafe;
        color: #1e40af;
        border: 1px solid #bfdbfe;
    }
    
    .badge-qpcode {
        background-color: #fef3c7;
        color: #92400e;
        border: 1px solid #fde68a;
    }
    
    .badge-success {
        background-color: #d1fae5;
        color: #065f46;
        border: 1px solid #a7f3d0;
    }
    
    .stDownloadButton > button {
        background: linear-gradient(135deg, #10b981 0%, #059669 100%) !important;
        color: white !important;
        border: none !important;
        font-weight: 600 !important;
        font-size: 1.1rem !important;
        padding: 0.75rem 2rem !important;
        border-radius: 10px !important;
        box-shadow: 0 4px 12px rgba(16, 185, 129, 0.25) !important;
        transition: all 0.2s ease !important;
    }
    
    .stDownloadButton > button:hover {
        transform: translateY(-2px) !important;
        box-shadow: 0 6px 18px rgba(16, 185, 129, 0.4) !important;
    }
</style>
""", unsafe_allow_html=True)


def convert_csv_to_excel_bytes(csv_file_or_bytes) -> io.BytesIO:
    """Converts CSV file to in-memory Excel workbook BytesIO without altering dtypes."""
    if isinstance(csv_file_or_bytes, (bytes, bytearray)):
        csv_io = io.BytesIO(csv_file_or_bytes)
    else:
        csv_io = csv_file_or_bytes
    df = pd.read_csv(csv_io, dtype=object, keep_default_na=False)
    out_buf = io.BytesIO()
    with pd.ExcelWriter(out_buf, engine='openpyxl') as writer:
        df.to_excel(writer, index=False)
    out_buf.seek(0)
    return out_buf


def main():
    # Sidebar details & documentation
    with st.sidebar:
        st.markdown("### ⚙️ Engine Settings")
        st.info(
            "🔒 **100% Data Fidelity Guarantee**\n\n"
            "- Leading zeros (e.g. `00123`) preserved verbatim\n"
            "- No automatic number/date truncation\n"
            "- Blank cells remain truly empty (no `#NaN` or string `'nan'`)\n"
            "- Sheet names sanitized to Excel rules (max 31 chars)"
        )
        
        st.markdown("---")
        st.markdown("### 🔍 Column Priority")
        st.markdown(
            "1. **`PCODE`** (Primary)\n"
            "2. **`QPCODE`** (Automatic fallback if PCODE not found)\n"
            "3. *Manual Override* (Select any column)"
        )
        
        st.markdown("---")
        # Check if local sample file exists
        local_sample = "MAY26_ODL31804-2_Results_300726.xlsx"
        has_sample = os.path.exists(local_sample)
        if has_sample:
            st.markdown("### 🧪 Quick Test Sample")
            if st.button("📁 Load Sample Excel", width="stretch"):
                with open(local_sample, "rb") as f:
                    st.session_state["sample_data"] = f.read()
                    st.session_state["sample_name"] = local_sample
                st.session_state["processed_data"] = None
                st.rerun()

    # Main Header
    st.markdown("""
    <div class="main-header">
        <h1>📊 Excel Sheet Separator</h1>
        <p>Effortlessly split your Excel file into individual sheets based on <b>PCODE</b> or <b>QPCODE</b> with strict data type & value preservation.</p>
    </div>
    """, unsafe_allow_html=True)

    # State initialization
    if "processed_data" not in st.session_state:
        st.session_state["processed_data"] = None
    if "summary_data" not in st.session_state:
        st.session_state["summary_data"] = None
    if "original_filename" not in st.session_state:
        st.session_state["original_filename"] = ""

    # Step 1: File Upload
    st.markdown("### 1️⃣ Upload Excel / CSV File")
    
    uploaded_file = st.file_uploader(
        "Choose an Excel or CSV file to split",
        type=["xlsx", "xls", "xlsm", "csv"],
        help="Upload any Excel (.xlsx, .xlsm, .xls) or CSV file containing a 'PCODE' or 'QPCODE' column."
    )

    file_bytes = None
    filename = ""

    if uploaded_file is not None:
        file_bytes = uploaded_file.read()
        filename = uploaded_file.name
    elif "sample_data" in st.session_state and st.session_state["sample_data"] is not None:
        file_bytes = st.session_state["sample_data"]
        filename = st.session_state.get("sample_name", "sample_results.xlsx")
        st.success(f"Loaded workspace sample dataset: `{filename}`")

    if file_bytes is not None:
        st.session_state["original_filename"] = filename
        
        # If CSV, convert to Excel bytes
        is_csv = filename.lower().endswith(".csv")
        if is_csv:
            with st.spinner("Preparing CSV for Excel conversion..."):
                excel_input_bytes = convert_csv_to_excel_bytes(file_bytes)
        else:
            excel_input_bytes = io.BytesIO(file_bytes)

        # Inspect workbook sheets and headers
        try:
            sheet_info = inspect_excel_file(excel_input_bytes)
            excel_input_bytes.seek(0)
        except Exception as e:
            st.error(f"Error inspecting Excel file: {e}")
            return

        sheet_names = list(sheet_info.keys())
        
        # Step 2: Configuration & Preview
        st.markdown("---")
        st.markdown("### 2️⃣ Sheet & Column Configuration")

        col1, col2 = st.columns([1, 1])

        # Sheet selection
        selected_sheet = sheet_names[0]
        with col1:
            if len(sheet_names) > 1:
                selected_sheet = st.selectbox(
                    "📑 Select Worksheet to Split:",
                    sheet_names,
                    index=0,
                    help="This file contains multiple sheets. Choose which sheet you want to split."
                )
            else:
                st.markdown(f"**Worksheet:** `{selected_sheet}` (Single sheet found)")

        current_headers = sheet_info[selected_sheet]["headers"]

        # Automatic detection check
        pcode_col_idx, detected_name = detect_target_column(current_headers)

        with col2:
            override_col = None
            if detected_name:
                badge_class = "badge-pcode" if detected_name.upper() == "PCODE" else "badge-qpcode"
                st.markdown(
                    f"**Detected Grouping Column:** <span class='badge-pill {badge_class}'>🎯 {detected_name}</span>",
                    unsafe_allow_html=True
                )
                with st.expander("🛠️ Change Column (Optional override)"):
                    override_col = st.selectbox(
                        "Override Grouping Column:",
                        ["[Auto-Detect: " + detected_name + "]"] + current_headers,
                        index=0
                    )
                    if override_col.startswith("[Auto-Detect"):
                        override_col = None
            else:
                st.warning("⚠️ Neither 'PCODE' nor 'QPCODE' was found automatically. Please pick the grouping column manually:")
                override_col = st.selectbox("Select Grouping Column:", current_headers)

        # Show preview of source table
        sample_rows = sheet_info[selected_sheet]["sample_rows"]
        if sample_rows and current_headers:
            with st.expander(f"👀 Preview Source Data ({selected_sheet})", expanded=False):
                preview_df = pd.DataFrame(sample_rows, columns=current_headers[:len(sample_rows[0])])
                st.dataframe(preview_df, width="stretch")

        # Step 3: Action Button
        st.markdown("---")
        st.markdown("### 3️⃣ Process & Split")

        col_act1, col_act2 = st.columns([2, 3])
        with col_act1:
            process_btn = st.button("⚡ Split into Separate Sheets", type="primary", width="stretch")

        if process_btn:
            progress_bar = st.progress(0.0)
            status_text = st.empty()

            def update_progress(pct: float, msg: str):
                progress_bar.progress(pct)
                status_text.markdown(f"**Status:** {msg}")

            try:
                t0 = time.time()
                excel_input_bytes.seek(0)
                split_bytes, summary = process_and_split_excel(
                    excel_input_bytes,
                    selected_sheet=selected_sheet,
                    preferred_column=override_col,
                    progress_callback=update_progress
                )
                elapsed = time.time() - t0
                summary["elapsed_seconds"] = elapsed

                st.session_state["processed_data"] = split_bytes
                st.session_state["summary_data"] = summary
                
                progress_bar.progress(1.0)
                status_text.empty()
                st.success(f"✨ Successfully split **{summary['total_rows_processed']:,}** rows into **{summary['total_sheets_created']}** separate sheets in {elapsed:.2f}s!")

            except Exception as e:
                st.error(f"❌ Failed to process Excel file: {e}")
                return

    # Step 4: Results & Download
    if st.session_state["processed_data"] is not None and st.session_state["summary_data"] is not None:
        summary = st.session_state["summary_data"]
        split_bytes = st.session_state["processed_data"]

        st.markdown("---")
        st.markdown("### 4️⃣ Results & Download")

        # Metric Cards
        mcol1, mcol2, mcol3, mcol4 = st.columns(4)
        with mcol1:
            st.markdown(f"""
            <div class="metric-card">
                <div class="metric-value">{summary['total_rows_processed']:,}</div>
                <div class="metric-label">Total Rows Processed</div>
            </div>
            """, unsafe_allow_html=True)
        with mcol2:
            st.markdown(f"""
            <div class="metric-card">
                <div class="metric-value">{summary['total_sheets_created']}</div>
                <div class="metric-label">Unique Sheets Created</div>
            </div>
            """, unsafe_allow_html=True)
        with mcol3:
            st.markdown(f"""
            <div class="metric-card">
                <div class="metric-value">{summary['target_column']}</div>
                <div class="metric-label">Target Column</div>
            </div>
            """, unsafe_allow_html=True)
        with mcol4:
            st.markdown(f"""
            <div class="metric-card">
                <div class="metric-value">{summary.get('elapsed_seconds', 0.0):.2f}s</div>
                <div class="metric-label">Processing Time</div>
            </div>
            """, unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)

        # Generate download filename
        orig_base = os.path.splitext(st.session_state.get("original_filename", "data"))[0]
        download_filename = f"{orig_base}_Separated_by_{summary['target_column']}.xlsx"

        # Download Button
        dcol1, dcol2 = st.columns([2, 1])
        with dcol1:
            st.download_button(
                label=f"📥 Download Separated Excel File ({summary['total_sheets_created']} Sheets)",
                data=split_bytes,
                file_name=download_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch"
            )
        with dcol2:
            st.caption(f"💾 File size: **{len(split_bytes) / 1024:.1f} KB** | Format: `.xlsx`")

        st.markdown("---")
        st.markdown("### 📋 Generated Sheets Breakdown & Inspector")

        # Sheet summary table
        sheet_df = pd.DataFrame(summary["sheets"])[["sheet_name", "pcode_value", "row_count"]]
        sheet_df.columns = ["Excel Sheet Name", f"{summary['target_column']} Value", "Row Count"]

        tab1, tab2 = st.tabs(["📊 Sheets Summary Table", "🔍 Interactive Sheet Inspector"])

        with tab1:
            st.dataframe(
                sheet_df,
                width="stretch",
                column_config={
                    "Row Count": st.column_config.ProgressColumn(
                        "Row Count",
                        format="%d rows",
                        min_value=0,
                        max_value=int(sheet_df["Row Count"].max())
                    )
                }
            )

        with tab2:
            sheet_options = [s["sheet_name"] for s in summary["sheets"]]
            inspect_sheet_name = st.selectbox("Select Sheet to Inspect:", sheet_options)
            
            # Find the matching sheet in summary
            selected_meta = next((s for s in summary["sheets"] if s["sheet_name"] == inspect_sheet_name), None)
            if selected_meta and "sample_rows" in selected_meta:
                st.markdown(f"**Sheet:** `{inspect_sheet_name}` | **Total Rows:** `{selected_meta['row_count']}`")
                preview_sample_df = pd.DataFrame(
                    selected_meta["sample_rows"],
                    columns=summary["headers"][:len(selected_meta["sample_rows"][0])]
                )
                st.dataframe(preview_sample_df, width="stretch")
                st.caption("Displaying the first 10 rows of this sheet as preview.")


if __name__ == "__main__":
    main()
