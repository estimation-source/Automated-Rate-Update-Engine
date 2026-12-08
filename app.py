from __future__ import annotations

from datetime import datetime
import io
import os
import re
import sys
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import PatternFill
import pandas as pd
from PIL import Image
import pypdf
import streamlit as st

# ============================================================
# 1. Streamlit Page Config
# ============================================================
st.set_page_config(
    page_title="WIN-SQUARE | Automated Rate Update Engine",
    layout="wide",
    page_icon="🪟",
    initial_sidebar_state="expanded",
)

# ============================================================
# 2. CSS Styling (Exact Win Square Dashboard Theme)
# ============================================================
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    header[data-testid="stHeader"] {
        z-index: 99999 !important;
        background: transparent !important;
    }

    button[data-testid="stSidebarCollapsedControl"],
    button[data-testid="stSidebarNavCollapseButton"] {
        display: flex !important;
        visibility: visible !important;
        opacity: 1 !important;
        background-color: #FF4B4B !important;
        color: white !important;
        border-radius: 8px !important;
        position: fixed !important;
        top: 12px !important;
        left: 12px !important;
        z-index: 999999 !important;
        box-shadow: 0px 3px 8px rgba(0,0,0,0.3) !important;
    }

    button[data-testid="stSidebarCollapsedControl"] svg,
    button[data-testid="stSidebarNavCollapseButton"] svg {
        fill: white !important;
        color: white !important;
        width: 22px !important;
        height: 22px !important;
    }

    [data-testid="stStatusWidget"], #MainMenu, footer {
        display: none !important;
        visibility: hidden !important;
    }

    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
        background-color: #f4f6f9;
        color: #334155;
    }

    .main .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2rem;
        max-width: 98%;
    }

    [data-testid="stSidebar"] {
        background-color: #f1f5f9;
        border-right: 1px solid #e2e8f0;
    }

    .quick-guide-title {
        font-size: 15px;
        font-weight: 700;
        color: #0f172a;
        margin-top: 15px;
        margin-bottom: 12px;
    }

    .quick-guide-step {
        font-size: 13px;
        color: #475569;
        margin-bottom: 10px;
        line-height: 1.4;
    }

    .hero-container {
        background: #ffffff;
        border-radius: 16px;
        padding: 24px 30px;
        border: 1px solid #e2e8f0;
        box-shadow: 0 2px 4px rgba(0,0,0,0.02);
        margin-bottom: 24px;
        display: flex;
        justify-content: space-between;
        align-items: center;
    }

    .hero-title-text {
        font-size: 22px;
        font-weight: 800;
        color: #0f172a;
        margin: 0;
    }

    .hero-sub-text {
        font-size: 13px;
        color: #64748b;
        margin-top: 4px;
    }

    .step-title {
        font-size: 16px;
        font-weight: 700;
        color: #1e293b;
        margin-bottom: 12px;
        display: flex;
        align-items: center;
        gap: 8px;
    }

    .kpi-card-box {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 10px;
        padding: 16px 20px;
        box-shadow: 0 1px 2px rgba(0,0,0,0.03);
    }

    .kpi-title-lbl {
        font-size: 11px;
        font-weight: 700;
        color: #64748b;
        text-transform: uppercase;
        letter-spacing: 0.5px;
    }

    .kpi-val-lbl {
        font-size: 24px;
        font-weight: 800;
        color: #0f172a;
        margin-top: 6px;
    }

    div.stButton > button[kind="primary"] {
        background-color: #2563eb !important;
        background: #2563eb !important;
        border: 1px solid #2563eb !important;
        color: #ffffff !important;
        border-radius: 6px !important;
        height: 38px !important;
        padding: 0 16px !important;
    }

    div.stButton > button[kind="secondary"] {
        background-color: #dc2626 !important;
        background: #dc2626 !important;
        border: 1px solid #dc2626 !important;
        color: #ffffff !important;
        border-radius: 6px !important;
        height: 38px !important;
        padding: 0 16px !important;
    }

    div.stDownloadButton > button {
        background-color: #059669 !important;
        background: #059669 !important;
        border: 1px solid #059669 !important;
        color: #ffffff !important;
        border-radius: 6px !important;
        height: 38px !important;
        padding: 0 16px !important;
    }

    div.stButton > button p, div.stButton > button span,
    div.stDownloadButton > button p, div.stDownloadButton > button span {
        color: #ffffff !important;
        font-weight: 500 !important;
        font-size: 13px !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

if "rate_uploader_key" not in st.session_state:
    st.session_state["rate_uploader_key"] = 0


def get_image_path(filename: str) -> str:
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, filename)
    return os.path.join(os.path.abspath("."), filename)


# =========================================================
# SIDEBAR
# =========================================================
with st.sidebar:
    logo_file = get_image_path("logo.png")
    if os.path.exists(logo_file):
        col_s1, col_s2, col_s3 = st.columns([1, 2, 1])
        with col_s2:
            st.image(Image.open(logo_file), width=110)
    else:
        st.markdown(
            "<h2 style='text-align: center; color:#1e293b;'><b>win square</b></h2>",
            unsafe_allow_html=True,
        )

    st.markdown("---")
    st.markdown(
        "<div class='quick-guide-title'>💡 Quick Guide</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        """
        <div class='quick-guide-step'><b>1.</b> Upload Target Price Template (<code>.xlsx</code>).</div>
        <div class='quick-guide-step'><b>2.</b> Upload Updated Price List (<code>.pdf</code> or <code>.xlsx</code>).</div>
        <div class='quick-guide-step'><b>3.</b> Click <b>Match & Update Rates</b>.</div>
        <div class='quick-guide-step'><b>4.</b> Verify Old vs New rates & unmatched codes.</div>
        <div class='quick-guide-step'><b>5.</b> Download updated Excel file with all sheets intact.</div>
        """,
        unsafe_allow_html=True,
    )

# =========================================================
# HEADER HERO BANNER
# =========================================================
st.markdown(
    """
    <div class="hero-container">
        <div>
            <div class="hero-title-text">Automated Rate Update Engine</div>
            <div class="hero-sub-text">Profile, Reinforcement & Hardware Price Synchronization (PDF / Excel Rate Master)</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# 3. Rate Master Parsers (PDF & Excel)
# ============================================================

def normalize_code(val: Any) -> str:
    if val is None or pd.isna(val):
        return ""
    return re.sub(r"\s+", "", str(val)).upper().strip()


def normalize_text(val: Any) -> str:
    if val is None or pd.isna(val):
        return ""
    return re.sub(r"[^A-Z0-9]", "", str(val).upper())


def parse_rate_master_pdf(file_bytes: bytes, file_name: str) -> pd.DataFrame:
    """Extracts Profile No., Name, Color Category, and Price Per Meter INR from Koemmerling PDF."""
    reader = pypdf.PdfReader(io.BytesIO(file_bytes))
    extracted_rows: List[Dict[str, Any]] = []

    for page_idx, page in enumerate(reader.pages):
        page_text = page.extract_text() or ""
        upper_page = page_text.upper()

        # Detect Color scope from Document Name in PDF
        detected_color = "WHITE" if "WHITE PROFILES" in upper_page else "ALL"

        for line in page_text.splitlines():
            clean_line = line.strip()
            # Match: S No. | Drawing Name | Profile No. | Length | Pcs | Price Per Meter INR
            match = re.match(
                r"^\s*(\d+)\s+(.+?)\s+([A-Za-z0-9\.\-]+)\s+(\d+\.\d+)\s+(\d+)\s+([\d,]+\.\d+)\s*$",
                clean_line,
            )
            if match:
                rate_val = float(match.group(6).replace(",", ""))
                extracted_rows.append(
                    {
                        "SNo": int(match.group(1)),
                        "ProfileCode": match.group(3).strip(),
                        "Description": match.group(2).strip(),
                        "ColorScope": detected_color,
                        "LengthMtr": float(match.group(4)),
                        "PcsPerBundle": int(match.group(5)),
                        "NewRate": rate_val,
                        "SourceFile": file_name,
                        "Page": page_idx + 1,
                    }
                )

    return pd.DataFrame(extracted_rows)


def parse_rate_master_excel(file_bytes: bytes, file_name: str) -> pd.DataFrame:
    """Supports Excel/CSV Rate Master uploads as well."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    extracted_rows: List[Dict[str, Any]] = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        headers = [
            normalize_text(ws.cell(1, c).value) for c in range(1, ws.max_column + 1)
        ]

        code_col = next(
            (i + 1 for i, h in enumerate(headers) if h in ["RMCODE", "CODE", "PROFILENO", "ITEMCODE"]),
            None,
        )
        desc_col = next(
            (i + 1 for i, h in enumerate(headers) if h in ["RMITEMNAME", "DESCRIPTION", "NAME", "ITEMNAME"]),
            None,
        )
        color_col = next(
            (i + 1 for i, h in enumerate(headers) if h in ["COLOR", "COLOUR", "FINISH"]),
            None,
        )
        rate_col = next(
            (i + 1 for i, h in enumerate(headers) if "RATE" in h or "PRICE" in h),
            None,
        )

        if code_col and rate_col:
            for r in range(2, ws.max_row + 1):
                raw_code = ws.cell(r, code_col).value
                raw_rate = ws.cell(r, rate_col).value
                if raw_code and raw_rate is not None:
                    try:
                        rate_float = float(str(raw_rate).replace(",", "").strip())
                        extracted_rows.append(
                            {
                                "SNo": r - 1,
                                "ProfileCode": str(raw_code).strip(),
                                "Description": str(ws.cell(r, desc_col).value or "").strip() if desc_col else "",
                                "ColorScope": str(ws.cell(r, color_col).value or "ALL").strip().upper() if color_col else "ALL",
                                "LengthMtr": 5.8,
                                "PcsPerBundle": 1,
                                "NewRate": rate_float,
                                "SourceFile": file_name,
                                "Page": sheet_name,
                            }
                        )
                    except ValueError:
                        continue

    return pd.DataFrame(extracted_rows)


# ============================================================
# 4. Target Workbook Rate Update Engine
# ============================================================

def update_target_workbook(
    target_bytes: bytes,
    master_df: pd.DataFrame,
    multiplier: float = 1.0,
    highlight_updated: bool = True,
) -> Tuple[bytes, pd.DataFrame, pd.DataFrame]:
    """
    Matches RmCode + Color (and keyword fallback) across Profile, Reinforcement & Hardware sheets,
    updates rates in place without disturbing formulas/formatting, and returns audit logs.
    """
    wb = openpyxl.load_workbook(io.BytesIO(target_bytes))
    updated_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

    # Build lookup dictionary: (NORMALIZED_CODE, COLOR_SCOPE) -> master row
    exact_lookup: Dict[Tuple[str, str], Dict[str, Any]] = {}
    code_only_lookup: Dict[str, Dict[str, Any]] = {}
    matched_master_codes = set()

    for _, m_row in master_df.iterrows():
        c_norm = normalize_code(m_row["ProfileCode"])
        col_norm = str(m_row.get("ColorScope", "ALL")).upper().strip()
        if c_norm:
            exact_lookup[(c_norm, col_norm)] = m_row.to_dict()
            code_only_lookup[c_norm] = m_row.to_dict()

    audit_logs: List[Dict[str, Any]] = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        headers = [normalize_text(ws.cell(1, c).value) for c in range(1, ws.max_column + 1)]

        code_col = next((i + 1 for i, h in enumerate(headers) if h == "RMCODE"), None)
        name_col = next((i + 1 for i, h in enumerate(headers) if h == "RMITEMNAME"), None)
        color_col = next((i + 1 for i, h in enumerate(headers) if h == "COLOR"), None)
        status_col = next((i + 1 for i, h in enumerate(headers) if h == "STATUS"), None)
        rate_col = next(
            (i + 1 for i, h in enumerate(headers) if "RATE" in h and "UOM" not in h),
            None,
        )

        if not code_col or not rate_col:
            continue

        for r in range(2, ws.max_row + 1):
            rm_code_raw = ws.cell(r, code_col).value
            rm_code_norm = normalize_code(rm_code_raw)
            if not rm_code_norm:
                continue

            row_color = (
                str(ws.cell(r, color_col).value or "").upper().strip()
                if color_col
                else "ALL"
            )
            row_desc = str(ws.cell(r, name_col).value or "").strip() if name_col else ""
            row_status = str(ws.cell(r, status_col).value or "Active").strip() if status_col else "Active"

            matched_entry = None

            # 1. Exact Code + Color Match (e.g., 2060.1 + WHITE)
            if (rm_code_norm, row_color) in exact_lookup:
                matched_entry = exact_lookup[(rm_code_norm, row_color)]
            # 2. Exact Code Match when Master applies to ALL colors or sheet has no Color column (e.g., Reinforcement)
            elif (rm_code_norm, "ALL") in exact_lookup:
                matched_entry = exact_lookup[(rm_code_norm, "ALL")]
            elif not color_col and rm_code_norm in code_only_lookup:
                matched_entry = code_only_lookup[rm_code_norm]

            if matched_entry is not None:
                matched_master_codes.add(rm_code_norm)

                old_val_raw = ws.cell(r, rate_col).value
                try:
                    old_rate = float(str(old_val_raw).replace(",", "").strip()) if old_val_raw is not None else 0.0
                except ValueError:
                    old_rate = 0.0

                new_rate = round(float(matched_entry["NewRate"]) * multiplier, 2)

                # Preserve exact numeric format in target sheet
                ws.cell(r, rate_col).value = f"{new_rate:.2f}" if isinstance(old_val_raw, str) else new_rate
                if highlight_updated:
                    ws.cell(r, rate_col).fill = updated_fill

                diff_val = round(new_rate - old_rate, 2)
                diff_pct = round(((new_rate - old_rate) / old_rate) * 100, 1) if old_rate > 0 else 0.0

                audit_logs.append(
                    {
                        "Sheet": sheet_name,
                        "Row": r,
                        "RmCode": str(rm_code_raw).strip(),
                        "TargetDescription": row_desc,
                        "PDFDescription": matched_entry.get("Description", ""),
                        "Color": row_color,
                        "Status": row_status,
                        "OldRate": old_rate,
                        "NewRate": new_rate,
                        "Diff": diff_val,
                        "Change%": diff_pct,
                    }
                )

    # Identify items from Rate Master that were not found in Target Excel
    unmatched_rows = master_df[
        ~master_df["ProfileCode"].apply(normalize_code).isin(matched_master_codes)
    ].copy()

    out_stream = io.BytesIO()
    wb.save(out_stream)
    return out_stream.getvalue(), pd.DataFrame(audit_logs), unmatched_rows


# ============================================================
# 5. STEP 1: FILE UPLOAD SECTION
# ============================================================
col_up1, col_up2 = st.columns(2)

with col_up1:
    st.markdown(
        "<div class='step-title'>📁 Step 1: Upload Target Price Template (.xlsx)</div>",
        unsafe_allow_html=True,
    )
    target_file = st.file_uploader(
        "Upload PriceTemplate Excel",
        type=["xlsx", "xlsm"],
        label_visibility="collapsed",
        key=f"target_uploader_{st.session_state['rate_uploader_key']}",
    )

with col_up2:
    st.markdown(
        "<div class='step-title'>📄 Step 2: Upload Updated Rate Master (.pdf / .xlsx)</div>",
        unsafe_allow_html=True,
    )
    rate_files = st.file_uploader(
        "Upload Updated Rate List PDF or Excel",
        type=["pdf", "xlsx", "xlsm"],
        accept_multiple_files=True,
        label_visibility="collapsed",
        key=f"master_uploader_{st.session_state['rate_uploader_key']}",
    )

# Optional Factor / Multiplier Setting
with st.expander("⚙️ Advanced Rate Settings (Optional Multiplier / Highlight)", expanded=False):
    opt_c1, opt_c2 = st.columns([1, 2])
    with opt_c1:
        rate_multiplier = st.number_input(
            "Rate Factor / Multiplier (Default = 1.00)",
            min_value=0.01,
            max_value=10.0,
            value=1.00,
            step=0.01,
            help="Keep 1.00 for direct PDF rates, or enter a factor (e.g., 0.515) if applying a conversion multiplier.",
        )
    with opt_c2:
        highlight_cells = st.checkbox(
            "Highlight updated rate cells in light green in output Excel",
            value=True,
        )

st.markdown("<br>", unsafe_allow_html=True)

btn_c1, btn_c2, _ = st.columns([1.3, 1, 5.7])

with btn_c1:
    if st.button("⚡ Match & Update Rates", type="primary", use_container_width=False):
        if not target_file or not rate_files:
            st.warning("Please upload both Target Excel file and Updated Rate Master file(s)!")
        else:
            with st.spinner("Extracting rates & matching codes across sheets..."):
                master_dfs = []
                for rf in rate_files:
                    rf_bytes = rf.read()
                    rf.seek(0)
                    if rf.name.lower().endswith(".pdf"):
                        master_dfs.append(parse_rate_master_pdf(rf_bytes, rf.name))
                    else:
                        master_dfs.append(parse_rate_master_excel(rf_bytes, rf.name))

                combined_master = (
                    pd.concat(master_dfs, ignore_index=True)
                    if master_dfs
                    else pd.DataFrame()
                )

                if combined_master.empty:
                    st.error("⚠️ Could not extract any valid rate rows from the uploaded Rate Master file(s).")
                else:
                    target_bytes = target_file.read()
                    target_file.seek(0)

                    updated_xlsx, audit_df, unmatched_df = update_target_workbook(
                        target_bytes=target_bytes,
                        master_df=combined_master,
                        multiplier=rate_multiplier,
                        highlight_updated=highlight_cells,
                    )

                    st.session_state["rate_master_df"] = combined_master
                    st.session_state["rate_audit_df"] = audit_df
                    st.session_state["rate_unmatched_df"] = unmatched_df
                    st.session_state["updated_excel_bytes"] = updated_xlsx
                    st.session_state["target_filename"] = target_file.name
                    st.session_state["rates_processed"] = True

                    st.toast(
                        f"Updated {len(audit_df)} rows across PriceTemplate!",
                        icon="✅",
                    )

with btn_c2:
    if st.button("Reset Data", type="secondary", use_container_width=False):
        for k in [
            "rate_master_df",
            "rate_audit_df",
            "rate_unmatched_df",
            "updated_excel_bytes",
            "target_filename",
            "rates_processed",
        ]:
            if k in st.session_state:
                del st.session_state[k]
        st.session_state["rate_uploader_key"] += 1
        st.rerun()


# ============================================================
# 6. RESULTS, KPI CARDS & LIVE AUDIT PREVIEW
# ============================================================
if st.session_state.get("rates_processed"):
    st.markdown("<br>", unsafe_allow_html=True)

    master_df = st.session_state["rate_master_df"]
    audit_df = st.session_state["rate_audit_df"]
    unmatched_df = st.session_state["rate_unmatched_df"]

    k1, k2, k3, k4 = st.columns(4)
    with k1:
        st.markdown(
            f"<div class='kpi-card-box'><div class='kpi-title-lbl'>PDF / MASTER ITEMS</div>"
            f"<div class='kpi-val-lbl'>{len(master_df)}</div></div>",
            unsafe_allow_html=True,
        )
    with k2:
        st.markdown(
            f"<div class='kpi-card-box'><div class='kpi-title-lbl'>MATCHED & UPDATED</div>"
            f"<div class='kpi-val-lbl'>{len(audit_df)}</div></div>",
            unsafe_allow_html=True,
        )
    with k3:
        st.markdown(
            f"<div class='kpi-card-box'><div class='kpi-title-lbl'>UNMATCHED CODES</div>"
            f"<div class='kpi-val-lbl'>{len(unmatched_df)}</div></div>",
            unsafe_allow_html=True,
        )
    with k4:
        avg_change = f"{audit_df['Change%'].mean():.1f}%" if not audit_df.empty else "0.0%"
        st.markdown(
            f"<div class='kpi-card-box'><div class='kpi-title-lbl'>AVG RATE CHANGE</div>"
            f"<div class='kpi-val-lbl'>{avg_change}</div></div>",
            unsafe_allow_html=True,
        )

    st.markdown("<br>", unsafe_allow_html=True)

    tab1, tab2, tab3 = st.tabs(
        [
            "✅ Updated Rates Comparison",
            "⚠️ Unmatched Master Items (New Codes)",
            "📄 Extracted Rate Master Data",
        ]
    )

    with tab1:
        if not audit_df.empty:
            search_code = st.text_input(
                "🔍 Filter Updated Items (RmCode / Description)",
                placeholder="Type code or profile name...",
            )
            disp_audit = audit_df.copy()
            if search_code:
                disp_audit = disp_audit[
                    disp_audit["RmCode"].str.contains(search_code, case=False, na=False)
                    | disp_audit["TargetDescription"].str.contains(search_code, case=False, na=False)
                ]
            st.dataframe(
                disp_audit.style.format(
                    {
                        "OldRate": "{:.2f}",
                        "NewRate": "{:.2f}",
                        "Diff": "{:+.2f}",
                        "Change%": "{:+.1f}%",
                    }
                ),
                use_container_width=True,
                height=360,
                hide_index=True,
            )
        else:
            st.info("No matching rows found in target Excel.")

    with tab2:
        if not unmatched_df.empty:
            st.caption("These codes exist in the uploaded Price List PDF/Excel but were not found in PriceTemplate:")
            st.dataframe(unmatched_df, use_container_width=True, height=320, hide_index=True)
        else:
            st.success("All items from Rate Master matched in the Target Excel!")

    with tab3:
        st.dataframe(master_df, use_container_width=True, height=320, hide_index=True)

    st.markdown("<br>", unsafe_allow_html=True)

    today_tag = datetime.now().strftime("%d_%b_%Y")
    base_name = st.session_state["target_filename"].rsplit(".", 1)[0]
    out_name = f"{base_name}_UPDATED_{today_tag}.xlsx"

    st.download_button(
        label=f"📥 DOWNLOAD UPDATED PRICE TEMPLATE ({out_name})",
        data=st.session_state["updated_excel_bytes"],
        file_name=out_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=False,
    )
