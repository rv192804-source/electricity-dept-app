import datetime
import io
import os
from pathlib import Path
import re
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Electricity Dept - Master Utility Portal", layout="wide")

# ==========================================
# ARCHIVE & SYSTEM BACKUP FOLDER SETUP
# ==========================================
ARCHIVE_ROOT = Path("urjas_archive")
ARCHIVE_ROOT.mkdir(parents=True, exist_ok=True)

SYSTEM_BACKUP_DIR = Path(
    os.getenv("URJAS_LOCAL_BACKUP", str(Path.home() / "Desktop" / "URJAS_Daily"))
)


def save_daily_artifacts(target_date: datetime.date, nsc_df, final_excel_bytes: bytes):
    stamp = target_date.strftime("%d_%m_%Y")
    day_folder = target_date.strftime("%Y-%m-%d")
    saved_nsc_paths = []
    saved_final_paths = []

    # 1. Portal archive copy + 2. System/Desktop copy
    for root in (ARCHIVE_ROOT, SYSTEM_BACKUP_DIR):
        try:
            nsc_dir = root / day_folder / "nsc_daily"
            final_dir = root / day_folder / "final_reports"
            nsc_dir.mkdir(parents=True, exist_ok=True)
            final_dir.mkdir(parents=True, exist_ok=True)

            final_path = final_dir / f"URJAS_Master_Pendency_Report_{stamp}.xlsx"
            final_path.write_bytes(final_excel_bytes)
            saved_final_paths.append(final_path)

            if nsc_df is not None and not nsc_df.empty:
                nsc_path = nsc_dir / f"NSC_Daily_{stamp}.xlsx"
                with pd.ExcelWriter(nsc_path, engine="openpyxl") as writer:
                    nsc_df.to_excel(writer, sheet_name="NSC_Data", index=False)
                saved_nsc_paths.append(nsc_path)
        except OSError:
            # Cloud ya read-only path hone par error skip karke dusri copy bachaye rakhega
            continue

    return saved_nsc_paths, saved_final_paths


# ==========================================
# SESSION STATE MANAGEMENT FOR MODE
# ==========================================
if "active_mode" not in st.session_state:
    st.session_state["active_mode"] = "URJAS"

# ==========================================
# SIDEBAR - NAVIGATION
# ==========================================
st.sidebar.title("🎛️ PORTAL NAVIGATION")
st.sidebar.markdown("---")

btn_urjas = st.sidebar.button(
    "⚡ URJAS PENDENCY PORTAL",
    use_container_width=True,
    type="primary" if st.session_state["active_mode"] == "URJAS" else "secondary"
)

st.sidebar.markdown("")

btn_merge = st.sidebar.button(
    "📊 MERGER & ZONE SPLITTER",
    use_container_width=True,
    type="primary" if st.session_state["active_mode"] == "MERGE" else "secondary"
)

st.sidebar.markdown("")

btn_archive = st.sidebar.button(
    "📁 SAVED ARCHIVE",
    use_container_width=True,
    type="primary" if st.session_state["active_mode"] == "ARCHIVE" else "secondary"
)

if btn_urjas:
    st.session_state["active_mode"] = "URJAS"
    st.rerun()

if btn_merge:
    st.session_state["active_mode"] = "MERGE"
    st.rerun()

if btn_archive:
    st.session_state["active_mode"] = "ARCHIVE"
    st.rerun()

st.sidebar.markdown("---")
if st.session_state["active_mode"] == "URJAS":
    st.sidebar.success("📌 Active: **URJAS Master Portal**")
    st.sidebar.caption("👉 Create Master Pendency Dashboard & auto-save daily NSC + Final files.")
elif st.session_state["active_mode"] == "MERGE":
    st.sidebar.success("📌 Active: **Universal Merger Portal**")
    st.sidebar.caption("👉 Merge multiple Excel files and make separate sheets for each zone.")
else:
    st.sidebar.success("📌 Active: **Saved Archive**")
    st.sidebar.caption("👉 Browse and download auto-saved daily NSC & Final reports.")


# ==============================================================================
# MODE 1: URJAS MASTER PENDENCY PORTAL
# ==============================================================================
if st.session_state["active_mode"] == "URJAS":
    st.title("⚡ Electricity Department - Master Pendency Report Generator")
    selected_date = st.date_input("📅 Target Pendency Date:", datetime.date.today())
    uploaded_file = st.file_uploader("Upload Raw Excel File (.xlsx)", type=["xlsx"])

    if uploaded_file:
        try:
            target_date = pd.to_datetime(selected_date).normalize()
            formatted_date_str = target_date.strftime("%d/%m/%Y")

            zones = [
                "ANNAPURNA",
                "GUMASTA NAGAR",
                "Hawa Bangla",
                "RAJ MOHALLA",
                "RAJENDRA NAGAR",
                "RAU",
                "SILICON CITY",
                "Sirpur",
            ]
            slabs = ["0 - 3 days", "4 - 6 days", "7 - 15 days", "16 - 30 days", "MORE THAN 30 DAYS"]

            # Broadened keywords and column patterns for seamless sheet matching
            sheet_configs = [
                {"title": "NSC LT Application", "keywords": ["nsc lt", "nsc", "new service"], "dc_patterns": ["DC", "ZONE"], "date_patterns": ["DATEOFAPPLICATION", "APP_DATE", "DATE"]},
                {"title": "LT Load Change", "keywords": ["load change", "load_change", "lt load"], "dc_patterns": ["DCNAME", "DC", "ZONE"], "date_patterns": ["DATEOFAPP", "DATE"]},
                {"title": "Meter Replacement App", "keywords": ["meter replacement", "meter_rep", "replacement"], "dc_patterns": ["DC", "ZONE"], "date_patterns": ["DATEOFAPPLICATION", "DATEOFAPP", "DATE"]},
                {"title": "Bill Correction App", "keywords": ["bill correction", "bill_corr", "correction"], "dc_patterns": ["DC", "ZONE"], "date_patterns": ["DATEOFAPP", "DATE"]},
                {"title": "Permanent Disconnection App", "keywords": ["permanent disconnection", "disconnection", "perm_disc"], "dc_patterns": ["DESCRIPTION", "DC", "ZONE"], "date_patterns": ["DATEOFAPP", "DATE"]},
                {"title": "LT Name Transfer App", "keywords": ["name transfer", "name_trans", "transfer"], "dc_patterns": ["DC", "ZONE"], "date_patterns": ["AADHARNO", "DATEOFAPP", "DATE"]},
                {"title": "LT Change Of Category", "keywords": ["change of category", "category_change", "category"], "dc_patterns": ["DC", "ZONE"], "date_patterns": ["DATEOFAPP", "DATE"]},
                {"title": "Cabel Replacement APP", "keywords": ["cabel", "cable", "cable_rep"], "dc_patterns": ["DC", "ZONE"], "date_patterns": ["DATEOFAPP", "DATE"]},
                {"title": "Transformer Fail App", "keywords": ["transformer", "transformer fail", "tf_fail"], "dc_patterns": ["DC", "ZONE"], "date_patterns": ["DATEOFAPPLICATION", "DATEOFAPP", "DATE"]},
                {"title": "LT Line/Meter Shifting App", "keywords": ["shifting", "meter shifting", "line shifting"], "dc_patterns": ["DC", "ZONE"], "date_patterns": ["DATEOFAPPLICATION", "DATEOFAPP", "DATE"]},
            ]
