import io
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Urjas Excel Consolidator", layout="wide")
st.title("📊 Multi-File & Multi-Sheet Excel Consolidator")

# 1. Enable multiple file uploads
uploaded_files = st.file_uploader(
    "Upload all Excel workbooks at once",
    type=["xlsx", "xls"],
    accept_multiple_files=True,
)

if uploaded_files:
    all_data = []

    for file in uploaded_files:
        # Read all sheets from the current workbook (sheet_name=None loads all sheets)
        sheets_dict = pd.read_excel(file, sheet_name=None)

        for sheet_name, df in sheets_dict.items():
            # Skip completely empty sheets
            if df.empty:
                continue

            # Track which file and sheet each row came from
            df.insert(0, "Source_File", file.name)
            df.insert(1, "Source_Sheet", sheet_name)
            all_data.append(df)

    if all_data:
        # Combine all sheets from all files into one DataFrame
        consolidated_df = pd.concat(all_data, ignore_index=True)

        st.success(
            f"Merged {len(all_data)} sheets across {len(uploaded_files)} files!"
        )
        st.dataframe(consolidated_df, use_container_width=True)

        # Prepare Excel download
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            consolidated_df.to_excel(
                writer, index=False, sheet_name="Consolidated_Data"
            )

        st.download_button(
            label="⬇️ Download Consolidated Excel",
            data=output.getvalue(),
            file_name="Consolidated_Urjas_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.warning("No non-empty sheets found in the uploaded files.")
