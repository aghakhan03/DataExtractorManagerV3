
import streamlit as st
import pandas as pd
import re
from io import BytesIO

st.set_page_config(page_title="📊 Valuation Section Extractor", layout="wide")

st.title("📊 Valuation Data Extractor (Multi-Section Smart Version)")
st.markdown("Upload one or multiple Excel files — app will detect and extract **Section A, B, C** automatically, even if multiple sections exist in one sheet. Each section will be saved in a separate sheet in the final Excel.")

uploaded_files = st.file_uploader("📁 Upload Excel Files", type=["xls", "xlsx"], accept_multiple_files=True)

def extract_sections_from_sheet(df):
    sections = {}
    current_section = None
    header_row_index = None
    for i, row in df.iterrows():
        row_values = row.astype(str).tolist()
        text_row = " ".join(row_values)
        match = re.search(r"Section[:\\s\\-]*([ABCabc])", text_row)
        if match:
            current_section = match.group(1).upper()
            header_row_index = i + 1
            continue
        if current_section and header_row_index == i:
            headers = [str(x).strip() for x in row_values if str(x).strip() != '']
            sections[current_section] = {"headers": headers, "rows": []}
        elif current_section and header_row_index is not None and i > header_row_index:
            # Stop if next section appears
            if any(re.search(r"Section[:\\s\\-]*[ABCabc]", str(x)) for x in row_values):
                current_section = None
                header_row_index = None
                continue
            if sections.get(current_section):
                sections[current_section]["rows"].append(row_values[:len(sections[current_section]["headers"])])
    return sections

if uploaded_files:
    all_sections = {"A": [], "B": [], "C": []}

    for uploaded_file in uploaded_files:
        excel = pd.ExcelFile(uploaded_file)
        st.write(f"📄 Processing: **{uploaded_file.name}**")
        for sheet_name in excel.sheet_names:
            df = excel.parse(sheet_name, header=None)
            found_sections = extract_sections_from_sheet(df)
            for sec, data in found_sections.items():
                temp_df = pd.DataFrame(data["rows"], columns=data["headers"])
                all_sections[sec].append(temp_df)

    output = BytesIO()
with pd.ExcelWriter(output, engine="openpyxl") as writer:
    any_written = False
    for sec in ["A", "B", "C"]:
        if all_sections[sec]:
            combined = pd.concat(all_sections[sec], ignore_index=True)
            combined.to_excel(writer, index=False, sheet_name=f"Section {sec}")
            any_written = True

    if not any_written:
        pd.DataFrame([["No data detected. Please check section headings."]]).to_excel(
            writer, index=False, header=False, sheet_name="No Data Found"
        )
    st.success("✅ Data extraction complete! Click below to download.")
    st.download_button(
        label="⬇️ Download Extracted Excel",
        data=output.getvalue(),
        file_name="Extracted_Sections.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
