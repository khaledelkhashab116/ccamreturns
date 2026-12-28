import pandas as pd
import openpyxl
import streamlit as st
import io
from fpdf import FPDF

st.set_page_config(page_title = "Client Returns", layout = "wide")
st.title("Upload the NAV Sheet")
         
def extract_sheet_data(file_path):
    wb = openpyxl.load_workbook(file_path,data_only = True)

    rows = []

    for name in wb.sheetnames:
        ws = wb[name]
        client = ws["B4"].value
        weighted_return = ws["B12"].value
        absolute_return = ws["B13"].value

        rows.append({
            "Client": client,
            "Weighted Return": weighted_return,
            "Absolute Return": absolute_return
        })
    df = pd.DataFrame(rows)

    return df

def build_goat_pdf():
    pdf = FPDF(orientation="landscape", format="A4")
    pdf.add_page()
    pdf.set_font("Helvetica", style="B", size=80)
    pdf.set_text_color(0, 0, 0)
    pdf.set_y(65)
    pdf.multi_cell(0, 40, "HUSSEIN IS\nTHE GOAT", align="C")
    return bytes(pdf.output())

st.download_button(
    label="🐐 Print PDF",
    data=build_goat_pdf(),
    file_name="hussein_is_the_goat.pdf",
    mime="application/pdf"
)

file = st.file_uploader("Upload Excel Sheet", type=["xlsx"])
if not file:
    st.info("Please upload a single Excel (.xlsx) file to begin.")
    st.stop()

with st.spinner("Reading and parsing workbook..."):
    df = extract_sheet_data(file)
st.dataframe(df, use_container_width=True)

output = io.BytesIO()

with pd.ExcelWriter(output, engine="openpyxl") as writer:
    df.to_excel(writer, index=False, sheet_name="Results")

output.seek(0)

st.download_button(
    label="⬇️ Download Results as Excel",
    data=output,
    file_name="client_returns.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
