import io
import pandas as pd
import pdfplumber
import streamlit as st

# Page setup
st.set_page_config(
    page_title="PDF to Excel Converter", page_icon="📄", layout="centered"
)

st.title("📄 PDF to Excel Converter")
st.write(
    "Upload a PDF file to extract structured tables directly into an Excel"
    " spreadsheet."
)


def process_pdf(pdf_file):
  excel_buffer = io.BytesIO()

  # Wrap uploaded file in BytesIO stream to avoid stream reading errors
  pdf_bytes = io.BytesIO(pdf_file.getvalue())

  with pdfplumber.open(pdf_bytes) as pdf:
    tables_found = False

    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
      for page_num, page in enumerate(pdf.pages, start=1):
        tables = page.extract_tables()

        for t_idx, table in enumerate(tables, start=1):
          if table and len(table) > 1:
            headers = [
                str(col) if col is not None else "" for col in table[0]
            ]
            data = table[1:]
            df = pd.DataFrame(data, columns=headers)

            sheet_name = f"P{page_num}_Table{t_idx}"[:31]
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            tables_found = True

      # Fallback: extract line-by-line text if no structured tables are found
      if not tables_found:
        text_rows = []
        for page_num, page in enumerate(pdf.pages, start=1):
          text = page.extract_text()
          if text:
            for line in text.split("\n"):
              text_rows.append({"Page": page_num, "Content": line.strip()})

        if text_rows:
          df = pd.DataFrame(text_rows)
          df.to_excel(writer, sheet_name="Extracted_Text", index=False)
        else:
          df = pd.DataFrame([{"Message": "No content found in PDF"}])
          df.to_excel(writer, sheet_name="Empty", index=False)

  excel_buffer.seek(0)
  return excel_buffer, tables_found


# Upload and process interface
uploaded_file = st.file_uploader("Upload a PDF document", type=["pdf"])

if uploaded_file is not None:
  st.info(f"File uploaded: **{uploaded_file.name}**")

  if st.button("Convert to Excel", type="primary"):
    with st.spinner("Processing PDF and generating Excel file..."):
      try:
        excel_data, has_tables = process_pdf(uploaded_file)

        if has_tables:
          st.success("Successfully extracted tables into Excel sheets!")
        else:
          st.warning(
              "No structured tables were detected. Raw text was extracted"
              " into a single sheet instead."
          )

        output_filename = uploaded_file.name.rsplit(".", 1)[0] + ".xlsx"

        st.download_button(
            label="📥 Download Excel File",
            data=excel_data,
            file_name=output_filename,
            mime=(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ),
        )
      except Exception as e:
        st.error(
            "Unable to process this PDF. Please check if the file is"
            f" password-protected or corrupted.\n\n**Error:** {e}"
        )