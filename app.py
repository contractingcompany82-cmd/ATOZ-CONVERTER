import streamlit as st
from pdf2docx import Converter
from docx import Document
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from PyPDF2 import PdfReader
from PIL import Image
import pandas as pd
import io
import os

st.set_page_config(page_title="A to Z File Converter", layout="wide")
st.title("🧰 A to Z File Converter (PDF, Word, Image, Excel)")

option = st.sidebar.selectbox(
    "Select Conversion Type",
    [
        "PDF → Word",
        "Word → PDF",
        "Images → PDF",
        "PDF → Images",
        "Excel → PDF"
    ]
)

# ---------- PDF → Word ----------
if option == "PDF → Word":
    st.header("📄 PDF to Word Converter")
    pdf_file = st.file_uploader("Upload PDF file", type=["pdf"])
    if pdf_file is not None:
        if st.button("Convert to Word"):
            with open("temp_input.pdf", "wb") as f:
                f.write(pdf_file.read())
            output_docx = "output.docx"
            cv = Converter("temp_input.pdf")
            cv.convert(output_docx, start=0, end=None)
            cv.close()
            with open(output_docx, "rb") as f:
                st.download_button(
                    "Download Word File",
                    f,
                    file_name="converted.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
            os.remove("temp_input.pdf")
            os.remove(output_docx)

# ---------- Word → PDF ----------
elif option == "Word → PDF":
    st.header("📝 Word to PDF Converter")
    docx_file = st.file_uploader("Upload Word file", type=["docx"])
    if docx_file is not None:
        if st.button("Convert to PDF"):
            doc = Document(docx_file)
            buffer = io.BytesIO()
            c = canvas.Canvas(buffer, pagesize=A4)
            width, height = A4
            y = height - 50
            for para in doc.paragraphs:
                text = para.text
                if y < 50:
                    c.showPage()
                    y = height - 50
                c.drawString(50, y, text[:100])  # simple text
                y -= 20
            c.save()
            buffer.seek(0)
            st.download_button(
                "Download PDF",
                buffer,
                file_name="converted.pdf",
                mime="application/pdf"
            )

# ---------- Images → PDF ----------
elif option == "Images → PDF":
    st.header("🖼 Images to PDF Converter")
    images = st.file_uploader("Upload Images", type=["png", "jpg", "jpeg"], accept_multiple_files=True)
    if images:
        if st.button("Convert to PDF"):
            pil_images = []
            for img in images:
                image = Image.open(img).convert("RGB")
                pil_images.append(image)
            buffer = io.BytesIO()
            pil_images[0].save(buffer, save_all=True, append_images=pil_images[1:], format="PDF")
            buffer.seek(0)
            st.download_button(
                "Download PDF",
                buffer,
                file_name="images_to_pdf.pdf",
                mime="application/pdf"
            )

# ---------- PDF → Images ----------
elif option == "PDF → Images":
    st.header("📄 PDF to Images Converter (per page)")
    pdf_file = st.file_uploader("Upload PDF file", type=["pdf"])
    if pdf_file is not None:
        if st.button("Convert to Images"):
            reader = PdfReader(pdf_file)
            st.info(f"Total pages: {len(reader.pages)}")
            st.warning("यह simple demo है — high‑quality image conversion के लिए pdf2image + poppler use कर सकते हैं।")

# ---------- Excel → PDF ----------
elif option == "Excel → PDF":
    st.header("📊 Excel to PDF Converter (Table Export)")
    excel_file = st.file_uploader("Upload Excel file", type=["xlsx"])
    if excel_file is not None:
        df = pd.read_excel(excel_file)
        st.dataframe(df)
        if st.button("Convert to PDF"):
            buffer = io.BytesIO()
            c = canvas.Canvas(buffer, pagesize=A4)
            width, height = A4
            y = height - 50
            for col in df.columns:
                c.drawString(50, y, str(col))
                y -= 20
            y -= 20
            for idx, row in df.iterrows():
                line = " | ".join([str(x) for x in row.values])
                if y < 50:
                    c.showPage()
                    y = height - 50
                c.drawString(50, y, line[:120])
                y -= 20
            c.save()
            buffer.seek(0)
            st.download_button(
                "Download PDF",
                buffer,
                file_name="excel_to_pdf.pdf",
                mime="application/pdf"
            )
