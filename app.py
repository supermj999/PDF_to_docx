import re
from io import BytesIO

import streamlit as st
from PyPDF2 import PdfReader
from docx import Document


def clean_xml_text(text):
    """
    Remove characters that are illegal in XML/Word documents.
    Keeps normal text, tabs, newlines, and carriage returns.
    """
    if text is None:
        return ""

    return re.sub(
        r"[\x00-\x08\x0B\x0C\x0E-\x1F]",
        "",
        text
    )


def pdf_to_docx_simple(pdf_file):
    """
    Convert uploaded PDF file to DOCX and return it as BytesIO.
    """
    reader = PdfReader(pdf_file, strict=False)
    doc = Document()

    for i, page in enumerate(reader.pages):
        text = page.extract_text()

        if text:
            text = clean_xml_text(text)

            for line in text.splitlines():
                line = clean_xml_text(line)

                if line.strip():
                    doc.add_paragraph(line)
                else:
                    doc.add_paragraph()

        if i < len(reader.pages) - 1:
            doc.add_page_break()

    output = BytesIO()
    doc.save(output)
    output.seek(0)
    return output


st.set_page_config(
    page_title="PDF to DOCX Converter",
    page_icon="📄",
    layout="centered"
)

st.title("📄 PDF to DOCX Converter")
st.write("PDF 파일을 업로드하면 텍스트를 추출하여 Word 파일(.docx)로 변환합니다.")

uploaded_file = st.file_uploader(
    "PDF 파일을 선택하세요",
    type=["pdf"]
)

if uploaded_file is not None:
    file_name = uploaded_file.name.rsplit(".", 1)[0]
    output_file_name = f"{file_name}.docx"

    st.info("변환 준비가 완료되었습니다.")

    if st.button("DOCX로 변환하기"):
        try:
            with st.spinner("변환 중입니다..."):
                docx_file = pdf_to_docx_simple(uploaded_file)

            st.success("변환이 완료되었습니다!")

            st.download_button(
                label="DOCX 파일 다운로드",
                data=docx_file,
                file_name=output_file_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )

        except Exception as e:
            st.error(f"오류가 발생했습니다: {e}")
else:
    st.warning("먼저 PDF 파일을 업로드해 주세요.")
