# streamlit_app.py
# PDF → PPTX 변환 스트림릿 앱
# 노트북LM 슬라이드 기능을 PPTX로 변환하기 위해 국어 교사 이대형이 제작

import streamlit as st
from io import BytesIO
from pptx import Presentation
from pptx.util import Inches
import fitz  # PyMuPDF

st.set_page_config(
    page_title="PDF → PPTX 변환기",
    page_icon="📑",
    layout="centered"
)

# ---- 헤더 & 안내 문구 ----
st.title("📑 PDF → PPTX 슬라이드 변환기")

st.markdown(
    """
노트북LM의 **슬라이드 기능으로 만든 PDF**를  
파워포인트 **PPTX 파일**로 변환할 수 있는 도구입니다.  

이 웹앱은 **노트북LM 슬라이드 기능을 PPTX로 변환하기 위해  
국어 교사 _이대형_이 제작**했습니다. 😊  

1. PDF 파일 업로드  
2. `PPTX로 변환하기` 클릭  
3. 변환된 PPTX 다운로드  

> 각 **PDF 페이지 1장 = PPT 슬라이드 1장**으로 변환됩니다.  
> 해상도는 PDF 원본 비율에 맞춰 변경 없이 그대로 유지됩니다.
"""
)

st.divider()

# ---- PDF → PPT 변환 함수 (해상도 원본 유지) ----
def pdf_to_pptx(pdf_bytes: bytes) -> BytesIO:
    pdf_doc = fitz.open(stream=pdf_bytes, filetype="pdf")

    prs = Presentation()
    blank_layout = prs.slide_layouts[6]  # 빈 슬라이드

    # PDF 첫 페이지 크기를 PPT 슬라이드 크기로 설정
    first_page = pdf_doc[0]
    rect = first_page.rect  # PDF 좌표, 1pt = 1/72 inch
    prs.slide_width = Inches(rect.width / 72)
    prs.slide_height = Inches(rect.height / 72)

    for idx in range(len(pdf_doc)):
        page = pdf_doc[idx]

        # 해상도 변경 없이 원본 크기 그대로 렌더링
        pix = page.get_pixmap(matrix=fitz.Matrix(1, 1))
        img = BytesIO(pix.tobytes("png"))

        slide = prs.slides.add_slide(blank_layout)
        slide.shapes.add_picture(
            img,
            0,
            0,
            width=prs.slide_width,
            height=prs.slide_height
        )

    pdf_doc.close()
    ppt_buffer = BytesIO()
    prs.save(ppt_buffer)
    ppt_buffer.seek(0)
    return ppt_buffer

# ---- 파일 업로드 영역 ----
uploaded_file = st.file_uploader("PDF 파일을 업로드하세요.", type=["pdf"])

if uploaded_file:
    st.info("파일 업로드 완료. 아래 버튼을 눌러 PPTX로 변환하세요.")
    if st.button("📂 PPTX로 변환하기"):
        with st.spinner("변환 중... 잠시만 기다려주세요."):
            try:
                pptx_file = pdf_to_pptx(uploaded_file.read())
                output_name = uploaded_file.name.replace(".pdf", ".pptx")

                st.success("변환 완료! 아래 버튼으로 다운로드하세요.")
                st.download_button(
                    label="💾 PPTX 다운로드",
                    data=pptx_file,
                    file_name=output_name,
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )

            except Exception as e:
                st.error("⚠ 변환 도중 오류가 발생했습니다.")
                st.exception(e)

else:
    st.caption("먼저 PDF 파일을 업로드하세요.")

st.divider()

# ---- 푸터 ----
st.markdown(
    """
<div style="text-align:center; font-size:0.85rem; color:#777;">
    © 2025 <strong>이대형</strong> ·
    <a href="https://aicreatorz.netlify.app" target="_blank" style="color:#777;">
        개인 프로필 페이지 보기
    </a>
</div>
""",
    unsafe_allow_html=True
)
