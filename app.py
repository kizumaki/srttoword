import streamlit as st
from docx import Document
from docx.shared import Pt
import pysrt
import io
import os

# --- Thiết lập định dạng cơ bản ---
TARGET_FONT = 'Times New Roman'
TARGET_SIZE = Pt(12)

def set_font_and_size(run, font_name, font_size):
    """Áp dụng Font và Size cho một run cụ thể."""
    run.font.name = font_name
    run.font.size = font_size

def process_srt_to_docx(uploaded_file, file_name_without_ext):
    """Đọc file SRT và chuyển đổi sang DOCX với định dạng cơ bản."""
    
    # Đọc nội dung file SRT từ Streamlit UploadedFile
    srt_content = uploaded_file.getvalue().decode('utf-8')
    
    # Phân tích nội dung SRT bằng thư viện pysrt
    subs = pysrt.from_string(srt_content)
    
    # Tạo tài liệu Word mới
    document = Document()
    
    # Thêm tiêu đề tạm thời (Optional, for better file organization)
    document.add_heading(f"SRT Conversion: {file_name_without_ext}", level=1)

    # Lặp qua từng mục (sub) trong file SRT
    for sub in subs:
        # Thêm số thứ tự (Index)
        p_index = document.add_paragraph(f"{sub.index}")
        set_font_and_size(p_index.runs[0], TARGET_FONT, TARGET_SIZE)
        p_index.paragraph_format.space_after = Pt(0) # Không dãn đoạn

        # Thêm Timecode
        timecode_str = f"{sub.start} --> {sub.end}"
        p_timecode = document.add_paragraph(timecode_str)
        set_font_and_size(p_timecode.runs[0], TARGET_FONT, TARGET_SIZE)
        p_timecode.paragraph_format.space_after = Pt(0) # Không dãn đoạn
        
        # Thêm Nội dung (loại bỏ thẻ HTML và giữ nguyên cấu trúc dòng)
        # Nội dung SRT có thể có nhiều dòng, pysrt đã giữ lại các ký tự xuống dòng (\n)
        p_content = document.add_paragraph(sub.text_without_tags)
        set_font_and_size(p_content.runs[0], TARGET_FONT, TARGET_SIZE)
        p_content.paragraph_format.space_after = Pt(12) # Dãn đoạn 12pt (mặc định) cho nội dung

    # Lưu file đã chỉnh sửa vào bộ nhớ đệm
    modified_file = io.BytesIO()
    document.save(modified_file)
    modified_file.seek(0)
    
    return modified_file

# --- GIAO DIỆN STREAMLIT ---
st.set_page_config(page_title="SRT to DOCX Converter", layout="wide")

st.markdown("## 🎬 Công Cụ Chuyển Đổi SRT sang Word (.docx)")
st.markdown("Ứng dụng này sẽ chuyển đổi file SRT sang DOCX, giữ nguyên cấu trúc dòng và định dạng thành **Times New Roman, 12pt**.")
st.markdown("---")

uploaded_file = st.file_uploader(
    "1. Tải lên file SRT (.srt) của bạn",
    type=['srt'],
    help="Chỉ chấp nhận định dạng .srt."
)

if uploaded_file is not None:
    # Lấy tên file
    original_filename = uploaded_file.name
    file_name_without_ext = os.path.splitext(original_filename)[0]
    
    st.info(f"Đã nhận file: **{original_filename}**.")
    
    if st.button("2. CHẠY CHUYỂN ĐỔI SANG WORD"):
        with st.spinner('Đang xử lý và tạo file Word...'):
            try:
                # Gọi hàm xử lý chính
                modified_file_io = process_srt_to_docx(uploaded_file, file_name_without_ext)
                
                new_filename = f"CONVERTED_{file_name_without_ext}.docx"

                st.success("✅ Chuyển đổi hoàn tất! Bạn có thể tải file về.")
                
                # Nút tải file
                st.download_button(
                    label="3. Tải File Word Đã Chuyển Đổi Về",
                    data=modified_file_io,
                    file_name=new_filename,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
                
                st.markdown("---")
                st.balloons()

            except Exception as e:
                st.error(f"Đã xảy ra lỗi trong quá trình xử lý: {e}")
                st.warning("Vui lòng kiểm tra lại định dạng file SRT đầu vào.")
