# streamlit_app.py

import streamlit as st
import os
from converters.docx_converter import convert_docx_to_pdf
from converters.powerpoint_converter import convert_powerpoint_to_pdf

# --- CẤU HÌNH CHUNG ---
# Tạo các thư mục cần thiết nếu chưa có
UPLOAD_FOLDER = "uploads"
CONVERTED_FOLDER = "converted"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(CONVERTED_FOLDER, exist_ok=True)

# --- GIAO DIỆN NGƯỜI DÙNG ---
st.set_page_config(page_title="Công cụ chuyển đổi File sang PDF", layout="centered")

st.title("🚀 Chuyển đổi File sang PDF")
st.write("Tải lên file Word (.docx) hoặc PowerPoint (.ppt, .pptx) của bạn để chuyển đổi sang định dạng PDF một cách nhanh chóng.")

# Widget để người dùng tải file lên
uploaded_file = st.file_uploader(
    "Chọn một file để tải lên",
    type=['docx', 'ppt', 'pptx'],
    help="Các định dạng được hỗ trợ: .docx, .ppt, .pptx"
)

# --- LOGIC XỬ LÝ ---
if uploaded_file is not None:
    # Hiển thị thông tin file đã tải lên
    st.info(f"Đã tải lên file: `{uploaded_file.name}`")

    # Lưu file tải lên vào thư mục `uploads`
    upload_path = os.path.join(UPLOAD_FOLDER, uploaded_file.name)
    with open(upload_path, "wb") as f:
        f.write(uploaded_file.getbuffer())

    # Nút để bắt đầu quá trình chuyển đổi
    if st.button("Chuyển đổi sang PDF", type="primary"):
        # Hiển thị thông báo đang xử lý
        with st.spinner("⏳ Đang xử lý, vui lòng chờ trong giây lát..."):
            file_extension = os.path.splitext(uploaded_file.name)[1].lower()
            output_pdf_path = None

            # Gọi hàm chuyển đổi tương ứng
            try:
                if file_extension == '.docx':
                    output_pdf_path = convert_docx_to_pdf(upload_path, CONVERTED_FOLDER)
                elif file_extension in ['.ppt', '.pptx']:
                    output_pdf_path = convert_powerpoint_to_pdf(upload_path, CONVERTED_FOLDER)
            except Exception as e:
                st.error(f"Đã xảy ra lỗi trong quá trình chuyển đổi: {e}")

            # Xóa file tạm sau khi đã xử lý xong
            if os.path.exists(upload_path):
                os.remove(upload_path)

            # Hiển thị kết quả và nút tải về
            if output_pdf_path and os.path.exists(output_pdf_path):
                st.success("🎉 Chuyển đổi thành công!")
                
                # Đọc nội dung file PDF để chuẩn bị cho việc tải xuống
                with open(output_pdf_path, "rb") as pdf_file:
                    pdf_bytes = pdf_file.read()

                st.download_button(
                    label="Tải file PDF về",
                    data=pdf_bytes,
                    file_name=os.path.basename(output_pdf_path),
                    mime="application/pdf"
                )
            else:
                st.error("Rất tiếc, đã có lỗi xảy ra. Không thể tạo file PDF.")

st.markdown("---")
st.write("MOOC ĐHQG TP.HCM")