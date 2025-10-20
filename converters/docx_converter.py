# converters/docx_converter.py

from docx2pdf import convert
import os

def convert_docx_to_pdf(source_path: str, output_folder: str):
    """
    Chuyển đổi một file DOCX thành file PDF.

    Args:
        source_path (str): Đường dẫn đến file DOCX nguồn.
        output_folder (str): Thư mục để lưu file PDF.

    Returns:
        str: Đường dẫn đến file PDF đã được tạo hoặc None nếu thất bại.
    """
    try:
        if not os.path.exists(source_path):
            print(f"Lỗi: File nguồn không tồn tại tại {source_path}")
            return None

        if not os.path.exists(output_folder):
            os.makedirs(output_folder)

        # Lấy tên file gốc không có đuôi file
        filename = os.path.splitext(os.path.basename(source_path))[0]
        pdf_path = os.path.join(output_folder, f"{filename}.pdf")

        # Thực hiện chuyển đổi
        convert(source_path, pdf_path)

        if os.path.exists(pdf_path):
            print(f"Chuyển đổi thành công: {pdf_path}")
            return pdf_path
        else:
            print("Lỗi: Không thể tạo file PDF.")
            return None

    except Exception as e:
        print(f"Đã xảy ra lỗi trong quá trình chuyển đổi DOCX: {e}")
        return None