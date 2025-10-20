# converters/powerpoint_converter.py

import comtypes.client
import os
import comtypes

def convert_powerpoint_to_pdf(source_path: str, output_folder: str):
    """
    Chuyển đổi một file PowerPoint (.ppt, .pptx) thành file PDF.
    Yêu cầu phải có Microsoft PowerPoint được cài đặt trên máy.

    Args:
        source_path (str): Đường dẫn đến file PowerPoint nguồn.
        output_folder (str): Thư mục để lưu file PDF.

    Returns:
        str: Đường dẫn đến file PDF đã được tạo hoặc None nếu thất bại.
    """
    powerpoint = None
    presentation = None
    
    comtypes.CoInitialize()

    try:
        source_path = os.path.abspath(source_path)
        output_folder = os.path.abspath(output_folder)

        if not os.path.exists(source_path):
            print(f"Lỗi: File nguồn không tồn tại tại {source_path}")
            return None

        if not os.path.exists(output_folder):
            os.makedirs(output_folder)

        pdf_format_type = 32
        filename = os.path.splitext(os.path.basename(source_path))[0]
        pdf_path = os.path.join(output_folder, f"{filename}.pdf")

        powerpoint = comtypes.client.CreateObject("Powerpoint.Application")
        powerpoint.Visible = 1

        presentation = powerpoint.Presentations.Open(source_path)
        presentation.SaveAs(pdf_path, pdf_format_type)
        print(f"Chuyển đổi thành công: {pdf_path}")
        
        return pdf_path

    except Exception as e:
        print(f"Đã xảy ra lỗi trong quá trình chuyển đổi PowerPoint: {e}")
        return None
    finally:
        # Đảm bảo đóng ứng dụng PowerPoint
        if presentation:
            presentation.Close()
        if powerpoint:
            powerpoint.Quit()
        
        comtypes.CoUninitialize()