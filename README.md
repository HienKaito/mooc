# MOOC File Converter

Ứng dụng chuyển đổi file Word (.docx) và PowerPoint (.ppt, .pptx) sang PDF sử dụng Streamlit.

## Tính năng

- Chuyển đổi file Word (.docx) sang PDF
- Chuyển đổi file PowerPoint (.ppt, .pptx) sang PDF
- Giao diện web thân thiện với người dùng
- Tải xuống file PDF sau khi chuyển đổi

## Yêu cầu hệ thống

- Python 3.7+
- Microsoft Office (để chuyển đổi PowerPoint)
- Windows OS (do sử dụng comtypes)

## Cài đặt

1. Clone repository:
```bash
git clone https://github.com/HienKaito/mooc.git
cd mooc
```

2. Tạo virtual environment:
```bash
python -m venv .venv
.venv\Scripts\activate  # Windows
```

3. Cài đặt dependencies:
```bash
pip install -r requirements.txt
```

## Sử dụng

1. Chạy ứng dụng:
```bash
streamlit run streamlit_app.py
```

2. Mở trình duyệt và truy cập `http://localhost:8501`

3. Upload file Word hoặc PowerPoint và nhấn "Chuyển đổi sang PDF"

## Cấu trúc dự án

```
mooc/
├── streamlit_app.py          # Ứng dụng chính
├── requirements.txt          # Dependencies
├── converters/               # Module chuyển đổi
│   ├── __init__.py
│   ├── docx_converter.py     # Chuyển đổi Word
│   └── powerpoint_converter.py # Chuyển đổi PowerPoint
├── uploads/                  # Thư mục tạm cho file upload
└── converted/                # Thư mục chứa file PDF đã chuyển đổi
```

## Dependencies

- `streamlit`: Framework web app
- `python-docx`: Xử lý file Word
- `docx2pdf`: Chuyển đổi DOCX sang PDF
- `comtypes`: Tương tác với Microsoft Office
- `pywin32`: Windows API

## Lưu ý

- Ứng dụng chỉ hoạt động trên Windows do yêu cầu Microsoft Office
- Cần cài đặt Microsoft PowerPoint để chuyển đổi file PowerPoint
- File tạm sẽ được tự động xóa sau khi chuyển đổi

## Tác giả

MOOC ĐHQG TP.HCM
