# PDF Data Extractor

Ứng dụng trích xuất dữ liệu từ file PDF với hỗ trợ OCR tiếng Việt.

## Yêu cầu hệ thống

1. Python 3.8 trở lên
2. Tesseract OCR
3. Poppler
4. Các thư viện Python trong `requirements.txt`

## Hướng dẫn cài đặt

### 1. Cài đặt Python packages
```bash
pip install -r requirements.txt
```

### 2. Cài đặt Tesseract OCR
1. Tải installer từ: https://github.com/UB-Mannheim/tesseract/wiki
2. Chọn phiên bản 64-bit mới nhất
3. Trong quá trình cài đặt:
   - Chọn "Vietnamese language data"
   - Ghi nhớ đường dẫn cài đặt (mặc định: `C:\Program Files\Tesseract-OCR`)
4. Thêm đường dẫn Tesseract vào PATH

### 3. Cài đặt Poppler
1. Tải Poppler từ: http://blog.alivate.com.au/poppler-windows/
2. Giải nén vào thư mục (ví dụ: `C:\Program Files\poppler-xx.xx`)
3. Thêm đường dẫn bin của Poppler vào PATH

## Sử dụng

1. Chạy ứng dụng:
```bash
python bot.py
```

2. Chọn các file PDF cần xử lý
3. Nhấn "Chuyển đổi sang Excel"
4. File Excel kết quả sẽ được lưu trong thư mục của ứng dụng
