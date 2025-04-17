import os
import re
import tkinter.messagebox
import customtkinter as ctk
import PyPDF2
import pdfplumber
import pandas as pd
from PIL import Image
import pytesseract
from pdf2image import convert_from_path
from datetime import datetime

class PDFExtractorApp:
    def __init__(self):
        self.app = ctk.CTk()
        self.app.title("PDF Data Extractor")
        self.app.geometry("800x600")
        
        # Khởi tạo Tesseract path
        if os.name == 'nt':  # Windows
            pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
        
        self.selected_files = []
        self.setup_gui()
        
    def setup_gui(self):
        # Tạo frame chính
        self.main_frame = ctk.CTkFrame(self.app)
        self.main_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Nút chọn files
        self.select_button = ctk.CTkButton(
            self.main_frame, 
            text="Chọn Files PDF",
            command=self.select_files
        )
        self.select_button.pack(pady=10)
        
        # Danh sách files
        self.files_list = ctk.CTkTextbox(self.main_frame, height=200)
        self.files_list.pack(fill="x", padx=10, pady=10)
        
        # Nút xử lý
        self.process_button = ctk.CTkButton(
            self.main_frame,
            text="Chuyển đổi sang Excel",
            command=self.process_files
        )
        self.process_button.pack(pady=10)
        
        # Thanh tiến trình
        self.progress_bar = ctk.CTkProgressBar(self.main_frame)
        self.progress_bar.pack(fill="x", padx=10, pady=10)
        self.progress_bar.set(0)
        
    def select_files(self):
        files = ctk.filedialog.askopenfilenames(
            filetypes=[("PDF files", "*.pdf")]
        )
        self.selected_files = list(files)
        self.files_list.delete("1.0", "end")
        for file in files:
            self.files_list.insert("end", f"{file}\n")
            
    def is_searchable_pdf(self, pdf_path):
        """Kiểm tra xem PDF có searchable hay không"""
        try:
            with pdfplumber.open(pdf_path) as pdf:
                first_page = pdf.pages[0]
                text = first_page.extract_text()
                return bool(text.strip())
        except Exception:
            return False
    
    def extract_invoice_date(self, text):
        """Trích xuất ngày hoá đơn từ text"""
        # Các mẫu định dạng ngày thường gặp
        date_patterns = [
            r'Ngày\s*:\s*(\d{1,2}[-/]\d{1,2}[-/]\d{4})',
            r'Ngày\s+(\d{1,2}[-/]\d{1,2}[-/]\d{4})',
            r'Date\s*:\s*(\d{1,2}[-/]\d{1,2}[-/]\d{4})',
            r'(\d{1,2}[-/]\d{1,2}[-/]\d{4})'  # Tìm bất kỳ ngày nào
        ]
        
        for pattern in date_patterns:
            match = re.search(pattern, text)
            if match:
                date_str = match.group(1)
                # Chuẩn hoá định dạng ngày
                date_str = date_str.replace('/', '-')
                return date_str
        return ''

    def extract_invoice_number(self, text):
        """Trích xuất số hoá đơn từ text"""
        patterns = [
            r'Số\s*:\s*(\d+)',
            r'Số\s+HĐ\s*:\s*(\d+)',
            r'Số\s+hoá\s+đơn\s*:\s*(\d+)',
            r'No\.\s*:\s*(\d+)'
        ]
        
        for pattern in patterns:
            match = re.search(pattern, text)
            if match:
                return match.group(1)
        return ''

    def extract_product_info(self, text):
        """Trích xuất thông tin sản phẩm và số lượng"""
        # Tách text thành các dòng
        lines = text.split('\n')
        products = []
        quantities = []
        
        # Các pattern để loại bỏ dòng không liên quan
        skip_patterns = ['tổng cộng', 'thành tiền', 'đơn giá', 'số:', 'ngày:']
        
        for line in lines:
            line = line.lower().strip()
            # Bỏ qua các dòng không liên quan
            if any(pattern in line for pattern in skip_patterns):
                continue
                
            # Tìm số lượng trong dòng
            quantity_match = re.search(r'\b(\d+(?:\.\d+)?)\s*(?:cái|chiếc|kg|g|cặp|đôi|hộp|thùng)?\b', line)
            if quantity_match:
                # Lấy phần text trước số làm tên sản phẩm
                product_name = line[:quantity_match.start()].strip()
                if product_name and len(product_name) > 2:  # Đảm bảo tên sản phẩm có ý nghĩa
                    products.append(product_name)
                    quantities.append(quantity_match.group(1))
        
        return products, quantities

    def extract_text_from_searchable_pdf(self, pdf_path):
        """Trích xuất text từ searchable PDF"""
        text = []
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                text.append(page.extract_text())
        return '\n'.join(text)
    
    def extract_text_with_ocr(self, pdf_path):
        """Trích xuất text từ scanned PDF sử dụng OCR"""
        text = []
        # Chuyển PDF sang ảnh
        images = convert_from_path(pdf_path)
        
        for image in images:
            # Sử dụng OCR với ngôn ngữ Việt
            text.append(pytesseract.image_to_string(image, lang='vie'))
        
        return '\n'.join(text)
    
    def process_files(self):
        """Xử lý các file PDF đã chọn"""
        if not self.selected_files:
            return
        
        # Reset progress bar
        self.progress_bar.set(0)
        total_files = len(self.selected_files)
        
        # Chuẩn bị data cho Excel
        processed_data = []
        
        for i, pdf_path in enumerate(self.selected_files):
            try:
                # Kiểm tra loại PDF và xử lý tương ứng
                if self.is_searchable_pdf(pdf_path):
                    text = self.extract_text_from_searchable_pdf(pdf_path)
                else:
                    text = self.extract_text_with_ocr(pdf_path)
                
                # Trích xuất thông tin chi tiết
                invoice_date = self.extract_invoice_date(text)
                invoice_number = self.extract_invoice_number(text)
                products, quantities = self.extract_product_info(text)
                
                # Thêm từng sản phẩm vào danh sách kết quả
                for product, quantity in zip(products, quantities):
                    processed_data.append({
                        'Ngày hoá đơn': invoice_date,
                        'Số hoá đơn': invoice_number,
                        'Tên sản phẩm': product,
                        'Số lượng': quantity
                    })
                
                # Cập nhật progress bar
                self.progress_bar.set((i + 1) / total_files)
                self.app.update()
                
            except Exception as e:
                print(f"Error processing {pdf_path}: {str(e)}")
        
        # Tạo DataFrame và xuất ra Excel
        if processed_data:
            df = pd.DataFrame(processed_data)
            output_file = 'extracted_data.xlsx'
            df.to_excel(output_file, index=False)
            
            # Thông báo hoàn thành
            tkinter.messagebox.showinfo(
                "Hoàn thành",
                f"Đã xử lý {len(self.selected_files)} file PDF.\n"
                f"Trích xuất được {len(processed_data)} sản phẩm.\n"
                f"Kết quả được lưu vào {output_file}"
            )
    
    def run(self):
        self.app.mainloop()

if __name__ == "__main__":
    app = PDFExtractorApp()
    app.run()