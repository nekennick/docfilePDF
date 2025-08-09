#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
vinvoice_gui.py
GUI đơn giản để trích xuất dữ liệu từ các file PDF hóa đơn Viettel (vInvoice) ra Excel.

TÍNH NĂNG:
- Nút "Chọn file PDF..." để chọn nhiều file .pdf đầu vào
- Nút "Xử lý" để bắt đầu trích xuất
- Thanh tiến trình & dòng trạng thái hiển thị quá trình
- Tự đặt tên file Excel đầu ra theo timestamp, lưu cùng thư mục với file PDF đầu tiên
  (ví dụ: hoa_don_tong_hop_2025-08-09_2030.xlsx)

YÊU CẦU THƯ VIỆN:
pip install pdfplumber pdfminer.six pandas openpyxl
"""

import os
import re
import threading
from datetime import datetime
from typing import List, Dict, Optional

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# Thử backend đọc PDF
text_extract_backend = None
try:
    import pdfplumber  # type: ignore
    text_extract_backend = "pdfplumber"
except Exception:
    try:
        from pdfminer.high_level import extract_text  # type: ignore
        text_extract_backend = "pdfminer"
    except Exception:
        text_extract_backend = None

import pandas as pd

VN_UNITS = [
    "Lít", "Cái", "Kg", "Tấn", "m3", "Chiếc", "Bộ", "Thùng", "Hộp", "Tuýp", "Can", "Bình"
]

def read_pdf_text(path: str) -> str:
    if text_extract_backend == "pdfplumber":
        import pdfplumber  # local import
        with pdfplumber.open(path) as pdf:
            pages = [p.extract_text() or "" for p in pdf.pages]
        return "\n".join(pages)
    elif text_extract_backend == "pdfminer":
        from pdfminer.high_level import extract_text
        return extract_text(path) or ""
    else:
        raise RuntimeError("Thiếu pdfplumber/pdfminer.six. Cài: pip install pdfplumber pdfminer.six")

def vn_number_to_float(s: str) -> float:
    s = (s or "").strip().replace(" ", "")
    if "." in s and "," in s:
        s = s.replace(".", "").replace(",", ".")
    else:
        if "." in s and s.count(".") >= 1:
            s = s.replace(".", "")
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        import re as _re
        s2 = _re.sub(r"[^\d\.]", "", s)
        return float(s2) if s2 else 0.0

def vn_number_to_int(s: str) -> int:
    return int(round(vn_number_to_float(s)))

def parse_date_vn(line: str) -> Optional[str]:
    m = re.search(r"Ngày\s+(\d{1,2})\s+tháng\s+(\d{1,2})\s+năm\s+(\d{4})", line, flags=re.IGNORECASE)
    if m:
        d, mth, y = map(int, m.groups())
        try:
            return datetime(y, mth, d).strftime("%d/%m/%Y")
        except ValueError:
            return None
    return None

def extract_header_fields(text: str, src_path: Optional[str] = None) -> Dict[str, Optional[str]]:
    invoice_no = None
    invoice_date = None
    # Bắt số hóa đơn ở chế độ multiline để chắc chắn
    m_no = re.search(r"(?m)^\s*Số:\s*([0-9]{4,})\s*$", text)
    if not m_no:
        # fallback: tìm bất kỳ 'Số:' rồi lấy dãy số dài nhất kế sau
        m_no = re.search(r"Số:\s*([0-9]{4,})", text)
    if m_no:
        invoice_no = m_no.group(1)
    # Fallback theo tên file: lấy nhóm số cuối cùng (thường là số hóa đơn)
    if not invoice_no and src_path:
        base = os.path.basename(src_path)
        mfiles = re.findall(r"(\d{4,})", base)
        if mfiles:
            invoice_no = mfiles[-1]

    for line in text.splitlines():
        if "Ngày" in line and "tháng" in line and "năm" in line:
            d = parse_date_vn(line)
            if d:
                invoice_date = d
                break
    return {"so_hd": invoice_no, "ngay_hd": invoice_date}

def extract_items_block(text: str) -> str:
    """Lấy đoạn văn bản chứa dòng item '1 ...' đến trước 'Cộng tiền hàng',
    bỏ dòng header '1 2 3 4 5 6 = 4 x 5', rồi gộp whitespace.
    """
    match_start = re.search(r"(?m)^\s*1\s+", text)
    match_end = re.search(r"(?m)^\s*Cộng tiền hàng:", text)
    if match_start:
        start = match_start.start()
        end = match_end.start() if match_end else len(text)
        block = text[start:end]
    else:
        block = text
    # Loại bỏ header cột nếu có
    block = re.sub(r"(?m)^\s*1\s+2\s+3\s+4\s+5\s+6\s*=\s*4\s*x\s*5\s*$", "", block)
    block_one_line = re.sub(r"\s+", " ", block).strip()
    return block_one_line

def extract_product_fields(text: str) -> Dict[str, Optional[str]]:
    """Bắt tên sp, số lượng, thành tiền từ block đã gộp một dòng."""
    block = extract_items_block(text)
    unit_pattern = "|".join(map(re.escape, VN_UNITS))
    rx = re.compile(
        rf"\b1\s+(?P<name>.+?)\s+(?P<unit>{unit_pattern})\s+(?P<qty>[\d\.,]+)\s+(?P<dongia>[\d\.,]+)\s+(?P<thanhtien>[\d\.,]+)\b"
    )
    m = rx.search(block)
    if m:
        name = re.sub(r"\b2\s+3\s+4\s+5\s+6\s*=\s*4\s*x\s*5\b", "", m.group("name")).strip()
        return {"ten_sp": name, "so_luong": m.group("qty"), "thanh_tien": m.group("thanhtien")}
    # Fallback đơn giản theo dòng
    for line in text.splitlines():
        l = re.sub(r"\s+", " ", line).strip()
        if l.startswith("1 "):
            tokens = l.split()
            if tokens and tokens[0] == "1":
                tokens = tokens[1:]
            unit_idx = None
            for i, tok in enumerate(tokens):
                if tok in VN_UNITS:
                    unit_idx = i
                    break
            if unit_idx is not None and unit_idx + 3 <= len(tokens):
                ten_sp = " ".join(tokens[:unit_idx])
                so_luong = tokens[unit_idx + 1]
                thanh_tien = tokens[-1]
                return {"ten_sp": ten_sp, "so_luong": so_luong, "thanh_tien": thanh_tien}
    return {"ten_sp": None, "so_luong": None, "thanh_tien": None}

def extract_totals(text: str) -> Dict[str, Optional[str]]:
    m_goods = re.search(r"Cộng tiền hàng:\s*([0-9\.\,]+)", text, flags=re.IGNORECASE)
    m_tax = re.search(r"Tiền thuế\s*GTGT:\s*([0-9\.\,]+)", text, flags=re.IGNORECASE)
    m_sum = re.search(r"Tổng cộng tiền thanh toán:\s*([0-9\.\,]+)", text, flags=re.IGNORECASE)
    return {
        "tien_hang": m_goods.group(1) if m_goods else None,
        "tien_thue": m_tax.group(1) if m_tax else None,
        "tong_tt": m_sum.group(1) if m_sum else None,
    }

def parse_invoice_pdf(path: str) -> Dict[str, object]:
    try:
        text = read_pdf_text(path)
    except Exception as e:
        return {"_source_file": os.path.basename(path), "_error": f"Lỗi đọc PDF: {e}"}
    header = extract_header_fields(text, path)
    item = extract_product_fields(text)
    totals = extract_totals(text)

    so_luong = vn_number_to_float(item["so_luong"]) if item["so_luong"] else None
    thanh_tien = vn_number_to_int(item["thanh_tien"]) if item["thanh_tien"] else None
    tien_hang = vn_number_to_int(totals["tien_hang"]) if totals["tien_hang"] else None
    tien_thue = vn_number_to_int(totals["tien_thue"]) if totals["tien_thue"] else None
    tong_tt = vn_number_to_int(totals["tong_tt"]) if totals["tong_tt"] else None

    if tien_hang is not None:
        thanh_tien = tien_hang

    return {
        "Số hóa đơn": header.get("so_hd"),
        "Ngày hóa đơn": header.get("ngay_hd"),
        "Tên sản phẩm": item.get("ten_sp"),
        "Số lượng": int(round(so_luong)) if so_luong is not None else None,
        "Thành tiền (trước thuế)": thanh_tien,
        "Tiền thuế": tien_thue,
        "Thành tiền + thuế (sau thuế)": tong_tt,
        "_source_file": os.path.basename(path),
    }

def batch_parse_to_excel(pdf_paths: List[str], output_excel: str, progress_cb=None, status_cb=None) -> str:
    rows: List[Dict[str, object]] = []
    total = len(pdf_paths)
    for idx, p in enumerate(pdf_paths, start=1):
        if status_cb:
            status_cb(f"Đang xử lý ({idx}/{total}): {os.path.basename(p)}")
        rec = parse_invoice_pdf(p)
        rows.append(rec)
        if progress_cb:
            progress_cb(idx, total)

    df = pd.DataFrame(rows)

    # Sắp xếp theo ngày & số hóa đơn nếu có
    def safe_date(x):
        try:
            return datetime.strptime(str(x), "%d/%m/%Y")
        except Exception:
            return None
    if not df.empty:
        df["_ngay_sort"] = df["Ngày hóa đơn"].apply(safe_date)
        df = df.sort_values(by=["_ngay_sort", "Số hóa đơn"], ascending=[True, True]).drop(columns=["_ngay_sort"])

    # Ghi Excel
    df.to_excel(output_excel, index=False)
    return output_excel

# ------------------- GUI -------------------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("vInvoice Extractor")
        self.geometry("680x360")
        self.resizable(False, False)

        self.pdf_paths: List[str] = []

        frm = ttk.Frame(self, padding=12)
        frm.pack(fill="both", expand=True)

        self.lbl_files = ttk.Label(frm, text="Chưa chọn file PDF nào.")
        self.lbl_files.pack(anchor="w", pady=(0,8))

        btn_row = ttk.Frame(frm)
        btn_row.pack(fill="x", pady=4)
        self.btn_browse = ttk.Button(btn_row, text="Chọn file PDF...", command=self.on_browse)
        self.btn_browse.pack(side="left")
        self.btn_run = ttk.Button(btn_row, text="Xử lý", command=self.on_run, state="disabled")
        self.btn_run.pack(side="left", padx=(8,0))

        self.progress = ttk.Progressbar(frm, orient="horizontal", mode="determinate", maximum=100, value=0)
        self.progress.pack(fill="x", pady=(16,4))

        self.lbl_status = ttk.Label(frm, text="Trạng thái: chờ thao tác.")
        self.lbl_status.pack(anchor="w")

        self.txt_log = tk.Text(frm, height=10)
        self.txt_log.pack(fill="both", expand=True, pady=(8,0))

    def on_browse(self):
        paths = filedialog.askopenfilenames(
            title="Chọn file PDF hóa đơn",
            filetypes=[("PDF files","*.pdf")]
        )
        if not paths:
            return
        self.pdf_paths = list(paths)
        self.lbl_files.config(text=f"Đã chọn {len(self.pdf_paths)} file PDF.")
        self.btn_run.config(state="normal")

    def set_status(self, msg: str):
        self.lbl_status.config(text=f"Trạng thái: {msg}")
        self.txt_log.insert("end", msg + "\n")
        self.txt_log.see("end")
        self.update_idletasks()

    def set_progress(self, idx: int, total: int):
        if total <= 0: 
            self.progress['value'] = 0
            return
        pct = int(idx * 100 / total)
        self.progress['value'] = pct
        self.update_idletasks()

    def on_run(self):
        if not self.pdf_paths:
            messagebox.showwarning("Thiếu dữ liệu", "Vui lòng chọn ít nhất một file PDF.")
            return

        first_dir = os.path.dirname(self.pdf_paths[0]) or os.getcwd()
        ts = datetime.now().strftime("%Y-%m-%d_%H%M%S")
        out_path = os.path.join(first_dir, f"hoa_don_tong_hop_{ts}.xlsx")

        self.btn_browse.config(state="disabled")
        self.btn_run.config(state="disabled")
        self.set_status("Bắt đầu xử lý...")

        def worker():
            try:
                def progress_cb(i, t):
                    self.set_progress(i, t)
                def status_cb(m):
                    self.set_status(m)
                result = batch_parse_to_excel(self.pdf_paths, out_path, progress_cb, status_cb)
                self.set_status(f"Hoàn tất! Đã xuất: {result}")
                messagebox.showinfo("Hoàn tất", f"Đã xuất file:\n{result}")
            except PermissionError as e:
                self.set_status(f"Lỗi quyền ghi file: {e}")
                messagebox.showerror("Lỗi", f"Không ghi được file Excel (PermissionError).\nHãy đóng file nếu đang mở, hoặc đổi thư mục.")
            except Exception as e:
                self.set_status(f"Lỗi: {e}")
                messagebox.showerror("Lỗi", f"Xảy ra lỗi khi xử lý:\n{e}")
            finally:
                self.btn_browse.config(state="normal")
                self.btn_run.config(state="normal")

        threading.Thread(target=worker, daemon=True).start()

if __name__ == "__main__":
    app = App()
    app.mainloop()
