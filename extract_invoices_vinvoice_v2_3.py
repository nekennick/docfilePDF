#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
extract_invoices_vinvoice_v2.py
- Cải thiện bắt "Tên sản phẩm" khi dòng item bị xuống dòng giữa các cột.
- Mặc định quét thư mục hiện tại nếu không truyền --input.
"""
import re
import os
import sys
import argparse
from datetime import datetime
from typing import List, Dict, Optional, Iterable

# Backend trích xuất text PDF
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
        s2 = re.sub(r"[^\d\.]", "", s)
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
    # Fallback theo tên file
    if not invoice_no and src_path:
        base = os.path.basename(src_path)
        mfiles = re.findall(r"(\d{4,})", base)
        if mfiles:
            invoice_no = mfiles[-1]  # lấy cụm số cuối cùng trong tên file

    for line in text.splitlines():
        if "Ngày" in line and "tháng" in line and "năm" in line:
            d = parse_date_vn(line)
            if d:
                invoice_date = d
                break
    return {"so_hd": invoice_no, "ngay_hd": invoice_date}

def extract_items_block(text: str) -> str:
    """Lấy đoạn văn bản chứa dòng item '1 ...' đến trước 'Cộng tiền hàng',
    bỏ dòng header '1 2 3 4 5 6 = 4 x 5', rồi gộp whitespace."""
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
    """
    Bắt tên sp, đơn vị, số lượng, đơn giá, thành tiền từ block đã gộp.
    Dạng mong đợi (sau khi gộp): '1 Xăng RON 95 Mức 3 Lít 32 18.555,5556 593.778'
    """
    block = extract_items_block(text)
    unit_pattern = "|".join(map(re.escape, VN_UNITS))
    # Regex chính: name (non-greedy) + unit + qty + dongia + thanhtien
    rx = re.compile(
        rf"\b1\s+(?P<name>.+?)\s+(?P<unit>{unit_pattern})\s+(?P<qty>[\d\.,]+)\s+(?P<dongia>[\d\.,]+)\s+(?P<thanhtien>[\d\.,]+)\b"
    )
    m = rx.search(block)
    if m:
        return {
            "ten_sp": re.sub(r"\b2\s+3\s+4\s+5\s+6\s*=\s*4\s*x\s*5\b", "", m.group("name")).strip(),
            "so_luong": m.group("qty"),
            "thanh_tien": m.group("thanhtien"),
        }
    # Fallback cũ: tìm theo dòng bắt đầu bằng "1 "
    for line in text.splitlines():
        l = re.sub(r"\s+", " ", line).strip()
        if l.startswith("1 "):
            # bắt theo token đơn giản
            tokens = l.split()
            if tokens and tokens[0] == "1":
                tokens = tokens[1:]
            # tìm đơn vị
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

def parse_invoice_pdf(path: str) -> Optional[Dict[str, object]]:
    try:
        text = read_pdf_text(path)
    except Exception as e:
        sys.stderr.write(f"Lỗi đọc PDF {path}: {e}\n")
        return None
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
        "Số hóa đơn": header["so_hd"],
        "Ngày hóa đơn": header["ngay_hd"],
        "Tên sản phẩm": item["ten_sp"],
        "Số lượng": int(round(so_luong)) if so_luong is not None else None,
        "Thành tiền (trước thuế)": thanh_tien,
        "Tiền thuế": tien_thue,
        "Thành tiền + thuế (sau thuế)": tong_tt,
        "_source_file": os.path.basename(path),
    }

def iter_pdf_paths(inputs: List[str], recursive: bool = True) -> Iterable[str]:
    for p in inputs or ["."]:
        if os.path.isfile(p) and p.lower().endswith(".pdf"):
            yield os.path.abspath(p)
        elif os.path.isdir(p):
            if recursive:
                for root, _, files in os.walk(p):
                    for fn in files:
                        if fn.lower().endswith(".pdf"):
                            yield os.path.abspath(os.path.join(root, fn))
            else:
                for fn in os.listdir(p):
                    full = os.path.join(p, fn)
                    if os.path.isfile(full) and fn.lower().endswith(".pdf"):
                        yield os.path.abspath(full)

def batch_parse_to_excel(pdf_paths: List[str], output_excel: str) -> str:
    rows: List[Dict[str, object]] = []
    for p in pdf_paths:
        rec = parse_invoice_pdf(p)
        if rec:
            rows.append(rec)
        else:
            rows.append({
                "Số hóa đơn": None, "Ngày hóa đơn": None, "Tên sản phẩm": None,
                "Số lượng": None, "Thành tiền (trước thuế)": None,
                "Tiền thuế": None, "Thành tiền + thuế (sau thuế)": None,
                "_source_file": os.path.basename(p),
                "_error": "Không trích xuất được",
            })
    df = pd.DataFrame(rows)

    def safe_date(x):
        try:
            return datetime.strptime(str(x), "%d/%m/%Y")
        except Exception:
            return None
    if not df.empty:
        df["_ngay_sort"] = df["Ngày hóa đơn"].apply(safe_date)
        df = df.sort_values(by=["_ngay_sort", "Số hóa đơn"], ascending=[True, True]).drop(columns=["_ngay_sort"])

    df.to_excel(output_excel, index=False)
    return output_excel

def main(argv=None):
    parser = argparse.ArgumentParser(description="Trích xuất dữ liệu hóa đơn Viettel (PDF text) -> Excel")
    parser.add_argument("--input", "-i", nargs="+", required=False, default=["."],
                        help="File PDF hoặc thư mục. Mặc định: thư mục hiện tại (đệ quy).")
    parser.add_argument("--output", "-o", default="hoa_don_tong_hop.xlsx",
                        help="File Excel đầu ra (.xlsx).")
    parser.add_argument("--no-recursive", action="store_true",
                        help="Không quét đệ quy khi input là thư mục.")
    args = parser.parse_args(argv)

    recursive = not args.no_recursive
    if not args.input:
        args.input = ["." ]

    pdfs = list(iter_pdf_paths(args.input, recursive=recursive))
    if not pdfs:
        sys.stderr.write("Không tìm thấy file PDF nào từ --input.\n")
        return 2

    out = batch_parse_to_excel(pdfs, args.output)
    print(f"Đã xuất: {out}")
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
