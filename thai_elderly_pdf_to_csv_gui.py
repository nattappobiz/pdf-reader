#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Thai Elderly Allowance PDF -> CSV (Windows GUI)
-----------------------------------------------
โปรแกรม Windows แบบใช้งานง่าย: เลือกไฟล์ PDF แล้วดึงข้อมูลฟิลด์ที่ต้องการ
(อ่านไฟล์เดียว -> บันทึก CSV หนึ่งแถว)

ฟิลด์ที่ดึง:
- วันที่เอกสาร
- คำนำหน้า
- ชื่อ
- นามสกุล
- เกิดวันที่
- ทะเบียนบ้านเลขที่
- หมู่ที่
- หมายเลขบัตรประชาชน (ของผู้สูงอายุที่ยื่นคำขอ)
- บัญชีเงินฝากธนาคาร
- บัญชีเลขที่

การติดตั้ง (ครั้งแรก):
    pip install pdfplumber

การสร้าง .exe (ไม่ต้องเปิด Terminal เวลาใช้งาน):
    pip install pyinstaller
    pyinstaller --onefile --windowed thai_elderly_pdf_to_csv_gui.py

หมายเหตุ:
- ถ้า PDF เป็นไฟล์สแกน (ตัวอักษรเป็นรูปภาพ) จะอ่านไม่ออก ต้องทำ OCR เพิ่มเติม (เช่น Tesseract)
- ไฟล์ CSV จะบันทึกเป็น UTF-8 (with BOM) เพื่อให้ Excel เปิดภาษาไทยได้ตรง
"""

import os
import re
import csv
import sys
import traceback
from typing import Dict, Tuple

import pdfplumber

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox
except Exception:
    tk = None

THAI_MONTHS = [
    "มกราคม","กุมภาพันธ์","มีนาคม","เมษายน","พฤษภาคม","มิถุนายน",
    "กรกฎาคม","สิงหาคม","กันยายน","ตุลาคม","พฤศจิกายน","ธันวาคม"
]
MONTH_REGEX = "(" + "|".join(THAI_MONTHS) + ")"

def normalize_spaces(s: str) -> str:
    s = s or ""
    s = re.sub(r"[ \t]+", " ", s)
    s = s.replace("\u200b", "")
    return s

def dash_nid(digits13: str) -> str:
    # 13 digits -> 1-xxxx-xxxxx-xx-x
    d = re.sub(r"\D", "", digits13 or "")
    if len(d) != 13:
        return d
    return f"{d[0]}-{d[1:5]}-{d[5:10]}-{d[10:12]}-{d[12]}"

def extract_from_pdf(pdf_path: str) -> Dict[str, str]:
    full_text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            full_text += "\n" + (page.extract_text() or "")
    text = normalize_spaces(full_text)

    result = {
        "วันที่เอกสาร": "",
        "คำนำหน้า": "",
        "ชื่อ": "",
        "นามสกุล": "",
        "เกิดวันที่": "",
        "ทะเบียนบ้านเลขที่": "",
        "หมู่ที่": "",
        "หมายเลขบัตรประชาชน": "",
        "บัญชีเงินฝากธนาคาร": "",
        "บัญชีเลขที่": "",
    }

    # 1) วันที่เอกสาร (ให้ต่างจาก "เกิดวันที่")
    for line in text.splitlines():
        l = line.strip()
        if not l:
            continue
        if "เกิดวันที่" in l:
            continue
        if "วันที่" in l and ("พ.ศ" in l or any(m in l for m in THAI_MONTHS)):
            m = re.search(r"(\d{1,2}\s+"+MONTH_REGEX+r"\s+\d{4})", l)
            if m:
                result["วันที่เอกสาร"] = m.group(1)
                break

    # 2) ชื่อ + นามสกุล
    m = re.search(r"ชื่อ\s+([^\s]+)\s+นามสกุล\s+([^\s]+)", text)
    if m:
        result["ชื่อ"], result["นามสกุล"] = m.group(1), m.group(2)

    # 3) คำนำหน้า (พยายามอ่านจากหลายบริบท)
    m = re.search(r"ด้วยข้าพเจ้า\s*(นาย|นางสาว|นาง)", text)
    if m:
        result["คำนำหน้า"] = m.group(1)
    if not result["คำนำหน้า"] and result["ชื่อ"]:
        ctx = re.search(r"(นาย|นางสาว|นาง)[^\n]{0,20}ชื่อ\s+"+re.escape(result["ชื่อ"]), text)
        if ctx:
            result["คำนำหน้า"] = ctx.group(1)
    if not result["คำนำหน้า"]:
        # เผื่อกรณี "ชื่อบัญชี นางรันดร ฤาชา"
        m = re.search(r"ชื่อบัญชี\s+(นาย|นางสาว|นาง)", text)
        if m:
            result["คำนำหน้า"] = m.group(1)

    # 4) เกิดวันที่
    m = re.search(r"เกิดวันที่\s*([0-9]{1,2}\s+"+MONTH_REGEX+r"\s+[0-9]{4})", text)
    if m:
        result["เกิดวันที่"] = m.group(1)

    # 5) ทะเบียนบ้านเลขที่ / หมู่ที่
    m = re.search(r"ทะเบียนบ้านเลขที่\s*([0-9/]+)", text)
    if m:
        result["ทะเบียนบ้านเลขที่"] = m.group(1)
    m = re.search(r"หมู่ที่\s*([0-9]+)", text)
    if m:
        result["หมู่ที่"] = m.group(1)

    # 6) หมายเลขบัตรประชาชน (หาใกล้ข้อความเป้าหมายก่อน)
    m = re.search(r"หมายเลขบัตรประจำตัวประชาชนของผู้สูงอายุที่ยื่นคำขอ(.{0,160})", text)
    digits = ""
    if m:
        digits = re.sub(r"\D", "", m.group(1))
    if len(digits) < 13:
        # fallback: ค้นหาลำดับตัวเลขยาวสุดในเอกสาร
        candidates = re.findall(r"\d+", text)
        if candidates:
            digits = max(candidates, key=len)
    if len(digits) >= 13:
        digits = digits[:13]
        result["หมายเลขบัตรประชาชน"] = dash_nid(digits)

    # 7) บัญชีเงินฝากธนาคาร (normalize ให้เป็น 'กรุงไทย' ถ้าพบ)
    bank = ""
    if re.search(r"ธนาคาร\s*กรุงไทย", text) or re.search(r"\bกรุงไทย\b", text):
        bank = "กรุงไทย"
    else:
        m = re.search(r"ธนาคาร\s*([ก-๙A-Za-z]+)", text)
        if m:
            bank = m.group(1)
    result["บัญชีเงินฝากธนาคาร"] = bank

    # 8) บัญชีเลขที่
    m = re.search(r"บัญชีเลขที่\s*([0-9\- ]+)", text)
    if m:
        acc = re.sub(r"\D", "", m.group(1))
        result["บัญชีเลขที่"] = acc

    return result

def save_csv(row: Dict[str, str], out_csv: str):
    fieldnames = [
        "วันที่เอกสาร","คำนำหน้า","ชื่อ","นามสกุล","เกิดวันที่",
        "ทะเบียนบ้านเลขที่","หมู่ที่","หมายเลขบัตรประชาชน",
        "บัญชีเงินฝากธนาคาร","บัญชีเลขที่"
    ]
    # ensure folder exists
    os.makedirs(os.path.dirname(out_csv) or ".", exist_ok=True)
    with open(out_csv, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerow({k: row.get(k, "") for k in fieldnames})

def cli_main(pdf_path: str, out_csv: str = None):
    if not out_csv:
        base = os.path.splitext(os.path.basename(pdf_path))[0]
        out_csv = os.path.join(os.path.dirname(pdf_path), f"{base}_ลงทะเบียน.csv")
    data = extract_from_pdf(pdf_path)
    save_csv(data, out_csv)
    print(f"บันทึก CSV แล้ว: {out_csv}")

def gui_main():
    if tk is None:
        print("ไม่พบ tkinter — กรุณาใช้โหมดบรรทัดคำสั่ง (CLI):")
        print("python thai_elderly_pdf_to_csv_gui.py input.pdf [output.csv]")
        sys.exit(1)

    root = tk.Tk()
    root.withdraw()

    messagebox.showinfo("PDF -> CSV ลงทะเบียน", "เลือกไฟล์ PDF (อ่านไฟล์เดียว)")
    pdf_path = filedialog.askopenfilename(
        title="เลือกไฟล์ PDF",
        filetypes=[("PDF files", "*.pdf")]
    )
    if not pdf_path:
        return

    base = os.path.splitext(os.path.basename(pdf_path))[0]
    default_csv = os.path.join(os.path.dirname(pdf_path), f"{base}_ลงทะเบียน.csv")

    messagebox.showinfo("บันทึก CSV", "เลือกที่จัดเก็บไฟล์ CSV")
    out_csv = filedialog.asksaveasfilename(
        title="บันทึกเป็น CSV",
        initialfile=os.path.basename(default_csv),
        defaultextension=".csv",
        filetypes=[("CSV files", "*.csv")]
    )
    if not out_csv:
        return

    try:
        data = extract_from_pdf(pdf_path)
        save_csv(data, out_csv)
        messagebox.showinfo("สำเร็จ", f"บันทึก CSV แล้ว:\n{out_csv}")
    except Exception as e:
        traceback.print_exc()
        messagebox.showerror("ผิดพลาด", f"เกิดข้อผิดพลาด:\n{e}")

if __name__ == "__main__":
    if len(sys.argv) >= 2:
        pdf_path = sys.argv[1]
        out_csv = sys.argv[2] if len(sys.argv) >= 3 else None
        cli_main(pdf_path, out_csv)
    else:
        gui_main()
