# -*- coding: utf-8 -*-
"""
Created on Fri Dec  4 13:37:48 2026

@author: MINH MAN
"""

import streamlit as st
import math
import io
import pandas as pd
from docx import Document
from docx.shared import RGBColor, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Cấu hình trang web
st.set_page_config(page_title="Kiểm Tra Dầm BTCT - TCVN 5574:2018", layout="wide")

st.title("ỨNG DỤNG KIỂM TRA DẦM BTCT & XUẤT THUYẾT MINH WORD")
st.caption("Tiêu chuẩn áp dụng: TCVN 5574:2018 | Tính toán tự động, khảo sát tham số & xuất báo cáo .DOCX")

# =====================================================================
# 1. HÀM LÕI TÍNH TOÁN DẦM THEO TCVN 5574:2018 (KHÔNG HARDCODE)
# =====================================================================
def tinh_toan_dam(ten, b, h, a, L, q, Rb, Rs, ten_bt, ten_thep):
    Es = 200000.0   # Mô đun đàn hồi cốt thép (MPa)
    eb2 = 0.0035    # Biến dạng cực hạn của bê tông nén

    h0 = h - a                          # Chiều cao làm việc của tiết diện (mm)
    M = (q * L * L) / 8.0               # Mô-men uốn lớn nhất (kNm)
    Q = (q * L) / 2.0                   # Lực cắt lớn nhất (kN)

    # Tính hệ số hạn chế vùng nén xi_R và alpha_R
    es_el = Rs / Es
    xi_R = 0.8 / (1.0 + es_el / eb2)
    alpha_R = xi_R * (1.0 - 0.5 * xi_R)

    # Hệ số alpha_m thực tế
    alpha_m = (M * 1_000_000.0) / (Rb * b * h0 * h0)

    # Kiểm tra chịu uốn và chịu nén nghiêng (lực cắt)
    Q_max = 0.3 * Rb * b * h0 * 0.001   # kN
    dat_uon = (alpha_m <= alpha_R)
    dat_cat = (Q <= Q_max)
    dat_chung = dat_uon and dat_cat

    xi = 0.0
    As = 0.0
    mu = 0.0
    if dat_uon:
        xi = 1.0 - math.sqrt(1.0 - 2.0 * alpha_m)
        As = (xi * Rb * b * h0) / Rs    # Diện tích cốt thép yêu cầu (mm2)
        mu = (As / (b * h0)) * 100.0    # Hàm lượng cốt thép (%)

    return {
        "Tên dầm": ten,
        "b (mm)": b,
        "h (mm)": h,
        "a (mm)": a,
        "h0 (mm)": h0,
        "Nhịp L (m)": L,
        "Tải q (kN/m)": q,
        "Bê tông": ten_bt,
        "Cốt thép": ten_thep,
        "Rb (MPa)": Rb,
        "Rs (MPa)": Rs,
        "Es (MPa)": Es,
        "es_el": round(es_el, 6),
        "M (kNm)": round(M, 2),
        "Q (kN)": round(Q, 2),
        "Q_max (kN)": round(Q_max, 2),
        "xi_R": round(xi_R, 4),
        "alpha_R": round(alpha_R, 4),
        "alpha_m": round(alpha_m, 4),
        "xi": round(xi, 4),
        "As (mm2)": round(As, 2) if dat_uon else 0.0,
        "Hàm lượng mu (%)": round(mu, 2) if dat_uon else 0.0,
        "Kết luận": "Đạt" if dat_chung else "Không đạt",
        "dat_uon": dat_uon,
        "dat_cat": dat_cat,
        "dat_chung": dat_chung
    }

# =====================================================================
# 2. HÀM TẠO FILE WORD THUYẾT MINH CÓ ĐIỀU KIỆN (ĐẠT / KHÔNG ĐẠT)
# =====================================================================
def tao_file_word(danh_sach_kq, tieu_de_chung=None):
    doc = Document()

    if tieu_de_chung:
        p_main = doc.add_paragraph()
        p_main.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_main = p_main.add_run(tieu_de_chung)
        r_main.bold = True
        r_main.font.size = Pt(16)

    for idx, kq in enumerate(danh_sach_kq):
        # Tiêu đề từng dầm
        p_title = doc.add_paragraph()
        prefix = f"CHƯƠNG {idx + 1}. " if len(danh_sach_kq) > 1 else ""
        r_title = p_title.add_run(f"{prefix}THUYẾT MINH KIỂM TRA DẦM BTCT: {kq['Tên dầm']}")
        r_title.bold = True
        r_title.font.size = Pt(13)

        # Mục 1: Số liệu đầu vào
        doc.add_paragraph("1. Thông số đầu vào:", style="List Bullet")
        doc.add_paragraph(f"   - Kích thước tiết diện: b = {kq['b (mm)']} mm, h = {kq['h (mm)']} mm, lớp bảo vệ a = {kq['a (mm)']} mm => Chiều cao làm việc h0 = {kq['h0 (mm)']} mm.")
        doc.add_paragraph(f"   - Nhịp tính toán: L = {kq['Nhịp L (m)']} m; Tải trọng phân bố đều: q = {kq['Tải q (kN/m)']} kN/m.")
