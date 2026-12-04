# -*- coding: utf-8 -*-
"""
Created on Fri Dec  4 13:37:48 2026

@author: MINH MAN
"""

import streamlit as st
import pandas as pd
import math
from io import BytesIO
from docx import Document
from docx.shared import Pt, RGBColor

st.set_page_config(page_title="Kiểm Tra Dầm BTCT - TCVN 5574:2018", layout="wide")

BETON = {"B15": 8.5, "B20": 11.5, "B25": 14.5, "B30": 17.0, "B35": 19.5}
THEP = {
    "CB240-T": {"Rs": 210, "Es": 200000},
    "CB300-V": {"Rs": 260, "Es": 200000},
    "CB400-V": {"Rs": 350, "Es": 200000},
    "CB500-V": {"Rs": 435, "Es": 200000},
}

def tinh_dam(b, h, a, M, mac_bt, mac_thep, n, d):
    Rb = round(BETON[mac_bt] * 0.9, 3)  # gamma_b2 = 0.9
    Rs = THEP[mac_thep]["Rs"]
    Es = THEP[mac_thep]["Es"]
    h0 = h - a
    As = n * math.pi * (d ** 2) / 4

    # 1. Hệ số giới hạn vùng nén xi_R
    eps_s_el = Rs / Es
    eps_b2 = 0.0035
    xi_R = 0.8 / (1 + eps_s_el / eps_b2)

    # 2. Hệ số vùng nén thực tế xi và hệ số chịu uốn alpha_m
    xi = (Rs * As) / (Rb * b * h0)
    alpha_m = xi * (1 - 0.5 * xi)
    M_gh = (alpha_m * Rb * b * (h0 ** 2)) / 1e6

    dat = (M_gh >= M) and (xi <= xi_R)
    return {
        "b": b, "h": h, "a": a, "h0": h0, "M": M,
        "mac_bt": mac_bt, "mac_thep": mac_thep,
        "Rb": Rb, "Rs": Rs, "Es": Es,
        "n": n, "d": d, "As": round(As, 2),
        "eps_s_el": round(eps_s_el, 6),
        "xi_R": round(xi_R, 4),
        "xi": round(xi, 4),
        "alpha_m": round(alpha_m, 4),
        "M_gh": round(M_gh, 2),
        "dat": dat
    }

def tao_word(kq):
    doc = Document()
    doc.styles['Normal'].font.name = 'Times New Roman'
    doc.styles['Normal'].font.size = Pt(13)

    doc.add_heading('THUYẾT MINH KIỂM TRA DẦM BTCT (TCVN 5574:2018)', 1)
    doc.add_paragraph(f"1. Tiết diện: b x h = {kq['b']} x {kq['h']} mm, a = {kq['a']} mm => h0 = {kq['h0']} mm.")
    doc.add_paragraph(f"2. Vật liệu: {kq['mac_bt']} (Rb = {kq['Rb']} MPa), {kq['mac_thep']} (Rs = {kq['Rs']} MPa, Es = {kq['Es']} MPa).")
    doc.add_paragraph(f"3. Cốt thép: {kq['n']}Ø{kq['d']} => As = {kq['As']} mm2. Nội lực M = {kq['M']} kN.m.")
    doc.add_paragraph(f"4. Hệ số giới hạn vùng nén: xi_R = 0.8 / (1 + (Rs/Es)/0.0035) = {kq['xi_R']}")
    doc.add_paragraph(f"5. Hệ số chịu uốn: xi = (Rs*As)/(Rb*b*h0) = {kq['xi']} => alpha_m = xi*(1 - 0.5*xi) = {kq['alpha_m']}")
    doc.add_paragraph(f"6. Khả năng chịu uốn: M_gh = alpha_m * Rb * b * h0^2 = {kq['M_gh']} kN.m.")

    p = doc.add_paragraph()
    r = p.add_run("KẾT LUẬN: ĐẠT YÊU CẦU" if kq["dat"] else "CẢNH BÁO: KHÔNG ĐẠT YÊU CẦU")
    r.bold = True
    r.font.color.rgb = RGBColor(0, 128, 0) if kq["dat"] else RGBColor(200, 0, 0)

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

# ==================== GIAO DIỆN ====================
st.title("🏗️ Kiểm Tra Khả Năng Chịu Uốn Dầm BTCT (TCVN 5574:2018)")

col1, col2 = st.columns([1, 1.5])
with col1:
    st.subheader("1. Nhập dữ liệu")
    b = st.number_input("Bề rộng b (mm)", value=220, step=10)
    h = st.number_input("Chiều cao h (mm)", value=450, step=10)
    a = st.number_input("Lớp bảo vệ a (mm)", value=35, step=5)
    M = st.number_input("Mômen M (kN.m)", value=120.0, step=5.0)
    mac_bt = st.selectbox("Bê tông", list(BETON.keys()), index=2)
    mac_thep = st.selectbox("Cốt thép", list(THEP.keys()), index=2)
    n = st.number_input("Số thanh thép (n)", value=3, step=1)
    d = st.selectbox("Đường kính Ø (mm)", [14, 16, 18, 20, 22, 25], index=3)

if b <= 0 or h <= 0 or a <= 0 or a >= h / 2 or M <= 0 or n < 1:
    st.error("❌ Dữ liệu nhập không hợp lệ (kích thước, nội lực phải > 0 và a < h/2).")
    st.stop()

kq = tinh_dam(b, h, a, M, mac_bt, mac_thep, n, d)

with col2:
    st.subheader("2. Kết quả & Công thức tính")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("ξ_R", kq["xi_R"])
    c2.metric("ξ", kq["xi"])
    c3.metric("α_m", kq["alpha_m"])
    c4.metric("M_gh (kN.m)", kq["M_gh"])

    # Công thức tính toán rõ ràng
    st.markdown(f"""
    * **Hệ số giới hạn vùng nén ($\\xi_R$):**
      $$\\xi_R = \\frac{{0.8}}{{1 + \\frac{{\\varepsilon_{{s,el}}}}{{\\varepsilon_{{b2}}}}}} = \\frac{{0.8}}{{1 + \\frac{{{kq['Rs']}/{kq['Es']}}}{{0.0035}}}} = \\mathbf{{{kq['xi_R']}}}$$
    * **Hệ số vùng nén thực tế ($\\xi$) & Hệ số chịu uốn ($\\alpha_m$):**
      $$\\xi = \\frac{{R_s \\cdot A_s}}{{R_b \\cdot b \\cdot h_0}} = \\frac{{{kq['Rs']} \\times {kq['As']}}}{{{kq['Rb']} \\times {kq['b']} \\times {kq['h0']}}} = \\mathbf{{{kq['xi']}}}$$
      $$\\alpha_m = \\xi \\cdot (1 - 0.5 \\cdot \\xi) = {kq['xi']} \\cdot (1 - 0.5 \\cdot {kq['xi']}) = \\mathbf{{{kq['alpha_m']}}}$$
    * **Khả năng chịu uốn giới hạn ($M_{{gh}}$):**
      $$M_{{gh}} = \\alpha_m \\cdot R_b \\cdot b \\cdot h_0^2 = {kq['alpha_m']} \\times {kq['Rb']} \\times {kq['b']} \\times {kq['h0']}^2 \\times 10^{{-6}} = \\mathbf{{{kq['M_gh']}\\text{{ kN.m}}}}$$
    """)

    if kq["dat"]:
        st.success(f"✅ ĐẠT: M_gh = {kq['M_gh']} kN.m ≥ M = {kq['M']} kN.m (ξ = {kq['xi']} ≤ ξ_R = {kq['xi_R']})")
    else:
        st.error(f"⚠️ KHÔNG ĐẠT: M_gh = {kq['M_gh']} kN.m < M = {kq['M']} kN.m hoặc ξ > ξ_R")

    # Khung xem trước thuyết minh Word
    with st.expander("👁️ Xem trước nội dung file Word (.docx)", expanded=True):
        st.text(f"""THUYẾT MINH KIỂM TRA DẦM BTCT (TCVN 5574:2018)
1. Tiết diện: b x h = {kq['b']} x {kq['h']} mm, a = {kq['a']} mm => h0 = {kq['h0']} mm.
2. Vật liệu: {kq['mac_bt']} (Rb = {kq['Rb']} MPa), {kq['mac_thep']} (Rs = {kq['Rs']} MPa, Es = {kq['Es']} MPa).
3. Cốt thép: {kq['n']}Ø{kq['d']} => As = {kq['As']} mm2. Nội lực M = {kq['M']} kN.m.
4. Hệ số giới hạn vùng nén: xi_R = {kq['xi_R']}
5. Hệ số chịu uốn: xi = {kq['xi']} => alpha_m = {kq['alpha_m']}
6. Khả năng chịu uốn: M_gh = {kq['M_gh']} kN.m.
KẾT LUẬN: {'ĐẠT YÊU CẦU' if kq['dat'] else 'CẢNH BÁO: KHÔNG ĐẠT YÊU CẦU'}""")

    st.download_button(
        "📥 Tải file Word thuyết minh (.docx)",
        data=tao_word(kq),
        file_name=f"ThuyetMinh_Dam_{b}x{h}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )

# ==================== KHẢO SÁT 20 TRƯỜNG HỢP ====================
st.divider()
st.subheader("📊 Khảo sát 20 trường hợp (thay đổi h từ 300 đến 680 mm)")

ds = []
for i in range(20):
    hi = 300 + i * 20
    r = tinh_dam(220, hi, 35, 120.0, "B25", "CB400-V", 3, 20)
    ds.append({
        "TH": i + 1, "h (mm)": hi, "h0 (mm)": r["h0"],
        "ξ_R": r["xi_R"], "ξ": r["xi"], "α_m": r["alpha_m"],
        "M_gh (kN.m)": r["M_gh"], "M (kN.m)": r["M"],
        "Kết quả": "ĐẠT" if r["dat"] else "KHÔNG ĐẠT"
    })
df = pd.DataFrame(ds)

st.bar_chart(df.set_index("h (mm)")[["M_gh (kN.m)", "M (kN.m)"]])
st.dataframe(df, use_container_width=True, hide_index=True)

st.download_button(
    "📥 Xuất CSV 20 trường hợp",
    data=df.to_csv(index=False).encode("utf-8-sig"),
    file_name="KhaoSat_20_Dam.csv",
    mime="text/csv"
)
