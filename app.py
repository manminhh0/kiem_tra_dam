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
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Cấu hình trang web
st.set_page_config(
    page_title="Kiểm Tra Khả Năng Chịu Uốn Dầm BTCT - TCVN 5574:2018",
    page_icon="🏗️",
    layout="wide"
)

# Dữ liệu vật liệu chuẩn theo TCVN 5574:2018
CONCRETE_DB = {
    "B15": {"Rb": 8.5, "Rbt": 0.75, "Eb": 24000},
    "B20": {"Rb": 11.5, "Rbt": 0.90, "Eb": 27500},
    "B25": {"Rb": 14.5, "Rbt": 1.05, "Eb": 30000},
    "B30": {"Rb": 17.0, "Rbt": 1.15, "Eb": 32500},
    "B35": {"Rb": 19.5, "Rbt": 1.30, "Eb": 34500},
    "B40": {"Rb": 22.0, "Rbt": 1.40, "Eb": 36000},
}

STEEL_DB = {
    "CB240-T": {"Rs": 210, "Rsc": 210, "Es": 200000},
    "CB300-V": {"Rs": 260, "Rsc": 260, "Es": 200000},
    "CB400-V": {"Rs": 350, "Rsc": 350, "Es": 200000},
    "CB500-V": {"Rs": 435, "Rsc": 435, "Es": 200000},
}

def tinh_toan_dam(b, h, a, M_kNm, mac_bt, mac_thep, n_thanh, d_thep, gamma_b2=0.9):
    """
    Tính toán kiểm tra khả năng chịu uốn tiết diện chữ nhật đặt cốt đơn theo TCVN 5574:2018
    Đơn vị đầu vào: b, h, a, d_thep (mm); M_kNm (kN.m)
    """
    Rb_tc = CONCRETE_DB[mac_bt]["Rb"]
    Rb = Rb_tc * gamma_b2  # MPa (N/mm2)
    Rs = STEEL_DB[mac_thep]["Rs"]  # MPa (N/mm2)
    Es = STEEL_DB[mac_thep]["Es"]  # MPa (N/mm2)

    # 1. Chiều cao làm việc
    h0 = h - a  # mm

    # 2. Diện tích cốt thép chịu kéo
    As = n_thanh * (math.pi * (d_thep ** 2) / 4.0)  # mm2
    mu = (As / (b * h0)) * 100.0  # Hàm lượng cốt thép (%)

    # 3. Hệ số giới hạn vùng nén xi_R và alpha_R theo TCVN 5574:2018 (Mục 8.1.2.2)
    eps_s_el = Rs / Es
    eps_b2 = 0.0035  # Biến dạng tương đối giới hạn của bê tông nặng chịu nén
    xi_R = 0.8 / (1.0 + (eps_s_el / eps_b2))
    alpha_R = xi_R * (1.0 - 0.5 * xi_R)

    # 4. Chiều cao tương đối vùng nén thực tế xi và hệ số chịu uốn alpha_m
    xi = (Rs * As) / (Rb * b * h0)
    
    # Nếu xi > xi_R (phá hoại giòn do bê tông vùng nén), lấy theo giới hạn dẻo xi_R
    vuot_xi_R = xi > xi_R
    xi_tinh = min(xi, xi_R)
    alpha_m = xi_tinh * (1.0 - 0.5 * xi_tinh)

    # 5. Khả năng chịu uốn giới hạn M_gh (đổi từ N.mm sang kN.m chia 10^6)
    M_gh = (alpha_m * Rb * b * (h0 ** 2)) / 1e6

    # 6. Đánh giá đạt / không đạt
    ty_so_tai = (M_kNm / M_gh) * 100.0 if M_gh > 0 else 999.0
    dat_yeu_cau = (M_gh >= M_kNm) and (not vuot_xi_R) and (mu >= 0.1)

    return {
        "b": b, "h": h, "a": a, "h0": h0,
        "M": M_kNm, "mac_bt": mac_bt, "mac_thep": mac_thep,
        "Rb": round(Rb, 3), "Rs": Rs, "Es": Es,
        "n_thanh": n_thanh, "d_thep": d_thep,
        "As": round(As, 2), "mu": round(mu, 3),
        "eps_s_el": round(eps_s_el, 6), "eps_b2": eps_b2,
        "xi_R": round(xi_R, 4), "alpha_R": round(alpha_R, 4),
        "xi": round(xi, 4), "alpha_m": round(alpha_m, 4),
        "M_gh": round(M_gh, 2), "ty_so_tai": round(ty_so_tai, 1),
        "vuot_xi_R": vuot_xi_R, "dat": dat_yeu_cau
    }

def tao_noi_dung_thuyet_minh_text(res):
    """Tạo chuỗi văn bản thuyết minh để hiển thị xem trước trên giao diện"""
    trang_thai = "ĐẠT YÊU CẦU CHỊU LỰC" if res["dat"] else "KHÔNG ĐẠT YÊU CẦU CHỊU LỰC"
    ghi_chu_xi = (
        f"Thỏa mãn điều kiện hạn chế vùng nén (ξ = {res['xi']} ≤ ξ_R = {res['xi_R']})."
        if not res["vuot_xi_R"]
        else f"CẢNH BÁO: Vượt giới hạn vùng nén (ξ = {res['xi']} > ξ_R = {res['xi_R']}), tiết diện phá hoại giòn!"
    )
    preview_md = f"""
### THUYẾT MINH TÍNH TOÁN KIỂM TRA DẦM BTCT (TCVN 5574:2018)

**1. Số liệu đầu vào:**
* Kích thước tiết diện: $b \\times h = {res['b']} \\times {res['h']}\\text{{ mm}}$, lớp bảo vệ $a = {res['a']}\\text{{ mm}} \\Rightarrow h_0 = {res['h']} - {res['a']} = {res['h0']}\\text{{ mm}}$.
* Vật liệu: Bê tông **{res['mac_bt']}** ($R_b = {res['Rb']}\\text{{ MPa}}$ đã nhân $\\gamma_{{b2}}=0.9$); Cốt thép **{res['mac_thep']}** ($R_s = {res['Rs']}\\text{{ MPa}}, E_s = {res['Es']}\\text{{ MPa}}$).
* Bố trí cốt thép chịu kéo: **{res['n_thanh']}Ø{res['d_thep']}** $\\Rightarrow A_s = {res['As']}\\text{{ mm}}^2$ (Hàm lượng $\\mu = {res['mu']}\\%$).
* Nội lực tính toán: $M = {res['M']}\\text{{ kN.m}}$.

**2. Tính toán các hệ số giới hạn vùng nén ($\\xi_R, \\alpha_R$):**
* Biến dạng tương đối giới hạn của cốt thép chịu kéo:
  $$\\varepsilon_{{s,el}} = \\frac{{R_s}}{{E_s}} = \\frac{{{res['Rs']}}}{{{res['Es']}}} = {res['eps_s_el']}$$
* Hệ số giới hạn chiều cao tương đối vùng nén ($\\varepsilon_{{b2}} = 0.0035$):
  $$\\xi_R = \\frac{{0.8}}{{1 + \\frac{{\\varepsilon_{{s,el}}}}{{\\varepsilon_{{b2}}}}}} = \\frac{{0.8}}{{1 + \\frac{{{res['eps_s_el']}}}{{0.0035}}}} = {res['xi_R']}$$
* Hệ số hạn chế vùng nén chịu uốn giới hạn:
  $$\\alpha_R = \\xi_R \\cdot (1 - 0.5 \\cdot \\xi_R) = {res['xi_R']} \\cdot (1 - 0.5 \\cdot {res['xi_R']}) = {res['alpha_R']}$$

**3. Tính toán hệ số chịu uốn thực tế ($\\xi, \\alpha_m$) và khả năng chịu lực ($M_{{gh}}$):**
* Chiều cao tương đối vùng nén thực tế:
  $$\\xi = \\frac{{R_s \\cdot A_s}}{{R_b \\cdot b \\cdot h_0}} = \\frac{{{res['Rs']} \\times {res['As']}}}{{{res['Rb']} \\times {res['b']} \\times {res['h0']}}} = {res['xi']}$$
  $\Rightarrow$ {ghi_chu_xi}
* Hệ số chịu uốn thực tế:
  $$\\alpha_m = \\xi \\cdot (1 - 0.5 \\cdot \\xi) = {res['alpha_m']} \\le \\alpha_R = {res['alpha_R']}$$
* Khả năng chịu uốn giới hạn của tiết diện:
  $$M_{{gh}} = \\alpha_m \\cdot R_b \\cdot b \\cdot h_0^2 = {res['alpha_m']} \\times {res['Rb']} \\times {res['b']} \\times {res['h0']}^2 \\times 10^{{-6}} = {res['M_gh']}\\text{{ kN.m}}$$

**4. Kết luận kiểm tra:**
* So sánh nội lực: $M_{{gh}} = {res['M_gh']}\\text{{ kN.m}}$ {'≥' if res['M_gh'] >= res['M'] else '<'} $M = {res['M']}\\text{{ kN.m}}$ (Mức độ sử dụng khả năng chịu lực: **{res['ty_so_tai']}%**).
* **KẾT LUẬN: {trang_thai}**
"""
    return preview_md

def xuat_file_word_1_dam(res):
    """Tạo file Word .docx chuyên nghiệp cho 1 dầm có điều kiện Đạt / Không Đạt"""
    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(13)

    title = doc.add_heading('THUYẾT MINH KIỂM TRA KHẢ NĂNG CHỊU UỐN DẦM BTCT', level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub = doc.add_paragraph('Tiêu chuẩn áp dụng: TCVN 5574:2018 - Thiết kế kết cấu bê tông và bê tông cốt thép')
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading('1. Thông số đầu vào', level=2)
    doc.add_paragraph(f"- Kích thước tiết diện dầm: b x h = {res['b']} x {res['h']} mm; Lớp bảo vệ a = {res['a']} mm.")
    doc.add_paragraph(f"- Chiều cao làm việc của tiết diện: h0 = h - a = {res['h']} - {res['a']} = {res['h0']} mm.")
    doc.add_paragraph(f"- Bê tông cấp độ bền {res['mac_bt']}: Rb = {res['Rb']} MPa (đã nhân hệ số điều kiện làm việc gamma_b2 = 0.9).")
    doc.add_paragraph(f"- Cốt thép dọc chịu kéo {res['mac_thep']}: Rs = {res['Rs']} MPa; Es = {res['Es']} MPa.")
    doc.add_paragraph(f"- Bố trí cốt thép chịu kéo: {res['n_thanh']}Ø{res['d_thep']} => Diện tích As = {res['As']} mm2 (Hàm lượng thép mu = {res['mu']}%).")
    doc.add_paragraph(f"- Mômen uốn tính toán tác dụng: M = {res['M']} kN.m.")

    doc.add_heading('2. Tính toán các hệ số giới hạn vùng nén (xi_R, alpha_R)', level=2)
    doc.add_paragraph(f"- Biến dạng tương đối giới hạn của cốt thép chịu kéo: eps_s,el = Rs / Es = {res['Rs']} / {res['Es']} = {res['eps_s_el']}")
    doc.add_paragraph(f"- Hệ số giới hạn chiều cao tương đối vùng nén (với eps_b2 = 0.0035):")
    doc.add_paragraph(f"  xi_R = 0.8 / (1 + eps_s,el / eps_b2) = 0.8 / (1 + {res['eps_s_el']} / 0.0035) = {res['xi_R']}")
    doc.add_paragraph(f"- Hệ số hạn chế vùng nén chịu uốn giới hạn:")
    doc.add_paragraph(f"  alpha_R = xi_R * (1 - 0.5 * xi_R) = {res['xi_R']} * (1 - 0.5 * {res['xi_R']}) = {res['alpha_R']}")

    doc.add_heading('3. Tính toán hệ số chịu uốn thực tế (xi, alpha_m) và khả năng chịu lực', level=2)
    doc.add_paragraph(f"- Chiều cao tương đối vùng nén thực tế:")
    doc.add_paragraph(f"  xi = (Rs * As) / (Rb * b * h0) = ({res['Rs']} * {res['As']}) / ({res['Rb']} * {res['b']} * {res['h0']}) = {res['xi']}")
    if res['vuot_xi_R']:
        doc.add_paragraph(f"  => Nhận xét: xi = {res['xi']} > xi_R = {res['xi_R']} (Vượt giới hạn vùng nén, nguy cơ phá hoại giòn!).")
    else:
        doc.add_paragraph(f"  => Nhận xét: xi = {res['xi']} <= xi_R = {res['xi_R']} (Thỏa mãn điều kiện hạn chế vùng nén).")

    doc.add_paragraph(f"- Hệ số chịu uốn thực tế:")
    doc.add_paragraph(f"  alpha_m = xi * (1 - 0.5 * xi) = {res['alpha_m']} (so với alpha_R = {res['alpha_R']})")
    doc.add_paragraph(f"- Khả năng chịu uốn giới hạn của tiết diện:")
    doc.add_paragraph(f"  M_gh = alpha_m * Rb * b * h0^2 = {res['alpha_m']} * {res['Rb']} * {res['b']} * {res['h0']}^2 * 10^-6 = {res['M_gh']} kN.m")

    doc.add_heading('4. Kết luận kiểm tra', level=2)
    p_kl = doc.add_paragraph()
    run_kl = p_kl.add_run()
    run_kl.bold = True
    run_kl.font.size = Pt(14)

    if res['dat']:
        run_kl.text = f"KẾT LUẬN: ĐẠT YÊU CẦU CHỊU LỰC (M_gh = {res['M_gh']} kN.m >= M = {res['M']} kN.m; Tỷ số tải = {res['ty_so_tai']}%)."
        run_kl.font.color.rgb = RGBColor(0, 128, 0)
        doc.add_paragraph("Khuyến nghị: Tiết diện và cốt thép bố trí đảm bảo khả năng chịu uốn theo TCVN 5574:2018.")
    else:
        run_kl.text = f"CẢNH BÁO: KHÔNG ĐẠT YÊU CẦU CHỊU LỰC (M_gh = {res['M_gh']} kN.m < M = {res['M']} kN.m hoặc vi phạm điều kiện cấu tạo/vùng nén)!"
        run_kl.font.color.rgb = RGBColor(200, 0, 0)
        doc.add_paragraph("Khuyến nghị kỹ thuật: Cần tăng chiều cao tiết diện h, tăng cấp độ bền bê tông hoặc tăng diện tích cốt thép chịu kéo As.")

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

def xuat_file_word_20_dam(df):
    """Tạo file Word tổng hợp khảo sát 20 trường hợp"""
    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(12)

    title = doc.add_heading('BÁO CÁO KHẢO SÁT 20 TRƯỜNG HỢP DẦM BTCT (TCVN 5574:2018)', level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    so_dat = int((df['Đánh giá'] == 'ĐẠT').sum())
    so_khong_dat = len(df) - so_dat
    doc.add_paragraph(f"Tổng số phương án khảo sát: {len(df)} trường hợp | Đạt yêu cầu: {so_dat} | Không đạt: {so_khong_dat}.")

    table = doc.add_table(rows=1, cols=len(df.columns))
    table.style = 'Table Grid'
    hdr_cells = table.rows[0].cells
    for i, col_name in enumerate(df.columns):
        hdr_cells[i].text = str(col_name)

    for _, row in df.iterrows():
        row_cells = table.add_row().cells
        for i, val in enumerate(row):
            row_cells[i].text = str(val)

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

# ==================== GIAO DIỆN CHÍNH ====================
st.title("🏗️ Ứng Dụng Tính Toán & Kiểm Tra Khả Năng Chịu Uốn Dầm BTCT")
st.caption("Theo tiêu chuẩn TCVN 5574:2018 | Tích hợp công thức chi tiết, xem trước thuyết minh và khảo sát 20 trường hợp")

tab1, tab2 = st.tabs(["📐 1. Kiểm Tra 1 Dầm & Xem Trước Thuyết Minh", "📊 2. Khảo Sát 20 Trường Hợp & Biểu Đồ"])

with tab1:
    col_in, col_out = st.columns([1, 1.4], gap="large")

    with col_in:
        st.subheader("Nhập thông số dầm")
        c1, c2 = st.columns(2)
        b = c1.number_input("Bề rộng dầm b (mm)", value=220, step=10)
        h = c2.number_input("Chiều cao dầm h (mm)", value=450, step=10)

        c3, c4 = st.columns(2)
        a = c3.number_input("Lớp bảo vệ a (mm)", value=35, step=5)
        M_kNm = c4.number_input("Mômen tính toán M (kN.m)", value=120.0, step=5.0)

        c5, c6 = st.columns(2)
        mac_bt = c5.selectbox("Cấp độ bền bê tông", list(CONCRETE_DB.keys()), index=2)
        mac_thep = c6.selectbox("Nhóm cốt thép dọc", list(STEEL_DB.keys()), index=2)

        c7, c8 = st.columns(2)
        n_thanh = c7.number_input("Số thanh thép chịu kéo (n)", value=3, step=1)
        d_thep = c8.selectbox("Đường kính thép Ø (mm)", [12, 14, 16, 18, 20, 22, 25, 28, 32], index=4)

    # Kiểm tra tính hợp lệ của dữ liệu đầu vào
    loi_nhap = []
    if b <= 0 or h <= 0:
        loi_nhap.append("Kích thước tiết diện b và h phải lớn hơn 0 mm.")
    if a <= 0 or a >= h / 2:
        loi_nhap.append("Khoảng cách a phải lớn hơn 0 và nhỏ hơn h/2.")
    if M_kNm <= 0:
        loi_nhap.append("Mômen uốn tính toán M phải lớn hơn 0 kN.m.")
    if n_thanh < 1:
        loi_nhap.append("Số lượng thanh thép chịu kéo phải ít nhất là 1 thanh.")

    with col_out:
        if loi_nhap:
            for err in loi_nhap:
                st.error(f"❌ Lỗi dữ liệu đầu vào: {err}")
            st.stop()

        res = tinh_toan_dam(b, h, a, M_kNm, mac_bt, mac_thep, n_thanh, d_thep)

        # Hiển thị các chỉ số chính
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Hệ số ξ_R", f"{res['xi_R']}")
        m2.metric("Hệ số α_R", f"{res['alpha_R']}")
        m3.metric("Hệ số α_m", f"{res['alpha_m']}")
        m4.metric("M_gh (kN.m)", f"{res['M_gh']}", delta=f"{round(res['M_gh'] - res['M'], 2)} kN.m")

        if res["dat"]:
            st.success(f"✅ **KẾT LUẬN: ĐẠT YÊU CẦU CHỊU LỰC** — M_gh = {res['M_gh']} kN.m ≥ M = {res['M']} kN.m (Tỷ số tải: {res['ty_so_tai']}%)")
        else:
            st.error(f"⚠️ **CẢNH BÁO: KHÔNG ĐẠT YÊU CẦU** — M_gh = {res['M_gh']} kN.m < M = {res['M']} kN.m hoặc vượt vùng nén giới hạn ξ_R!")

        # Khung công thức tính toán rõ ràng
        with st.expander("📖 Xem chi tiết công thức tính toán từng bước (TCVN 5574:2018)", expanded=True):
            st.markdown(f"""
            **1. Hệ số giới hạn chiều cao tương đối vùng nén ($\\xi_R$):**
            $$\\xi_R = \\frac{{0.8}}{{1 + \\frac{{\\varepsilon_{{s,el}}}}{{\\varepsilon_{{b2}}}}}} = \\frac{{0.8}}{{1 + \\frac{{{res['Rs']}/{res['Es']}}}{{0.0035}}}} = \\frac{{0.8}}{{1 + \\frac{{{res['eps_s_el']}}}{{0.0035}}}} = \\mathbf{{{res['xi_R']}}}$$

            **2. Hệ số hạn chế vùng nén chịu uốn ($\\alpha_R$):**
            $$\\alpha_R = \\xi_R \\cdot (1 - 0.5 \\cdot \\xi_R) = {res['xi_R']} \\cdot (1 - 0.5 \\cdot {res['xi_R']}) = \\mathbf{{{res['alpha_R']}}}$$

            **3. Chiều cao tương đối vùng nén thực tế ($\\xi$) và hệ số chịu uốn ($\\alpha_m$):**
            $$\\xi = \\frac{{R_s \\cdot A_s}}{{R_b \\cdot b \\cdot h_0}} = \\frac{{{res['Rs']} \\times {res['As']}}}{{{res['Rb']} \\times {res['b']} \\times {res['h0']}}} = \\mathbf{{{res['xi']}}}$$
            $$\\alpha_m = \\xi \\cdot (1 - 0.5 \\cdot \\xi) = \\mathbf{{{res['alpha_m']}}}$$

            **4. Khả năng chịu uốn giới hạn của tiết diện ($M_{{gh}}$):**
            $$M_{{gh}} = \\alpha_m \\cdot R_b \\cdot b \\cdot h_0^2 = {res['alpha_m']} \\times {res['Rb']} \\times {res['b']} \\times {res['h0']}^2 \\times 10^{{-6}} = \\mathbf{{{res['M_gh']}\\text{{ kN.m}}}}$$
            """)

        # Khung xem trước file Word
        st.subheader("👁️ Xem trước Thuyết minh Word (.docx)")
        with st.container(border=True):
            st.markdown(tao_noi_dung_thuyet_minh_text(res))

        # Nút tải file Word 1 dầm
        word_buf = xuat_file_word_1_dam(res)
        st.download_button(
            label="📥 Tải Thuyết Minh Word 1 Dầm (.docx)",
            data=word_buf,
            file_name=f"ThuyetMinh_Dam_{b}x{h}_{mac_bt}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )

with tab2:
    st.subheader("📊 Khảo Sát 20 Trường Hợp Thay Đổi Chiều Cao Dầm h")
    st.write("Giữ nguyên bề rộng $b = 220\\text{ mm}$, bê tông **B25**, cốt thép **CB400-V** ($3\\varnothing 20$), mômen $M = 120\\text{ kN.m}$ và khảo sát 20 giá trị chiều cao $h$ từ $300\\text{ mm}$ đến $680\\text{ mm}$.")

    ds_ket_qua = []
    for i in range(20):
        h_i = 300 + i * 20
        kq = tinh_toan_dam(220, h_i, 35, 120.0, "B25", "CB400-V", 3, 20)
        ds_ket_qua.append({
            "TH": f"TH-{i+1:02d}",
            "b (mm)": kq["b"],
            "h (mm)": kq["h"],
            "h0 (mm)": kq["h0"],
            "ξ_R": kq["xi_R"],
            "α_R": kq["alpha_R"],
            "ξ": kq["xi"],
            "α_m": kq["alpha_m"],
            "M (kN.m)": kq["M"],
            "M_gh (kN.m)": kq["M_gh"],
            "Tỷ số tải (%)": kq["ty_so_tai"],
            "Đánh giá": "ĐẠT" if kq["dat"] else "KHÔNG ĐẠT"
        })

    df_20 = pd.DataFrame(ds_ket_qua)

    # Biểu đồ trực quan
    st.markdown("**Biểu đồ so sánh Khả năng chịu uốn $M_{gh}$ và Mômen tác dụng $M$ theo chiều cao $h$:**")
    chart_data = df_20.set_index("h (mm)")[["M_gh (kN.m)", "M (kN.m)"]]
    st.bar_chart(chart_data)

    # Khung xem trước bảng kết quả
    st.subheader("👁️ Xem trước Bảng Tổng Hợp 20 Trường Hợp")
    st.dataframe(df_20, use_container_width=True, hide_index=True)

    # Nút tải CSV và Word 20 dầm
    col_dl1, col_dl2 = st.columns(2)
    csv_data = df_20.to_csv(index=False).encode('utf-8-sig')
    col_dl1.download_button(
        label="📥 Xuất bảng kết quả ra CSV (.csv)",
        data=csv_data,
        file_name="KhaoSat_20_TruongHop_Dam.csv",
        mime="text/csv",
        use_container_width=True
    )

    word_20_buf = xuat_file_word_20_dam(df_20)
    col_dl2.download_button(
        label="📥 Xuất Báo Cáo Word Hàng Loạt (20 dầm .docx)",
        data=word_20_buf,
        file_name="BaoCao_KhaoSat_20_Dam.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        use_container_width=True
    )
