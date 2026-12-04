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
        doc.add_paragraph(f"   - Vật liệu: Bê tông {kq['Bê tông']} (Rb = {kq['Rb (MPa)']} MPa); Cốt thép {kq['Cốt thép']} (Rs = {kq['Rs (MPa)']} MPa, Es = {kq['Es (MPa)']} MPa).")

        # Mục 2: Kết quả tính toán kèm công thức chi tiết
        doc.add_paragraph("2. Tính toán nội lực & Kiểm tra khả năng chịu lực (TCVN 5574:2018):", style="List Bullet")
        doc.add_paragraph(f"   - Mô-men uốn lớn nhất: M = q.L² / 8 = ({kq['Tải q (kN/m)']} × {kq['Nhịp L (m)']}²) / 8 = {kq['M (kNm)']} kNm.")
        doc.add_paragraph(f"   - Lực cắt lớn nhất: Q = q.L / 2 = ({kq['Tải q (kN/m)']} × {kq['Nhịp L (m)']}) / 2 = {kq['Q (kN)']} kN.")
        doc.add_paragraph(f"   - Biến dạng đàn hồi cốt thép: εs,el = Rs / Es = {kq['Rs (MPa)']} / {kq['Es (MPa)']} = {kq['es_el']}.")
        doc.add_paragraph(f"   - Hệ số giới hạn vùng nén: ξR = 0.8 / (1 + εs,el / εb2) = 0.8 / (1 + {kq['es_el']} / 0.0035) = {kq['xi_R']}.")
        doc.add_paragraph(f"   - Hệ số hạn chế vùng nén chịu uốn: αR = ξR × (1 - 0.5 × ξR) = {kq['xi_R']} × (1 - 0.5 × {kq['xi_R']}) = {kq['alpha_R']}.")
        doc.add_paragraph(f"   - Hệ số chịu uốn thực tế: αm = M / (Rb × b × h0²) = ({kq['M (kNm)']} × 10⁶) / ({kq['Rb (MPa)']} × {kq['b (mm)']} × {kq['h0 (mm)']}²) = {kq['alpha_m']}.")
        doc.add_paragraph(f"   - Lực cắt giới hạn nén nghiêng: Qmax = 0.3 × Rb × b × h0 = {kq['Q_max (kN)']} kN.")

        # Mục 3: Kết luận CÓ ĐIỀU KIỆN (Đạt hiện đoạn văn khác Không đạt)
        doc.add_paragraph("3. Đánh giá & Kết luận thiết kế:", style="List Bullet")
        p_kl = doc.add_paragraph()

        if kq["dat_chung"]:
            r_tag = p_kl.add_run("   => KẾT LUẬN: ĐẠT YÊU CẦU CHỊU LỰC. ")
            r_tag.bold = True
            r_tag.font.color.rgb = RGBColor(0, 128, 0)  # Màu xanh lá
            p_kl.add_run(
                f"Tiết diện dầm {kq['b (mm)']}x{kq['h (mm)']} mm đảm bảo điều kiện chịu uốn "
                f"(αm = {kq['alpha_m']} ≤ αR = {kq['alpha_R']}) và điều kiện nén nghiêng "
                f"(Q = {kq['Q (kN)']} kN ≤ Qmax = {kq['Q_max (kN)']} kN). "
                f"Diện tích cốt thép dọc chịu kéo yêu cầu tối thiểu là As,yc = {kq['As (mm2)']} mm² "
                f"(hàm lượng cốt thép μ = {kq['Hàm lượng mu (%)']}%)."
            )
        else:
            r_tag = p_kl.add_run("   => CẢNH BÁO: KHÔNG ĐẠT YÊU CẦU CHỊU LỰC. ")
            r_tag.bold = True
            r_tag.font.color.rgb = RGBColor(220, 38, 38)  # Màu đỏ
            ly_do = []
            if not kq["dat_uon"]:
                ly_do.append(f"αm = {kq['alpha_m']} > αR = {kq['alpha_R']} (phá hoại giòn vùng nén do uốn)")
            if not kq["dat_cat"]:
                ly_do.append(f"Q = {kq['Q (kN)']} kN > Qmax = {kq['Q_max (kN)']} kN (quá tải nén nghiêng)")
            p_kl.add_run(
                f"Tiết diện dầm {kq['b (mm)']}x{kq['h (mm)']} mm không đủ khả năng chịu lực do {', '.join(ly_do)}. "
                f"Kiến nghị kỹ sư tăng chiều cao tiết diện dầm h hoặc nâng cấp độ bền bê tông."
            )

        doc.add_paragraph("")  # Dòng trống ngăn cách giữa các dầm

    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()

# =====================================================================
# GIAO DIỆN PHẦN 1: NHẬP SỐ LIỆU 1 DẦM & XUẤT WORD
# =====================================================================
st.header("1. Kiểm tra 1 dầm đơn lẻ & Xuất thuyết minh Word")

col1, col2, col3, col4 = st.columns(4)
with col1:
    ten_dam = st.text_input("Ký hiệu dầm", value="D1")
    L = st.number_input("Nhịp tính toán L (m)", value=6.0, step=0.5)
with col2:
    b = st.number_input("Bề rộng dầm b (mm)", value=220.0, step=10.0)
    q = st.number_input("Tải trọng phân bố q (kN/m)", value=28.5, step=0.5)
with col3:
    h = st.number_input("Chiều cao dầm h (mm)", value=450.0, step=10.0)
    ds_betong = {"B20 (Rb = 11.5 MPa)": 11.5, "B25 (Rb = 14.5 MPa)": 14.5, "B30 (Rb = 17.0 MPa)": 17.0}
    ten_bt = st.selectbox("Cấp độ bền bê tông", list(ds_betong.keys()), index=1)
    Rb = ds_betong[ten_bt]
with col4:
    a = st.number_input("Lớp bảo vệ a (mm)", value=35.0, step=5.0)
    ds_thep = {"CB300-V (Rs = 260 MPa)": 260.0, "CB400-V (Rs = 350 MPa)": 350.0, "CB500-V (Rs = 435 MPa)": 435.0}
    ten_thep = st.selectbox("Nhóm cốt thép dọc", list(ds_thep.keys()), index=1)
    Rs = ds_thep[ten_thep]

# CHẶN ĐẦU VÀO SAI (VALIDATION)
loi_dau_vao = []
if ten_dam.strip() == "":
    loi_dau_vao.append("Ký hiệu dầm không được để trống.")
if b <= 0 or b > 3000:
    loi_dau_vao.append("Bề rộng dầm b phải lớn hơn 0 và ≤ 3000 mm.")
if h <= 0 or h > 4000:
    loi_dau_vao.append("Chiều cao dầm h phải lớn hơn 0 và ≤ 4000 mm.")
if a <= 0 or a >= h / 2:
    loi_dau_vao.append("Lớp bảo vệ a phải lớn hơn 0 và nhỏ hơn h/2.")
if L <= 0 or L > 40:
    loi_dau_vao.append("Nhịp dầm L phải lớn hơn 0 và ≤ 40 m.")
if q <= 0 or q > 2000:
    loi_dau_vao.append("Tải trọng q phải lớn hơn 0 và ≤ 2000 kN/m.")

if len(loi_dau_vao) > 0:
    for loi in loi_dau_vao:
        st.error(f"Lỗi đầu vào: {loi}")
    st.stop()  # Dừng chương trình ngay lập tức nếu đầu vào sai

# Tính toán 1 dầm
kq_don = tinh_toan_dam(ten_dam, b, h, a, L, q, Rb, Rs, ten_bt, ten_thep)

# Hiển thị kết quả trực quan
m1, m2, m3, m4 = st.columns(4)
m1.metric("Mô-men uốn M", f"{kq_don['M (kNm)']} kNm")
m2.metric("Lực cắt Q", f"{kq_don['Q (kN)']} kN")
m3.metric("Hệ số αm / αR", f"{kq_don['alpha_m']} / {kq_don['alpha_R']}")
m4.metric("Thép yêu cầu As", f"{kq_don['As (mm2)']} mm²" if kq_don["dat_uon"] else "Quá tải")

# PHẦN BỔ SUNG 1: HIỂN THỊ RÕ CÔNG THỨC HỆ SỐ GIỚI HẠN VÙNG NÉN & HỆ SỐ CHỊU UỐN
with st.expander("📐 Chi tiết công thức tính hệ số giới hạn vùng nén (ξR, αR) & hệ số chịu uốn (αm)", expanded=True):
    st.markdown(f"""
    * **1. Hệ số giới hạn chiều cao tương đối vùng nén ($\\xi_R$):**
      $$\\xi_R = \\frac{{0.8}}{{1 + \\frac{{\\varepsilon_{{s,el}}}}{{\\varepsilon_{{b2}}}}}} = \\frac{{0.8}}{{1 + \\frac{{R_s / E_s}}{{0.0035}}}} = \\frac{{0.8}}{{1 + \\frac{{{kq_don['Rs (MPa)']} / {kq_don['Es (MPa)']}}}{{0.0035}}}} = \\frac{{0.8}}{{1 + \\frac{{{kq_don['es_el']}}}{{0.0035}}}} = \\mathbf{{{kq_don['xi_R']}}}$$

    * **2. Hệ số hạn chế vùng nén chịu uốn ($\\alpha_R$):**
      $$\\alpha_R = \\xi_R \\cdot (1 - 0.5 \\cdot \\xi_R) = {kq_don['xi_R']} \\cdot (1 - 0.5 \\cdot {kq_don['xi_R']}) = \\mathbf{{{kq_don['alpha_R']}}}$$

    * **3. Hệ số chịu uốn thực tế ($\\alpha_m$):**
      $$\\alpha_m = \\frac{{M}}{{R_b \\cdot b \\cdot h_0^2}} = \\frac{{{kq_don['M (kNm)']} \\times 10^6}}{{{kq_don['Rb (MPa)']} \\times {kq_don['b (mm)']} \\times {kq_don['h0 (mm)']}^2}} = \\mathbf{{{kq_don['alpha_m']}}}$$
    """)

if kq_don["dat_chung"]:
    st.success(f"KẾT LUẬN: DẦM {ten_dam} ĐẠT YÊU CẦU CHỊU LỰC (Hàm lượng thép μ = {kq_don['Hàm lượng mu (%)']}%).")
else:
    st.warning(f"CẢNH BÁO: DẦM {ten_dam} KHÔNG ĐẠT YÊU CẦU CHỊU LỰC. Vui lòng tăng chiều cao h hoặc chọn mác bê tông cao hơn!")

# PHẦN BỔ SUNG 2: XEM TRƯỚC NỘI DUNG FILE WORD TRƯỚC KHI TẢI
with st.expander("👁️ Xem trước nội dung Thuyết minh Word (.docx)", expanded=False):
    ket_luan_preview = (
        f"=> KẾT LUẬN: ĐẠT YÊU CẦU CHỊU LỰC. Tiết diện dầm {kq_don['b (mm)']}x{kq_don['h (mm)']} mm đảm bảo điều kiện chịu uốn "
        f"(αm = {kq_don['alpha_m']} ≤ αR = {kq_don['alpha_R']}) và điều kiện nén nghiêng "
        f"(Q = {kq_don['Q (kN)']} kN ≤ Qmax = {kq_don['Q_max (kN)']} kN). "
        f"Diện tích cốt thép dọc chịu kéo yêu cầu tối thiểu là As,yc = {kq_don['As (mm2)']} mm² (μ = {kq_don['Hàm lượng mu (%)']}%)."
        if kq_don["dat_chung"]
        else f"=> CẢNH BÁO: KHÔNG ĐẠT YÊU CẦU CHỊU LỰC. Tiết diện dầm {kq_don['b (mm)']}x{kq_don['h (mm)']} mm không đủ khả năng chịu lực. Kiến nghị tăng chiều cao h hoặc nâng cấp độ bền bê tông."
    )
    st.markdown(f"""
**THUYẾT MINH KIỂM TRA DẦM BTCT: {kq_don['Tên dầm']}**

* **1. Thông số đầu vào:**
  * Kích thước tiết diện: $b = {kq_don['b (mm)']}\\text{{ mm}}, h = {kq_don['h (mm)']}\\text{{ mm}}, a = {kq_don['a (mm)']}\\text{{ mm}} \\Rightarrow h_0 = {kq_don['h0 (mm)']}\\text{{ mm}}$.
  * Nhịp tính toán: $L = {kq_don['Nhịp L (m)']}\\text{{ m}}$; Tải trọng phân bố đều: $q = {kq_don['Tải q (kN/m)']}\\text{{ kN/m}}$.
  * Vật liệu: Bê tông **{kq_don['Bê tông']}** ($R_b = {kq_don['Rb (MPa)']}\\text{{ MPa}}$); Cốt thép **{kq_don['Cốt thép']}** ($R_s = {kq_don['Rs (MPa)']}\\text{{ MPa}}, E_s = {kq_don['Es (MPa)']}\\text{{ MPa}}$).
* **2. Tính toán nội lực & Kiểm tra khả năng chịu lực (TCVN 5574:2018):**
  * Mô-men uốn lớn nhất: $M = q \\cdot L^2 / 8 = {kq_don['M (kNm)']}\\text{{ kNm}}$.
  * Lực cắt lớn nhất: $Q = q \\cdot L / 2 = {kq_don['Q (kN)']}\\text{{ kN}}$.
  * Hệ số giới hạn vùng nén: $\\xi_R = {kq_don['xi_R']} \\Rightarrow \\alpha_R = {kq_don['alpha_R']}$.
  * Hệ số chịu uốn thực tế: $\\alpha_m = {kq_don['alpha_m']}$.
  * Lực cắt giới hạn nén nghiêng: $Q_{{max}} = 0.3 \\cdot R_b \\cdot b \\cdot h_0 = {kq_don['Q_max (kN)']}\\text{{ kN}}$.
* **3. Đánh giá & Kết luận thiết kế:**
  * {ket_luan_preview}
    """)

file_word_don = tao_file_word([kq_don])
st.download_button(
    label="📥 Tải Thuyết Minh Word 1 Dầm (.docx)",
    data=file_word_don,
    file_name=f"Thuyet_Minh_Dam_{ten_dam}.docx",
    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
)

st.divider()

# =====================================================================
# GIAO DIỆN PHẦN 2: KHẢO SÁT >= 20 TRƯỜNG HỢP + BIỂU ĐỒ + CSV + WORD
# =====================================================================
st.header("2. Khảo sát tham số (≥ 20 trường hợp) & Xuất hàng loạt")

c_ks1, c_ks2, c_ks3 = st.columns(3)
with c_ks1:
    so_luong = st.number_input("Số trường hợp khảo sát (tối thiểu 20)", min_value=20, max_value=100, value=20, step=1)
with c_ks2:
    L_bat_dau = st.number_input("Nhịp L bắt đầu (m)", min_value=1.0, max_value=20.0, value=4.0, step=0.5)
with c_ks3:
    buoc_nhay_L = st.number_input("Bước nhảy nhịp ΔL (m)", min_value=0.05, max_value=2.0, value=0.2, step=0.05)

# Vòng lặp chạy khảo sát >= 20 trường hợp
danh_sach_khao_sat = []
for i in range(int(so_luong)):
    L_hien_tai = round(L_bat_dau + i * buoc_nhay_L, 2)
    kq_i = tinh_toan_dam(f"TH-{i+1} (L={L_hien_tai}m)", b, h, a, L_hien_tai, q, Rb, Rs, ten_bt, ten_thep)
    danh_sach_khao_sat.append(kq_i)

df_khao_sat = pd.DataFrame(danh_sach_khao_sat)
bang_hien_thi = df_khao_sat[["Tên dầm", "Nhịp L (m)", "Tải q (kN/m)", "M (kNm)", "Q (kN)", "alpha_m", "alpha_R", "As (mm2)", "Kết luận"]]

# Vẽ biểu đồ trực quan ngay trên app
st.subheader("Biểu đồ khảo sát Mô-men uốn M (kNm) theo nhịp L")
st.bar_chart(data=bang_hien_thi, x="Nhịp L (m)", y="M (kNm)")

# Hiển thị bảng số liệu
st.subheader(f"Bảng tổng hợp kết quả {int(so_luong)} trường hợp")
st.dataframe(bang_hien_thi, use_container_width=True)

# Nút xuất CSV và xuất Word hàng loạt >= 20 dầm
btn1, btn2 = st.columns(2)
with btn1:
    csv_bytes = bang_hien_thi.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        label="📊 Xuất bảng kết quả ra CSV (.csv)",
        data=csv_bytes,
        file_name=f"Khao_Sat_{int(so_luong)}_Truong_Hop.csv",
        mime="text/csv"
    )

with btn2:
    word_hang_loat = tao_file_word(
        danh_sach_khao_sat,
        tieu_de_chung=f"BÁO CÁO THUYẾT MINH TỔNG HỢP {int(so_luong)} TRƯỜNG HỢP DẦM BTCT"
    )
    st.download_button(
        label=f"📑 Xuất Word hàng loạt ({int(so_luong)} dầm).docx",
        data=word_hang_loat,
        file_name=f"Thuyet_Minh_Hang_Loat_{int(so_luong)}_Dam.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
