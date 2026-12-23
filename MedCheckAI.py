import streamlit as st
import pandas as pd
from itertools import combinations

# Cấu hình trang
st.set_page_config(
    page_title="MedCheck VN - Tra cứu Tương tác & Tham khảo Thuốc Thử nghiệm",
    page_icon="logo1.png",
    layout="wide"
)

EXCEL_FILE = "data_medcheck.xlsx"
ADMIN_PASSWORD = "admin123"  # <-- Bạn có thể đổi mật khẩu Admin ở đây

# ==========================================
# HÀM ĐỌC & GHI DỮ LIỆU EXCEL
# ==========================================
def load_raw_data():
    df_thuoc = pd.read_excel(EXCEL_FILE, sheet_name="Thuoc").fillna("")
    df_tuong_tac = pd.read_excel(EXCEL_FILE, sheet_name="TuongTac").fillna("")
    return df_thuoc, df_tuong_tac

def save_to_excel(df_thuoc, df_tuong_tac):
    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        df_thuoc.to_excel(writer, sheet_name="Thuoc", index=False)
        df_tuong_tac.to_excel(writer, sheet_name="TuongTac", index=False)

@st.cache_data
def get_processed_data():
    df_thuoc, df_tuong_tac = load_raw_data()

    drugs = {}
    for _, row in df_thuoc.iterrows():
        ten = str(row["ten_thuoc"]).strip()
        if not ten:
            continue
        tri_benh = [x.strip() for x in str(row["tri_benh"]).split(",") if x.strip()]
        chong_chi_dinh = [x.strip() for x in str(row["chong_chi_dinh"]).split(",") if x.strip()]
        drugs[ten] = {
            "nhom": str(row["nhom"]).strip(),
            "cong_dung": str(row["cong_dung"]).strip(),
            "tri_benh": tri_benh,
            "chong_chi_dinh": chong_chi_dinh,
            "luu_y_lieu": str(row["luu_y_lieu"]).strip(),
        }

    interactions = {}
    for _, row in df_tuong_tac.iterrows():
        t1 = str(row["thuoc_1"]).strip()
        t2 = str(row["thuoc_2"]).strip()
        if not t1 or not t2:
            continue
        interactions[frozenset([t1, t2])] = {
            "muc_do": str(row["muc_do"]).strip().upper(),
            "loai": str(row["loai"]).strip(),
            "mo_ta": str(row["mo_ta"]).strip(),
        }
    return drugs, interactions

try:
    DRUGS, INTERACTIONS = get_processed_data()
except Exception as e:
    st.error(f"Không thể đọc file `{EXCEL_FILE}`. Vui lòng đảm bảo file nằm cùng thư mục với `MedCheckAI.py`. Chi tiết lỗi: {e}")
    st.stop()

# Danh sách tiền sử bệnh / dị ứng
MEDICAL_CONDITIONS = [
    "Suy gan nặng",
    "Suy thận",
    "Loét dạ dày tá tràng",
    "Rối loạn đông máu",
    "Dị ứng Penicillin",
    "Dị ứng NSAID/Aspirin",
    "Phụ nữ mang thai",
    "Phụ nữ mang thai (3 tháng cuối)",
    "Trẻ em dưới 16 tuổi",
    "Trẻ em dưới 18 tuổi"
]

ALL_DISEASES = sorted(list({disease for info in DRUGS.values() for disease in info["tri_benh"]}))

# ==========================================
# GIAO DIỆN CHÍNH
# ==========================================
col_logo, col_title = st.columns([0.08, 0.92])
with col_logo:
    st.image("logo1.png", width=65)  # <-- Chỉnh số 65 to/nhỏ tùy ý bạn
with col_title:
    st.title("MedCheck VN")
st.caption(f"Hệ thống tra cứu tương tác thuốc & tham khảo theo hồ sơ (Đang nạp **{len(DRUGS)}** loại thuốc & **{len(INTERACTIONS)}** cặp tương tác từ Excel)")

tab1, tab2, tab3 = st.tabs([
    "🔍 Tra cứu Tương tác Thuốc",
    "📋 Gợi ý theo Bệnh & Hồ sơ",
    "⚙️ Quản trị (Admin)"
])

# ------------------------------------------
# TAB 1: TRA CỨU TƯƠNG TÁC THUỐC
# ------------------------------------------
with tab1:
    st.subheader("Kiểm tra tương tác giữa nhiều loại thuốc")
    st.write("Chọn từ 2 loại thuốc trở lên để kiểm tra xem chúng có gây **tăng tác dụng, giảm tác dụng hoặc phản tác dụng** hay không.")

    default_drugs = [d for d in ["Warfarin", "Aspirin", "Omeprazole"] if d in DRUGS]
    selected_drugs = st.multiselect(
        "Nhập hoặc chọn tên thuốc:",
        options=sorted(DRUGS.keys()),
        default=default_drugs,
        placeholder="Gõ tên thuốc (ví dụ: Paracetamol, Ibuprofen...)"
    )

    if st.button("🔎 Kiểm tra ngay", type="primary"):
        if not selected_drugs:
            st.warning("Vui lòng chọn ít nhất 1 loại thuốc.")
        else:
            st.markdown("### 1. Công dụng điều trị của các thuốc đã chọn")
            cols = st.columns(min(len(selected_drugs), 3))
            for idx, drug in enumerate(selected_drugs):
                info = DRUGS[drug]
                with cols[idx % len(cols)]:
                    with st.container(border=True):
                        st.markdown(f"**{drug}**")
                        st.caption(f"Nhóm: {info['nhom']}")
                        st.write(f"• **Công dụng:** {info['cong_dung']}")
                        st.write(f"• **Trị bệnh:** {', '.join(info['tri_benh'])}")
                        st.write(f"• **Lưu ý:** {info['luu_y_lieu']}")

            if len(selected_drugs) >= 2:
                st.markdown("### 2. Kết quả kiểm tra tương tác thuốc")
                pairs = list(combinations(selected_drugs, 2))
                has_danger = False
                has_warning = False

                for d1, d2 in pairs:
                    pair_key = frozenset([d1, d2])
                    if pair_key in INTERACTIONS:
                        inter = INTERACTIONS[pair_key]
                        if inter["muc_do"] == "ĐỎ":
                            has_danger = True
                            st.error(f"🔴 **NGUY HIỂM | {d1} + {d2}** — *{inter['loai']}*\n\n{inter['mo_ta']}")
                        elif inter["muc_do"] == "VÀNG":
                            has_warning = True
                            st.warning(f"🟡 **THẬN TRỌNG | {d1} + {d2}** — *{inter['loai']}*\n\n{inter['mo_ta']}")
                    else:
                        st.success(f"🟢 **AN TOÀN | {d1} + {d2}** — Chưa ghi nhận tương tác bất lợi nghiêm trọng trong dữ liệu.")

                if not has_danger and not has_warning:
                    st.info("Tất cả các cặp thuốc bạn chọn hiện đều ở mức an toàn theo dữ liệu hiện có.")
            else:
                st.info("Chọn thêm ít nhất 1 loại thuốc nữa để kiểm tra tương tác giữa các thuốc.")

# ------------------------------------------
# TAB 2: GỢI Ý THEO BỆNH & HỒ SƠ
# ------------------------------------------
with tab2:
    st.subheader("Tham khảo thuốc theo Bệnh & Hồ sơ cá nhân")
    st.write("Nhập độ tuổi, chỉ số cơ thể và tiền sử bệnh để hệ thống tự động tính BMI và lọc bỏ các thuốc chống chỉ định.")

    col_left, col_right = st.columns([1, 1.2], gap="large")

    with col_left:
        st.markdown("#### Thông tin bệnh nhân")
        selected_disease = st.selectbox("Chọn bệnh / triệu chứng cần tra cứu:", options=ALL_DISEASES)

        c1, c2, c3 = st.columns(3)
        with c1:
            age = st.number_input("Tuổi:", min_value=0, max_value=120, value=25, step=1)
        with c2:
            weight = st.number_input("Cân nặng (kg):", min_value=1.0, max_value=250.0, value=60.0, step=0.5)
        with c3:
            height = st.number_input("Chiều cao (cm):", min_value=40.0, max_value=250.0, value=168.0, step=1.0)

        history = st.multiselect(
            "Tiền sử bệnh nền / Dị ứng / Đối tượng đặc biệt:",
            options=[c for c in MEDICAL_CONDITIONS if "Trẻ em" not in c],
            placeholder="Chọn nếu có (ví dụ: Loét dạ dày, Dị ứng Penicillin...)"
        )

        # Cảnh báo theo độ tuổi
        age_flags = []
        if age < 16:
            age_flags.append("Trẻ em dưới 16 tuổi")
        if age < 18:
            age_flags.append("Trẻ em dưới 18 tuổi")
        if age >= 65:
            st.info("👴 **Lưu ý người cao tuổi (≥ 65 tuổi):** Chức năng gan/thận có thể suy giảm, cần thận trọng liều dùng và theo dõi tác dụng phụ chặt chẽ.")
        elif age < 12:
            st.warning("👶 **Lưu ý trẻ em (< 12 tuổi):** Liều dùng bắt buộc phải tính chính xác theo cân nặng (mg/kg) và có chỉ định của bác sĩ nhi khoa.")

        # Tính toán BMI
        height_m = height / 100.0
        bmi = weight / (height_m ** 2)
        if age < 18:
            bmi_cat = "Cần đối chiếu biểu đồ BMI theo tuổi (trẻ em/vị thành niên)"
            bmi_color = "blue"
        elif bmi < 18.5:
            bmi_cat = "Gầy (Thiếu cân)"
            bmi_color = "blue"
        elif bmi < 23.0:
            bmi_cat = "Bình thường (Chuẩn châu Á)"
            bmi_color = "green"
        elif bmi < 25.0:
            bmi_cat = "Thừa cân (Tiền béo phì)"
            bmi_color = "orange"
        else:
            bmi_cat = "Béo phì"
            bmi_color = "red"

        with st.container(border=True):
            st.metric(label="Chỉ số BMI", value=f"{bmi:.1f} kg/m²")
            st.markdown(f"Phân loại thể trạng: **:{bmi_color}[{bmi_cat}]**")
            if weight < 50:
                st.caption("⚠️ Cân nặng dưới 50kg: cần đặc biệt thận trọng tính lại liều theo mg/kg với các thuốc giảm đau/kháng sinh.")

    with col_right:
        st.markdown(f"#### Kết quả tham khảo cho bệnh: **{selected_disease}**")
        matching_drugs = [name for name, info in DRUGS.items() if selected_disease in info["tri_benh"]]
        safe_drugs = []
        excluded_drugs = []

        all_patient_flags = list(history) + age_flags
        for drug in matching_drugs:
            info = DRUGS[drug]
            conflicts = [cond for cond in all_patient_flags if cond in info["chong_chi_dinh"]]
            if conflicts:
                excluded_drugs.append((drug, info, conflicts))
            else:
                safe_drugs.append((drug, info))

        st.markdown("##### ✅ Thuốc tham khảo phù hợp (không trùng chống chỉ định đã chọn)")
        if safe_drugs:
            for drug, info in safe_drugs:
                with st.container(border=True):
                    st.markdown(f"🟢 **{drug}** *({info['nhom']})*")
                    st.write(f"**Công dụng:** {info['cong_dung']}")
                    st.caption(f"Lưu ý: {info['luu_y_lieu']}")
        else:
            st.warning("Không tìm thấy thuốc an toàn nào trong dữ liệu sau khi loại trừ theo tuổi và tiền sử bệnh của bạn. Vui lòng tham khảo ý kiến bác sĩ trực tiếp.")

        if excluded_drugs:
            st.markdown("##### 🚫 Thuốc đã bị loại trừ do xung đột tuổi / tiền sử bệnh")
            for drug, info, conflicts in excluded_drugs:
                st.error(f"🔴 **{drug}** — **Tránh dùng** do xung đột với: **{', '.join(conflicts)}**")

# ------------------------------------------
# TAB 3: QUẢN TRỊ (ADMIN)
# ------------------------------------------
with tab3:
    st.subheader("⚙️ Khu vực Quản trị dữ liệu (Admin)")

    # Khởi tạo trạng thái đăng nhập
    if "is_admin" not in st.session_state:
        st.session_state.is_admin = False

    if not st.session_state.is_admin:
        pwd = st.text_input("Nhập mật khẩu Admin để mở khóa:", type="password", placeholder="Mật khẩu mặc định: admin123")
        if st.button("🔓 Đăng nhập Admin"):
            if pwd == ADMIN_PASSWORD:
                st.session_state.is_admin = True
                st.rerun()
            else:
                st.error("Sai mật khẩu! Vui lòng thử lại.")
    else:
        col_top1, col_top2 = st.columns([4, 1])
        with col_top1:
            st.success("✅ Đã đăng nhập quyền Admin. Mọi thay đổi sẽ được lưu thẳng vào file `data_medcheck.xlsx`.")
        with col_top2:
            if st.button("🚪 Đăng xuất"):
                st.session_state.is_admin = False
                st.rerun()

        df_thuoc_raw, df_tuong_tac_raw = load_raw_data()

        admin_sub1, admin_sub2, admin_sub3 = st.tabs([
            "➕ Thêm thuốc mới",
            "⚡ Thêm tương tác thuốc",
            "📝 Sửa / Xóa bảng dữ liệu"
        ])

        # --- SUB-TAB 1: THÊM THUỐC MỚI ---
        with admin_sub1:
            with st.form("form_add_drug", clear_on_submit=True):
                st.markdown("#### Thêm nhanh một loại thuốc mới")
                c1, c2 = st.columns(2)
                with c1:
                    new_name = st.text_input("Tên thuốc * (VD: Azithromycin):")
                    new_group = st.text_input("Nhóm thuốc (VD: Kháng sinh Macrolide):")
                with c2:
                    new_diseases = st.text_input("Trị bệnh (cách nhau dấu phẩy, VD: Viêm họng, Nhiễm khuẩn hô hấp):")
                    new_contra = st.multiselect("Chống chỉ định / Cảnh báo:", options=MEDICAL_CONDITIONS)
                new_usage = st.text_area("Công dụng chi tiết:")
                new_note = st.text_input("Lưu ý liều dùng / cách uống:")

                submitted_drug = st.form_submit_button("💾 Lưu thuốc mới vào Excel", type="primary")
                if submitted_drug:
                    if not new_name.strip():
                        st.error("Vui lòng nhập Tên thuốc!")
                    elif new_name.strip() in DRUGS:
                        st.warning(f"Thuốc **{new_name}** đã tồn tại trong dữ liệu!")
                    else:
                        new_row = pd.DataFrame([{
                            "ten_thuoc": new_name.strip(),
                            "nhom": new_group.strip(),
                            "cong_dung": new_usage.strip(),
                            "tri_benh": new_diseases.strip(),
                            "chong_chi_dinh": ", ".join(new_contra),
                            "luu_y_lieu": new_note.strip()
                        }])
                        df_thuoc_updated = pd.concat([df_thuoc_raw, new_row], ignore_index=True)
                        save_to_excel(df_thuoc_updated, df_tuong_tac_raw)
                        st.cache_data.clear()
                        st.success(f"🎉 Đã thêm thuốc **{new_name}** vào `data_medcheck.xlsx`!")
                        st.rerun()

        # --- SUB-TAB 2: THÊM TƯƠNG TÁC ---
        with admin_sub2:
            with st.form("form_add_interaction", clear_on_submit=True):
                st.markdown("#### Thêm nhanh một cặp tương tác thuốc")
                drug_list = sorted(DRUGS.keys())
                c1, c2, c3 = st.columns(3)
                with c1:
                    t1 = st.selectbox("Thuốc thứ 1:", options=drug_list)
                with c2:
                    t2 = st.selectbox("Thuốc thứ 2:", options=drug_list, index=1 if len(drug_list) > 1 else 0)
                with c3:
                    muc_do = st.selectbox("Mức độ cảnh báo:", options=["ĐỎ", "VÀNG"])

                loai = st.text_input("Loại tương tác (VD: Giảm tác dụng, Tăng độc tính, Phản tác dụng...):")
                mo_ta = st.text_area("Giải thích / Cơ chế tương tác:")

                submitted_inter = st.form_submit_button("💾 Lưu tương tác vào Excel", type="primary")
                if submitted_inter:
                    if t1 == t2:
                        st.error("Vui lòng chọn 2 loại thuốc khác nhau!")
                    else:
                        new_row = pd.DataFrame([{
                            "thuoc_1": t1,
                            "thuoc_2": t2,
                            "muc_do": muc_do,
                            "loai": loai.strip(),
                            "mo_ta": mo_ta.strip()
                        }])
                        df_tt_updated = pd.concat([df_tuong_tac_raw, new_row], ignore_index=True)
                        save_to_excel(df_thuoc_raw, df_tt_updated)
                        st.cache_data.clear()
                        st.success(f"🎉 Đã thêm tương tác **{t1} + {t2}** ({muc_do}) vào Excel!")
                        st.rerun()

        # --- SUB-TAB 3: SỬA / XÓA TRỰC TIẾP TRÊN BẢNG ---
        with admin_sub3:
            st.markdown("#### Chỉnh sửa trực tiếp như Excel (có thể thêm/sửa/xóa dòng)")
            st.caption("Bấm đúp vào ô để sửa, chọn dòng rồi nhấn phím Delete để xóa.")

            st.markdown("**1. Bảng Thuốc (`Thuoc`)**")
            edited_thuoc = st.data_editor(df_thuoc_raw, num_rows="dynamic", use_container_width=True, key="editor_thuoc")

            st.markdown("**2. Bảng Tương tác (`TuongTac`)**")
            edited_tt = st.data_editor(df_tuong_tac_raw, num_rows="dynamic", use_container_width=True, key="editor_tt")

            if st.button("💾 Lưu toàn bộ thay đổi của 2 bảng vào Excel", type="primary"):
                save_to_excel(edited_thuoc, edited_tt)
                st.cache_data.clear()
                st.success("✅ Đã lưu toàn bộ chỉnh sửa vào `data_medcheck.xlsx`!")
                st.rerun()

# ==========================================
# CHÂN TRANG & MIỄN TRỪ TRÁCH NHIỆM
# ==========================================
st.divider()
st.warning(
    "⚠️ **Miễn trừ trách nhiệm y tế:** Thông tin trên **MedCheck VN** chỉ mang tính chất tham khảo, học tập "
    "và thử nghiệm phần mềm, **không thay thế chẩn đoán, kê đơn hay chỉ định chuyên môn của bác sĩ/dược sĩ**. "
    "Tuyệt đối không tự ý mua hoặc thay đổi liều dùng thuốc khi chưa có sự tư vấn từ nhân viên y tế."
)