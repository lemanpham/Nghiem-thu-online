import hashlib

import pandas as pd
import streamlit as st

import core

st.set_page_config(page_title="Tạo biên bản nghiệm thu", page_icon="📄", layout="centered")

ITEM_COLS = ["Nội dung", "Mã nhân công/phụ tùng", "Số lượng", "Đơn vị"]


# ---------------------------------------------------------
# Mật khẩu (tùy chọn): chỉ bật khi có APP_PASSWORD trong Secrets
# ---------------------------------------------------------
def check_password():
    try:
        expected = st.secrets.get("APP_PASSWORD", "")
    except Exception:
        expected = ""
    if not expected:
        return True
    if st.session_state.get("authed"):
        return True
    pw = st.text_input("Mật khẩu", type="password")
    if pw:
        if pw == expected:
            st.session_state["authed"] = True
            st.rerun()
        else:
            st.error("Sai mật khẩu.")
    return False


@st.cache_data(show_spinner="Đang đọc báo giá...", max_entries=20)
def parse_cached(pdf_bytes):
    return core.parse_quote(pdf_bytes)


def render_file(uploaded, key_prefix):
    pdf_bytes = uploaded.getvalue()
    data = parse_cached(pdf_bytes)
    k = key_prefix

    for w in data["warnings"]:
        st.warning(w)

    if not data["blocks"] and not data["quote_no"]:
        st.error("Không đọc được dữ liệu từ file này nên chưa tạo được biên bản.")
        return

    st.markdown("**Thông tin chung** (kiểm tra và sửa nếu cần)")
    c1, c2 = st.columns(2)
    quote_no = c1.text_input("Số báo giá", data["quote_no"], key=f"{k}_q")
    company = c2.text_input("Bên B (công ty khách hàng)", data["company"], key=f"{k}_co")
    address = st.text_input("Địa chỉ khách hàng", data["address"], key=f"{k}_ad")
    project_address = st.text_input("Địa chỉ dự án", data["project_address"], key=f"{k}_pa")
    c3, c4 = st.columns(2)
    contact = c3.text_input("Người liên hệ", data["contact"], key=f"{k}_ct")
    phone = c4.text_input("Số điện thoại", data["phone"], key=f"{k}_ph")

    with st.expander("Tùy chọn: người ký Bên B, ngày lập (có thể để trống để ký tay)"):
        d1, d2 = st.columns(2)
        day = d1.text_input("Ngày", "", key=f"{k}_d")
        month = d2.text_input("Tháng", "", key=f"{k}_m")
        r1, r2 = st.columns(2)
        rep_name = r1.text_input("Ông/Bà (Bên B)", "", key=f"{k}_rn")
        rep_title = r2.text_input("Chức vụ (Bên B)", "", key=f"{k}_rt")

    st.markdown("**Nội dung nghiệm thu**")
    blocks = []
    for i, block in enumerate(data["blocks"]):
        system = st.text_input(
            f"Hạng mục {i + 1} - Hệ thống", block["system"], key=f"{k}_sys{i}"
        )
        df = pd.DataFrame(block["items"], columns=ITEM_COLS)
        edited = st.data_editor(
            df,
            num_rows="dynamic",
            width="stretch",
            key=f"{k}_items{i}",
            column_config={
                "Nội dung": st.column_config.TextColumn(width=260),
                "Mã nhân công/phụ tùng": st.column_config.TextColumn("Mã", width=90),
                "Số lượng": st.column_config.TextColumn("SL", width=60),
                "Đơn vị": st.column_config.TextColumn("ĐV", width=70),
            },
        )
        items = []
        for row in edited.fillna("").astype(str).values.tolist():
            if any(x.strip() for x in row):
                items.append([x.strip() for x in row])
        blocks.append({"system": system, "items": items})

    final = {
        "quote_no": quote_no.strip(),
        "company": company.strip(),
        "address": address.strip(),
        "project_address": project_address.strip(),
        "contact": contact.strip(),
        "phone": phone.strip(),
        "blocks": [b for b in blocks if b["items"]],
    }
    extras = {
        "day": day.strip(), "month": month.strip(),
        "rep_name": rep_name.strip(), "rep_title": rep_title.strip(),
    }

    if not final["blocks"]:
        st.error("Chưa có dòng hạng mục nào để đưa vào biên bản.")
        return

    xlsx = core.build_excel(final, extras)
    st.download_button(
        "⬇️ Tải biên bản (Excel)",
        data=xlsx,
        file_name=core.output_filename(final),
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        key=f"{k}_dl",
    )


# ---------------------------------------------------------
st.title("📄 Tạo biên bản nghiệm thu")
st.caption("Tải báo giá PDF lên, kiểm tra thông tin, rồi tải biên bản Excel về.")

if check_password():
    files = st.file_uploader(
        "Chọn file báo giá PDF (có thể chọn nhiều file)",
        type=["pdf"],
        accept_multiple_files=True,
    )

    if not files:
        st.info("Chưa có file nào. Kéo thả hoặc bấm để chọn file PDF báo giá.")

    for f in files or []:
        digest = hashlib.md5(f.getvalue()).hexdigest()[:8]
        with st.expander(f.name, expanded=len(files) == 1):
            render_file(f, digest)

    st.divider()
    st.caption(
        "File chỉ được xử lý tạm thời trong lúc bạn dùng trang này, không được lưu lại. "
        "Hãy kiểm tra lại biên bản trước khi in/ký."
    )
