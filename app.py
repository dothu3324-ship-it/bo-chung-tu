import io
import os
import tempfile
import zipfile
import pandas as pd
import streamlit as st

from invoice_core import (
    extract_invoice_pdf,
    generate_dntt_doc,
    generate_excel_docs,
    load_sellers_config,
    make_short_code,
    save_sellers_config,
)

st.set_page_config(
    page_title="Xuất Chứng Từ Từ Hóa Đơn PDF",
    page_icon="📄",
    layout="wide",
)


def get_temp_output_dir() -> str:
    base_tmp = "/tmp" if os.name != "nt" else tempfile.gettempdir()
    out_dir = os.path.join(base_tmp, "bo_chung_tu_export")
    os.makedirs(out_dir, exist_ok=True)
    return out_dir


def init_state():
    if "sellers_cfg" not in st.session_state:
        st.session_state.sellers_cfg = load_sellers_config()
    if "invoices_by_key" not in st.session_state:
        st.session_state.invoices_by_key = {}
    if "generated_files" not in st.session_state:
        st.session_state.generated_files = []
    if "zip_bytes" not in st.session_state:
        st.session_state.zip_bytes = None


init_state()

st.title("📄 Xuất Chứng Từ Từ Hóa Đơn PDF")
st.caption("Tự động đọc hóa đơn PDF và xuất Báo giá, Biên bản bàn giao (Excel), Đề nghị thanh toán (Word).")

# ---------------------------------------------------------
# 1. Upload nhiều file PDF & Bảng tổng hợp
# ---------------------------------------------------------
st.subheader("1. Tải lên hóa đơn PDF")
uploaded_files = st.file_uploader(
    "Chọn một hoặc nhiều file PDF hóa đơn",
    type=["pdf"],
    accept_multiple_files=True,
)

current_keys = []
if uploaded_files:
    for uf in uploaded_files:
        fkey = f"{uf.name}_{uf.size}"
        current_keys.append(fkey)
        if fkey not in st.session_state.invoices_by_key:
            try:
                inv = extract_invoice_pdf(io.BytesIO(uf.getvalue()))
                inv["pdf_path"] = uf.name
                tax = inv["seller"].get("tax", "")
                if tax and tax in st.session_state.sellers_cfg:
                    for k, v in st.session_state.sellers_cfg[tax].items():
                        if v:
                            inv["seller"][k] = v
                st.session_state.invoices_by_key[fkey] = inv
            except Exception as e:
                st.error(f"Không đọc được file `{uf.name}`: {e}")

# Xóa các file đã bị gỡ khỏi uploader
for existing_key in list(st.session_state.invoices_by_key.keys()):
    if existing_key not in current_keys:
        del st.session_state.invoices_by_key[existing_key]

invoices_list = list(st.session_state.invoices_by_key.items())

if not invoices_list:
    st.info("Vui lòng tải lên ít nhất 1 file PDF hóa đơn để bắt đầu.")
    st.stop()

summary_rows = []
for fkey, inv in invoices_list:
    summary_rows.append({
        "File PDF": inv["pdf_path"],
        "Số HĐ": inv["invoice_no"],
        "Ngày HĐ": f"{inv['day']}/{inv['month']}/{inv['year']}",
        "Mã KH": inv["customer_code"],
        "Khách hàng": inv["buyer_name"],
        "Người bán": inv["seller"].get("name", ""),
        "MST người bán": inv["seller"].get("tax", ""),
        "Tổng tiền (VNĐ)": inv["total_payment_str"],
        "Số dòng hàng": len(inv["items"]),
    })

st.dataframe(pd.DataFrame(summary_rows), use_container_width=True, hide_index=True)

# ---------------------------------------------------------
# 2. Chọn hóa đơn & Chỉnh sửa thông tin
# ---------------------------------------------------------
st.divider()
col_left, col_right = st.columns([1.2, 1], gap="large")

with col_left:
    st.subheader("2. Thông tin người bán & chứng từ")
    options = {
        fkey: f"HĐ {inv['invoice_no'] or '?'} - {inv['buyer_name'] or inv['pdf_path']}"
        for fkey, inv in invoices_list
    }
    selected_key = st.selectbox(
        "Chọn hóa đơn cần kiểm tra / chỉnh sửa:",
        options=list(options.keys()),
        format_func=lambda k: options[k],
    )
    inv = st.session_state.invoices_by_key[selected_key]
    seller = inv["seller"]

    c1, c2 = st.columns(2)
    customer_code = c1.text_input(
        "Mã KH (số ĐNTT)",
        value=inv.get("customer_code", ""),
        key=f"customer_code_{selected_key}",
    )
    quote_date_str = c2.text_input(
        "Ngày báo giá",
        value=inv.get("quote_date_str", ""),
        key=f"quote_date_str_{selected_key}",
    )

    seller_name = st.text_input(
        "Tên người bán",
        value=seller.get("name", ""),
        key=f"seller_name_{selected_key}",
    )
    c3, c4 = st.columns(2)
    seller_tax = c3.text_input(
        "MST người bán",
        value=seller.get("tax", ""),
        key=f"seller_tax_{selected_key}",
    )
    seller_tel = c4.text_input(
        "Điện thoại",
        value=seller.get("tel", ""),
        key=f"seller_tel_{selected_key}",
    )

    seller_address = st.text_input(
        "Địa chỉ người bán",
        value=seller.get("address", ""),
        key=f"seller_address_{selected_key}",
    )
    seller_email = st.text_input(
        "Email",
        value=seller.get("email", ""),
        key=f"seller_email_{selected_key}",
    )

    c5, c6 = st.columns(2)
    seller_account = c5.text_input(
        "Số tài khoản",
        value=seller.get("account", ""),
        key=f"seller_account_{selected_key}",
    )
    seller_bank = c6.text_input(
        "Ngân hàng",
        value=seller.get("bank", ""),
        key=f"seller_bank_{selected_key}",
    )

    # Cập nhật trực tiếp vào hóa đơn đang chọn ngay khi người dùng chỉnh sửa
    inv["customer_code"] = customer_code.strip()
    inv["quote_date_str"] = quote_date_str.strip()
    seller["name"] = seller_name.strip()
    seller["tax"] = seller_tax.strip()
    seller["address"] = seller_address.strip()
    seller["tel"] = seller_tel.strip()
    seller["email"] = seller_email.strip()
    seller["account"] = seller_account.strip()
    seller["bank"] = seller_bank.strip()

    if st.button("💾 Lưu cấu hình người bán (theo MST)", use_container_width=True):
        if not seller["tax"]:
            st.warning("Cần có Mã số thuế người bán để lưu cấu hình.")
        else:
            st.session_state.sellers_cfg[seller["tax"]] = dict(seller)
            save_sellers_config(st.session_state.sellers_cfg)
            st.success(f"Đã lưu cấu hình người bán theo MST `{seller['tax']}`.")

    with st.expander(f"Chi tiết hàng hóa ({len(inv['items'])} dòng)"):
        if inv["items"]:
            st.dataframe(pd.DataFrame(inv["items"]), use_container_width=True, hide_index=True)
        else:
            st.warning("Không trích xuất được danh sách hàng hóa từ PDF này.")

# ---------------------------------------------------------
# 3. Chọn loại chứng từ & Xuất file / Tải về
# ---------------------------------------------------------
with col_right:
    st.subheader("3. Xuất chứng từ & Tải về")
    exp_bg = st.checkbox("Báo giá (Excel)", value=True)
    exp_bbbg = st.checkbox("Biên bản bàn giao (Excel)", value=True)
    exp_dntt = st.checkbox("Đề nghị thanh toán (Word)", value=True)

    if st.button("🚀 Xuất tất cả chứng từ", type="primary", use_container_width=True):
        if not any([exp_bg, exp_bbbg, exp_dntt]):
            st.warning("Vui lòng tích chọn ít nhất 1 loại chứng từ cần xuất.")
        else:
            out_dir = get_temp_output_dir()
            generated = []
            errors = []

            for _, item_inv in invoices_list:
                code = item_inv.get("customer_code") or make_short_code(item_inv["buyer_name"])
                inv_no = item_inv["invoice_no"] or "NO_NUM"
                try:
                    if exp_bg or exp_bbbg:
                        xlsx_name = f"TH - {code} - BBGH_BG - HD {inv_no}.xlsx"
                        out_xlsx = os.path.join(out_dir, xlsx_name)
                        generate_excel_docs(item_inv, out_xlsx, export_bg=exp_bg, export_bbbg=exp_bbbg)
                        with open(out_xlsx, "rb") as f:
                            generated.append({
                                "filename": xlsx_name,
                                "data": f.read(),
                                "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            })
                    if exp_dntt:
                        docx_name = f"De nghi thanh toan HD {inv_no} ({code}).docx"
                        out_docx = os.path.join(out_dir, docx_name)
                        generate_dntt_doc(item_inv, out_docx)
                        with open(out_docx, "rb") as f:
                            generated.append({
                                "filename": docx_name,
                                "data": f.read(),
                                "mime": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            })
                except Exception as e:
                    errors.append(f"HĐ {inv_no}: {e}")

            st.session_state.generated_files = generated
            if generated:
                zip_buf = io.BytesIO()
                with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                    for gf in generated:
                        zf.writestr(gf["filename"], gf["data"])
                st.session_state.zip_bytes = zip_buf.getvalue()
            else:
                st.session_state.zip_bytes = None

            if errors:
                for err in errors:
                    st.error(err)
            if generated:
                st.success(f"Đã xuất thành công {len(generated)} file chứng từ!")

    if st.session_state.generated_files:
        st.markdown("---")
        if st.session_state.zip_bytes:
            st.download_button(
                label="📦 Tải tất cả (.zip)",
                data=st.session_state.zip_bytes,
                file_name="bo_chung_tu.zip",
                mime="application/zip",
                use_container_width=True,
                type="primary",
            )

        st.markdown("**Tải từng file lẻ:**")
        for idx, gf in enumerate(st.session_state.generated_files):
            st.download_button(
                label=f"⬇️ {gf['filename']}",
                data=gf["data"],
                file_name=gf["filename"],
                mime=gf["mime"],
                key=f"dl_{idx}_{gf['filename']}",
                use_container_width=True,
            )
