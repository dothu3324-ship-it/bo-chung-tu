import io
import os
import tempfile
import zipfile

import pandas as pd
import streamlit as st

from invoice_core import (
    extract_invoice,
    generate_delivery_excel,
    generate_delivery_pdf,
    generate_dntt_docx,
    generate_dntt_pdf,
    generate_quote_excel,
    generate_quote_pdf,
    load_sellers_config,
    make_short_code,
    save_sellers_config,
)

st.set_page_config(
    page_title="Xuất Bộ Chứng Từ Từ Hóa Đơn (XML / PDF)",
    page_icon="📄",
    layout="wide",
)

MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MIME_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
MIME_PDF = "application/pdf"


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


def _safe_filename_part(text: str, fallback: str = "KH") -> str:
    cleaned = "".join(ch for ch in (text or "").strip() if ch not in r'\/:*?"<>|')
    return cleaned or fallback


init_state()

st.title("📄 Xuất Bộ Chứng Từ Từ Hóa Đơn (XML / PDF)")
st.caption(
    "Đọc hóa đơn điện tử (.xml ưu tiên, hoặc .pdf) và dựng mới 100% Báo giá, "
    "Biên bản bàn giao / Phiếu xuất kho, Đề nghị thanh toán chuẩn in A4 (Arial 10pt)."
)

# ---------------------------------------------------------
# 1. Tải lên hóa đơn XML / PDF & Bảng tổng hợp
# ---------------------------------------------------------
st.subheader("1. Tải lên hóa đơn (.xml hoặc .pdf)")
uploaded_files = st.file_uploader(
    "Chọn một hoặc nhiều file hóa đơn (ưu tiên .xml để đọc chính xác tuyệt đối)",
    type=["xml", "pdf"],
    accept_multiple_files=True,
)

# Sắp xếp ưu tiên .xml trước .pdf
if uploaded_files:
    uploaded_files = sorted(uploaded_files, key=lambda f: (0 if f.name.lower().endswith(".xml") else 1, f.name))

current_keys = []
if uploaded_files:
    for uf in uploaded_files:
        fkey = f"{uf.name}_{uf.size}"
        current_keys.append(fkey)
        if fkey not in st.session_state.invoices_by_key:
            try:
                buf = io.BytesIO(uf.getvalue())
                buf.name = uf.name
                inv = extract_invoice(buf, filename=uf.name)
                tax = inv["seller"].get("tax", "")
                if tax and tax in st.session_state.sellers_cfg:
                    cfg_seller = st.session_state.sellers_cfg[tax]
                    for k in ("name", "address", "tel", "email", "account", "bank", "rep"):
                        val = (cfg_seller.get(k) or "").strip()
                        if val and not inv["seller"].get(k):
                            inv["seller"][k] = val
                st.session_state.invoices_by_key[fkey] = inv
            except Exception as e:
                st.error(f"Không đọc được file `{uf.name}`: {e}")

# Xóa các file đã bị gỡ khỏi uploader
for existing_key in list(st.session_state.invoices_by_key.keys()):
    if existing_key not in current_keys:
        del st.session_state.invoices_by_key[existing_key]

invoices_list = list(st.session_state.invoices_by_key.items())

if not invoices_list:
    st.info("Vui lòng tải lên ít nhất 1 file hóa đơn `.xml` hoặc `.pdf` để bắt đầu.")
    st.stop()

summary_rows = []
for _, inv in invoices_list:
    summary_rows.append({
        "Nguồn": inv.get("source_type", "pdf").upper(),
        "Tên file": inv.get("source_name", inv.get("pdf_path", "")),
        "Số HĐ": inv["invoice_no"],
        "Ngày HĐ": f"{inv['day']}/{inv['month']}/{inv['year']}",
        "Mã KH": inv["customer_code"],
        "Khách hàng": inv["buyer_name"],
        "Người bán": inv["seller"].get("name", ""),
        "Tổng tiền (VNĐ)": inv["total_payment_str"],
        "Số dòng hàng": len(inv["items"]),
    })

st.dataframe(pd.DataFrame(summary_rows), use_container_width=True, hide_index=True)

# ---------------------------------------------------------
# 2. Thông tin người bán & chứng từ (đồng bộ trực tiếp)
# ---------------------------------------------------------
st.divider()
col_left, col_right = st.columns([1.25, 1], gap="large")

with col_left:
    st.subheader("2. Thông tin người bán & chứng từ")
    options = {
        fkey: f"[{inv.get('source_type', 'pdf').upper()}] HĐ {inv['invoice_no'] or '?'} - {inv['buyer_name'] or inv['source_name']}"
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
    customer_code = c1.text_input("Mã KH", value=inv.get("customer_code", ""), key=f"customer_code_{selected_key}")
    quote_date_str = c2.text_input("Ngày báo giá", value=inv.get("quote_date_str", ""), key=f"quote_date_{selected_key}")

    c_no1, c_no2, c_no3 = st.columns(3)
    quote_no = c_no1.text_input("Số báo giá", value=inv.get("quote_no", ""), key=f"quote_no_{selected_key}")
    delivery_no = c_no2.text_input("Số BBBG / PXK", value=inv.get("delivery_no", ""), key=f"delivery_no_{selected_key}")
    dntt_no = c_no3.text_input("Số ĐNTT", value=inv.get("dntt_no", ""), key=f"dntt_no_{selected_key}")

    st.markdown("**Thông tin người bán (để trống sẽ tự động ẩn dòng):**")
    seller_name = st.text_input("Tên người bán", value=seller.get("name", ""), key=f"seller_name_{selected_key}")
    c3, c4 = st.columns(2)
    seller_tax = c3.text_input("MST người bán", value=seller.get("tax", ""), key=f"seller_tax_{selected_key}")
    seller_tel = c4.text_input("Điện thoại", value=seller.get("tel", ""), key=f"seller_tel_{selected_key}")

    seller_address = st.text_input("Địa chỉ người bán", value=seller.get("address", ""), key=f"seller_address_{selected_key}")
    c5, c6 = st.columns(2)
    seller_email = c5.text_input("Email", value=seller.get("email", ""), key=f"seller_email_{selected_key}")
    seller_rep = c6.text_input("Đại diện bên bán", value=seller.get("rep", ""), key=f"seller_rep_{selected_key}")

    c7, c8 = st.columns(2)
    seller_account = c7.text_input("Số tài khoản", value=seller.get("account", ""), key=f"seller_account_{selected_key}")
    seller_bank = c8.text_input("Ngân hàng", value=seller.get("bank", ""), key=f"seller_bank_{selected_key}")

    with st.expander("Thông tin khách hàng (liên hệ bổ sung)", expanded=False):
        cb1, cb2, cb3 = st.columns(3)
        buyer_contact = cb1.text_input("Người liên hệ / Đại diện", value=inv.get("buyer_contact", ""), key=f"b_contact_{selected_key}")
        buyer_tel = cb2.text_input("SĐT khách hàng", value=inv.get("buyer_tel", ""), key=f"b_tel_{selected_key}")
        buyer_email = cb3.text_input("Email khách hàng", value=inv.get("buyer_email", ""), key=f"b_email_{selected_key}")

    with st.expander("Thông tin dự án (dùng cho Báo giá dịch vụ)", expanded=False):
        project_name = st.text_input("Tên dự án / Yêu cầu", value=inv.get("project_name", ""), key=f"proj_name_{selected_key}")
        cp1, cp2 = st.columns(2)
        project_duration = cp1.text_input("Thời gian thực hiện", value=inv.get("project_duration", ""), key=f"proj_dur_{selected_key}")
        project_location = cp2.text_input("Địa điểm thực hiện", value=inv.get("project_location", ""), key=f"proj_loc_{selected_key}")

    with st.expander("Thông tin xuất kho (dùng cho BBGN kiêm Phiếu xuất kho)", expanded=False):
        export_reason = st.text_input("Lý do xuất kho", value=inv.get("export_reason", ""), key=f"exp_reason_{selected_key}")
        cw1, cw2 = st.columns(2)
        warehouse_location = cw1.text_input("Xuất tại kho / Địa điểm", value=inv.get("warehouse_location", ""), key=f"wh_loc_{selected_key}")
        attached_docs = cw2.text_input("Chứng từ gốc kèm theo", value=inv.get("attached_docs", ""), key=f"att_docs_{selected_key}")

    # Cập nhật trực tiếp vào hóa đơn đang chọn ngay trước khi xuất file
    inv["customer_code"] = customer_code.strip()
    inv["quote_date_str"] = quote_date_str.strip()
    inv["quote_no"] = quote_no.strip()
    inv["delivery_no"] = delivery_no.strip()
    inv["pxk_no"] = delivery_no.strip()
    inv["dntt_no"] = dntt_no.strip()
    inv["buyer_contact"] = buyer_contact.strip()
    inv["buyer_tel"] = buyer_tel.strip()
    inv["buyer_email"] = buyer_email.strip()
    inv["project_name"] = project_name.strip()
    inv["project_duration"] = project_duration.strip()
    inv["project_location"] = project_location.strip()
    inv["export_reason"] = export_reason.strip()
    inv["warehouse_location"] = warehouse_location.strip()
    inv["attached_docs"] = attached_docs.strip()

    seller["name"] = seller_name.strip()
    seller["tax"] = seller_tax.strip()
    seller["address"] = seller_address.strip()
    seller["tel"] = seller_tel.strip()
    seller["email"] = seller_email.strip()
    seller["rep"] = seller_rep.strip()
    seller["account"] = seller_account.strip()
    seller["bank"] = seller_bank.strip()

    if st.button("💾 Lưu cấu hình người bán (theo MST)", use_container_width=True):
        if not seller["tax"]:
            st.warning("Cần có Mã số thuế người bán để lưu cấu hình.")
        else:
            st.session_state.sellers_cfg[seller["tax"]] = dict(seller)
            save_sellers_config(st.session_state.sellers_cfg)
            st.success(f"Đã lưu cấu hình người bán theo MST `{seller['tax']}`.")

    with st.expander(f"Chi tiết hàng hóa / dịch vụ ({len(inv['items'])} dòng)"):
        if inv["items"]:
            st.dataframe(pd.DataFrame(inv["items"]), use_container_width=True, hide_index=True)
        else:
            st.warning("Không trích xuất được danh sách hàng hóa từ file này.")

# ---------------------------------------------------------
# 3. Tùy chọn loại chứng từ, định dạng & Tải về
# ---------------------------------------------------------
with col_right:
    st.subheader("3. Tùy chọn & Xuất chứng từ")

    # A. Báo giá
    with st.container(border=True):
        exp_quote = st.checkbox("**A. Báo giá**", value=True)
        if exp_quote:
            quote_variant_label = st.radio(
                "Loại mẫu Báo giá:",
                options=["Báo giá hàng hóa", "Báo giá dịch vụ"],
                horizontal=True,
                key="quote_variant",
            )
            quote_fmt = st.radio(
                "Định dạng Báo giá:",
                options=["Excel (.xlsx)", "PDF (.pdf)", "Cả hai"],
                horizontal=True,
                key="quote_fmt",
            )
            include_spec = True
            if quote_variant_label == "Báo giá hàng hóa":
                include_spec = st.checkbox("Hiển thị cột Quy cách / Ghi chú", value=True, key="quote_spec")

    # B. Biên bản bàn giao
    with st.container(border=True):
        exp_delivery = st.checkbox("**B. Biên bản bàn giao**", value=True)
        if exp_delivery:
            delivery_variant_label = st.radio(
                "Loại mẫu Biên bản bàn giao:",
                options=["Biên bản bàn giao cơ bản", "Biên bản giao nhận kiêm phiếu xuất kho"],
                horizontal=False,
                key="delivery_variant",
            )
            delivery_fmt = st.radio(
                "Định dạng Biên bản bàn giao:",
                options=["Excel (.xlsx)", "PDF (.pdf)", "Cả hai"],
                horizontal=True,
                key="delivery_fmt",
            )
            pxk_show_prices = True
            if delivery_variant_label == "Biên bản giao nhận kiêm phiếu xuất kho":
                pxk_show_prices = st.checkbox("Hiển thị cột Đơn giá & Thành tiền", value=True, key="pxk_prices")

    # C. Đề nghị thanh toán
    with st.container(border=True):
        exp_dntt = st.checkbox("**C. Đề nghị thanh toán**", value=True)
        if exp_dntt:
            dntt_fmt = st.radio(
                "Định dạng Đề nghị thanh toán:",
                options=["Word (.docx)", "PDF (.pdf)", "Cả hai"],
                horizontal=True,
                key="dntt_fmt",
            )
            dntt_cust_sign = st.checkbox("Thêm cột Xác nhận của khách hàng", value=False, key="dntt_cust_sign")

    if st.button("🚀 Tạo file tải về", type="primary", use_container_width=True):
        if not any([exp_quote, exp_delivery, exp_dntt]):
            st.warning("Vui lòng tích chọn ít nhất 1 loại chứng từ cần xuất.")
        else:
            out_dir = get_temp_output_dir()
            generated = []
            errors = []

            q_variant = "service" if (exp_quote and quote_variant_label == "Báo giá dịch vụ") else "goods"
            d_variant = "pxk" if (exp_delivery and delivery_variant_label == "Biên bản giao nhận kiêm phiếu xuất kho") else "basic"

            for _, item_inv in invoices_list:
                code = _safe_filename_part(item_inv.get("customer_code") or make_short_code(item_inv["buyer_name"]))
                inv_no = _safe_filename_part(item_inv.get("invoice_no", ""), fallback="NO_NUM")

                try:
                    # A. Báo giá
                    if exp_quote:
                        q_prefix = "Bao_Gia_Dich_Vu" if q_variant == "service" else "Bao_Gia"
                        if quote_fmt in ("Excel (.xlsx)", "Cả hai"):
                            fname = f"{q_prefix}_{code}_HD_{inv_no}.xlsx"
                            fpath = os.path.join(out_dir, fname)
                            generate_quote_excel(item_inv, fpath, variant=q_variant, include_spec=include_spec)
                            with open(fpath, "rb") as f:
                                generated.append({"filename": fname, "data": f.read(), "mime": MIME_XLSX})
                        if quote_fmt in ("PDF (.pdf)", "Cả hai"):
                            fname = f"{q_prefix}_{code}_HD_{inv_no}.pdf"
                            fpath = os.path.join(out_dir, fname)
                            generate_quote_pdf(item_inv, fpath, variant=q_variant, include_spec=include_spec)
                            with open(fpath, "rb") as f:
                                generated.append({"filename": fname, "data": f.read(), "mime": MIME_PDF})

                    # B. Biên bản bàn giao
                    if exp_delivery:
                        d_prefix = "BBGN_PXK" if d_variant == "pxk" else "BBBG"
                        if delivery_fmt in ("Excel (.xlsx)", "Cả hai"):
                            fname = f"{d_prefix}_{code}_HD_{inv_no}.xlsx"
                            fpath = os.path.join(out_dir, fname)
                            generate_delivery_excel(item_inv, fpath, variant=d_variant, show_prices=pxk_show_prices)
                            with open(fpath, "rb") as f:
                                generated.append({"filename": fname, "data": f.read(), "mime": MIME_XLSX})
                        if delivery_fmt in ("PDF (.pdf)", "Cả hai"):
                            fname = f"{d_prefix}_{code}_HD_{inv_no}.pdf"
                            fpath = os.path.join(out_dir, fname)
                            generate_delivery_pdf(item_inv, fpath, variant=d_variant, show_prices=pxk_show_prices)
                            with open(fpath, "rb") as f:
                                generated.append({"filename": fname, "data": f.read(), "mime": MIME_PDF})

                    # C. Đề nghị thanh toán
                    if exp_dntt:
                        if dntt_fmt in ("Word (.docx)", "Cả hai"):
                            fname = f"De_nghi_thanh_toan_{code}_HD_{inv_no}.docx"
                            fpath = os.path.join(out_dir, fname)
                            generate_dntt_docx(item_inv, fpath, include_customer_sign=dntt_cust_sign)
                            with open(fpath, "rb") as f:
                                generated.append({"filename": fname, "data": f.read(), "mime": MIME_DOCX})
                        if dntt_fmt in ("PDF (.pdf)", "Cả hai"):
                            fname = f"De_nghi_thanh_toan_{code}_HD_{inv_no}.pdf"
                            fpath = os.path.join(out_dir, fname)
                            generate_dntt_pdf(item_inv, fpath, include_customer_sign=dntt_cust_sign)
                            with open(fpath, "rb") as f:
                                generated.append({"filename": fname, "data": f.read(), "mime": MIME_PDF})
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

            for err in errors:
                st.error(err)
            if generated:
                st.success(f"Đã xuất thành công {len(generated)} file chứng từ!")

    if st.session_state.generated_files:
        st.markdown("---")
        if st.session_state.zip_bytes:
            st.download_button(
                label="📦 Tải trọn bộ (.zip)",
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
