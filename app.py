import importlib
import io
import os
import tempfile
import zipfile

import pandas as pd
import streamlit as st

import doc_docx
import doc_excel
import doc_pdf
import doc_registry
import invoice_core
import vn_utils

# Tự động nạp lại các module nội bộ khi Streamlit Cloud hot-reload sau git pull
_LOCAL_MODS = (vn_utils, doc_excel, doc_docx, doc_pdf, invoice_core, doc_registry)
_prev_mtimes: dict[str, float] = getattr(st, "_local_mod_mtimes", {})
_cur_mtimes = {
    m.__name__: os.path.getmtime(m.__file__)
    for m in _LOCAL_MODS
    if getattr(m, "__file__", None) and os.path.exists(m.__file__)
}
_needs_reload = (
    not hasattr(invoice_core, "is_household_business")
    or not hasattr(invoice_core, "should_apply_vat")
    or any(_prev_mtimes.get(k) != v for k, v in _cur_mtimes.items() if k in _prev_mtimes)
)
if _needs_reload:
    for _m in _LOCAL_MODS:
        importlib.reload(_m)
setattr(st, "_local_mod_mtimes", _cur_mtimes)

from doc_registry import DOCUMENT_REGISTRY
from invoice_core import (
    extract_invoice,
    is_household_business,
    load_sellers_config,
    recompute_totals,
    save_sellers_config,
)

st.set_page_config(
    page_title="Xuất Bộ Chứng Từ Hóa Đơn",
    page_icon="📄",
    layout="wide",
)

# CSS nhẹ nhàng giúp thu gọn khoảng trắng trên/dưới và giữ giao diện sáng, thoáng
st.markdown(
    """
    <style>
      .block-container {
        padding-top: 3rem !important;
        padding-bottom: 1.5rem !important;
      }
      .app-header {
        margin-bottom: 0.65rem;
      }
      .app-title {
        font-size: 22px;
        font-weight: 600;
        line-height: 1.3;
        margin: 0 0 2px 0;
        color: inherit;
      }
      .app-subtitle {
        font-size: 13px;
        opacity: 0.72;
        margin: 0;
      }
      .section-label {
        font-size: 15px;
        font-weight: 600;
        margin: 0.25rem 0 0.4rem 0;
      }
      div[data-testid="stVerticalBlock"] > div {
        gap: 0.55rem;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


def _base_tmp_dir() -> str:
    return "/tmp" if os.name != "nt" else tempfile.gettempdir()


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

# ---------------------------------------------------------
# Header gọn nhẹ
# ---------------------------------------------------------
st.markdown(
    """
    <div class="app-header">
      <div class="app-title">📄 Xuất Bộ Chứng Từ Từ Hóa Đơn (XML / PDF)</div>
      <p class="app-subtitle">
        Đọc hóa đơn điện tử (.xml ưu tiên, hoặc .pdf) và xuất Báo giá, Biên bản bàn giao / Phiếu xuất kho, Đề nghị thanh toán chuẩn in A4.
      </p>
    </div>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------
# 1. Tải lên hóa đơn XML / PDF & Bảng tổng hợp
# ---------------------------------------------------------
uploaded_files = st.file_uploader(
    "1. Tải lên hóa đơn (.xml hoặc .pdf)",
    type=["xml", "pdf"],
    accept_multiple_files=True,
)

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

for existing_key in list(st.session_state.invoices_by_key.keys()):
    if existing_key not in current_keys:
        del st.session_state.invoices_by_key[existing_key]

invoices_list = list(st.session_state.invoices_by_key.items())

if not invoices_list:
    st.info("Vui lòng tải lên ít nhất 1 file hóa đơn `.xml` hoặc `.pdf` để bắt đầu.")
    st.stop()

summary_rows = [
    {
        "Nguồn": inv.get("source_type", "pdf").upper(),
        "File": inv.get("source_name", inv.get("pdf_path", "")),
        "Số HĐ": inv["invoice_no"],
        "Ngày": f"{inv['day']}/{inv['month']}/{inv['year']}",
        "Mã KH": inv["customer_code"],
        "Khách hàng": inv["buyer_name"],
        "Thuế GTGT": inv["vat_rate"] if inv.get("apply_vat") and inv.get("vat_rate") else "Không",
        "Tổng tiền (VNĐ)": inv["total_payment_str"],
        "SL dòng": len(inv["items"]),
    }
    for _, inv in invoices_list
]
st.dataframe(pd.DataFrame(summary_rows), use_container_width=True, hide_index=True)

# ---------------------------------------------------------
# 2. Vùng làm việc chính (2 cột gọn gàng)
# ---------------------------------------------------------
col_left, col_right = st.columns([1.25, 1], gap="medium")

with col_left:
    st.markdown('<div class="section-label">2. Thông tin hóa đơn & người bán</div>', unsafe_allow_html=True)

    options = {
        fkey: f"[{inv.get('source_type', 'pdf').upper()}] HĐ {inv['invoice_no'] or '?'} — {inv['buyer_name'] or inv['source_name']}"
        for fkey, inv in invoices_list
    }
    selected_key = st.selectbox(
        "Chọn hóa đơn",
        options=list(options.keys()),
        format_func=lambda k: options[k],
        label_visibility="collapsed",
    )
    inv = st.session_state.invoices_by_key[selected_key]
    seller = inv["seller"]

    c1, c2, c3, c4 = st.columns([0.9, 1.4, 1, 1])
    customer_code = c1.text_input("Mã KH", value=inv.get("customer_code", ""), key=f"customer_code_{selected_key}")
    quote_date_str = c2.text_input("Ngày báo giá", value=inv.get("quote_date_str", ""), key=f"quote_date_{selected_key}")
    quote_no = c3.text_input("Số BG", value=inv.get("quote_no", ""), key=f"quote_no_{selected_key}")
    dntt_no = c4.text_input("Số ĐNTT", value=inv.get("dntt_no", ""), key=f"dntt_no_{selected_key}")

    with st.expander("Thông tin người bán & cấu hình theo MST", expanded=True):
        seller_name = st.text_input("Tên người bán", value=seller.get("name", ""), key=f"seller_name_{selected_key}")
        s1, s2 = st.columns(2)
        seller_tax = s1.text_input("MST người bán", value=seller.get("tax", ""), key=f"seller_tax_{selected_key}")
        seller_tel = s2.text_input("Điện thoại", value=seller.get("tel", ""), key=f"seller_tel_{selected_key}")

        seller_address = st.text_input("Địa chỉ người bán", value=seller.get("address", ""), key=f"seller_address_{selected_key}")
        s3, s4 = st.columns(2)
        seller_email = s3.text_input("Email", value=seller.get("email", ""), key=f"seller_email_{selected_key}")
        seller_rep = s4.text_input("Đại diện bên bán", value=seller.get("rep", ""), key=f"seller_rep_{selected_key}")

        s5, s6 = st.columns(2)
        seller_account = s5.text_input("Số tài khoản", value=seller.get("account", ""), key=f"seller_account_{selected_key}")
        seller_bank = s6.text_input("Ngân hàng", value=seller.get("bank", ""), key=f"seller_bank_{selected_key}")

        if st.button("💾 Lưu cấu hình người bán theo MST", use_container_width=True):
            if not seller_tax.strip():
                st.warning("Cần có Mã số thuế người bán để lưu cấu hình.")
            else:
                st.session_state.sellers_cfg[seller_tax.strip()] = {
                    "name": seller_name.strip(),
                    "tax": seller_tax.strip(),
                    "address": seller_address.strip(),
                    "tel": seller_tel.strip(),
                    "email": seller_email.strip(),
                    "rep": seller_rep.strip(),
                    "account": seller_account.strip(),
                    "bank": seller_bank.strip(),
                }
                save_sellers_config(st.session_state.sellers_cfg)
                st.success(f"Đã lưu cấu hình người bán cho MST `{seller_tax.strip()}`.")

    with st.expander("Thông tin bổ sung (Khách hàng, Dự án, Xuất kho)", expanded=False):
        delivery_no = st.text_input("Số BBBG / Phiếu xuất kho", value=inv.get("delivery_no", ""), key=f"delivery_no_{selected_key}")
        cb1, cb2, cb3 = st.columns(3)
        buyer_contact = cb1.text_input("Người liên hệ KH", value=inv.get("buyer_contact", ""), key=f"b_contact_{selected_key}")
        buyer_tel = cb2.text_input("SĐT khách hàng", value=inv.get("buyer_tel", ""), key=f"b_tel_{selected_key}")
        buyer_email = cb3.text_input("Email khách hàng", value=inv.get("buyer_email", ""), key=f"b_email_{selected_key}")

        project_name = st.text_input("Tên dự án (Báo giá dịch vụ)", value=inv.get("project_name", ""), key=f"proj_name_{selected_key}")
        cp1, cp2 = st.columns(2)
        project_duration = cp1.text_input("Thời gian thực hiện", value=inv.get("project_duration", ""), key=f"proj_dur_{selected_key}")
        project_location = cp2.text_input("Địa điểm thực hiện", value=inv.get("project_location", ""), key=f"proj_loc_{selected_key}")

        export_reason = st.text_input("Lý do xuất kho (PXK)", value=inv.get("export_reason", ""), key=f"exp_reason_{selected_key}")
        cw1, cw2 = st.columns(2)
        warehouse_location = cw1.text_input("Xuất tại kho / Địa điểm", value=inv.get("warehouse_location", ""), key=f"wh_loc_{selected_key}")
        attached_docs = cw2.text_input("Chứng từ gốc kèm theo", value=inv.get("attached_docs", ""), key=f"att_docs_{selected_key}")

    with st.expander(f"Chi tiết hàng hóa / dịch vụ ({len(inv['items'])} dòng)", expanded=False):
        if inv["items"]:
            st.dataframe(pd.DataFrame(inv["items"]), use_container_width=True, hide_index=True)
        else:
            st.warning("Không trích xuất được danh sách hàng hóa từ file này.")

    # Đồng bộ trực tiếp mọi chỉnh sửa vào hóa đơn đang chọn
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

    # Tùy chỉnh bật/tắt Thuế GTGT cho từng hóa đơn (mặc định tắt với Hộ kinh doanh / hóa đơn không có thuế)
    is_hkd = is_household_business(seller["name"])
    cv1, cv2 = st.columns([1.2, 1])
    if is_hkd:
        cv1.checkbox("Áp dụng thuế GTGT trên báo giá", value=False, disabled=True, key=f"vat_hkd_{selected_key}")
        cv2.caption("Hộ kinh doanh — không tách thuế GTGT")
        new_apply_vat = False
        new_vat_rate = ""
    else:
        new_apply_vat = cv1.checkbox(
            "Áp dụng thuế GTGT trên báo giá",
            value=bool(inv.get("apply_vat", False)),
            key=f"apply_vat_{selected_key}",
        )
        if new_apply_vat:
            new_vat_rate = cv2.text_input(
                "Thuế suất GTGT",
                value=inv.get("vat_rate") or "8%",
                placeholder="vd: 8%, 10%",
                key=f"vat_rate_{selected_key}",
                label_visibility="collapsed",
            ).strip()
        else:
            new_vat_rate = ""

    prev_apply = bool(inv.get("apply_vat", False))
    prev_rate = (inv.get("vat_rate") or "").strip()
    if (new_apply_vat != prev_apply) or (new_vat_rate != prev_rate):
        inv["apply_vat"] = new_apply_vat
        inv["vat_rate"] = new_vat_rate
        recompute_totals(inv, force_recalc=True)

# ---------------------------------------------------------
# 3. Chọn loại chứng từ & Xuất file (Registry độc lập)
# ---------------------------------------------------------
with col_right:
    st.markdown('<div class="section-label">3. Chọn chứng từ & Định dạng xuất</div>', unsafe_allow_html=True)

    selected_configs: list[tuple[str, dict]] = []

    for doc_key, spec in DOCUMENT_REGISTRY.items():
        with st.container(border=True):
            enabled = st.checkbox(f"**{spec.title}**", value=spec.default_enabled, key=f"en_{doc_key}")
            if not enabled:
                continue

            opts: dict = {}
            if len(spec.variants) > 1:
                variant_labels = [lbl for _, lbl in spec.variants]
                label_to_id = {lbl: vid for vid, lbl in spec.variants}
                chosen_lbl = st.radio(
                    f"Mẫu {spec.title}",
                    options=variant_labels,
                    horizontal=(doc_key == "bao_gia"),
                    key=f"var_{doc_key}",
                    label_visibility="collapsed",
                )
                opts["variant"] = label_to_id[chosen_lbl]
            else:
                opts["variant"] = spec.variants[0][0]

            opts["format"] = st.radio(
                f"Định dạng {spec.title}",
                options=list(spec.formats),
                horizontal=True,
                key=f"fmt_{doc_key}",
                label_visibility="collapsed",
            )

            # Tùy chọn mở rộng đặt gọn theo từng loại chứng từ
            if doc_key == "bao_gia" and opts["variant"] == "goods":
                opts["include_spec"] = st.checkbox("Hiện cột Quy cách / Ghi chú", value=True, key="opt_bg_spec")
            elif doc_key == "bbbg" and opts["variant"] == "pxk":
                opts["show_prices"] = st.checkbox("Hiện cột Đơn giá & Thành tiền", value=True, key="opt_pxk_price")
            elif doc_key == "dntt":
                opts["include_customer_sign"] = st.checkbox("Thêm cột Xác nhận của khách hàng", value=False, key="opt_dntt_sign")

            selected_configs.append((doc_key, opts))

    if st.button("🚀 Tạo file tải về", type="primary", use_container_width=True):
        if not selected_configs:
            st.warning("Vui lòng tích chọn ít nhất 1 loại chứng từ cần xuất.")
        else:
            generated = []
            errors = []

            # Sinh file vào thư mục tạm /tmp và tự động dọn sạch ngay sau khi đóng gói xong
            with tempfile.TemporaryDirectory(prefix="bo_chung_tu_", dir=_base_tmp_dir()) as tmp_dir:
                for _, item_inv in invoices_list:
                    inv_no = item_inv.get("invoice_no") or "?"
                    for doc_key, opts in selected_configs:
                        spec = DOCUMENT_REGISTRY[doc_key]
                        try:
                            docs = spec.builder(item_inv, tmp_dir, opts)
                            generated.extend(docs)
                        except Exception as e:
                            errors.append(f"{spec.title} (HĐ {inv_no}): {e}")

            st.session_state.generated_files = generated
            if generated:
                zip_buf = io.BytesIO()
                with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                    for gf in generated:
                        zf.writestr(gf.filename, gf.data)
                st.session_state.zip_bytes = zip_buf.getvalue()
            else:
                st.session_state.zip_bytes = None

            for err in errors:
                st.error(err)
            if generated:
                st.success(f"Đã tạo xong {len(generated)} file chứng từ!")

    if st.session_state.generated_files:
        if st.session_state.zip_bytes:
            st.download_button(
                label="📦 Tải trọn bộ (.zip)",
                data=st.session_state.zip_bytes,
                file_name="bo_chung_tu.zip",
                mime="application/zip",
                use_container_width=True,
                type="primary",
            )
        with st.expander(f"Tải từng file lẻ ({len(st.session_state.generated_files)} file)", expanded=True):
            for idx, gf in enumerate(st.session_state.generated_files):
                st.download_button(
                    label=f"⬇️ {gf.filename}",
                    data=gf.data,
                    file_name=gf.filename,
                    mime=gf.mime,
                    key=f"dl_{idx}_{gf.filename}",
                    use_container_width=True,
                )
