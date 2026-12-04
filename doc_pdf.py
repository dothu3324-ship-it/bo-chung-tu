"""Dựng mới 100% file PDF (.pdf) Báo giá, Biên bản bàn giao & Đề nghị thanh toán bằng ReportLab.

Sử dụng bộ font Arimo (mã nguồn mở tương thích chuẩn kích thước Arial, hỗ trợ đầy đủ tiếng Việt Unicode)
đóng gói sẵn trong thư mục `fonts/` để chạy ổn định trên cả Windows và Linux (Streamlit Cloud).
"""
from __future__ import annotations

import os
from datetime import date
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.pdfmetrics import registerFontFamily
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    HRFlowable,
    KeepTogether,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from vn_utils import (
    date_line,
    fmt_date,
    format_vn_number,
    normalize_number,
    number_to_vietnamese_words,
    parse_vat_rate,
    round_half_up,
    vat_label,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FONTS_DIR = os.path.join(BASE_DIR, "fonts")

FONT_REG = "Arimo"
FONT_BOLD = "Arimo-Bold"
FONT_ITAL = "Arimo-Italic"
FONT_BI = "Arimo-BoldItalic"

BORDER_COLOR = colors.HexColor("#333333")
BLACK = colors.black

_FONTS_READY = False


def _ensure_fonts():
    global _FONTS_READY
    if _FONTS_READY:
        return
    mapping = {
        FONT_REG: os.path.join(FONTS_DIR, "Arimo-Regular.ttf"),
        FONT_BOLD: os.path.join(FONTS_DIR, "Arimo-Bold.ttf"),
        FONT_ITAL: os.path.join(FONTS_DIR, "Arimo-Italic.ttf"),
        FONT_BI: os.path.join(FONTS_DIR, "Arimo-BoldItalic.ttf"),
    }
    for name, path in mapping.items():
        if not os.path.exists(path):
            raise FileNotFoundError(f"Thiếu file font tiếng Việt: {path}")
        pdfmetrics.registerFont(TTFont(name, path))
    registerFontFamily(
        FONT_REG,
        normal=FONT_REG,
        bold=FONT_BOLD,
        italic=FONT_ITAL,
        boldItalic=FONT_BI,
    )
    _FONTS_READY = True


def _esc(text) -> str:
    return escape("" if text is None else str(text))


def _styles() -> dict[str, ParagraphStyle]:
    _ensure_fonts()
    return {
        "normal": ParagraphStyle("normal", fontName=FONT_REG, fontSize=10, leading=13.5, textColor=BLACK, alignment=TA_LEFT),
        "normal_c": ParagraphStyle("normal_c", fontName=FONT_REG, fontSize=10, leading=13.5, textColor=BLACK, alignment=TA_CENTER),
        "normal_r": ParagraphStyle("normal_r", fontName=FONT_REG, fontSize=10, leading=13.5, textColor=BLACK, alignment=TA_RIGHT),
        "bold": ParagraphStyle("bold", fontName=FONT_BOLD, fontSize=10, leading=13.5, textColor=BLACK, alignment=TA_LEFT),
        "bold_c": ParagraphStyle("bold_c", fontName=FONT_BOLD, fontSize=10, leading=13.5, textColor=BLACK, alignment=TA_CENTER),
        "bold_r": ParagraphStyle("bold_r", fontName=FONT_BOLD, fontSize=10, leading=13.5, textColor=BLACK, alignment=TA_RIGHT),
        "italic": ParagraphStyle("italic", fontName=FONT_ITAL, fontSize=10, leading=13.5, textColor=BLACK, alignment=TA_LEFT),
        "italic_c": ParagraphStyle("italic_c", fontName=FONT_ITAL, fontSize=10, leading=13.5, textColor=BLACK, alignment=TA_CENTER),
        "italic_r": ParagraphStyle("italic_r", fontName=FONT_ITAL, fontSize=10, leading=13.5, textColor=BLACK, alignment=TA_RIGHT),
        "note_c": ParagraphStyle("note_c", fontName=FONT_ITAL, fontSize=9, leading=12, textColor=BLACK, alignment=TA_CENTER),
        "company": ParagraphStyle("company", fontName=FONT_BOLD, fontSize=11, leading=14.5, textColor=BLACK, alignment=TA_LEFT),
        "title": ParagraphStyle("title", fontName=FONT_BOLD, fontSize=14, leading=18, textColor=BLACK, alignment=TA_CENTER),
        "th": ParagraphStyle("th", fontName=FONT_BOLD, fontSize=9.5, leading=12.5, textColor=BLACK, alignment=TA_CENTER),
        "td_l": ParagraphStyle("td_l", fontName=FONT_REG, fontSize=9.5, leading=12.5, textColor=BLACK, alignment=TA_LEFT),
        "td_c": ParagraphStyle("td_c", fontName=FONT_REG, fontSize=9.5, leading=12.5, textColor=BLACK, alignment=TA_CENTER),
        "td_r": ParagraphStyle("td_r", fontName=FONT_REG, fontSize=9.5, leading=12.5, textColor=BLACK, alignment=TA_RIGHT),
        "td_rb": ParagraphStyle("td_rb", fontName=FONT_BOLD, fontSize=9.5, leading=12.5, textColor=BLACK, alignment=TA_RIGHT),
    }


def _grid_table_style() -> TableStyle:
    """Style bảng tối giản: nền trắng, viền mảnh #333333, padding gọn."""
    return TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, BORDER_COLOR),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ])


def _plain_table_style() -> TableStyle:
    return TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 1),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
    ])


def _join_non_empty(parts: list[tuple[str, str]], sep: str = "   |   ") -> str:
    return sep.join(f"{label}: {val.strip()}" for label, val in parts if (val or "").strip())


def _get_invoice_date_obj(data: dict) -> date:
    d = data.get("invoice_date")
    if isinstance(d, date):
        return d
    return date(int(data.get("year", 2026)), int(data.get("month", 1)), int(data.get("day", 1)))


def _build_doc(output_pdf: str, margin_lr_cm: float = 1.5, margin_tb_cm: float = 1.5) -> SimpleDocTemplate:
    return SimpleDocTemplate(
        output_pdf,
        pagesize=A4,
        leftMargin=margin_lr_cm * cm,
        rightMargin=margin_lr_cm * cm,
        topMargin=margin_tb_cm * cm,
        bottomMargin=margin_tb_cm * cm,
    )


# ============================================================================
# A. BÁO GIÁ PDF (Hàng hóa & Dịch vụ)
# ============================================================================
def generate_quote_pdf(
    data: dict,
    output_pdf: str,
    variant: str = "goods",
    include_spec: bool = True,
):
    st = _styles()
    doc = _build_doc(output_pdf, margin_lr_cm=1.5, margin_tb_cm=1.5)
    story = []
    is_service = variant == "service"
    use_spec_col = True if is_service else bool(include_spec)

    seller = data.get("seller") or {}
    s_name = (seller.get("name") or "").strip()
    s_tax = (seller.get("tax") or "").strip()
    s_addr = (seller.get("address") or "").strip()

    # 1. Header người bán (ẩn dòng trống)
    if s_name:
        story.append(Paragraph(_esc(s_name.upper()), st["company"]))
    if s_tax:
        story.append(Paragraph(f"<b>MST:</b> {_esc(s_tax)}", st["normal"]))
    if s_addr:
        story.append(Paragraph(f"<b>Địa chỉ:</b> {_esc(s_addr)}", st["normal"]))
    contact_line = _join_non_empty([("Điện thoại", seller.get("tel", "")), ("Email", seller.get("email", ""))])
    if contact_line:
        story.append(Paragraph(_esc(contact_line), st["normal"]))
    if story:
        story.append(Spacer(1, 3))
        story.append(HRFlowable(width="100%", thickness=0.6, color=BORDER_COLOR))
    story.append(Spacer(1, 8))

    # 2. Tiêu đề + Số & Ngày báo giá
    story.append(Paragraph("BẢNG BÁO GIÁ DỊCH VỤ" if is_service else "BẢNG BÁO GIÁ", st["title"]))
    meta_parts = []
    if (data.get("quote_no") or "").strip():
        meta_parts.append(f"Số: {data['quote_no'].strip()}")
    if (data.get("quote_date_str") or "").strip():
        meta_parts.append(data["quote_date_str"].strip())
    if meta_parts:
        story.append(Paragraph(_esc("   —   ".join(meta_parts)), st["italic_c"]))
    story.append(Spacer(1, 8))

    # 3. Thông tin khách hàng (ẩn dòng trống)
    b_name = (data.get("buyer_name") or "").strip()
    if b_name:
        story.append(Paragraph(f"<b>Kính gửi: {_esc(b_name)}</b>", st["normal"]))
    if (data.get("buyer_address") or "").strip():
        story.append(Paragraph(f"Địa chỉ: {_esc(data['buyer_address'].strip())}", st["normal"]))
    if (data.get("buyer_tax") or "").strip():
        story.append(Paragraph(f"Mã số thuế: {_esc(data['buyer_tax'].strip())}", st["normal"]))
    b_contact = _join_non_empty([
        ("Người liên hệ", data.get("buyer_contact", "")),
        ("Điện thoại", data.get("buyer_tel", "")),
        ("Email", data.get("buyer_email", "")),
    ])
    if b_contact:
        story.append(Paragraph(_esc(b_contact), st["normal"]))

    # 3b. Khối Thông tin dự án (chỉ Báo giá dịch vụ, ẩn nếu trống)
    if is_service:
        proj_rows = [
            ("Tên dự án / Yêu cầu", (data.get("project_name") or "").strip()),
            ("Thời gian thực hiện", (data.get("project_duration") or "").strip()),
            ("Địa điểm thực hiện", (data.get("project_location") or "").strip()),
        ]
        proj_rows = [(lbl, val) for lbl, val in proj_rows if val]
        if proj_rows:
            story.append(Spacer(1, 5))
            story.append(Paragraph("<b>THÔNG TIN DỰ ÁN / NHU CẦU:</b>", st["normal"]))
            for lbl, val in proj_rows:
                story.append(Paragraph(f"- {_esc(lbl)}: {_esc(val)}", st["normal"]))

    story.append(Spacer(1, 5))
    intro = (
        f"Lời đầu tiên, {s_name or 'Công ty chúng tôi'} xin trân trọng cảm ơn sự quan tâm của Quý Công ty. "
        f"Chúng tôi xin gửi tới Quý Công ty bảng báo giá {'dịch vụ' if is_service else 'vật tư, hàng hóa'} với chi tiết như sau:"
    )
    story.append(Paragraph(_esc(intro), st["normal"]))
    story.append(Spacer(1, 6))

    # 4. Bảng chi tiết (tổng 18.0 cm)
    if use_spec_col:
        if is_service:
            headers = ["STT", "Hạng mục dịch vụ", "Phạm vi công việc", "ĐVT", "Khối lượng", "Đơn giá (VNĐ)", "Thành tiền (VNĐ)"]
        else:
            headers = ["STT", "Tên sản phẩm / Hàng hóa", "Quy cách / Ghi chú", "ĐVT", "Số lượng", "Đơn giá (VNĐ)", "Thành tiền (VNĐ)"]
        col_w = [1.0 * cm, 5.5 * cm, 2.8 * cm, 1.7 * cm, 1.8 * cm, 2.5 * cm, 2.7 * cm]
    else:
        headers = ["STT", "Tên sản phẩm / Hàng hóa", "ĐVT", "Số lượng", "Đơn giá (VNĐ)", "Thành tiền (VNĐ)"]
        col_w = [1.1 * cm, 8.1 * cm, 1.7 * cm, 1.8 * cm, 2.5 * cm, 2.8 * cm]

    rows = [[Paragraph(_esc(h), st["th"]) for h in headers]]
    items = data.get("items") or []
    calc_sub = 0
    for idx, item in enumerate(items, start=1):
        qty = normalize_number(item.get("qty", 0))
        price = normalize_number(item.get("price", 0))
        amt = normalize_number(item.get("amount", 0)) or round_half_up(qty * price)
        calc_sub += amt
        r_cells = [
            Paragraph(_esc(item.get("stt", idx)), st["td_c"]),
            Paragraph(_esc((item.get("name") or "").strip()), st["td_l"]),
        ]
        if use_spec_col:
            r_cells.append(Paragraph(_esc((item.get("spec") or "").strip()), st["td_l"]))
        r_cells += [
            Paragraph(_esc((item.get("unit") or "").strip()), st["td_c"]),
            Paragraph(_esc(format_vn_number(qty)), st["td_r"]),
            Paragraph(_esc(format_vn_number(price)), st["td_r"]),
            Paragraph(_esc(format_vn_number(amt)), st["td_r"]),
        ]
        rows.append(r_cells)

    # 5. Dòng tổng cuối bảng (chỉ hiển thị Thuế GTGT khi người bán là Công ty và có thuế suất > 0%)
    from invoice_core import should_apply_vat

    subtotal = normalize_number(data.get("subtotal", 0)) or calc_sub
    has_vat, rate, v_lbl = should_apply_vat(data)
    if has_vat and rate is not None:
        vat_amt = (
            normalize_number(data.get("vat_amount", 0))
            if data.get("vat_amount") not in (None, "")
            else round_half_up(subtotal * rate)
        )
        total_pay = normalize_number(data.get("total_payment", 0)) or round_half_up(subtotal + vat_amt)
        summary_rows = [
            ("Cộng tiền dịch vụ" if is_service else "Cộng tiền hàng", subtotal),
            (f"Thuế GTGT ({v_lbl})", vat_amt),
            ("TỔNG CỘNG THANH TOÁN", total_pay),
        ]
    else:
        total_pay = subtotal if subtotal else normalize_number(data.get("total_payment", 0))
        summary_rows = [
            ("Cộng tiền dịch vụ" if is_service else "Cộng tiền hàng", subtotal),
            ("TỔNG CỘNG THANH TOÁN", total_pay),
        ]

    ncols = len(headers)
    summary_start = len(rows)
    for lbl, val in summary_rows:
        s_row = [Paragraph(f"<b>{_esc(lbl)}</b>", st["td_rb"])] + [""] * (ncols - 2) + [Paragraph(_esc(format_vn_number(val)), st["td_rb"])]
        rows.append(s_row)

    tbl = Table(rows, colWidths=col_w, repeatRows=1)
    ts = _grid_table_style()
    for r_idx in range(summary_start, len(rows)):
        ts.add("SPAN", (0, r_idx), (ncols - 2, r_idx))
    tbl.setStyle(ts)
    story.append(tbl)
    story.append(Spacer(1, 5))

    amount_words = (data.get("amount_words") or "").strip() or number_to_vietnamese_words(total_pay)
    story.append(Paragraph(f"<b>Bằng chữ:</b> <i>{_esc(amount_words)}.</i>", st["normal"]))
    story.append(Spacer(1, 8))

    # 6. Điều khoản & Thông tin chuyển khoản (nếu có)
    story.append(Paragraph("<b>Điều khoản &amp; Ghi chú:</b>", st["normal"]))
    terms = [
        "- Báo giá có hiệu lực trong vòng 30 ngày kể từ ngày phát hành.",
        "- Hình thức thanh toán: Tiền mặt hoặc chuyển khoản.",
    ]
    if not is_service:
        terms.append("- Hàng hóa mới 100%, đúng chủng loại và tiêu chuẩn chất lượng.")

    s_acc = (seller.get("account") or "").strip()
    s_bank = (seller.get("bank") or "").strip()
    if s_acc or s_bank:
        bank_bits = []
        if s_name:
            bank_bits.append(f"Đơn vị thụ hưởng: {s_name}")
        if s_acc:
            bank_bits.append(f"STK: {s_acc}")
        if s_bank:
            bank_bits.append(f"Ngân hàng: {s_bank}")
        terms.append("- Thông tin chuyển khoản: " + " — ".join(bank_bits) + ".")

    for t in terms:
        story.append(Paragraph(_esc(t), st["normal"]))

    # 7. Chữ ký đại diện bên bán
    sig_parts = [Paragraph("<b>ĐẠI DIỆN BÊN BÁN</b>", st["bold_c"])]
    if s_name:
        sig_parts.append(Paragraph(f"<b>{_esc(s_name.upper())}</b>", st["bold_c"]))
    sig_parts.append(Paragraph("(Ký, ghi rõ họ tên và đóng dấu)", st["note_c"]))
    sig_tbl = Table([["", sig_parts]], colWidths=[9.5 * cm, 8.5 * cm])
    sig_tbl.setStyle(_plain_table_style())
    story.append(Spacer(1, 14))
    story.append(KeepTogether([sig_tbl]))

    doc.build(story)


# ============================================================================
# B. BIÊN BẢN BÀN GIAO PDF (Cơ bản & Kiêm phiếu xuất kho)
# ============================================================================
def generate_delivery_pdf(
    data: dict,
    output_pdf: str,
    variant: str = "basic",
    show_prices: bool = True,
):
    if variant == "pxk":
        _generate_pxk_pdf(data, output_pdf, show_prices=show_prices)
    else:
        _generate_bbbg_basic_pdf(data, output_pdf)


def _generate_bbbg_basic_pdf(data: dict, output_pdf: str):
    st = _styles()
    doc = _build_doc(output_pdf, margin_lr_cm=1.5, margin_tb_cm=1.5)
    story = []

    seller = data.get("seller") or {}
    inv_date = _get_invoice_date_obj(data)
    city = (data.get("city") or "Hải Phòng").strip()

    # 1. Quốc hiệu
    story.append(Paragraph("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", st["bold_c"]))
    story.append(Paragraph("<u>Độc lập - Tự do - Hạnh phúc</u>", st["bold_c"]))
    story.append(Spacer(1, 6))

    del_no = (data.get("delivery_no") or "").strip()
    d_line = date_line(city, inv_date)
    meta_tbl = Table(
        [[Paragraph(f"Số: {_esc(del_no)}" if del_no else "", st["normal"]), Paragraph(_esc(d_line), st["italic_r"])]],
        colWidths=[8.0 * cm, 10.0 * cm],
    )
    meta_tbl.setStyle(_plain_table_style())
    story.append(meta_tbl)
    story.append(Spacer(1, 8))

    # 2. Tiêu đề & Căn cứ
    story.append(Paragraph("BIÊN BẢN BÀN GIAO HÀNG HÓA", st["title"]))
    inv_no = (data.get("invoice_no") or "").strip()
    serial = (data.get("serial") or "").strip()
    basis_parts = []
    if inv_no:
        basis_parts.append(f"Hóa đơn số {inv_no}")
    if serial:
        basis_parts.append(f"ký hiệu {serial}")
    basis_parts.append(f"ngày {fmt_date(inv_date)}")
    story.append(Paragraph(_esc(f"Căn cứ {', '.join(basis_parts)};"), st["italic_c"]))
    story.append(Spacer(1, 8))

    # 3. Thông tin BÊN GIAO & BÊN NHẬN
    s_name = (seller.get("name") or "").strip()
    story.append(Paragraph(f"<b>BÊN GIAO (Bên bán): {_esc(s_name)}</b>", st["normal"]))
    for lbl, val in [
        ("Mã số thuế", seller.get("tax", "")),
        ("Địa chỉ", seller.get("address", "")),
        ("Điện thoại", seller.get("tel", "")),
        ("Đại diện", seller.get("rep", "")),
    ]:
        if (val or "").strip():
            story.append(Paragraph(f"{_esc(lbl)}: {_esc(val.strip())}", st["normal"]))

    story.append(Spacer(1, 5))

    b_name = (data.get("buyer_name") or "").strip()
    story.append(Paragraph(f"<b>BÊN NHẬN (Bên mua): {_esc(b_name)}</b>", st["normal"]))
    for lbl, val in [
        ("Mã số thuế", data.get("buyer_tax", "")),
        ("Địa chỉ", data.get("buyer_address", "")),
        ("Điện thoại", data.get("buyer_tel", "")),
        ("Đại diện", data.get("buyer_contact", "")),
    ]:
        if (val or "").strip():
            story.append(Paragraph(f"{_esc(lbl)}: {_esc(val.strip())}", st["normal"]))

    story.append(Spacer(1, 6))
    story.append(Paragraph("Hai bên tiến hành bàn giao và nghiệm thu hàng hóa với số lượng, chủng loại chi tiết như sau:", st["normal"]))
    story.append(Spacer(1, 5))

    # 4. Bảng hàng hóa (18.0 cm)
    headers = ["STT", "Tên hàng hóa, quy cách", "ĐVT", "Số lượng", "Ghi chú"]
    col_w = [1.1 * cm, 9.3 * cm, 1.8 * cm, 2.2 * cm, 3.6 * cm]
    rows = [[Paragraph(_esc(h), st["th"]) for h in headers]]
    items = data.get("items") or []
    total_qty = 0
    for idx, item in enumerate(items, start=1):
        qty = normalize_number(item.get("qty", 0))
        total_qty += qty
        rows.append([
            Paragraph(_esc(item.get("stt", idx)), st["td_c"]),
            Paragraph(_esc((item.get("name") or "").strip()), st["td_l"]),
            Paragraph(_esc((item.get("unit") or "").strip()), st["td_c"]),
            Paragraph(_esc(format_vn_number(qty)), st["td_r"]),
            Paragraph(_esc((item.get("spec") or "").strip()), st["td_l"]),
        ])

    tot_row_idx = len(rows)
    rows.append([
        Paragraph("<b>Tổng cộng</b>", st["td_rb"]), "", "",
        Paragraph(_esc(format_vn_number(total_qty)), st["td_rb"]), "",
    ])

    tbl = Table(rows, colWidths=col_w, repeatRows=1)
    ts = _grid_table_style()
    ts.add("SPAN", (0, tot_row_idx), (2, tot_row_idx))
    tbl.setStyle(ts)
    story.append(tbl)
    story.append(Spacer(1, 8))

    story.append(Paragraph(
        "Hai bên thống nhất xác nhận hàng hóa đã được giao nhận đầy đủ số lượng, đúng chủng loại, quy cách, nguyên đai nguyên kiện. "
        "Biên bản được lập thành 02 bản có giá trị pháp lý như nhau, mỗi bên giữ 01 bản.",
        st["normal"],
    ))
    story.append(Spacer(1, 14))

    sig_tbl = Table(
        [[
            [Paragraph("<b>ĐẠI DIỆN BÊN NHẬN</b>", st["bold_c"]), Paragraph("(Ký, ghi rõ họ tên và đóng dấu)", st["note_c"])],
            [Paragraph("<b>ĐẠI DIỆN BÊN GIAO</b>", st["bold_c"]), Paragraph("(Ký, ghi rõ họ tên và đóng dấu)", st["note_c"])],
        ]],
        colWidths=[9.0 * cm, 9.0 * cm],
    )
    sig_tbl.setStyle(_plain_table_style())
    story.append(KeepTogether([sig_tbl]))

    doc.build(story)


def _generate_pxk_pdf(data: dict, output_pdf: str, show_prices: bool = True):
    st = _styles()
    doc = _build_doc(output_pdf, margin_lr_cm=1.5, margin_tb_cm=1.5)
    story = []

    seller = data.get("seller") or {}
    inv_date = _get_invoice_date_obj(data)
    city = (data.get("city") or "Hải Phòng").strip()

    s_name = (seller.get("name") or "").strip()
    s_addr = (seller.get("address") or "").strip()
    pxk_no = (data.get("pxk_no") or "").strip()
    d_line = date_line(city, inv_date)

    # 1. Header góc trái & phải
    left_box = []
    if s_name:
        left_box.append(Paragraph(f"<b>Đơn vị: {_esc(s_name)}</b>", st["normal"]))
    if s_addr:
        left_box.append(Paragraph(f"Địa chỉ: {_esc(s_addr)}", st["normal"]))
    right_box = []
    if pxk_no:
        right_box.append(Paragraph(f"<b>Số phiếu: {_esc(pxk_no)}</b>", st["bold_r"]))
    right_box.append(Paragraph(_esc(d_line), st["italic_r"]))

    head_tbl = Table([[left_box or "", right_box]], colWidths=[11.0 * cm, 7.0 * cm])
    head_tbl.setStyle(_plain_table_style())
    story.append(head_tbl)
    story.append(Spacer(1, 10))

    # 2. Tiêu đề
    story.append(Paragraph("BIÊN BẢN GIAO NHẬN KIÊM PHIẾU XUẤT KHO", st["title"]))
    story.append(Spacer(1, 8))

    # 3. Thông tin phiếu
    b_contact = (data.get("buyer_contact") or "").strip()
    b_name = (data.get("buyer_name") or "").strip()
    recipient = f"{b_contact} — {b_name}" if (b_contact and b_name) else (b_name or b_contact)
    if recipient:
        story.append(Paragraph(f"<b>Họ tên người nhận hàng / Đơn vị nhận:</b> {_esc(recipient)}", st["normal"]))
    if (data.get("buyer_address") or "").strip():
        story.append(Paragraph(f"Địa chỉ: {_esc(data['buyer_address'].strip())}", st["normal"]))
    reason = (data.get("export_reason") or "").strip()
    if not reason:
        inv_no = (data.get("invoice_no") or "").strip()
        reason = f"Xuất bán hàng theo HĐ số {inv_no} ngày {fmt_date(inv_date)}" if inv_no else "Xuất bán hàng hóa"
    story.append(Paragraph(f"Lý do xuất kho: {_esc(reason)}", st["normal"]))
    if (data.get("warehouse_location") or "").strip():
        story.append(Paragraph(f"Xuất tại kho / Địa điểm: {_esc(data['warehouse_location'].strip())}", st["normal"]))
    story.append(Spacer(1, 6))

    # 4. Bảng chi tiết (tổng 18.0 cm)
    if show_prices:
        headers = ["STT", "Tên, nhãn hiệu, quy cách hàng hóa", "ĐVT", "SL Yêu cầu", "SL Thực xuất", "Đơn giá (VNĐ)", "Thành tiền (VNĐ)"]
        col_w = [1.0 * cm, 5.8 * cm, 1.7 * cm, 2.0 * cm, 2.1 * cm, 2.6 * cm, 2.8 * cm]
    else:
        headers = ["STT", "Tên, nhãn hiệu, quy cách hàng hóa", "ĐVT", "SL Yêu cầu", "SL Thực xuất", "Ghi chú"]
        col_w = [1.1 * cm, 8.0 * cm, 1.8 * cm, 2.2 * cm, 2.2 * cm, 2.7 * cm]

    rows = [[Paragraph(_esc(h), st["th"]) for h in headers]]
    items = data.get("items") or []
    total_qty = 0
    total_amt = 0
    for idx, item in enumerate(items, start=1):
        qty = normalize_number(item.get("qty", 0))
        price = normalize_number(item.get("price", 0))
        amt = normalize_number(item.get("amount", 0)) or round_half_up(qty * price)
        total_qty += qty
        total_amt += amt

        r_cells = [
            Paragraph(_esc(item.get("stt", idx)), st["td_c"]),
            Paragraph(_esc((item.get("name") or "").strip()), st["td_l"]),
            Paragraph(_esc((item.get("unit") or "").strip()), st["td_c"]),
            Paragraph(_esc(format_vn_number(qty)), st["td_r"]),
            Paragraph(_esc(format_vn_number(qty)), st["td_r"]),
        ]
        if show_prices:
            r_cells += [
                Paragraph(_esc(format_vn_number(price)), st["td_r"]),
                Paragraph(_esc(format_vn_number(amt)), st["td_r"]),
            ]
        else:
            r_cells.append(Paragraph(_esc((item.get("spec") or "").strip()), st["td_l"]))
        rows.append(r_cells)

    sum_idx = len(rows)
    if show_prices:
        rows.append([
            Paragraph("<b>Cộng</b>", st["td_rb"]), "", "",
            Paragraph(_esc(format_vn_number(total_qty)), st["td_rb"]),
            Paragraph(_esc(format_vn_number(total_qty)), st["td_rb"]),
            "",
            Paragraph(_esc(format_vn_number(total_amt)), st["td_rb"]),
        ])
    else:
        rows.append([
            Paragraph("<b>Cộng</b>", st["td_rb"]), "", "",
            Paragraph(_esc(format_vn_number(total_qty)), st["td_rb"]),
            Paragraph(_esc(format_vn_number(total_qty)), st["td_rb"]),
            "",
        ])

    tbl = Table(rows, colWidths=col_w, repeatRows=1)
    ts = _grid_table_style()
    ts.add("SPAN", (0, sum_idx), (2, sum_idx))
    tbl.setStyle(ts)
    story.append(tbl)
    story.append(Spacer(1, 6))

    if show_prices:
        sub_words = number_to_vietnamese_words(total_amt)
        story.append(Paragraph(f"<b>Tổng số tiền trước thuế (viết bằng chữ):</b> <i>{_esc(sub_words)}.</i>", st["normal"]))
    if (data.get("attached_docs") or "").strip():
        story.append(Paragraph(f"Số chứng từ gốc kèm theo: {_esc(data['attached_docs'].strip())}.", st["normal"]))

    story.append(Spacer(1, 14))

    # 5. Khối 4 cột chữ ký đều nhau (4.5cm x 4 = 18.0cm)
    sig_titles = ["Người lập phiếu", "Người nhận hàng", "Thủ kho", "Giám đốc / Đại diện bên bán"]
    sig_row = [[Paragraph(f"<b>{_esc(t)}</b>", st["bold_c"]), Paragraph("(Ký, họ tên)", st["note_c"])] for t in sig_titles]
    sig_tbl = Table([sig_row], colWidths=[4.5 * cm] * 4)
    sig_tbl.setStyle(_plain_table_style())
    story.append(KeepTogether([sig_tbl]))

    doc.build(story)


# ============================================================================
# C. ĐỀ NGHỊ THANH TOÁN PDF (Lề 1.75cm -> vùng nội dung đúng 17.5cm)
# ============================================================================
def generate_dntt_pdf(
    data: dict,
    output_pdf: str,
    include_customer_sign: bool = False,
):
    st = _styles()
    doc = _build_doc(output_pdf, margin_lr_cm=1.75, margin_tb_cm=1.5)
    story = []

    seller = data.get("seller") or {}
    inv_date = _get_invoice_date_obj(data)
    city = (data.get("city") or "Hải Phòng").strip()

    s_name = (seller.get("name") or "").strip()
    s_addr = (seller.get("address") or "").strip()
    s_tax = (seller.get("tax") or "").strip()
    s_tel = (seller.get("tel") or "").strip()
    s_email = (seller.get("email") or "").strip()
    s_acc = (seller.get("account") or "").strip()
    s_bank = (seller.get("bank") or "").strip()

    b_name = (data.get("buyer_name") or "").strip()
    b_addr = (data.get("buyer_address") or "").strip()
    b_tax = (data.get("buyer_tax") or "").strip()

    inv_no = (data.get("invoice_no") or "").strip()
    serial = (data.get("serial") or "").strip()
    dntt_no = (data.get("dntt_no") or "").strip()

    # 1. Header 2 cột (9.5cm + 8.0cm = 17.5cm)
    left_box = []
    if s_name:
        left_box.append(Paragraph(f"<b>{_esc(s_name.upper())}</b>", st["bold"]))
    if s_addr:
        left_box.append(Paragraph(f"<b>Địa chỉ:</b> {_esc(s_addr)}", st["normal"]))
    if s_tax:
        left_box.append(Paragraph(f"<b>MST:</b> {_esc(s_tax)}", st["normal"]))
    contact_bits = [f"{k}: {v}" for k, v in (("ĐT", s_tel), ("Email", s_email)) if v]
    if contact_bits:
        left_box.append(Paragraph(_esc(" | ".join(contact_bits)), st["normal"]))
    if dntt_no:
        left_box.append(Spacer(1, 3))
        left_box.append(Paragraph(f"<b>Số: {_esc(dntt_no)}</b>", st["bold"]))

    right_box = [
        Paragraph("<b>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b>", st["bold_c"]),
        Paragraph("<b><u>Độc lập - Tự do - Hạnh phúc</u></b>", st["bold_c"]),
        Spacer(1, 5),
        Paragraph(_esc(date_line(city, inv_date)), st["italic_c"]),
    ]

    head_tbl = Table([[left_box or "", right_box]], colWidths=[9.5 * cm, 8.0 * cm])
    head_tbl.setStyle(_plain_table_style())
    story.append(head_tbl)
    story.append(Spacer(1, 14))

    # 2. Tiêu đề chính
    story.append(Paragraph("GIẤY ĐỀ NGHỊ THANH TOÁN", st["title"]))
    story.append(Spacer(1, 10))

    # 3. Kính gửi
    if b_name:
        story.append(Paragraph(f"<b>Kính gửi: {_esc(b_name.upper())}</b>", st["normal"]))
    if b_addr:
        story.append(Paragraph(f"<b>Địa chỉ:</b> {_esc(b_addr)}", st["normal"]))
    if b_tax:
        story.append(Paragraph(f"<b>Mã số thuế:</b> {_esc(b_tax)}", st["normal"]))
    story.append(Spacer(1, 6))

    # 4. Nội dung đề nghị
    story.append(Paragraph(
        f"<i>- Căn cứ báo giá / hợp đồng và biên bản giao nhận giữa {_esc(s_name or 'chúng tôi')} và {_esc(b_name or 'Quý Công ty')};</i>",
        st["normal"],
    ))
    inv_desc_parts = []
    if inv_no:
        inv_desc_parts.append(f"số {inv_no}")
    if serial:
        inv_desc_parts.append(f"ký hiệu {serial}")
    inv_desc_parts.append(f"ngày {fmt_date(inv_date)}")
    story.append(Paragraph(f"<i>- Căn cứ Hóa đơn {_esc(', '.join(inv_desc_parts))}.</i>", st["normal"]))
    story.append(Spacer(1, 6))

    story.append(Paragraph(
        f"{_esc(s_name or 'Đơn vị chúng tôi')} đã hoàn thành việc cung cấp hàng hóa/dịch vụ đầy đủ theo thỏa thuận. "
        "Kính đề nghị Quý Công ty tiến hành thanh toán giá trị theo hóa đơn nêu trên với thông tin chi tiết như sau:",
        st["normal"],
    ))
    story.append(Spacer(1, 6))

    inv_bits = []
    if inv_no:
        inv_bits.append(f"<b>Số hóa đơn:</b> {_esc(inv_no)}")
    if serial:
        inv_bits.append(f"<b>Ký hiệu:</b> {_esc(serial)}")
    inv_bits.append(f"<b>Ngày phát hành:</b> {_esc(fmt_date(inv_date))}")
    story.append(Paragraph("   |   ".join(inv_bits), st["normal"]))
    story.append(Spacer(1, 3))

    total_str = (data.get("total_payment_str") or "").strip() or format_vn_number(data.get("total_payment", 0))
    story.append(Paragraph(f"<b>Tổng số tiền đề nghị thanh toán: {_esc(total_str)} VNĐ</b>", st["normal"]))
    story.append(Spacer(1, 3))

    amount_words = (data.get("amount_words") or "").strip() or number_to_vietnamese_words(data.get("total_payment", 0))
    story.append(Paragraph(f"<b>Số tiền bằng chữ:</b> <i>{_esc(amount_words)}.</i>", st["normal"]))

    # 5. Bảng Thông tin tài khoản thụ hưởng (4.2cm + 13.3cm = 17.5cm)
    if s_acc or s_bank:
        story.append(Spacer(1, 8))
        story.append(Paragraph("<b>Thông tin tài khoản thụ hưởng:</b>", st["normal"]))
        story.append(Spacer(1, 4))

        bank_rows = []
        if s_name:
            bank_rows.append([Paragraph("<b>Đơn vị thụ hưởng:</b>", st["normal"]), Paragraph(_esc(s_name.upper()), st["normal"])])
        if s_acc:
            bank_rows.append([Paragraph("<b>Số tài khoản:</b>", st["normal"]), Paragraph(f"<b>{_esc(s_acc)}</b>", st["normal"])])
        if s_bank:
            bank_rows.append([Paragraph("<b>Tại ngân hàng:</b>", st["normal"]), Paragraph(_esc(s_bank), st["normal"])])

        t_bank = Table(bank_rows, colWidths=[4.2 * cm, 13.3 * cm])
        t_bank.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, BORDER_COLOR),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ]))
        story.append(t_bank)

    # 6. Lời cảm ơn & Khối chữ ký (8.75cm + 8.75cm = 17.5cm)
    story.append(Spacer(1, 10))
    story.append(Paragraph("Rất mong nhận được sự quan tâm và thanh toán của Quý Công ty. Xin trân trọng cảm ơn!", st["normal"]))
    story.append(Spacer(1, 14))

    left_sig = (
        [Paragraph("<b>XÁC NHẬN CỦA KHÁCH HÀNG</b>", st["bold_c"]), Paragraph("(Ký, ghi rõ họ tên và đóng dấu)", st["note_c"])]
        if include_customer_sign
        else ""
    )
    right_sig = [Paragraph("<b>ĐẠI DIỆN ĐƠN VỊ ĐỀ NGHỊ</b>", st["bold_c"])]
    if s_name:
        right_sig.append(Paragraph(f"<b>{_esc(s_name.upper())}</b>", st["bold_c"]))
    right_sig.append(Paragraph("(Ký, ghi rõ họ tên và đóng dấu)", st["note_c"]))

    t_sig = Table([[left_sig, right_sig]], colWidths=[8.75 * cm, 8.75 * cm])
    t_sig.setStyle(_plain_table_style())
    story.append(KeepTogether([t_sig]))

    doc.build(story)
