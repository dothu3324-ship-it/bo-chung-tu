"""Dựng mới 100% file Excel (.xlsx) Báo giá & Biên bản bàn giao bằng openpyxl.

Quy chuẩn chung:
- Font Arial 10pt (tiêu đề chính 14pt đậm, tiêu đề mục/header bảng 10pt đậm, ghi chú 9-10pt nghiêng).
- Nền trắng 100% (không tô màu nền), viền mảnh #333333 rõ nét, chữ đen #000000.
- Khổ giấy A4 dọc, căn lề ~1.5cm, fitToWidth=1, fitToHeight=0.
- Tự động bỏ qua/ẩn mọi dòng thông tin trống, tự tính chiều cao dòng sát nội dung.
"""
from __future__ import annotations

import math
from datetime import date

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from vn_utils import (
    date_line,
    fmt_date,
    format_vn_number,
    number_to_vietnamese_words,
    parse_vat_rate,
    vat_label,
)

# Style constants (Arial, black text, crisp #333333 thin borders, NO fill)
FONT_NAME = "Arial"
BORDER_COLOR = "333333"

_THIN_SIDE = Side(style="thin", color=BORDER_COLOR)
BORDER_BOX = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
BORDER_BOTTOM_THIN = Border(bottom=_THIN_SIDE)

FONT_REGULAR = Font(name=FONT_NAME, size=10, color="000000")
FONT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_ITALIC = Font(name=FONT_NAME, size=10, italic=True, color="000000")
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="000000")
FONT_COMPANY = Font(name=FONT_NAME, size=11, bold=True, color="000000")
FONT_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="000000")
FONT_SUBTITLE = Font(name=FONT_NAME, size=11, bold=True, color="000000")

ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

NUM_FMT_INT = "#,##0"
NUM_FMT_DEC = "#,##0.##"


def _setup_a4_sheet(ws, col_widths: dict[str, float]):
    """Cấu hình khổ giấy A4 dọc, lề ~1.5cm, fit 1 trang ngang, độ rộng từng cột."""
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    ws.page_margins.left = 0.59
    ws.page_margins.right = 0.59
    ws.page_margins.top = 0.59
    ws.page_margins.bottom = 0.59
    ws.page_margins.header = 0.25
    ws.page_margins.footer = 0.25

    ws.views.sheetView[0].showGridLines = True

    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width


def _estimate_lines(text: str, col_chars: float, font_size: int = 10) -> int:
    if not text:
        return 1
    scale = 10.0 / max(font_size, 8.0)
    cap = max(8.0, col_chars * 0.90 * scale)
    total = 0
    for para in str(text).splitlines():
        total += max(1, math.ceil(len(para) / cap))
    return max(1, total)


def _calc_row_height(lines: int, base: float = 19.0, per_extra: float = 14.5) -> float:
    return base if lines <= 1 else base + (lines - 1) * per_extra


def _span_width(col_widths: dict[str, float], c1: int, c2: int) -> float:
    return sum(col_widths.get(get_column_letter(c), 10.0) for c in range(c1, c2 + 1))


def _write_merged_line(
    ws,
    row: int,
    c1: int,
    c2: int,
    text: str,
    col_widths: dict[str, float],
    *,
    font: Font = FONT_REGULAR,
    alignment: Alignment = ALIGN_LEFT,
    base_height: float = 18.5,
    border: Border | None = None,
) -> int:
    if c2 > c1:
        ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
    cell = ws.cell(row=row, column=c1, value=text)
    cell.font = font
    cell.alignment = alignment
    if border:
        for c in range(c1, c2 + 1):
            ws.cell(row=row, column=c).border = border
    lines = _estimate_lines(text, _span_width(col_widths, c1, c2), font.size or 10)
    ws.row_dimensions[row].height = _calc_row_height(lines, base=base_height, per_extra=14.5)
    return row + 1


def _join_non_empty(parts: list[tuple[str, str]], sep: str = "   |   ") -> str:
    return sep.join(f"{label}: {val.strip()}" for label, val in parts if (val or "").strip())


def _qty_num_fmt(val) -> str:
    if isinstance(val, float) and not val.is_integer():
        return NUM_FMT_DEC
    return NUM_FMT_INT


def _get_invoice_date_obj(data: dict) -> date:
    d = data.get("invoice_date")
    if isinstance(d, date):
        return d
    return date(int(data.get("year", 2026)), int(data.get("month", 1)), int(data.get("day", 1)))


# ============================================================================
# A. BÁO GIÁ (Hàng hóa & Dịch vụ)
# ============================================================================
def generate_quote_excel(
    data: dict,
    output_xlsx: str,
    variant: str = "goods",
    include_spec: bool = True,
):
    """Xuất file Excel Báo giá dựng mới 100% (variant: 'goods' | 'service')."""
    wb = openpyxl.Workbook()
    ws = wb.active
    is_service = variant == "service"
    ws.title = "Bao Gia Dich Vu" if is_service else "Bao Gia"

    use_spec_col = True if is_service else bool(include_spec)
    if use_spec_col:
        col_widths = {"A": 6.0, "B": 38.0, "C": 20.0, "D": 10.5, "E": 12.0, "F": 16.0, "G": 18.0}
        last_col = 7
        col_unit, col_qty, col_price, col_amt = 4, 5, 6, 7
    else:
        col_widths = {"A": 6.0, "B": 48.0, "C": 10.5, "D": 12.0, "E": 16.0, "F": 18.0}
        last_col = 6
        col_unit, col_qty, col_price, col_amt = 3, 4, 5, 6

    _setup_a4_sheet(ws, col_widths)
    seller = data.get("seller") or {}
    row = 1

    # 1. Header công ty bán (tự bỏ dòng trống)
    s_name = (seller.get("name") or "").strip()
    if s_name:
        row = _write_merged_line(ws, row, 1, last_col, s_name.upper(), col_widths, font=FONT_COMPANY, base_height=21.0)
    s_tax = (seller.get("tax") or "").strip()
    if s_tax:
        row = _write_merged_line(ws, row, 1, last_col, f"MST: {s_tax}", col_widths, font=FONT_REGULAR, base_height=18.0)
    s_addr = (seller.get("address") or "").strip()
    if s_addr:
        row = _write_merged_line(ws, row, 1, last_col, f"Địa chỉ: {s_addr}", col_widths, font=FONT_REGULAR, base_height=18.5)
    contact_line = _join_non_empty([("Điện thoại", seller.get("tel", "")), ("Email", seller.get("email", ""))])
    if contact_line:
        row = _write_merged_line(ws, row, 1, last_col, contact_line, col_widths, font=FONT_REGULAR, base_height=18.5)

    # Đường kẻ phân cách header
    if row > 1:
        for c in range(1, last_col + 1):
            ws.cell(row=row - 1, column=c).border = BORDER_BOTTOM_THIN

    ws.row_dimensions[row].height = 8
    row += 1

    # 2. Tiêu đề chứng từ + Số & Ngày báo giá
    title_text = "BẢNG BÁO GIÁ DỊCH VỤ" if is_service else "BẢNG BÁO GIÁ"
    row = _write_merged_line(ws, row, 1, last_col, title_text, col_widths, font=FONT_TITLE, alignment=ALIGN_CENTER, base_height=25.0)

    quote_no = (data.get("quote_no") or "").strip()
    quote_date_str = (data.get("quote_date_str") or "").strip()
    meta_parts = []
    if quote_no:
        meta_parts.append(f"Số: {quote_no}")
    if quote_date_str:
        meta_parts.append(quote_date_str)
    if meta_parts:
        row = _write_merged_line(ws, row, 1, last_col, "   —   ".join(meta_parts), col_widths, font=FONT_ITALIC, alignment=ALIGN_CENTER, base_height=18.5)

    ws.row_dimensions[row].height = 6
    row += 1

    # 3. Thông tin khách hàng (chỉ hiện các trường có dữ liệu)
    b_name = (data.get("buyer_name") or "").strip()
    if b_name:
        row = _write_merged_line(ws, row, 1, last_col, f"Kính gửi: {b_name}", col_widths, font=FONT_BOLD, base_height=19.5)
    b_addr = (data.get("buyer_address") or "").strip()
    if b_addr:
        row = _write_merged_line(ws, row, 1, last_col, f"Địa chỉ: {b_addr}", col_widths, font=FONT_REGULAR, base_height=18.5)
    b_tax = (data.get("buyer_tax") or "").strip()
    if b_tax:
        row = _write_merged_line(ws, row, 1, last_col, f"Mã số thuế: {b_tax}", col_widths, font=FONT_REGULAR, base_height=18.0)
    b_contact = _join_non_empty([
        ("Người liên hệ", data.get("buyer_contact", "")),
        ("Điện thoại", data.get("buyer_tel", "")),
        ("Email", data.get("buyer_email", "")),
    ])
    if b_contact:
        row = _write_merged_line(ws, row, 1, last_col, b_contact, col_widths, font=FONT_REGULAR, base_height=18.0)

    # 3b. Khối Thông tin dự án / Nhu cầu (riêng Báo giá dịch vụ, ẩn nếu cả 3 trống)
    if is_service:
        proj_rows = [
            ("Tên dự án / Yêu cầu", (data.get("project_name") or "").strip()),
            ("Thời gian thực hiện", (data.get("project_duration") or "").strip()),
            ("Địa điểm thực hiện", (data.get("project_location") or "").strip()),
        ]
        proj_rows = [(lbl, val) for lbl, val in proj_rows if val]
        if proj_rows:
            ws.row_dimensions[row].height = 6
            row += 1
            row = _write_merged_line(ws, row, 1, last_col, "THÔNG TIN DỰ ÁN / NHU CẦU:", col_widths, font=FONT_BOLD, base_height=19.0)
            for lbl, val in proj_rows:
                row = _write_merged_line(ws, row, 1, last_col, f"- {lbl}: {val}", col_widths, font=FONT_REGULAR, base_height=18.5)

    # Lời mở đầu
    ws.row_dimensions[row].height = 6
    row += 1
    intro = (
        f"Lời đầu tiên, {s_name or 'Công ty chúng tôi'} xin trân trọng cảm ơn sự quan tâm của Quý Công ty. "
        f"Chúng tôi xin gửi tới Quý Công ty bảng báo giá {'dịch vụ' if is_service else 'vật tư, hàng hóa'} với chi tiết như sau:"
    )
    row = _write_merged_line(ws, row, 1, last_col, intro, col_widths, font=FONT_REGULAR, base_height=18.5)

    ws.row_dimensions[row].height = 6
    row += 1

    # 4. Bảng chi tiết (KHÔNG tô màu nền, viền mảnh #333333)
    if is_service:
        headers = ["STT", "Hạng mục dịch vụ", "Phạm vi công việc", "ĐVT", "Khối lượng", "Đơn giá (VNĐ)", "Thành tiền (VNĐ)"]
    elif use_spec_col:
        headers = ["STT", "Tên sản phẩm / Hàng hóa", "Quy cách / Ghi chú", "ĐVT", "Số lượng", "Đơn giá (VNĐ)", "Thành tiền (VNĐ)"]
    else:
        headers = ["STT", "Tên sản phẩm / Hàng hóa", "ĐVT", "Số lượng", "Đơn giá (VNĐ)", "Thành tiền (VNĐ)"]

    header_row = row
    for idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=idx, value=h_text)
        cell.font = FONT_BOLD
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_BOX
    ws.row_dimensions[header_row].height = 24.0
    row += 1

    items = data.get("items") or []
    start_item_row = row
    qty_col_letter = get_column_letter(col_qty)
    price_col_letter = get_column_letter(col_price)
    amt_col_letter = get_column_letter(col_amt)

    for idx, item in enumerate(items, start=1):
        name = (item.get("name") or "").strip()
        spec = (item.get("spec") or "").strip()
        unit = (item.get("unit") or "").strip()
        qty = item.get("qty", 0)
        price = item.get("price", 0)

        c_stt = ws.cell(row=row, column=1, value=item.get("stt", idx))
        c_stt.alignment = ALIGN_CENTER

        c_name = ws.cell(row=row, column=2, value=name)
        c_name.alignment = ALIGN_LEFT

        if use_spec_col:
            c_spec = ws.cell(row=row, column=3, value=spec)
            c_spec.alignment = ALIGN_LEFT

        c_unit = ws.cell(row=row, column=col_unit, value=unit)
        c_unit.alignment = ALIGN_CENTER

        c_qty = ws.cell(row=row, column=col_qty, value=qty)
        c_qty.alignment = ALIGN_RIGHT
        c_qty.number_format = _qty_num_fmt(qty)

        c_price = ws.cell(row=row, column=col_price, value=price)
        c_price.alignment = ALIGN_RIGHT
        c_price.number_format = NUM_FMT_INT

        c_amt = ws.cell(row=row, column=col_amt, value=f"={qty_col_letter}{row}*{price_col_letter}{row}")
        c_amt.alignment = ALIGN_RIGHT
        c_amt.number_format = NUM_FMT_INT

        for c in range(1, last_col + 1):
            ws.cell(row=row, column=c).font = FONT_REGULAR
            ws.cell(row=row, column=c).border = BORDER_BOX

        max_lines = max(
            _estimate_lines(name, col_widths["B"], 10),
            _estimate_lines(spec, col_widths.get("C", 18.0), 10) if use_spec_col else 1,
        )
        ws.row_dimensions[row].height = _calc_row_height(max_lines, base=19.5, per_extra=14.5)
        row += 1

    end_item_row = max(start_item_row, row - 1)

    # 5. Các dòng tổng cuối bảng (nhãn căn phải, số in đậm, KHÔNG fill màu)
    def _write_summary_row(label: str, formula_or_val, bold_label: bool = True):
        nonlocal row
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col - 1)
        c_lbl = ws.cell(row=row, column=1, value=label)
        c_lbl.font = FONT_BOLD if bold_label else FONT_REGULAR
        c_lbl.alignment = ALIGN_RIGHT

        c_val = ws.cell(row=row, column=last_col, value=formula_or_val)
        c_val.font = FONT_BOLD
        c_val.alignment = ALIGN_RIGHT
        c_val.number_format = NUM_FMT_INT

        for c in range(1, last_col + 1):
            ws.cell(row=row, column=c).border = BORDER_BOX
        ws.row_dimensions[row].height = 20.5
        row += 1

    from invoice_core import should_apply_vat

    row_sub = row
    sub_formula = f"=SUM({amt_col_letter}{start_item_row}:{amt_col_letter}{end_item_row})" if items else 0
    _write_summary_row("Cộng tiền dịch vụ" if is_service else "Cộng tiền hàng", sub_formula)

    has_vat, rate, v_lbl = should_apply_vat(data)
    if has_vat and rate is not None:
        row_vat = row
        vat_formula = f"=ROUND({amt_col_letter}{row_sub}*{rate},0)" if items else 0
        _write_summary_row(f"Thuế GTGT ({v_lbl})", vat_formula)
        _write_summary_row("TỔNG CỘNG THANH TOÁN", f"={amt_col_letter}{row_sub}+{amt_col_letter}{row_vat}")
    else:
        _write_summary_row("TỔNG CỘNG THANH TOÁN", f"={amt_col_letter}{row_sub}")

    # Dòng Bằng chữ
    fallback_total = data.get("total_payment", 0) if has_vat else (data.get("subtotal", 0) or data.get("total_payment", 0))
    amount_words = (data.get("amount_words") or "").strip() or number_to_vietnamese_words(fallback_total)
    row = _write_merged_line(
        ws, row, 1, last_col, f"Bằng chữ: {amount_words}.", col_widths, font=FONT_ITALIC, base_height=19.5
    )

    ws.row_dimensions[row].height = 8
    row += 1

    # 6. Điều khoản & Thông tin chuyển khoản (chỉ hiện nếu có STK/Ngân hàng)
    row = _write_merged_line(ws, row, 1, last_col, "Điều khoản & Ghi chú:", col_widths, font=FONT_BOLD, base_height=18.5)
    terms = [
        "- Báo giá có hiệu lực trong vòng 30 ngày kể từ ngày phát hành.",
        "- Hình thức thanh toán: Tiền mặt hoặc chuyển khoản.",
    ]
    if not is_service:
        terms.append("- Hàng hóa mới 100%, đúng chủng loại và tiêu chuẩn chất lượng.")

    s_acc = (seller.get("account") or "").strip()
    s_bank = (seller.get("bank") or "").strip()
    if s_acc or s_bank:
        bank_parts = []
        if s_name:
            bank_parts.append(f"Đơn vị thụ hưởng: {s_name}")
        if s_acc:
            bank_parts.append(f"STK: {s_acc}")
        if s_bank:
            bank_parts.append(f"Ngân hàng: {s_bank}")
        terms.append("- Thông tin chuyển khoản: " + " — ".join(bank_parts) + ".")

    for t in terms:
        row = _write_merged_line(ws, row, 1, last_col, t, col_widths, font=FONT_REGULAR, base_height=18.0)

    ws.row_dimensions[row].height = 12
    row += 1

    # 7. Khối chữ ký Đại diện bên bán (góc phải cân đối)
    sig_start = max(3, last_col - 2)
    row = _write_merged_line(
        ws, row, sig_start, last_col, "ĐẠI DIỆN BÊN BÁN", col_widths, font=FONT_BOLD, alignment=ALIGN_CENTER, base_height=19.0
    )
    if s_name:
        row = _write_merged_line(
            ws, row, sig_start, last_col, s_name.upper(), col_widths, font=FONT_BOLD, alignment=ALIGN_CENTER, base_height=19.0
        )
    row = _write_merged_line(
        ws, row, sig_start, last_col, "(Ký, ghi rõ họ tên và đóng dấu)", col_widths, font=FONT_NOTE, alignment=ALIGN_CENTER, base_height=17.0
    )

    wb.save(output_xlsx)


# ============================================================================
# B. BIÊN BẢN BÀN GIAO (Cơ bản & Kiêm phiếu xuất kho)
# ============================================================================
def generate_delivery_excel(
    data: dict,
    output_xlsx: str,
    variant: str = "basic",
    show_prices: bool = True,
):
    """Xuất file Excel Biên bản bàn giao dựng mới 100% (variant: 'basic' | 'pxk')."""
    if variant == "pxk":
        _generate_pxk_excel(data, output_xlsx, show_prices=show_prices)
    else:
        _generate_bbbg_basic_excel(data, output_xlsx)


def _generate_bbbg_basic_excel(data: dict, output_xlsx: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BBBG"

    col_widths = {"A": 6.0, "B": 48.0, "C": 10.0, "D": 13.0, "E": 22.0}
    last_col = 5
    _setup_a4_sheet(ws, col_widths)

    seller = data.get("seller") or {}
    inv_date = _get_invoice_date_obj(data)
    city = (data.get("city") or "Hải Phòng").strip()
    row = 1

    # 1. Quốc hiệu
    row = _write_merged_line(ws, row, 1, last_col, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", col_widths, font=FONT_BOLD, alignment=ALIGN_CENTER, base_height=18.5)
    row = _write_merged_line(ws, row, 1, last_col, "Độc lập - Tự do - Hạnh phúc", col_widths, font=FONT_BOLD, alignment=ALIGN_CENTER, base_height=18.0)
    row = _write_merged_line(ws, row, 1, last_col, "---------------", col_widths, font=FONT_REGULAR, alignment=ALIGN_CENTER, base_height=14.0)

    # Số biên bản & Ngày bàn giao
    del_no = (data.get("delivery_no") or "").strip()
    d_line = date_line(city, inv_date)
    if del_no:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=last_col)
        c_l = ws.cell(row=row, column=1, value=f"Số: {del_no}")
        c_l.font = FONT_REGULAR
        c_l.alignment = ALIGN_LEFT
        c_r = ws.cell(row=row, column=3, value=d_line)
        c_r.font = FONT_ITALIC
        c_r.alignment = ALIGN_RIGHT
        ws.row_dimensions[row].height = 18.5
        row += 1
    else:
        row = _write_merged_line(ws, row, 1, last_col, d_line, col_widths, font=FONT_ITALIC, alignment=ALIGN_RIGHT, base_height=18.5)

    ws.row_dimensions[row].height = 6
    row += 1

    # 2. Tiêu đề & Căn cứ
    row = _write_merged_line(ws, row, 1, last_col, "BIÊN BẢN BÀN GIAO HÀNG HÓA", col_widths, font=FONT_TITLE, alignment=ALIGN_CENTER, base_height=24.0)

    inv_no = (data.get("invoice_no") or "").strip()
    serial = (data.get("serial") or "").strip()
    basis_parts = []
    if inv_no:
        basis_parts.append(f"Hóa đơn số {inv_no}")
    if serial:
        basis_parts.append(f"ký hiệu {serial}")
    basis_parts.append(f"ngày {fmt_date(inv_date)}")
    row = _write_merged_line(
        ws, row, 1, last_col, f"Căn cứ {', '.join(basis_parts)};", col_widths, font=FONT_ITALIC, alignment=ALIGN_CENTER, base_height=18.5
    )

    ws.row_dimensions[row].height = 6
    row += 1

    # 3. Thông tin BÊN GIAO & BÊN NHẬN (chỉ hiện các trường có dữ liệu)
    s_name = (seller.get("name") or "").strip()
    row = _write_merged_line(ws, row, 1, last_col, f"BÊN GIAO (Bên bán): {s_name}", col_widths, font=FONT_BOLD, base_height=19.5)
    for lbl, val in [
        ("Mã số thuế", seller.get("tax", "")),
        ("Địa chỉ", seller.get("address", "")),
        ("Điện thoại", seller.get("tel", "")),
        ("Đại diện", seller.get("rep", "")),
    ]:
        if (val or "").strip():
            row = _write_merged_line(ws, row, 1, last_col, f"{lbl}: {val.strip()}", col_widths, font=FONT_REGULAR, base_height=18.5)

    ws.row_dimensions[row].height = 5
    row += 1

    b_name = (data.get("buyer_name") or "").strip()
    row = _write_merged_line(ws, row, 1, last_col, f"BÊN NHẬN (Bên mua): {b_name}", col_widths, font=FONT_BOLD, base_height=19.5)
    for lbl, val in [
        ("Mã số thuế", data.get("buyer_tax", "")),
        ("Địa chỉ", data.get("buyer_address", "")),
        ("Điện thoại", data.get("buyer_tel", "")),
        ("Đại diện", data.get("buyer_contact", "")),
    ]:
        if (val or "").strip():
            row = _write_merged_line(ws, row, 1, last_col, f"{lbl}: {val.strip()}", col_widths, font=FONT_REGULAR, base_height=18.5)

    ws.row_dimensions[row].height = 6
    row += 1
    row = _write_merged_line(
        ws, row, 1, last_col,
        "Hai bên tiến hành bàn giao và nghiệm thu hàng hóa với số lượng, chủng loại chi tiết như sau:",
        col_widths, font=FONT_REGULAR, base_height=18.5,
    )

    ws.row_dimensions[row].height = 4
    row += 1

    # 4. Bảng hàng hóa
    headers = ["STT", "Tên hàng hóa, quy cách", "ĐVT", "Số lượng", "Ghi chú"]
    for idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=idx, value=h_text)
        cell.font = FONT_BOLD
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_BOX
    ws.row_dimensions[row].height = 22.0
    row += 1

    items = data.get("items") or []
    start_item_row = row
    for idx, item in enumerate(items, start=1):
        name = (item.get("name") or "").strip()
        spec = (item.get("spec") or "").strip()
        unit = (item.get("unit") or "").strip()
        qty = item.get("qty", 0)

        ws.cell(row=row, column=1, value=item.get("stt", idx)).alignment = ALIGN_CENTER
        ws.cell(row=row, column=2, value=name).alignment = ALIGN_LEFT
        ws.cell(row=row, column=3, value=unit).alignment = ALIGN_CENTER
        c_qty = ws.cell(row=row, column=4, value=qty)
        c_qty.alignment = ALIGN_RIGHT
        c_qty.number_format = _qty_num_fmt(qty)
        ws.cell(row=row, column=5, value=spec).alignment = ALIGN_LEFT

        for c in range(1, last_col + 1):
            ws.cell(row=row, column=c).font = FONT_REGULAR
            ws.cell(row=row, column=c).border = BORDER_BOX

        max_lines = max(_estimate_lines(name, col_widths["B"], 10), _estimate_lines(spec, col_widths["E"], 10))
        ws.row_dimensions[row].height = _calc_row_height(max_lines, base=19.5, per_extra=14.5)
        row += 1

    end_item_row = max(start_item_row, row - 1)

    # Dòng Tổng cộng số lượng
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    c_tot_lbl = ws.cell(row=row, column=1, value="Tổng cộng")
    c_tot_lbl.font = FONT_BOLD
    c_tot_lbl.alignment = ALIGN_RIGHT

    c_tot_qty = ws.cell(row=row, column=4, value=f"=SUM(D{start_item_row}:D{end_item_row})" if items else 0)
    c_tot_qty.font = FONT_BOLD
    c_tot_qty.alignment = ALIGN_RIGHT
    c_tot_qty.number_format = NUM_FMT_DEC

    for c in range(1, last_col + 1):
        ws.cell(row=row, column=c).border = BORDER_BOX
    ws.row_dimensions[row].height = 20.5
    row += 1

    ws.row_dimensions[row].height = 6
    row += 1

    # 5. Xác nhận & 2 cột chữ ký cân đối
    row = _write_merged_line(
        ws, row, 1, last_col,
        "Hai bên thống nhất xác nhận hàng hóa đã được giao nhận đầy đủ số lượng, đúng chủng loại, quy cách, nguyên đai nguyên kiện. "
        "Biên bản được lập thành 02 bản có giá trị pháp lý như nhau, mỗi bên giữ 01 bản.",
        col_widths, font=FONT_REGULAR, base_height=18.5,
    )

    ws.row_dimensions[row].height = 12
    row += 1

    # 2 cột chữ ký: Trái (A:B), Phải (C:E)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=5)
    c_sig_l = ws.cell(row=row, column=1, value="ĐẠI DIỆN BÊN NHẬN")
    c_sig_l.font = FONT_BOLD
    c_sig_l.alignment = ALIGN_CENTER
    c_sig_r = ws.cell(row=row, column=3, value="ĐẠI DIỆN BÊN GIAO")
    c_sig_r.font = FONT_BOLD
    c_sig_r.alignment = ALIGN_CENTER
    ws.row_dimensions[row].height = 19.0
    row += 1

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=5)
    ws.cell(row=row, column=1, value="(Ký, ghi rõ họ tên và đóng dấu)").font = FONT_NOTE
    ws.cell(row=row, column=1).alignment = ALIGN_CENTER
    ws.cell(row=row, column=3, value="(Ký, ghi rõ họ tên và đóng dấu)").font = FONT_NOTE
    ws.cell(row=row, column=3).alignment = ALIGN_CENTER
    ws.row_dimensions[row].height = 17.0

    wb.save(output_xlsx)


def _generate_pxk_excel(data: dict, output_xlsx: str, show_prices: bool = True):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BBGN_PXK"

    if show_prices:
        col_widths = {"A": 6.0, "B": 36.0, "C": 10.5, "D": 12.0, "E": 12.0, "F": 16.0, "G": 18.0}
        last_col = 7
        split_col = 4  # Header trái 1..4, phải 5..7
    else:
        col_widths = {"A": 6.0, "B": 44.0, "C": 10.5, "D": 13.0, "E": 13.0, "F": 20.0}
        last_col = 6
        split_col = 3  # Header trái 1..3, phải 4..6

    _setup_a4_sheet(ws, col_widths)
    seller = data.get("seller") or {}
    inv_date = _get_invoice_date_obj(data)
    city = (data.get("city") or "Hải Phòng").strip()
    row = 1

    # 1. Header góc trái (Đơn vị, Địa chỉ) & góc phải (Số phiếu, Ngày tháng năm)
    s_name = (seller.get("name") or "").strip()
    s_addr = (seller.get("address") or "").strip()
    pxk_no = (data.get("pxk_no") or "").strip()
    d_line = date_line(city, inv_date)

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=split_col)
    ws.merge_cells(start_row=row, start_column=split_col + 1, end_row=row, end_column=last_col)
    c_l1 = ws.cell(row=row, column=1, value=f"Đơn vị: {s_name}" if s_name else "")
    c_l1.font = FONT_BOLD
    c_l1.alignment = ALIGN_LEFT
    c_r1 = ws.cell(row=row, column=split_col + 1, value=f"Số phiếu: {pxk_no}" if pxk_no else "")
    c_r1.font = FONT_BOLD
    c_r1.alignment = ALIGN_RIGHT
    lines_r1 = _estimate_lines(c_l1.value, _span_width(col_widths, 1, split_col), 10)
    ws.row_dimensions[row].height = _calc_row_height(lines_r1, base=19.0)
    row += 1

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=split_col)
    ws.merge_cells(start_row=row, start_column=split_col + 1, end_row=row, end_column=last_col)
    c_l2 = ws.cell(row=row, column=1, value=f"Địa chỉ: {s_addr}" if s_addr else "")
    c_l2.font = FONT_REGULAR
    c_l2.alignment = ALIGN_LEFT
    c_r2 = ws.cell(row=row, column=split_col + 1, value=d_line)
    c_r2.font = FONT_ITALIC
    c_r2.alignment = ALIGN_RIGHT
    lines_r2 = max(
        _estimate_lines(c_l2.value, _span_width(col_widths, 1, split_col), 10),
        _estimate_lines(c_r2.value, _span_width(col_widths, split_col + 1, last_col), 10),
    )
    ws.row_dimensions[row].height = _calc_row_height(lines_r2, base=18.5)
    row += 1

    ws.row_dimensions[row].height = 6
    row += 1

    # 2. Tiêu đề chính
    row = _write_merged_line(
        ws, row, 1, last_col, "BIÊN BẢN GIAO NHẬN KIÊM PHIẾU XUẤT KHO", col_widths, font=FONT_TITLE, alignment=ALIGN_CENTER, base_height=24.0
    )

    ws.row_dimensions[row].height = 6
    row += 1

    # 3. Thông tin phiếu xuất kho (ẩn các trường trống)
    b_contact = (data.get("buyer_contact") or "").strip()
    b_name = (data.get("buyer_name") or "").strip()
    recipient = f"{b_contact} — {b_name}" if (b_contact and b_name) else (b_name or b_contact)
    if recipient:
        row = _write_merged_line(ws, row, 1, last_col, f"Họ tên người nhận hàng / Đơn vị nhận: {recipient}", col_widths, font=FONT_BOLD, base_height=19.0)
    b_addr = (data.get("buyer_address") or "").strip()
    if b_addr:
        row = _write_merged_line(ws, row, 1, last_col, f"Địa chỉ: {b_addr}", col_widths, font=FONT_REGULAR, base_height=18.5)
    reason = (data.get("export_reason") or "").strip()
    if not reason:
        inv_no = (data.get("invoice_no") or "").strip()
        reason = f"Xuất bán hàng theo HĐ số {inv_no} ngày {fmt_date(inv_date)}" if inv_no else "Xuất bán hàng hóa"
    row = _write_merged_line(ws, row, 1, last_col, f"Lý do xuất kho: {reason}", col_widths, font=FONT_REGULAR, base_height=18.5)
    wh_loc = (data.get("warehouse_location") or "").strip()
    if wh_loc:
        row = _write_merged_line(ws, row, 1, last_col, f"Xuất tại kho / Địa điểm: {wh_loc}", col_widths, font=FONT_REGULAR, base_height=18.5)

    ws.row_dimensions[row].height = 6
    row += 1

    # 4. Bảng chi tiết
    if show_prices:
        headers = ["STT", "Tên, nhãn hiệu, quy cách hàng hóa", "ĐVT", "SL Yêu cầu", "SL Thực xuất", "Đơn giá (VNĐ)", "Thành tiền (VNĐ)"]
    else:
        headers = ["STT", "Tên, nhãn hiệu, quy cách hàng hóa", "ĐVT", "SL Yêu cầu", "SL Thực xuất", "Ghi chú"]

    for idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=idx, value=h_text)
        cell.font = FONT_BOLD
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_BOX
    ws.row_dimensions[row].height = 24.0
    row += 1

    items = data.get("items") or []
    start_item_row = row
    for idx, item in enumerate(items, start=1):
        name = (item.get("name") or "").strip()
        spec = (item.get("spec") or "").strip()
        unit = (item.get("unit") or "").strip()
        qty = item.get("qty", 0)
        price = item.get("price", 0)
        q_fmt = _qty_num_fmt(qty)

        ws.cell(row=row, column=1, value=item.get("stt", idx)).alignment = ALIGN_CENTER
        ws.cell(row=row, column=2, value=name).alignment = ALIGN_LEFT
        ws.cell(row=row, column=3, value=unit).alignment = ALIGN_CENTER

        c_req = ws.cell(row=row, column=4, value=qty)
        c_req.alignment = ALIGN_RIGHT
        c_req.number_format = q_fmt

        c_act = ws.cell(row=row, column=5, value=qty)
        c_act.alignment = ALIGN_RIGHT
        c_act.number_format = q_fmt

        if show_prices:
            c_p = ws.cell(row=row, column=6, value=price)
            c_p.alignment = ALIGN_RIGHT
            c_p.number_format = NUM_FMT_INT

            c_a = ws.cell(row=row, column=7, value=f"=E{row}*F{row}")
            c_a.alignment = ALIGN_RIGHT
            c_a.number_format = NUM_FMT_INT
        else:
            ws.cell(row=row, column=6, value=spec).alignment = ALIGN_LEFT

        for c in range(1, last_col + 1):
            ws.cell(row=row, column=c).font = FONT_REGULAR
            ws.cell(row=row, column=c).border = BORDER_BOX

        max_lines = max(
            _estimate_lines(name, col_widths["B"], 10),
            _estimate_lines(spec, col_widths["F"], 10) if not show_prices else 1,
        )
        ws.row_dimensions[row].height = _calc_row_height(max_lines, base=19.5, per_extra=14.5)
        row += 1

    end_item_row = max(start_item_row, row - 1)

    # Dòng Cộng (SUM)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    c_sum_lbl = ws.cell(row=row, column=1, value="Cộng")
    c_sum_lbl.font = FONT_BOLD
    c_sum_lbl.alignment = ALIGN_RIGHT

    c_sum_req = ws.cell(row=row, column=4, value=f"=SUM(D{start_item_row}:D{end_item_row})" if items else 0)
    c_sum_req.font = FONT_BOLD
    c_sum_req.alignment = ALIGN_RIGHT
    c_sum_req.number_format = NUM_FMT_DEC

    c_sum_act = ws.cell(row=row, column=5, value=f"=SUM(E{start_item_row}:E{end_item_row})" if items else 0)
    c_sum_act.font = FONT_BOLD
    c_sum_act.alignment = ALIGN_RIGHT
    c_sum_act.number_format = NUM_FMT_DEC

    if show_prices:
        c_sum_amt = ws.cell(row=row, column=7, value=f"=SUM(G{start_item_row}:G{end_item_row})" if items else 0)
        c_sum_amt.font = FONT_BOLD
        c_sum_amt.alignment = ALIGN_RIGHT
        c_sum_amt.number_format = NUM_FMT_INT

    for c in range(1, last_col + 1):
        ws.cell(row=row, column=c).border = BORDER_BOX
    ws.row_dimensions[row].height = 20.5
    row += 1

    ws.row_dimensions[row].height = 6
    row += 1

    # Tổng số tiền bằng chữ (khi hiện giá) & Chứng từ gốc kèm theo
    if show_prices:
        sub_words = number_to_vietnamese_words(data.get("subtotal", 0))
        row = _write_merged_line(
            ws, row, 1, last_col,
            f"Tổng số tiền trước thuế (viết bằng chữ): {sub_words}.",
            col_widths, font=FONT_ITALIC, base_height=18.5,
        )
    attached = (data.get("attached_docs") or "").strip()
    if attached:
        row = _write_merged_line(
            ws, row, 1, last_col, f"Số chứng từ gốc kèm theo: {attached}.", col_widths, font=FONT_REGULAR, base_height=18.5
        )

    ws.row_dimensions[row].height = 12
    row += 1

    # 5. Khối 4 cột chữ ký đều nhau trên 1 hàng ngang
    # Map 4 nhóm cột cân đối trên 7 cột (hoặc 6 cột)
    if last_col == 7:
        sig_spans = [(1, 2), (3, 4), (5, 5), (6, 7)]
    else:
        sig_spans = [(1, 2), (3, 3), (4, 4), (5, 6)]

    sig_titles = ["Người lập phiếu", "Người nhận hàng", "Thủ kho", "Giám đốc / Đại diện bên bán"]
    for (c1, c2), title in zip(sig_spans, sig_titles):
        if c2 > c1:
            ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
        cell = ws.cell(row=row, column=c1, value=title)
        cell.font = FONT_BOLD
        cell.alignment = ALIGN_CENTER
    ws.row_dimensions[row].height = 20.0
    row += 1

    for c1, c2 in sig_spans:
        if c2 > c1:
            ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
        cell = ws.cell(row=row, column=c1, value="(Ký, họ tên)")
        cell.font = FONT_NOTE
        cell.alignment = ALIGN_CENTER
    ws.row_dimensions[row].height = 16.5

    wb.save(output_xlsx)
