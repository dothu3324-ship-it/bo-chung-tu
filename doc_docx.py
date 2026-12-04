"""Dựng mới 100% file Word (.docx) Giấy Đề Nghị Thanh Toán bằng python-docx.

Quy chuẩn:
- Khổ giấy A4, lề trái/phải 1.75cm, trên/dưới 1.5cm -> vùng nội dung rộng đúng 17.5cm.
- Font Arial 10pt (tiêu đề chính 14pt in đậm), line_spacing 1.15, space_after 2-4pt.
- Nền trắng 100%, viền bảng mảnh #333333 rõ nét.
- Bảng Thông tin thụ hưởng rộng 100% vùng nội dung (17.5cm = 4.2cm + 13.3cm, autofit=False, fixed layout).
- Bảng chữ ký chia đều 2 cột (8.75cm + 8.75cm, không viền).
- Tự động bỏ qua mọi dòng/khối thông tin trống.
"""
from __future__ import annotations

from datetime import date

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from vn_utils import date_line, fmt_date, format_vn_number, number_to_vietnamese_words

FONT_NAME = "Arial"
BLACK = RGBColor(0, 0, 0)
BORDER_HEX = "333333"
CONTENT_WIDTH_CM = 17.5


def _cm_to_dxa(cm_val: float) -> int:
    return int(round(cm_val * 566.9291339))


def _set_run_font(run, *, size: float = 10.0, bold: bool = False, italic: bool = False, underline: bool = False):
    run.font.name = FONT_NAME
    run.font.size = Pt(size)
    run.font.color.rgb = BLACK
    run.bold = bold
    run.italic = italic
    run.underline = underline
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rfonts.set(qn(f"w:{attr}"), FONT_NAME)


def _add_para(
    container,
    parts: list[tuple[str, dict]],
    *,
    align=WD_ALIGN_PARAGRAPH.LEFT,
    space_before: float = 0.0,
    space_after: float = 3.0,
    line_spacing: float = 1.15,
):
    p = container.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing
    for text, style in parts:
        r = p.add_run(text)
        _set_run_font(r, **style)
    return p


def _set_table_fixed_widths(table, col_widths_cm: list[float]):
    """Cố định 100% chiều rộng bảng và từng cột trong XML của Word."""
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    total_dxa = sum(_cm_to_dxa(w) for w in col_widths_cm)
    tblPr = table._tbl.tblPr

    for tag in ("w:tblW", "w:tblLayout"):
        old = tblPr.find(qn(tag))
        if old is not None:
            tblPr.remove(old)

    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total_dxa))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)

    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)

    # Cập nhật tblGrid
    tblGrid = table._tbl.tblGrid
    if tblGrid is not None:
        table._tbl.remove(tblGrid)
    new_grid = OxmlElement("w:tblGrid")
    for w_cm in col_widths_cm:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(_cm_to_dxa(w_cm)))
        new_grid.append(gc)
    table._tbl.insert(1, new_grid)

    for row in table.rows:
        for idx, w_cm in enumerate(col_widths_cm):
            cell = row.cells[idx]
            cell.width = Cm(w_cm)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            tcPr = cell._tc.get_or_add_tcPr()
            old_tcW = tcPr.find(qn("w:tcW"))
            if old_tcW is not None:
                tcPr.remove(old_tcW)
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), str(_cm_to_dxa(w_cm)))
            tcW.set(qn("w:type"), "dxa")
            tcPr.insert(0, tcW)


def _set_table_borders(table, bordered: bool):
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)

    if bordered:
        val, sz, color = "single", "4", BORDER_HEX
    else:
        val, sz, color = "none", "0", "auto"

    borders_xml = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideV w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders_xml)


def _set_table_cell_margins(table, top: int = 65, bottom: int = 65, left: int = 110, right: int = 110):
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblCellMar"))
    if old is not None:
        tblPr.remove(old)
    mar_xml = parse_xml(
        f'<w:tblCellMar {nsdecls("w")}>'
        f'  <w:top w:w="{top}" w:type="dxa"/>'
        f'  <w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'  <w:left w:w="{left}" w:type="dxa"/>'
        f'  <w:right w:w="{right}" w:type="dxa"/>'
        f"</w:tblCellMar>"
    )
    tblPr.append(mar_xml)


def _clear_first_empty_para(cell):
    """Dùng đoạn đầu tiên có sẵn của cell thay vì để dư 1 dòng trống phía trên."""
    p = cell.paragraphs[0]
    p.text = ""
    return p


def _write_cell_lines(cell, lines_spec: list[tuple[list[tuple[str, dict]], dict]]):
    for idx, (parts, p_kwargs) in enumerate(lines_spec):
        if idx == 0:
            p = _clear_first_empty_para(cell)
            p.alignment = p_kwargs.get("align", WD_ALIGN_PARAGRAPH.LEFT)
            pf = p.paragraph_format
            pf.space_before = Pt(p_kwargs.get("space_before", 0.0))
            pf.space_after = Pt(p_kwargs.get("space_after", 2.0))
            pf.line_spacing = p_kwargs.get("line_spacing", 1.15)
            for text, style in parts:
                r = p.add_run(text)
                _set_run_font(r, **style)
        else:
            _add_para(cell, parts, **p_kwargs)


def _get_invoice_date_obj(data: dict) -> date:
    d = data.get("invoice_date")
    if isinstance(d, date):
        return d
    return date(int(data.get("year", 2026)), int(data.get("month", 1)), int(data.get("day", 1)))


def generate_dntt_docx(
    data: dict,
    output_docx: str,
    include_customer_sign: bool = False,
):
    """Xuất Giấy Đề Nghị Thanh Toán (.docx) dựng mới 100% chuẩn hành chính A4."""
    doc = docx.Document()

    # Cấu hình trang A4 & lề chuẩn (vùng nội dung rộng đúng 17.5 cm)
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(1.75)
    sec.right_margin = Cm(1.75)
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)

    normal = doc.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(10)
    normal.font.color.rgb = BLACK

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

    # =====================================================================
    # 1. HEADER: Bên bán (trái 9.5cm) | Quốc hiệu & Ngày tháng (phải 8.0cm)
    # =====================================================================
    t_head = doc.add_table(rows=1, cols=2)
    _set_table_borders(t_head, bordered=False)
    _set_table_cell_margins(t_head, top=0, bottom=20, left=0, right=40)
    _set_table_fixed_widths(t_head, [9.5, 8.0])

    left_lines = []
    if s_name:
        left_lines.append(([(s_name.upper(), {"size": 10.0, "bold": True})], {"space_after": 2.0}))
    if s_addr:
        left_lines.append(([("Địa chỉ: ", {"bold": True}), (s_addr, {})], {"size": 9.5, "space_after": 2.0}))
    if s_tax:
        left_lines.append(([("MST: ", {"bold": True}), (s_tax, {})], {"space_after": 2.0}))
    contact_bits = [f"{k}: {v}" for k, v in (("ĐT", s_tel), ("Email", s_email)) if v]
    if contact_bits:
        left_lines.append(([(" | ".join(contact_bits), {"size": 9.5})], {"space_after": 2.0}))
    if dntt_no:
        left_lines.append(([("Số: ", {"bold": True}), (dntt_no, {"bold": True})], {"space_before": 3.0, "space_after": 0.0}))

    if left_lines:
        # Remove unused "size" key from paragraph kwargs if present
        cleaned_left = []
        for parts, pk in left_lines:
            pk = {k: v for k, v in pk.items() if k != "size"}
            cleaned_left.append((parts, pk))
        _write_cell_lines(t_head.cell(0, 0), cleaned_left)

    right_lines = [
        ([("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", {"size": 9.5, "bold": True})], {"align": WD_ALIGN_PARAGRAPH.CENTER, "space_after": 1.5}),
        ([("Độc lập - Tự do - Hạnh phúc", {"size": 10.0, "bold": True, "underline": True})], {"align": WD_ALIGN_PARAGRAPH.CENTER, "space_after": 6.0}),
        ([(date_line(city, inv_date), {"size": 10.0, "italic": True})], {"align": WD_ALIGN_PARAGRAPH.CENTER, "space_after": 0.0}),
    ]
    _write_cell_lines(t_head.cell(0, 1), right_lines)

    # =====================================================================
    # 2. TIÊU ĐỀ CHÍNH
    # =====================================================================
    _add_para(
        doc,
        [("GIẤY ĐỀ NGHỊ THANH TOÁN", {"size": 14.0, "bold": True})],
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=12.0,
        space_after=10.0,
    )

    # =====================================================================
    # 3. KÍNH GỬI (Bên mua - bỏ qua dòng trống)
    # =====================================================================
    if b_name:
        _add_para(
            doc,
            [("Kính gửi: ", {"bold": True}), (b_name.upper(), {"bold": True})],
            space_after=2.5,
        )
    if b_addr:
        _add_para(doc, [("Địa chỉ: ", {"bold": True}), (b_addr, {})], space_after=2.5)
    if b_tax:
        _add_para(doc, [("Mã số thuế: ", {"bold": True}), (b_tax, {})], space_after=6.0)

    # =====================================================================
    # 4. NỘI DUNG ĐỀ NGHỊ THANH TOÁN
    # =====================================================================
    _add_para(
        doc,
        [(f"- Căn cứ báo giá / hợp đồng và biên bản giao nhận giữa {s_name or 'chúng tôi'} và {b_name or 'Quý Công ty'};", {"italic": True})],
        space_before=2.0,
        space_after=2.5,
    )

    inv_desc_parts = []
    if inv_no:
        inv_desc_parts.append(f"số {inv_no}")
    if serial:
        inv_desc_parts.append(f"ký hiệu {serial}")
    inv_desc_parts.append(f"ngày {fmt_date(inv_date)}")
    _add_para(
        doc,
        [(f"- Căn cứ Hóa đơn {', '.join(inv_desc_parts)}.", {"italic": True})],
        space_after=6.0,
    )

    _add_para(
        doc,
        [(
            f"{s_name or 'Đơn vị chúng tôi'} đã hoàn thành việc cung cấp hàng hóa/dịch vụ đầy đủ theo thỏa thuận. "
            "Kính đề nghị Quý Công ty tiến hành thanh toán giá trị theo hóa đơn nêu trên với thông tin chi tiết như sau:",
            {},
        )],
        space_after=6.0,
    )

    # Thông tin hóa đơn & số tiền thanh toán
    inv_line_parts = []
    if inv_no:
        inv_line_parts += [("Số hóa đơn: ", {"bold": True}), (inv_no, {})]
    if serial:
        if inv_line_parts:
            inv_line_parts.append(("   |   ", {}))
        inv_line_parts += [("Ký hiệu: ", {"bold": True}), (serial, {})]
    if inv_line_parts:
        inv_line_parts.append(("   |   ", {}))
    inv_line_parts += [("Ngày phát hành: ", {"bold": True}), (fmt_date(inv_date), {})]
    _add_para(doc, inv_line_parts, space_after=3.0)

    total_str = (data.get("total_payment_str") or "").strip() or format_vn_number(data.get("total_payment", 0))
    _add_para(
        doc,
        [("Tổng số tiền đề nghị thanh toán: ", {"bold": True}), (f"{total_str} VNĐ", {"bold": True, "size": 10.5})],
        space_after=3.0,
    )

    amount_words = (data.get("amount_words") or "").strip() or number_to_vietnamese_words(data.get("total_payment", 0))
    _add_para(
        doc,
        [("Số tiền bằng chữ: ", {"bold": True}), (f"{amount_words}.", {"italic": True})],
        space_after=8.0,
    )

    # =====================================================================
    # 5. BẢNG THÔNG TIN TÀI KHOẢN THỤ HƯỞNG (17.5cm = 4.2cm + 13.3cm)
    #    Ẩn hoàn toàn nếu không có STK và không có Ngân hàng
    # =====================================================================
    if s_acc or s_bank:
        _add_para(
            doc,
            [("Thông tin tài khoản thụ hưởng:", {"bold": True})],
            space_before=2.0,
            space_after=4.0,
        )
        bank_rows = []
        if s_name:
            bank_rows.append(("Đơn vị thụ hưởng:", s_name.upper(), False))
        if s_acc:
            bank_rows.append(("Số tài khoản:", s_acc, True))
        if s_bank:
            bank_rows.append(("Tại ngân hàng:", s_bank, False))

        t_bank = doc.add_table(rows=len(bank_rows), cols=2)
        _set_table_borders(t_bank, bordered=True)
        _set_table_cell_margins(t_bank, top=70, bottom=70, left=120, right=120)
        _set_table_fixed_widths(t_bank, [4.2, 13.3])

        for r_idx, (lbl, val, val_bold) in enumerate(bank_rows):
            _write_cell_lines(t_bank.cell(r_idx, 0), [([(lbl, {"bold": True})], {"space_after": 0.0})])
            _write_cell_lines(t_bank.cell(r_idx, 1), [([(val, {"bold": val_bold})], {"space_after": 0.0})])

    # =====================================================================
    # 6. LỜI CẢM ƠN & KHỐI CHỮ KÝ (17.5cm = 8.75cm + 8.75cm, không viền)
    # =====================================================================
    _add_para(
        doc,
        [("Rất mong nhận được sự quan tâm và thanh toán của Quý Công ty. Xin trân trọng cảm ơn!", {})],
        space_before=10.0,
        space_after=12.0,
    )

    t_sig = doc.add_table(rows=1, cols=2)
    _set_table_borders(t_sig, bordered=False)
    _set_table_cell_margins(t_sig, top=20, bottom=20, left=40, right=40)
    _set_table_fixed_widths(t_sig, [8.75, 8.75])

    if include_customer_sign:
        _write_cell_lines(
            t_sig.cell(0, 0),
            [
                ([("XÁC NHẬN CỦA KHÁCH HÀNG", {"bold": True})], {"align": WD_ALIGN_PARAGRAPH.CENTER, "space_after": 2.0}),
                ([("(Ký, ghi rõ họ tên và đóng dấu)", {"size": 9.0, "italic": True})], {"align": WD_ALIGN_PARAGRAPH.CENTER, "space_after": 0.0}),
            ],
        )
    else:
        _clear_first_empty_para(t_sig.cell(0, 0))

    right_sig = [
        ([("ĐẠI DIỆN ĐƠN VỊ ĐỀ NGHỊ", {"bold": True})], {"align": WD_ALIGN_PARAGRAPH.CENTER, "space_after": 2.0}),
    ]
    if s_name:
        right_sig.append(([(s_name.upper(), {"bold": True})], {"align": WD_ALIGN_PARAGRAPH.CENTER, "space_after": 2.0}))
    right_sig.append(
        ([("(Ký, ghi rõ họ tên và đóng dấu)", {"size": 9.0, "italic": True})], {"align": WD_ALIGN_PARAGRAPH.CENTER, "space_after": 0.0})
    )
    _write_cell_lines(t_sig.cell(0, 1), right_sig)

    doc.save(output_docx)
