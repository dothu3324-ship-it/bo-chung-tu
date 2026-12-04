import math
import os
import re
import json
from copy import copy
from datetime import datetime, timedelta
from pypdf import PdfReader
import openpyxl
from openpyxl.styles import Alignment
from openpyxl.utils import column_index_from_string, get_column_letter
import docx


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATES_DIR = os.path.join(BASE_DIR, "templates")
CONFIG_FILE = os.path.join(BASE_DIR, "sellers_config.json")
DEFAULT_TEMPLATE_XLSX = os.path.join(TEMPLATES_DIR, "Mau_Bao_Gia.xlsx")
DEFAULT_TEMPLATE_DOCX = os.path.join(TEMPLATES_DIR, "Mau_DNTT.docx")

# Các nhãn trường phổ biến trên hóa đơn điện tử dùng để nhận biết điểm dừng khi nối dòng
FIELD_LABEL_RE = re.compile(
    r"^(?:"
    r"Đơn vị bán hàng|Người bán hàng|Mã số thuế|Địa chỉ|Điện thoại|Tel|Fax|Website|Email|"
    r"Số tài khoản|Ngân hàng|Họ tên người mua|Tên đơn vị|Hình thức thanh toán|"
    r"Ghi chú|STT|\(No\.\)|Ngày\s*\(date\)|Ký hiệu|Số\s*\(No\.\)|"
    r"Cộng tiền hàng|Thuế suất|TỔNG CỘNG|Số tiền viết bằng chữ|"
    r"Người mua hàng|Người bán hàng|Ký bởi|Ký ngày|Mã của cơ quan thuế|"
    r"Đơn vị cung cấp|Tra cứu hóa đơn"
    r")\b",
    re.IGNORECASE,
)


def resolve_template_path(path: str, default_path: str) -> str:
    """Resolve a template path against CWD, BASE_DIR, or templates/, falling back to default_path."""
    if path:
        if os.path.exists(path):
            return path
        rel_base = os.path.join(BASE_DIR, path)
        if os.path.exists(rel_base):
            return rel_base
        in_templates = os.path.join(TEMPLATES_DIR, os.path.basename(path))
        if os.path.exists(in_templates):
            return in_templates
    return default_path


def parse_vn_number(s: str):
    s = s.strip().replace(".", "").replace(",", ".")
    return float(s) if "." in s else int(s)


def make_short_code(company_name: str) -> str:
    words = [w for w in re.sub(r"[^\w\s]", "", company_name).split() if w]
    ignore = {
        "CÔNG", "TY", "TNHH", "CỔ", "PHẦN", "THƯƠNG", "MẠI",
        "VÀ", "DỊCH", "VỤ", "SẢN", "XUẤT", "ĐẦU", "TƯ"
    }
    filtered = [w for w in words if w.upper() not in ignore]
    if not filtered:
        return "KH"
    if len(filtered[-1]) <= 4 and any(ch.isdigit() for ch in filtered[-1]):
        return filtered[-1].upper()
    return "".join(w[0].upper() for w in filtered[:3])


def load_sellers_config(path: str = CONFIG_FILE) -> dict:
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def save_sellers_config(data: dict, path: str = CONFIG_FILE):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def _collect_multiline_matches(lines: list[str], pattern: re.Pattern) -> list[str]:
    """Extract all matches of `pattern` across `lines`, appending continuation lines
    that do not start with another known invoice field label."""
    results = []
    n = len(lines)
    for i, line in enumerate(lines):
        m = pattern.search(line)
        if not m:
            continue
        val = m.group(1).strip().strip(":")
        j = i + 1
        while j < n:
            nxt = lines[j].strip()
            if not nxt or FIELD_LABEL_RE.match(nxt):
                break
            # Dừng nếu dòng tiếp theo chứa nhãn kèm dấu hai chấm (vd: "Fax:", "Ngân hàng (Bank):")
            if re.match(r"^[A-Za-zÀ-ỹ\s\(\)\.'-]{2,40}:\s*", nxt) and not re.match(r"^(?:Số|Ngõ|Tổ|Khu|Phường|Quận|Huyện|Thành phố|Tỉnh|CN|Chi nhánh)\b", nxt, re.IGNORECASE):
                break
            val = f"{val} {nxt}".strip() if val else nxt
            j += 1
        results.append(val)
    return results


def extract_invoice_pdf(pdf_source) -> dict:
    """Extract invoice metadata and line items from a PDF file path or file-like object."""
    reader = PdfReader(pdf_source)
    full_text = "\n".join(page.extract_text() or "" for page in reader.pages)
    lines = [line.strip() for line in full_text.splitlines() if line.strip()]

    pdf_name = (
        str(pdf_source)
        if isinstance(pdf_source, (str, os.PathLike))
        else getattr(pdf_source, "name", "uploaded.pdf")
    )

    m_date = re.search(
        r"Ngày\s*\(date\)\s*(\d{1,2})\s*tháng\s*\(month\)\s*(\d{1,2})\s*năm\s*\(year\)\s*(\d{4})",
        full_text,
    )
    day, month, year = m_date.groups() if m_date else ("01", "01", "2026")

    m_no = re.search(r"Số\s*\(No\.\)\s*:\s*(\S+)", full_text)
    invoice_no = m_no.group(1) if m_no else ""

    m_serial = re.search(r"Ký hiệu\s*\(Serial\)\s*:\s*(\S+)", full_text)
    serial = m_serial.group(1) if m_serial else ""

    # Thông tin người bán
    m_seller = re.search(r"(?:Đơn vị bán hàng|Người bán hàng)[^:]*:\s*(.+)", full_text)
    seller_name = m_seller.group(1).strip() if m_seller else ""

    m_tel = re.search(r"(?:Điện thoại|Tel)[^:]*:\s*([^\n]+)", full_text)
    seller_tel = ""
    if m_tel:
        raw_tel = m_tel.group(1)
        raw_tel = re.split(r"\bFax\b|\bWebsite\b", raw_tel, maxsplit=1)[0]
        seller_tel = raw_tel.strip().strip(":")

    m_email = re.search(r"Email\s*:\s*([^\s\n]+)", full_text)
    seller_email = m_email.group(1).strip() if m_email else ""

    tax_codes = re.findall(r"Mã số thuế\s*\(Tax code\)\s*:\s*(\S+)", full_text)
    seller_tax = tax_codes[0].strip() if len(tax_codes) >= 1 else ""
    buyer_tax = tax_codes[1].strip() if len(tax_codes) >= 2 else ""

    # Trích xuất Địa chỉ (hỗ trợ nối dòng khi địa chỉ dài bị xuống dòng)
    addr_pattern = re.compile(r"Địa chỉ\s*(?:\(Address\))?\s*:\s*(.*)")
    addresses = _collect_multiline_matches(lines, addr_pattern)
    seller_address = addresses[0].strip() if len(addresses) >= 1 else ""
    buyer_address = addresses[1].strip() if len(addresses) >= 2 else ""

    accounts = re.findall(r"Số tài khoản\s*\(Account No\.\)\s*:\s*([^\n]+)", full_text)
    seller_acc = ""
    if accounts:
        seller_acc = re.split(r"Ngân hàng\s*(?:\(Bank\))?", accounts[0], maxsplit=1)[0].strip().strip(":")

    # Trích xuất Ngân hàng (hỗ trợ nối dòng khi tên ngân hàng dài bị xuống dòng)
    bank_pattern = re.compile(r"Ngân hàng\s*(?:\(Bank\))?\s*:\s*(.*)")
    banks = _collect_multiline_matches(lines, bank_pattern)
    seller_bank = banks[0].strip() if banks else ""

    # Thông tin người mua
    m_buyer = re.search(r"Tên đơn vị\s*\(Company's name\)\s*:\s*(.+)", full_text)
    buyer_name = m_buyer.group(1).strip() if m_buyer else ""

    m_vat_rate = re.search(r"Thuế suất GTGT\s*\(VAT rate\)\s*:\s*(\d+%)", full_text)
    vat_rate = m_vat_rate.group(1) if m_vat_rate else "8%"

    m_total = re.search(
        r"TỔNG CỘNG TIỀN THANH TOÁN\s*\(Total payment\)\s*:\s*([\d\.,]+)", full_text
    )
    total_payment_str = m_total.group(1).strip() if m_total else "0"

    m_words = re.search(
        r"Số tiền viết bằng chữ\s*\(Amount in words\)\s*:\s*(.+)", full_text
    )
    amount_words = m_words.group(1).strip().rstrip(".") if m_words else ""

    # Danh sách hàng hóa
    items = []
    start_idx, end_idx = -1, len(lines)
    for i, line in enumerate(lines):
        if re.match(r"^1\s+2\s+3\s+4\s+5\s+6", line):
            start_idx = i + 1
        elif line.startswith("Cộng tiền hàng"):
            end_idx = i
            break

    if start_idx != -1:
        item_pattern = re.compile(
            r"^(\d+)\s+(.+?)\s+(\S+)\s+([\d\.,]+)\s+([\d\.,]+)\s+([\d\.,]+)$"
        )
        for line in lines[start_idx:end_idx]:
            m = item_pattern.match(line)
            if m:
                stt, name, unit, qty, price, amount = m.groups()
                items.append({
                    "stt": int(stt),
                    "name": name.strip(),
                    "unit": unit.strip(),
                    "qty": parse_vn_number(qty),
                    "price": parse_vn_number(price),
                    "amount": parse_vn_number(amount),
                })
            elif items:
                items[-1]["name"] += " " + line.strip()

    inv_dt = datetime(int(year), int(month), int(day))
    q_dt = inv_dt - timedelta(days=1)

    return {
        "pdf_path": pdf_name,
        "day": day.zfill(2),
        "month": month.zfill(2),
        "year": year,
        "invoice_no": invoice_no,
        "serial": serial,
        "buyer_name": buyer_name,
        "buyer_tax": buyer_tax,
        "buyer_address": buyer_address,
        "customer_code": make_short_code(buyer_name),
        "quote_date_str": f"Hải Phòng, ngày {q_dt.day:02d} tháng {q_dt.month:02d} năm {q_dt.year}",
        "items": items,
        "vat_rate": vat_rate,
        "total_payment_str": total_payment_str,
        "amount_words": amount_words,
        "seller": {
            "name": seller_name,
            "tax": seller_tax,
            "address": seller_address,
            "tel": seller_tel,
            "email": seller_email,
            "account": seller_acc,
            "bank": seller_bank,
            "template_xlsx": "templates/Mau_Bao_Gia.xlsx",
            "template_docx": "templates/Mau_DNTT.docx",
        },
    }


def copy_row_style(ws, src_row: int, dst_row: int, max_col: int):
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    for col in range(1, max_col + 1):
        src = ws.cell(src_row, col)
        dst = ws.cell(dst_row, col)
        if src.has_style:
            dst.font = copy(src.font)
            dst.fill = copy(src.fill)
            dst.border = copy(src.border)
            dst.alignment = copy(src.alignment)
            dst.number_format = src.number_format


def replace_text_in_sheet(ws, old_to_new: dict, regex_cleanups: list[tuple[re.Pattern, str]] | None = None):
    valid_keys = sorted((k for k in old_to_new if k), key=len, reverse=True)
    combined_pat = re.compile("|".join(re.escape(k) for k in valid_keys)) if valid_keys else None

    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str):
                val = cell.value
                if regex_cleanups:
                    for pat, repl in regex_cleanups:
                        val = pat.sub(repl, val)
                if combined_pat:
                    val = combined_pat.sub(lambda m: old_to_new[m.group(0)], val)
                cell.value = val


def _get_effective_cell_char_width(ws, row_idx: int, col_letter: str) -> float:
    """Estimate visible character capacity of a cell (including merged horizontal span)."""
    col_idx = column_index_from_string(col_letter)
    min_c, max_c = col_idx, col_idx
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row_idx <= rng.max_row and rng.min_col <= col_idx <= rng.max_col:
            min_c, max_c = rng.min_col, rng.max_col
            break

    total_width = 0.0
    for c in range(min_c, max_c + 1):
        c_letter = get_column_letter(c)
        w = ws.column_dimensions[c_letter].width
        total_width += float(w) if w else 10.0

    # Trừ hao cho font chữ lớn / in đậm / padding
    cell = ws[f"{col_letter}{row_idx}"]
    font_size = cell.font.size if cell.font and cell.font.size else 11
    scale = 11.0 / max(font_size, 8.0)
    return max(12.0, total_width * 0.85 * scale)


def auto_fit_row_height(
    ws,
    row_idx: int,
    col_letter: str = "A",
    min_height: float = 18.0,
    line_height: float = 16.5,
):
    """Enable wrap_text on a cell and adjust row height to prevent text clipping."""
    cell = ws[f"{col_letter}{row_idx}"]
    text = "" if cell.value is None else str(cell.value).strip()

    orig_align = cell.alignment
    h_align = orig_align.horizontal if orig_align and orig_align.horizontal else "left"
    cell.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)

    if not text:
        return

    char_cap = _get_effective_cell_char_width(ws, row_idx, col_letter)
    total_lines = 0
    for paragraph in text.splitlines():
        p_len = len(paragraph.strip())
        total_lines += max(1, math.ceil(p_len / char_cap))

    font_size = cell.font.size if cell.font and cell.font.size else 11
    effective_line_h = max(line_height, font_size * 1.45)
    ws.row_dimensions[row_idx].height = max(min_height, total_lines * effective_line_h + 4.0)


def _build_seller_replacements(seller: dict) -> tuple[dict, list[tuple[re.Pattern, str]]]:
    """Build exact string replacements and regex cleanups so empty fields never retain sample data."""
    s_name = (seller.get("name") or "").strip()
    s_addr = (seller.get("address") or "").strip()
    s_tel = (seller.get("tel") or "").strip()
    s_email = (seller.get("email") or "").strip()
    s_acc = (seller.get("account") or "").strip()
    s_bank = (seller.get("bank") or "").strip()

    replacements = {}
    regex_cleanups: list[tuple[re.Pattern, str]] = []

    if s_name:
        replacements["CÔNG TY TNHH THỊNH HƯỜNG"] = s_name
        replacements["Công ty Thịnh Hường"] = s_name
    else:
        replacements["CÔNG TY TNHH THỊNH HƯỜNG"] = ""
        replacements["Công ty Thịnh Hường"] = ""

    # Thay chuỗi dài hơn trước để tránh lặp ", Việt Nam"
    if s_addr:
        replacements["Số 80 Tôn Đản, Phường Hồng Bàng, Thành phố Hải Phòng, Việt Nam"] = s_addr
        replacements["Số 80 Tôn Đản, Phường Hồng Bàng, Thành phố Hải Phòng"] = s_addr
    else:
        regex_cleanups.append((
            re.compile(r"Địa chỉ\s*:\s*Số 80 Tôn Đản, Phường Hồng Bàng, Thành phố Hải Phòng(?:,\s*Việt Nam)?", re.IGNORECASE),
            "",
        ))
        replacements["Số 80 Tôn Đản, Phường Hồng Bàng, Thành phố Hải Phòng, Việt Nam"] = ""
        replacements["Số 80 Tôn Đản, Phường Hồng Bàng, Thành phố Hải Phòng"] = ""

    if s_tel:
        replacements["0333.636.699"] = s_tel
    else:
        regex_cleanups.append((
            re.compile(r"Điện thoại\s*:\s*0333\.636\.699\s*", re.IGNORECASE),
            "",
        ))
        replacements["0333.636.699"] = ""

    if s_email:
        replacements["vongbithinhhuong@gmail.com"] = s_email
    else:
        regex_cleanups.append((
            re.compile(r"\s*Email\s*:\s*vongbithinhhuong@gmail\.com\s*", re.IGNORECASE),
            "",
        ))
        replacements["vongbithinhhuong@gmail.com"] = ""

    if s_acc:
        replacements["26826866666"] = s_acc
    else:
        regex_cleanups.append((
            re.compile(r"(?:Số\s*)?Tài khoản\s*:\s*26826866666\s*", re.IGNORECASE),
            "",
        ))
        replacements["26826866666"] = ""

    if s_bank:
        replacements["Á Châu - ACB Bank Hải Phòng"] = s_bank
    else:
        regex_cleanups.append((
            re.compile(r"\s*Ngân hàng\s*(?:\(Bank\))?\s*:\s*Á Châu - ACB Bank Hải Phòng\s*", re.IGNORECASE),
            "",
        ))
        replacements["Á Châu - ACB Bank Hải Phòng"] = ""

    return replacements, regex_cleanups


def generate_excel_docs(
    data: dict,
    output_xlsx: str,
    export_bg: bool = True,
    export_bbbg: bool = True,
):
    seller = data["seller"]
    template_xlsx = resolve_template_path(seller.get("template_xlsx", ""), DEFAULT_TEMPLATE_XLSX)
    wb = openpyxl.load_workbook(template_xlsx)
    day, month, year = data["day"], data["month"], data["year"]
    items = data["items"]

    seller_replacements, regex_cleanups = _build_seller_replacements(seller)
    s_tel = (seller.get("tel") or "").strip()
    s_email = (seller.get("email") or "").strip()
    s_acc = (seller.get("account") or "").strip()
    s_bank = (seller.get("bank") or "").strip()

    # ==========================
    # 1. XỬ LÝ SHEET BBBG
    # ==========================
    if "BBBG" in wb.sheetnames and export_bbbg:
        ws = wb["BBBG"]
        replace_text_in_sheet(ws, seller_replacements, regex_cleanups)
        ws["C6"] = f"Hải Phòng, ngày {day} tháng {month} năm {year}"
        ws["A11"] = f"BÊN NHẬN: {data['buyer_name']}"
        ws["A12"] = f"Địa chỉ: {data['buyer_address']}"

        # Merge A12:G12 nếu chưa merge để địa chỉ bên nhận hiển thị hết chiều rộng khi wrap_text
        if "A12:G12" not in [str(r) for r in ws.merged_cells.ranges]:
            ws.merge_cells("A12:G12")

        # Bật wrap_text và tự tính chiều cao cho thông tin bên giao & bên nhận
        auto_fit_row_height(ws, 7, "A", min_height=19.5)
        auto_fit_row_height(ws, 8, "A", min_height=19.5)
        auto_fit_row_height(ws, 11, "A", min_height=19.5)
        auto_fit_row_height(ws, 12, "A", min_height=19.5)

        base_capacity = 35
        extra_rows = max(0, len(items) - base_capacity)
        if extra_rows > 0:
            for rng in ["A53:G53", "A56:B56"]:
                if rng in [str(r) for r in ws.merged_cells.ranges]:
                    ws.unmerge_cells(rng)
            ws.insert_rows(52, amount=extra_rows)
            for r in range(52, 52 + extra_rows):
                copy_row_style(ws, 51, r, 7)
            ws.merge_cells(f"A{53 + extra_rows}:G{53 + extra_rows}")
            ws.merge_cells(f"A{56 + extra_rows}:B{56 + extra_rows}")

        end_item_row = 51 + extra_rows

        for idx, item in enumerate(items):
            r = 17 + idx
            ws[f"A{r}"] = item["stt"]
            ws[f"B{r}"] = item["name"]
            ws[f"C{r}"] = item["unit"]
            ws[f"D{r}"] = item["qty"]

            orig_align = ws[f"B{r}"].alignment
            h_align = orig_align.horizontal if orig_align and orig_align.horizontal else "left"
            ws[f"B{r}"].alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)

            name_len = len(item["name"])
            est_lines = max(1, (name_len // 40) + (1 if name_len % 40 else 0))
            ws.row_dimensions[r].height = 18 if est_lines <= 1 else est_lines * 16

        for r in range(17 + len(items), end_item_row + 1):
            for col in ("A", "B", "C", "D", "E", "F", "G"):
                ws[f"{col}{r}"] = None
            ws.row_dimensions[r].hidden = True

        total_row = end_item_row + 1
        ws[f"D{total_row}"] = f"=SUM(D17:D{end_item_row})"
        ws[f"F{total_row}"] = f"=SUM(F17:F{end_item_row})"

    # ==========================
    # 2. XỬ LÝ SHEET BÁO GIÁ
    # ==========================
    if "Bao Gia" in wb.sheetnames and export_bg:
        ws = wb["Bao Gia"]
        replace_text_in_sheet(ws, seller_replacements, regex_cleanups)

        # Dọn gọn dòng 3 (SĐT & Email): ẩn dòng nếu cả hai đều rỗng
        if not s_tel and not s_email:
            for col in ("A", "B", "C", "D", "E", "F", "G", "H"):
                cell = ws[f"{col}3"]
                if not isinstance(cell, openpyxl.cell.cell.MergedCell):
                    cell.value = None
            ws.row_dimensions[3].hidden = True
        else:
            if isinstance(ws["A3"].value, str):
                ws["A3"] = ws["A3"].value.strip()
            ws.row_dimensions[3].hidden = False

        # Dọn gọn dòng 4 (STK & Ngân hàng): ẩn dòng nếu cả hai đều rỗng
        if not s_acc and not s_bank:
            for col in ("A", "B", "C", "D", "E", "F", "G", "H"):
                cell = ws[f"{col}4"]
                if not isinstance(cell, openpyxl.cell.cell.MergedCell):
                    cell.value = None
            ws.row_dimensions[4].hidden = True
        else:
            if isinstance(ws["A4"].value, str):
                ws["A4"] = ws["A4"].value.strip()
            ws.row_dimensions[4].hidden = False

        ws["A7"] = f"Kính gửi: {data['buyer_name']}"
        ws["A8"] = f"Địa chỉ: {data['buyer_address']}"

        # Bật wrap_text và tự tính lại chiều cao dòng cho tiêu đề người bán (1-4) & khách hàng (7-8)
        auto_fit_row_height(ws, 1, "A", min_height=28.5)
        auto_fit_row_height(ws, 2, "A", min_height=18.0)
        if not ws.row_dimensions[3].hidden:
            auto_fit_row_height(ws, 3, "A", min_height=18.0)
        if not ws.row_dimensions[4].hidden:
            auto_fit_row_height(ws, 4, "A", min_height=18.0)
        auto_fit_row_height(ws, 7, "A", min_height=24.0)
        auto_fit_row_height(ws, 8, "A", min_height=24.0)
        auto_fit_row_height(ws, 10, "A", min_height=19.5)

        base_capacity = 35
        extra_rows = max(0, len(items) - base_capacity)
        if extra_rows > 0:
            merged_bottom = [
                "A61:C61", "D63:H63", "E64:H64",
                "A65:B65", "A66:B66", "A67:B67", "A68:B68", "D69:H69"
            ]
            for rng in merged_bottom:
                if rng in [str(r) for r in ws.merged_cells.ranges]:
                    ws.unmerge_cells(rng)
            ws.insert_rows(50, amount=extra_rows)
            for r in range(50, 50 + extra_rows):
                copy_row_style(ws, 49, r, 8)
            for rng in merged_bottom:
                c1, c2 = rng.split(":")
                col1, row1 = re.match(r"([A-Z]+)(\d+)", c1).groups()
                col2, row2 = re.match(r"([A-Z]+)(\d+)", c2).groups()
                ws.merge_cells(f"{col1}{int(row1)+extra_rows}:{col2}{int(row2)+extra_rows}")

        end_item_row = 49 + extra_rows

        for idx, item in enumerate(items):
            r = 15 + idx
            ws[f"A{r}"] = item["stt"]
            ws[f"B{r}"] = item["name"]
            ws[f"D{r}"] = item["unit"]
            ws[f"E{r}"] = item["qty"]
            ws[f"F{r}"] = item["price"]
            ws[f"G{r}"] = f"=F{r}*E{r}"

            orig_align = ws[f"B{r}"].alignment
            h_align = orig_align.horizontal if orig_align and orig_align.horizontal else "left"
            ws[f"B{r}"].alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)

            name_len = len(item["name"])
            est_lines = max(1, (name_len // 40) + (1 if name_len % 40 else 0))
            ws.row_dimensions[r].height = 18 if est_lines <= 1 else est_lines * 16

        for r in range(15 + len(items), end_item_row + 1):
            for col in ("A", "B", "C", "D", "E", "F", "G", "H"):
                ws[f"{col}{r}"] = None
            ws.row_dimensions[r].hidden = True

        row_sub = end_item_row + 1
        row_vat = end_item_row + 2
        row_tot = end_item_row + 3

        ws[f"E{row_sub}"] = f"=SUM(E15:E{end_item_row})"
        ws[f"G{row_sub}"] = f"=SUM(G15:G{end_item_row})"
        ws[f"B{row_vat}"] = f"Thuế VAT {data['vat_rate']}"
        ws[f"G{row_vat}"] = f"=G{row_sub}*{data['vat_rate']}"
        ws[f"G{row_tot}"] = f"=SUM(G{row_sub}:G{row_vat})"

        row_date = 63 + extra_rows
        ws[f"D{row_date}"] = data["quote_date_str"]

    for name in list(wb.sheetnames):
        if name == "Bao Gia" and not export_bg:
            wb.remove(wb[name])
        elif name == "BBBG" and not export_bbbg:
            wb.remove(wb[name])

    wb.save(output_xlsx)


def set_paragraph_runs(paragraph, parts):
    if not paragraph.runs:
        for text, bold, italic in parts:
            r = paragraph.add_run(text)
            r.bold = bold
            r.italic = italic
        return
    base_font = paragraph.runs[0].font
    font_name = base_font.name
    font_size = base_font.size
    for r in paragraph.runs:
        r.text = ""
    for i, (text, bold, italic) in enumerate(parts):
        r = paragraph.runs[0] if i == 0 else paragraph.add_run()
        r.text = text
        r.bold = bold
        r.italic = italic
        if font_name:
            r.font.name = font_name
        if font_size:
            r.font.size = font_size


def generate_dntt_doc(data: dict, output_docx: str):
    seller = data["seller"]
    template_docx = resolve_template_path(seller.get("template_docx", ""), DEFAULT_TEMPLATE_DOCX)
    doc = docx.Document(template_docx)
    day, month, year = data["day"], data["month"], data["year"]
    buyer = data["buyer_name"]
    code = data["customer_code"] or make_short_code(buyer)
    s_name = seller.get("name") or "CÔNG TY TNHH THỊNH HƯỜNG"

    for p in doc.paragraphs:
        if "CÔNG TY TNHH THỊNH HƯỜNG" in p.text:
            for r in p.runs:
                if "CÔNG TY TNHH THỊNH HƯỜNG" in r.text:
                    r.text = r.text.replace("CÔNG TY TNHH THỊNH HƯỜNG", s_name)
        if "Công ty TNHH Thịnh Hường" in p.text:
            for r in p.runs:
                if "Công ty TNHH Thịnh Hường" in r.text:
                    r.text = r.text.replace("Công ty TNHH Thịnh Hường", s_name)

    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for r in p.runs:
                        if "CÔNG TY TNHH THỊNH HƯỜNG" in r.text:
                            r.text = r.text.replace("CÔNG TY TNHH THỊNH HƯỜNG", s_name)

    cell_so = doc.tables[0].cell(1, 0)
    set_paragraph_runs(cell_so.paragraphs[0], [(f"Số:\xa0       /{code}/DNTT", True, None)])
    set_paragraph_runs(doc.paragraphs[0], [(f"Hải Phòng, ngày {day} tháng {month} năm {year}", None, True)])
    set_paragraph_runs(doc.paragraphs[2], [("Kính gửi:  ", True, None), (buyer, True, None)])
    set_paragraph_runs(doc.paragraphs[3], [(f"- Căn cứ báo giá đã ký giữa {s_name} và {buyer};", None, True)])
    set_paragraph_runs(doc.paragraphs[8], [
        ("Số hóa đơn:", True, None), (f" {data['invoice_no']}  |  ", None, None),
        ("Ngày xuất hóa đơn:", True, None), (f" {day}/{month}/{year}", None, None)
    ])
    set_paragraph_runs(doc.paragraphs[9], [
        ("Tổng số tiền thanh toán:", True, None), (f"  {data['total_payment_str']}  VNĐ", True, None)
    ])
    set_paragraph_runs(doc.paragraphs[10], [
        ("Bằng chữ:", True, None), (" ", None, None), (data["amount_words"], None, True), (".", None, None)
    ])

    if len(doc.tables) >= 2:
        t_bank = doc.tables[1]
        if len(t_bank.rows) >= 3:
            set_paragraph_runs(t_bank.cell(0, 1).paragraphs[0], [(s_name, None, None)])
            set_paragraph_runs(t_bank.cell(1, 1).paragraphs[0], [(seller.get("account", ""), True, None)])
            set_paragraph_runs(t_bank.cell(2, 1).paragraphs[0], [(seller.get("bank", ""), None, None)])
    doc.save(output_docx)
