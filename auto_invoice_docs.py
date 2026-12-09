import os
import re
import json
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from copy import copy
from datetime import datetime, timedelta
from pypdf import PdfReader
import openpyxl
from openpyxl.styles import Alignment
import docx


CONFIG_FILE = "sellers_config.json"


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


def extract_invoice_pdf(pdf_path: str) -> dict:
    reader = PdfReader(pdf_path)
    full_text = "\n".join(page.extract_text() or "" for page in reader.pages)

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

    addresses = re.findall(r"Địa chỉ\s*\(Address\)\s*:\s*(.+)", full_text)
    seller_address = addresses[0].strip() if len(addresses) >= 1 else ""
    buyer_address = addresses[1].strip() if len(addresses) >= 2 else ""

    accounts = re.findall(r"Số tài khoản\s*\(Account No\.\)\s*:\s*([^\n]+)", full_text)
    seller_acc = ""
    if accounts:
        seller_acc = re.split(r"Ngân hàng\s*\(Bank\)", accounts[0], maxsplit=1)[0].strip().strip(":")

    banks = re.findall(r"Ngân hàng\s*\(Bank\)\s*:\s*([^\n]+)", full_text)
    seller_bank = banks[0].strip().strip(":") if banks else ""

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

    # Danh sách hàng hóa (duyệt từng trang để hỗ trợ hóa đơn nhiều trang)
    items = []
    item_pattern = re.compile(
        r"^(\d+)\s+(.+?)\s+(\S+)\s+(\d+(?:[.,]\d+)*)\s+(\d+(?:[.,]\d+)*)\s+(\d+(?:[.,]\d+)*)$"
    )
    stt_start_pattern = re.compile(r"^(\d+)(?:\s+.*)?$")
    header_pattern = re.compile(r"^1\s+2\s+3\s+4\s+5\s+6\b")
    footer_prefixes = (
        "Đơn vị cung cấp dịch vụ Hóa đơn điện tử",
        "Tra cứu hóa đơn điện tử",
        "Mã của cơ quan thuế",
    )
    page_marker_pattern = re.compile(r"^(?:\(\s*)?Trang\s+\d+\s*/\s*\d+", re.IGNORECASE)

    def _append_item(match):
        stt, name, unit, qty, price, amount = match.groups()
        items.append({
            "stt": int(stt),
            "name": re.sub(r"\s+", " ", name).strip(),
            "unit": unit.strip(),
            "qty": parse_vn_number(qty),
            "price": parse_vn_number(price),
            "amount": parse_vn_number(amount),
        })

    def _flush_pending_to_prev(pending_lines):
        if pending_lines and items:
            leftover = " ".join(pending_lines).strip()
            if leftover and not leftover.isdigit():
                items[-1]["name"] = f"{items[-1]['name']} {leftover}".strip()
        pending_lines.clear()

    reached_total = False
    for page in reader.pages:
        if reached_total:
            break
        page_text = page.extract_text() or ""
        page_lines = [line.strip() for line in page_text.splitlines() if line.strip()]
        in_table = False
        pending_lines = []

        for line in page_lines:
            if not in_table:
                if header_pattern.match(line):
                    in_table = True
                continue

            if line.startswith("Cộng tiền hàng"):
                _flush_pending_to_prev(pending_lines)
                in_table = False
                reached_total = True
                break

            if line.startswith(footer_prefixes) or page_marker_pattern.match(line):
                _flush_pending_to_prev(pending_lines)
                in_table = False
                break

            expected_stt = (items[-1]["stt"] + 1) if items else 1
            m_direct = item_pattern.match(line)

            if not pending_lines:
                if m_direct:
                    _append_item(m_direct)
                else:
                    m_stt = stt_start_pattern.match(line)
                    if m_stt and int(m_stt.group(1)) == expected_stt:
                        pending_lines.append(line)
                    elif items:
                        items[-1]["name"] += " " + line
            else:
                if m_direct and int(m_direct.group(1)) == expected_stt:
                    _flush_pending_to_prev(pending_lines)
                    _append_item(m_direct)
                else:
                    pending_lines.append(line)
                    m_combined = item_pattern.match(" ".join(pending_lines))
                    if m_combined:
                        _append_item(m_combined)
                        pending_lines.clear()

        _flush_pending_to_prev(pending_lines)

    inv_dt = datetime(int(year), int(month), int(day))
    q_dt = inv_dt - timedelta(days=1)

    return {
        "pdf_path": pdf_path,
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
            "template_xlsx": "TH - X4 -BBGH - HD 993.xlsx",
            "template_docx": "De nghi thanh toan HD 964 (MS).docx",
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


def replace_text_in_sheet(ws, old_to_new: dict):
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str):
                val = cell.value
                for old_s, new_s in old_to_new.items():
                    if old_s and old_s in val:
                        val = val.replace(old_s, new_s)
                cell.value = val


def generate_excel_docs(
    data: dict,
    output_xlsx: str,
    export_bg: bool = True,
    export_bbbg: bool = True,
):
    seller = data["seller"]
    template_xlsx = seller["template_xlsx"]
    wb = openpyxl.load_workbook(template_xlsx)
    day, month, year = data["day"], data["month"], data["year"]
    items = data["items"]

    seller_replacements = {}
    if seller.get("name"):
        seller_replacements["CÔNG TY TNHH THỊNH HƯỜNG"] = seller["name"]
        seller_replacements["Công ty Thịnh Hường"] = seller["name"]
    if seller.get("address"):
        seller_replacements["Số 80 Tôn Đản, Phường Hồng Bàng, Thành phố Hải Phòng"] = seller["address"]
    if seller.get("tel"):
        seller_replacements["0333.636.699"] = seller["tel"]
    if seller.get("email"):
        seller_replacements["vongbithinhhuong@gmail.com"] = seller["email"]
    if seller.get("account"):
        seller_replacements["26826866666"] = seller["account"]
    if seller.get("bank"):
        seller_replacements["Á Châu - ACB Bank Hải Phòng"] = seller["bank"]

    # ==========================
    # 1. XỬ LÝ SHEET BBBG
    # ==========================
    if "BBBG" in wb.sheetnames and export_bbbg:
        ws = wb["BBBG"]
        replace_text_in_sheet(ws, seller_replacements)
        ws["C6"] = f"Hải Phòng, ngày {day} tháng {month} năm {year}"
        ws["A11"] = f"BÊN NHẬN: {data['buyer_name']}"
        ws["A12"] = f"Địa chỉ: {data['buyer_address']}"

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

        # Ghi danh sách hàng hóa và căn chỉnh chiều cao
        for idx, item in enumerate(items):
            r = 17 + idx
            ws[f"A{r}"] = item["stt"]
            ws[f"B{r}"] = item["name"]
            ws[f"C{r}"] = item["unit"]
            ws[f"D{r}"] = item["qty"]

            # Căn giữa và tự động xuống dòng cho ô Tên hàng
            orig_align = ws[f"B{r}"].alignment
            h_align = orig_align.horizontal if orig_align and orig_align.horizontal else "left"
            ws[f"B{r}"].alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)

            # Tính toán chiều cao (khoảng 40 ký tự/dòng)
            name_len = len(item["name"])
            est_lines = max(1, (name_len // 40) + (1 if name_len % 40 else 0))
            ws.row_dimensions[r].height = 18 if est_lines <= 1 else est_lines * 16

        # XÓA DỮ LIỆU & ẨN TOÀN BỘ CÁC DÒNG THỪA KHÔNG DÙNG ĐẾN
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
        replace_text_in_sheet(ws, seller_replacements)
        ws["A7"] = f"Kính gửi: {data['buyer_name']}"
        ws["A8"] = f"Địa chỉ: {data['buyer_address']}"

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

        # Ghi danh sách hàng hóa và căn chỉnh chiều cao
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

        # XÓA DỮ LIỆU & ẨN TOÀN BỘ CÁC DÒNG THỪA KHÔNG DÙNG ĐẾN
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
    doc = docx.Document(seller["template_docx"])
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
            if seller.get("account"):
                set_paragraph_runs(t_bank.cell(1, 1).paragraphs[0], [(seller["account"], True, None)])
            if seller.get("bank"):
                set_paragraph_runs(t_bank.cell(2, 1).paragraphs[0], [(seller["bank"], None, None)])
    doc.save(output_docx)


class InvoiceApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Xuất Chứng Từ Từ Hóa Đơn PDF (Báo Giá / BBBG / ĐNTT)")
        self.geometry("980x640")
        self.invoices = []
        self.sellers_cfg = load_sellers_config()
        self.current_idx = None
        self._build_ui()

    def _build_ui(self):
        top_frame = ttk.LabelFrame(self, text="1. Import hóa đơn & Chọn chứng từ xuất", padding=10)
        top_frame.pack(fill="x", padx=10, pady=(10, 5))
        ttk.Button(top_frame, text="Import PDF...", command=self.import_pdfs).grid(row=0, column=0, padx=(0, 6))
        ttk.Button(top_frame, text="Xóa hóa đơn chọn", command=self.remove_selected).grid(row=0, column=1, padx=(0, 18))
        self.var_bg, self.var_bbbg, self.var_dntt = tk.BooleanVar(value=True), tk.BooleanVar(value=True), tk.BooleanVar(value=True)
        ttk.Checkbutton(top_frame, text="Báo giá", variable=self.var_bg).grid(row=0, column=2, padx=6)
        ttk.Checkbutton(top_frame, text="Biên bản bàn giao", variable=self.var_bbbg).grid(row=0, column=3, padx=6)
        ttk.Checkbutton(top_frame, text="Đề nghị thanh toán", variable=self.var_dntt).grid(row=0, column=4, padx=6)
        ttk.Button(top_frame, text="Xuất hàng loạt", command=self.export_batch).grid(row=0, column=5, padx=(18, 0))
        ttk.Label(top_frame, text="Thư mục xuất:").grid(row=1, column=0, sticky="w", pady=(8, 0))
        self.var_out_dir = tk.StringVar(value="output")
        ttk.Entry(top_frame, textvariable=self.var_out_dir, width=45).grid(row=1, column=1, columnspan=3, sticky="we", pady=(8, 0), padx=4)
        ttk.Button(top_frame, text="Chọn thư mục...", command=self.choose_out_dir).grid(row=1, column=4, pady=(8, 0))

        mid_frame = ttk.Frame(self)
        mid_frame.pack(fill="both", expand=True, padx=10, pady=5)
        left_frame = ttk.LabelFrame(mid_frame, text="Danh sách hóa đơn đã import", padding=8)
        left_frame.pack(side="left", fill="both", expand=True, padx=(0, 5))
        self.tree = ttk.Treeview(left_frame, columns=("no", "date", "buyer", "total"), show="headings", height=16)
        self.tree.heading("no", text="Số HĐ"); self.tree.heading("date", text="Ngày HĐ")
        self.tree.heading("buyer", text="Khách hàng"); self.tree.heading("total", text="Tổng tiền")
        self.tree.column("no", width=65, anchor="center"); self.tree.column("date", width=90, anchor="center")
        self.tree.column("buyer", width=230); self.tree.column("total", width=105, anchor="e")
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", self.on_select_invoice)

        right_frame = ttk.LabelFrame(mid_frame, text="2. Thông tin người bán & chứng từ (tự nhận / chỉnh sửa)", padding=10)
        right_frame.pack(side="right", fill="both", expand=True, padx=(5, 0))
        self.fields = {}
        labels = [("Mã KH (số ĐNTT)", "customer_code"), ("Ngày báo giá", "quote_date_str"),
                  ("Tên người bán", "seller_name"), ("MST người bán", "seller_tax"),
                  ("Địa chỉ người bán", "seller_address"), ("Điện thoại", "seller_tel"),
                  ("Email", "seller_email"), ("Số tài khoản", "seller_account"),
                  ("Ngân hàng", "seller_bank"), ("File Excel mẫu", "template_xlsx"),
                  ("File Word mẫu", "template_docx")]
        for r_idx, (lbl, key) in enumerate(labels):
            ttk.Label(right_frame, text=lbl).grid(row=r_idx, column=0, sticky="w", pady=3)
            var = tk.StringVar()
            entry = ttk.Entry(right_frame, textvariable=var, width=42)
            entry.grid(row=r_idx, column=1, sticky="we", pady=3, padx=(6, 4))
            self.fields[key] = var
            if key in ("template_xlsx", "template_docx"):
                ttk.Button(right_frame, text="...", width=3, command=lambda k=key: self.browse_file(k, [(k.split("_")[1].capitalize(), f"*.{k.split('_')[1]}")])).grid(row=r_idx, column=2)

        btn_save_box = ttk.Frame(right_frame)
        btn_save_box.grid(row=len(labels), column=0, columnspan=3, pady=(10, 0), sticky="e")
        ttk.Button(btn_save_box, text="Áp dụng cho hóa đơn này", command=self.apply_to_current).pack(side="left", padx=4)
        ttk.Button(btn_save_box, text="Lưu cấu hình người bán (theo MST)", command=self.save_seller_profile).pack(side="left", padx=4)

        log_frame = ttk.LabelFrame(self, text="Trạng thái xử lý", padding=6)
        log_frame.pack(fill="both", padx=10, pady=(0, 10))
        self.txt_log = tk.Text(log_frame, height=6, state="disabled")
        self.txt_log.pack(fill="both", expand=True)

    def log(self, msg: str):
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", msg + "\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def choose_out_dir(self):
        folder = filedialog.askdirectory()
        if folder: self.var_out_dir.set(folder)

    def browse_file(self, key: str, filetypes):
        if p := filedialog.askopenfilename(filetypes=filetypes):
            self.fields[key].set(p)

    def import_pdfs(self):
        paths = filedialog.askopenfilenames(title="Chọn một hoặc nhiều file PDF hóa đơn", filetypes=[("PDF files", "*.pdf")])
        for p in paths:
            try:
                inv = extract_invoice_pdf(p)
                if tax := inv["seller"].get("tax", ""):
                    if tax in self.sellers_cfg:
                        for k, v in self.sellers_cfg[tax].items():
                            if v: inv["seller"][k] = v
                self.invoices.append(inv)
                self.tree.insert("", "end", values=(inv["invoice_no"], f"{inv['day']}/{inv['month']}/{inv['year']}", inv["buyer_name"], inv["total_payment_str"]))
                self.log(f"Đã import HĐ số {inv['invoice_no']} - {inv['buyer_name']}")
            except Exception as e:
                self.log(f"[LỖI] Không đọc được {os.path.basename(p)}: {e}")
        if self.invoices and self.current_idx is None:
            self.tree.selection_set(self.tree.get_children()[0])
            self.on_select_invoice()

    def remove_selected(self):
        if not (sel := self.tree.selection()): return
        for item_id in sel:
            idx = self.tree.index(item_id)
            self.tree.delete(item_id)
            if 0 <= idx < len(self.invoices): self.invoices.pop(idx)
        self.current_idx = None

    def on_select_invoice(self, event=None):
        if not (sel := self.tree.selection()): return
        self.current_idx = self.tree.index(sel[0])
        inv = self.invoices[self.current_idx]
        s = inv["seller"]
        self.fields["customer_code"].set(inv.get("customer_code", ""))
        self.fields["quote_date_str"].set(inv.get("quote_date_str", ""))
        self.fields["seller_name"].set(s.get("name", ""))
        self.fields["seller_tax"].set(s.get("tax", ""))
        self.fields["seller_address"].set(s.get("address", ""))
        self.fields["seller_tel"].set(s.get("tel", ""))
        self.fields["seller_email"].set(s.get("email", ""))
        self.fields["seller_account"].set(s.get("account", ""))
        self.fields["seller_bank"].set(s.get("bank", ""))
        self.fields["template_xlsx"].set(s.get("template_xlsx", ""))
        self.fields["template_docx"].set(s.get("template_docx", ""))

    def apply_to_current(self):
        if self.current_idx is None:
            messagebox.showwarning("Thông báo", "Hãy chọn một hóa đơn trong danh sách trước.")
            return
        inv = self.invoices[self.current_idx]
        inv["customer_code"] = self.fields["customer_code"].get().strip()
        inv["quote_date_str"] = self.fields["quote_date_str"].get().strip()
        inv["seller"].update({k.split("_", 1)[1]: self.fields[k].get().strip() for k in self.fields if k.startswith("seller_")} |
                             {k: self.fields[k].get().strip() for k in ["template_xlsx", "template_docx"]})
        self.log(f"Đã cập nhật thông tin cho HĐ số {inv['invoice_no']}.")

    def save_seller_profile(self):
        self.apply_to_current()
        if self.current_idx is None: return
        s = self.invoices[self.current_idx]["seller"]
        if not (tax := s.get("tax", "").strip()):
            messagebox.showwarning("Thiếu MST", "Cần có Mã số thuế người bán để lưu cấu hình.")
            return
        self.sellers_cfg[tax] = dict(s)
        save_sellers_config(self.sellers_cfg)
        self.log(f"Đã lưu cấu hình người bán theo MST {tax}.")

    def export_batch(self):
        if not self.invoices:
            return messagebox.showwarning("Chưa có dữ liệu", "Vui lòng Import ít nhất 1 file PDF hóa đơn.")
        exp_bg, exp_bbbg, exp_dntt = self.var_bg.get(), self.var_bbbg.get(), self.var_dntt.get()
        if not any([exp_bg, exp_bbbg, exp_dntt]):
            return messagebox.showwarning("Chưa chọn chứng từ", "Vui lòng tích chọn ít nhất 1 loại chứng từ cần xuất.")
        out_dir = self.var_out_dir.get().strip() or "output"
        os.makedirs(out_dir, exist_ok=True)
        success_count = 0
        for inv in self.invoices:
            code, inv_no = inv.get("customer_code") or make_short_code(inv["buyer_name"]), inv["invoice_no"]
            try:
                if exp_bg or exp_bbbg:
                    out_xlsx = os.path.join(out_dir, f"TH - {code} - BBGH_BG - HD {inv_no}.xlsx")
                    generate_excel_docs(inv, out_xlsx, export_bg=exp_bg, export_bbbg=exp_bbbg)
                    self.log(f"[OK Excel] {out_xlsx}")
                if exp_dntt:
                    out_docx = os.path.join(out_dir, f"De nghi thanh toan HD {inv_no} ({code}).docx")
                    generate_dntt_doc(inv, out_docx)
                    self.log(f"[OK Word]  {out_docx}")
                success_count += 1
            except Exception as e:
                self.log(f"[LỖI HĐ {inv_no}] {e}")
        messagebox.showinfo("Hoàn tất", f"Đã xử lý xong {success_count}/{len(self.invoices)} hóa đơn tại thư mục '{out_dir}'.")


if __name__ == "__main__":
    InvoiceApp().mainloop()