"""Core trích xuất dữ liệu hóa đơn (XML & PDF), cấu hình người bán và API xuất chứng từ."""
from __future__ import annotations

import io
import json
import os
import re
import xml.etree.ElementTree as ET
from datetime import date, datetime, timedelta

from pypdf import PdfReader

from vn_utils import (
    date_line,
    fmt_date,
    format_vn_number,
    guess_city,
    normalize_number,
    number_to_vietnamese_words,
    parse_plain_number,
    parse_vat_rate,
    parse_vn_number,
    round_half_up,
    vat_label,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = os.path.join(BASE_DIR, "sellers_config.json")
FONTS_DIR = os.path.join(BASE_DIR, "fonts")

# Nhãn trường trên hóa đơn điện tử PDF để nhận biết điểm dừng khi nối dòng
FIELD_LABEL_RE = re.compile(
    r"^(?:"
    r"Đơn vị bán hàng|Người bán hàng|Mã số thuế|Địa chỉ|Điện thoại|Tel|Fax|Website|Email|"
    r"Số tài khoản|Ngân hàng|Họ tên người mua|Tên đơn vị|Hình thức thanh toán|"
    r"Ghi chú|STT|\(No\.\)|Ngày\s*\(date\)|Ký hiệu|Số\s*\(No\.\)|"
    r"Cộng tiền hàng|Thuế suất|TỔNG CỘNG|Số tiền viết bằng chữ|"
    r"Người mua hàng|Ký bởi|Ký ngày|Mã của cơ quan thuế|"
    r"Đơn vị cung cấp|Tra cứu hóa đơn"
    r")\b",
    re.IGNORECASE,
)

# Chuỗi nhãn rỗng/bị dính (luôn có dấu hai chấm phía sau nhãn) cần lọc sạch khi trích xuất PDF
_LEAKED_LABEL_RE = re.compile(
    r"^(?:Fax|Website|Email|Ngân hàng(?:\s*\(Bank\))?|Bank|Số tài khoản(?:\s*\(Account No\.?\))?|Account No\.?|"
    r"Điện thoại(?:\s*\(Tel\))?|Tel|Mã số thuế(?:\s*\(Tax code\))?|Tax code|"
    r"Địa chỉ(?:\s*\(Address\))?|Address|Họ tên người mua(?:\s*\(Customer's name\))?|Tên đơn vị(?:\s*\(Company's name\))?)\s*:\s*.*$",
    re.IGNORECASE,
)


def make_short_code(company_name: str) -> str:
    words = [w for w in re.sub(r"[^\w\s]", "", company_name or "").split() if w]
    ignore = {
        "CÔNG", "TY", "TNHH", "CỔ", "PHẦN", "THƯƠNG", "MẠI",
        "VÀ", "DỊCH", "VỤ", "SẢN", "XUẤT", "ĐẦU", "TƯ",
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


def _clean_field(value: str) -> str:
    """Làm sạch giá trị trường, tránh dính nhãn trường kế tiếp khi hóa đơn để trống."""
    s = re.sub(r"\s+", " ", str(value or "")).strip().strip(":").strip()
    if not s or _LEAKED_LABEL_RE.match(s):
        return ""
    return s


_HOUSEHOLD_RE = re.compile(r"^(?:HỘ\s+KINH\s+DOANH|HO\s+KINH\s+DOANH|HKD)\b", re.IGNORECASE)


def is_household_business(seller_name: str) -> bool:
    """Nhận diện người bán là Hộ kinh doanh (không tách thuế GTGT trên báo giá)."""
    return bool(_HOUSEHOLD_RE.match((seller_name or "").strip()))


def should_apply_vat(inv: dict) -> tuple[bool, float | None, str]:
    """Chỉ áp dụng thuế GTGT khi người bán không phải Hộ kinh doanh, được bật áp dụng thuế,
    và có thuế suất hợp lệ > 0%."""
    seller_name = ((inv.get("seller") or {}).get("name") or "").strip()
    if is_household_business(seller_name):
        return False, None, ""
    if inv.get("apply_vat") is False:
        return False, None, ""
    raw_rate = (inv.get("vat_rate") or "").strip()
    rate = parse_vat_rate(raw_rate)
    if rate is None or rate <= 0:
        return False, None, ""
    return True, rate, vat_label(raw_rate)


def recompute_totals(inv: dict, force_recalc: bool = False) -> dict:
    """Đồng bộ tổng tiền hàng, VAT, tổng thanh toán và số tiền bằng chữ."""
    items = inv.get("items") or []
    calc_sub = sum(normalize_number(it.get("amount", 0)) for it in items)
    subtotal = calc_sub if (force_recalc and items) else (normalize_number(inv.get("subtotal", 0)) or calc_sub)

    has_vat, rate, v_lbl = should_apply_vat(inv)
    if has_vat and rate is not None:
        inv["apply_vat"] = True
        inv["vat_rate"] = v_lbl
        if force_recalc or inv.get("vat_amount") in (None, ""):
            vat_amount = round_half_up(subtotal * rate)
        else:
            vat_amount = normalize_number(inv.get("vat_amount"))
        if force_recalc or not inv.get("total_payment"):
            total_payment = round_half_up(subtotal + vat_amount)
        else:
            total_payment = normalize_number(inv.get("total_payment"))
    else:
        inv["apply_vat"] = False
        inv["vat_rate"] = ""
        vat_amount = 0
        total_payment = subtotal if subtotal else normalize_number(inv.get("total_payment", 0))

    inv["subtotal"] = subtotal
    inv["vat_amount"] = vat_amount
    inv["total_payment"] = total_payment
    inv["total_payment_str"] = format_vn_number(total_payment)
    if force_recalc or not (inv.get("amount_words") or "").strip():
        inv["amount_words"] = number_to_vietnamese_words(total_payment)
    else:
        inv["amount_words"] = inv["amount_words"].strip().rstrip(".")
    return inv


def _build_invoice_dict(
    *,
    source_name: str,
    source_type: str,
    inv_date: date,
    invoice_no: str,
    serial: str,
    seller: dict,
    buyer_name: str,
    buyer_tax: str,
    buyer_address: str,
    buyer_contact: str = "",
    buyer_tel: str = "",
    buyer_email: str = "",
    items: list[dict],
    vat_rate: str,
    subtotal=None,
    vat_amount=None,
    total_payment=None,
    amount_words: str = "",
) -> dict:
    city = guess_city(seller.get("address", ""), default="Hải Phòng")
    code = make_short_code(buyer_name)
    q_date = inv_date - timedelta(days=1)
    inv_no_clean = (invoice_no or "").strip()

    inv = {
        "pdf_path": source_name,
        "source_name": source_name,
        "source_type": source_type,
        "day": f"{inv_date.day:02d}",
        "month": f"{inv_date.month:02d}",
        "year": f"{inv_date.year:04d}",
        "invoice_date": inv_date,
        "invoice_no": inv_no_clean,
        "serial": (serial or "").strip(),
        "city": city,
        "customer_code": code,
        "quote_no": f"BG-{inv_no_clean}/{code}" if inv_no_clean else f"BG/{code}",
        "quote_date": q_date,
        "quote_date_str": date_line(city, q_date),
        "delivery_no": f"BBBG-{inv_no_clean}/{code}" if inv_no_clean else f"BBBG/{code}",
        "pxk_no": f"PXK-{inv_no_clean}/{code}" if inv_no_clean else f"PXK/{code}",
        "dntt_no": f"{inv_no_clean}/{code}/DNTT" if inv_no_clean else f"/{code}/DNTT",
        "buyer_name": _clean_field(buyer_name),
        "buyer_tax": _clean_field(buyer_tax),
        "buyer_address": _clean_field(buyer_address),
        "buyer_contact": _clean_field(buyer_contact),
        "buyer_tel": _clean_field(buyer_tel),
        "buyer_email": _clean_field(buyer_email),
        "project_name": "",
        "project_duration": "",
        "project_location": "",
        "warehouse_location": "",
        "export_reason": f"Xuất bán hàng theo HĐ số {inv_no_clean} ngày {fmt_date(inv_date)}" if inv_no_clean else "Xuất bán hàng hóa",
        "attached_docs": f"01 Hóa đơn số {inv_no_clean} ngày {fmt_date(inv_date)}" if inv_no_clean else "",
        "items": items,
        "apply_vat": (not is_household_business(seller.get("name", "")))
        and ((parse_vat_rate(vat_rate) or 0) > 0),
        "vat_rate": vat_label(vat_rate) if (parse_vat_rate(vat_rate) or 0) > 0 else "",
        "subtotal": subtotal if subtotal is not None else 0,
        "vat_amount": vat_amount if vat_amount is not None else "",
        "total_payment": total_payment if total_payment is not None else 0,
        "total_payment_str": "",
        "amount_words": (amount_words or "").strip().rstrip("."),
        "seller": {
            "name": _clean_field(seller.get("name", "")),
            "tax": _clean_field(seller.get("tax", "")),
            "address": _clean_field(seller.get("address", "")),
            "tel": _clean_field(seller.get("tel", "")),
            "email": _clean_field(seller.get("email", "")),
            "account": _clean_field(seller.get("account", "")),
            "bank": _clean_field(seller.get("bank", "")),
            "rep": _clean_field(seller.get("rep", "")),
        },
    }
    return recompute_totals(inv)


# ============================================================================
# 1. ĐỌC HÓA ĐƠN XML (Chuẩn Thông tư 78 / Nghị định 123)
# ============================================================================
def _local_tag(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def _find_child(elem: ET.Element | None, name: str) -> ET.Element | None:
    if elem is None:
        return None
    for child in elem:
        if _local_tag(child.tag) == name:
            return child
    return None


def _find_descendant(elem: ET.Element | None, name: str) -> ET.Element | None:
    if elem is None:
        return None
    for node in elem.iter():
        if _local_tag(node.tag) == name:
            return node
    return None


def _child_text(elem: ET.Element | None, *names: str) -> str:
    if elem is None:
        return ""
    for name in names:
        node = _find_child(elem, name)
        if node is not None and node.text and node.text.strip():
            return node.text.strip()
    return ""


def extract_invoice_xml(xml_source) -> dict:
    """Đọc hóa đơn điện tử định dạng XML chuẩn Việt Nam (TT78 / NĐ123)."""
    if isinstance(xml_source, (str, os.PathLike)):
        source_name = os.path.basename(str(xml_source))
        with open(xml_source, "rb") as f:
            raw_bytes = f.read()
    else:
        source_name = getattr(xml_source, "name", "uploaded.xml")
        raw_bytes = xml_source.read()
        if isinstance(raw_bytes, str):
            raw_bytes = raw_bytes.encode("utf-8")

    root = ET.fromstring(raw_bytes)
    dlhdon = _find_descendant(root, "DLHDon") or root
    ttchung = _find_descendant(dlhdon, "TTChung")
    ndhdon = _find_descendant(dlhdon, "NDHDon") or dlhdon
    nban = _find_child(ndhdon, "NBan") or _find_descendant(ndhdon, "NBan")
    nmua = _find_child(ndhdon, "NMua") or _find_descendant(ndhdon, "NMua")
    ttoan = _find_child(ndhdon, "TToan") or _find_descendant(ndhdon, "TToan")

    # Ngày hóa đơn (YYYY-MM-DD hoặc DD/MM/YYYY)
    nlap = _child_text(ttchung, "NLap")
    inv_date = date.today()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d"):
        try:
            inv_date = datetime.strptime(nlap[:10], fmt).date()
            break
        except Exception:
            continue

    khmshdon = _child_text(ttchung, "KHMSHDon")
    khhdon = _child_text(ttchung, "KHHDon")
    serial = f"{khmshdon}{khhdon}" if khmshdon and not khhdon.startswith(khmshdon) else khhdon
    invoice_no = _child_text(ttchung, "SHDon")

    seller = {
        "name": _child_text(nban, "Ten"),
        "tax": _child_text(nban, "MST"),
        "address": _child_text(nban, "DChi"),
        "tel": _child_text(nban, "SDThoai"),
        "email": _child_text(nban, "DCTDTu"),
        "account": _child_text(nban, "STKNHang"),
        "bank": _child_text(nban, "TNHang"),
        "rep": "",
    }

    buyer_name = _child_text(nmua, "Ten") or _child_text(nmua, "HVTNMHang")
    buyer_contact = _child_text(nmua, "HVTNMHang")
    if buyer_contact == buyer_name:
        buyer_contact = ""
    buyer_tax = _child_text(nmua, "MST")
    buyer_address = _child_text(nmua, "DChi")
    buyer_tel = _child_text(nmua, "SDThoai")
    buyer_email = _child_text(nmua, "DCTDTu")

    items: list[dict] = []
    vat_rates_seen: list[str] = []
    dshhdvu = _find_descendant(ndhdon, "DSHHDVu")
    if dshhdvu is not None:
        idx_auto = 1
        for hh in dshhdvu:
            if _local_tag(hh.tag) != "HHDVu":
                continue
            # Bỏ qua dòng ghi chú thuần (TChat=4) không có số lượng/thành tiền
            tchat = _child_text(hh, "TChat")
            name = _child_text(hh, "THHDVu")
            unit = _child_text(hh, "DVTinh")
            qty = parse_plain_number(_child_text(hh, "SLuong"))
            price = parse_plain_number(_child_text(hh, "DGia"))
            amount = parse_plain_number(_child_text(hh, "ThTien"))
            if tchat == "4" and not qty and not amount:
                continue
            stt_str = _child_text(hh, "STT")
            stt = int(stt_str) if stt_str.isdigit() else idx_auto
            idx_auto += 1
            ts = _child_text(hh, "TSuat")
            if ts:
                vat_rates_seen.append(ts)
            items.append({
                "stt": stt,
                "name": name,
                "spec": "",
                "unit": unit,
                "qty": qty,
                "price": price,
                "amount": amount or round_half_up(qty * price),
            })

    # Tổng hợp thuế suất & tiền thanh toán
    xml_vat_rate = ""
    ltsuat = _find_descendant(ttoan, "LTSuat")
    if ltsuat is not None:
        xml_vat_rate = _child_text(ltsuat, "TSuat")
    if not xml_vat_rate and vat_rates_seen:
        xml_vat_rate = vat_rates_seen[0]

    subtotal = parse_plain_number(_child_text(ttoan, "TgTCThue"))
    vat_amount = parse_plain_number(_child_text(ttoan, "TgTThue"))
    total_payment = parse_plain_number(_child_text(ttoan, "TgTTTBSo"))
    amount_words = _child_text(ttoan, "TgTTTBChu")

    return _build_invoice_dict(
        source_name=source_name,
        source_type="xml",
        inv_date=inv_date,
        invoice_no=invoice_no,
        serial=serial,
        seller=seller,
        buyer_name=buyer_name,
        buyer_tax=buyer_tax,
        buyer_address=buyer_address,
        buyer_contact=buyer_contact,
        buyer_tel=buyer_tel,
        buyer_email=buyer_email,
        items=items,
        vat_rate=xml_vat_rate,
        subtotal=subtotal if subtotal else None,
        vat_amount=vat_amount if _child_text(ttoan, "TgTThue") != "" else None,
        total_payment=total_payment if total_payment else None,
        amount_words=amount_words,
    )


# ============================================================================
# 2. ĐỌC HÓA ĐƠN PDF
# ============================================================================
def _collect_multiline_matches(lines: list[str], pattern: re.Pattern) -> list[str]:
    """Trích xuất tất cả giá trị khớp `pattern` trên `lines`, tự nối dòng tiếp theo
    nếu dòng đó không bắt đầu bằng nhãn trường khác."""
    results = []
    n = len(lines)
    for i, line in enumerate(lines):
        m = pattern.search(line)
        if not m:
            continue
        val = m.group(1).strip().strip(":")
        # Dừng nối nếu giá trị cùng dòng đã chứa nhãn trường tiếp theo bị rỗng
        if _LEAKED_LABEL_RE.match(val):
            val = ""
        j = i + 1
        while j < n:
            nxt = lines[j].strip()
            if not nxt or FIELD_LABEL_RE.match(nxt):
                break
            if (
                re.match(r"^[A-Za-zÀ-ỹ\s\(\)\.'-]{2,40}:\s*", nxt)
                and not re.match(r"^(?:Số|Ngõ|Tổ|Khu|Phường|Quận|Huyện|Thành phố|Tỉnh|CN|Chi nhánh)\b", nxt, re.IGNORECASE)
            ):
                break
            val = f"{val} {nxt}".strip() if val else nxt
            j += 1
        results.append(_clean_field(val))
    return results


def extract_invoice_pdf(pdf_source) -> dict:
    """Trích xuất dữ liệu hóa đơn điện tử từ file PDF (đường dẫn hoặc luồng bytes)."""
    reader = PdfReader(pdf_source)
    full_text = "\n".join(page.extract_text() or "" for page in reader.pages)
    lines = [line.strip() for line in full_text.splitlines() if line.strip()]

    source_name = (
        os.path.basename(str(pdf_source))
        if isinstance(pdf_source, (str, os.PathLike))
        else getattr(pdf_source, "name", "uploaded.pdf")
    )

    m_date = re.search(
        r"Ngày\s*(?:\(date\))?\s*(\d{1,2})\s*tháng\s*(?:\(month\))?\s*(\d{1,2})\s*năm\s*(?:\(year\))?\s*(\d{4})",
        full_text,
        re.IGNORECASE,
    )
    if m_date:
        d, mo, y = m_date.groups()
        inv_date = date(int(y), int(mo), int(d))
    else:
        inv_date = date.today()

    m_no = re.search(r"Số\s*(?:\(No\.\))?\s*:\s*(\S+)", full_text)
    invoice_no = m_no.group(1).strip() if m_no else ""

    m_serial = re.search(r"Ký hiệu\s*(?:\(Serial\))?\s*:\s*(\S+)", full_text)
    serial = m_serial.group(1).strip() if m_serial else ""

    # Thông tin người bán
    m_seller = re.search(r"(?:Đơn vị bán hàng|Người bán hàng)[^:\n]*:\s*(.+)", full_text)
    seller_name = _clean_field(m_seller.group(1)) if m_seller else ""

    # Tách sạch Điện thoại — tránh dính "Fax:", "Website:", "Email:"
    m_tel = re.search(r"(?:Điện thoại|Tel)[^:\n]*:\s*([^\n]*)", full_text)
    seller_tel = ""
    if m_tel:
        raw_tel = re.split(r"\b(?:Fax|Website|Email)\b", m_tel.group(1), maxsplit=1, flags=re.IGNORECASE)[0]
        seller_tel = _clean_field(raw_tel)

    # Tách sạch Email — chỉ nhận định dạng email hợp lệ chứa '@'
    m_email = re.search(r"Email\s*:\s*([^\s\n]+)", full_text, re.IGNORECASE)
    seller_email = ""
    if m_email:
        cand = _clean_field(m_email.group(1))
        if "@" in cand:
            seller_email = cand

    tax_codes = re.findall(r"Mã số thuế\s*(?:\(Tax code\))?\s*:\s*([0-9\-]+)", full_text)
    seller_tax = tax_codes[0].strip() if len(tax_codes) >= 1 else ""
    buyer_tax = tax_codes[1].strip() if len(tax_codes) >= 2 else ""

    addr_pattern = re.compile(r"Địa chỉ\s*(?:\(Address\))?\s*:\s*(.*)")
    addresses = _collect_multiline_matches(lines, addr_pattern)
    seller_address = addresses[0] if len(addresses) >= 1 else ""
    buyer_address = addresses[1] if len(addresses) >= 2 else ""

    # Tách sạch Số tài khoản — tránh dính "Ngân hàng (Bank):" khi STK để trống
    accounts = re.findall(r"Số tài khoản\s*(?:\(Account No\.\))?\s*:\s*([^\n]*)", full_text)
    seller_acc = ""
    if accounts:
        raw_acc = re.split(r"Ngân hàng\s*(?:\(Bank\))?", accounts[0], maxsplit=1, flags=re.IGNORECASE)[0]
        seller_acc = _clean_field(raw_acc)

    bank_pattern = re.compile(r"Ngân hàng\s*(?:\(Bank\))?\s*:\s*(.*)")
    banks = _collect_multiline_matches(lines, bank_pattern)
    seller_bank = banks[0] if banks else ""

    # Thông tin người mua
    m_buyer = re.search(r"Tên đơn vị\s*(?:\(Company's name\))?\s*:\s*(.+)", full_text)
    buyer_name = _clean_field(m_buyer.group(1)) if m_buyer else ""

    m_contact = re.search(r"Họ tên người mua hàng\s*(?:\(Customer's name\))?\s*:\s*([^\n]*)", full_text)
    buyer_contact = _clean_field(m_contact.group(1)) if m_contact else ""

    m_vat_rate = re.search(r"Thuế suất GTGT\s*(?:\(VAT rate\))?\s*:\s*(\d+(?:[.,]\d+)?%|\w+)", full_text)
    vat_rate = m_vat_rate.group(1) if m_vat_rate else ""

    m_sub = re.search(r"Cộng tiền hàng\s*(?:\(Total amount\))?\s*:\s*([\d\.,]+)", full_text)
    subtotal = parse_vn_number(m_sub.group(1)) if m_sub else None

    m_vat_amt = re.search(r"Tiền thuế GTGT\s*(?:\(VAT amount\))?\s*:\s*([\d\.,]+)", full_text)
    vat_amount = parse_vn_number(m_vat_amt.group(1)) if m_vat_amt else None

    m_total = re.search(
        r"TỔNG CỘNG TIỀN THANH TOÁN\s*(?:\(Total payment\))?\s*:\s*([\d\.,]+)", full_text
    )
    total_payment = parse_vn_number(m_total.group(1)) if m_total else None

    m_words = re.search(
        r"Số tiền viết bằng chữ\s*(?:\(Amount in words\))?\s*:\s*(.+)", full_text
    )
    amount_words = m_words.group(1).strip().rstrip(".") if m_words else ""

    # Danh sách hàng hóa (duyệt từng trang để hỗ trợ hóa đơn nhiều trang)
    items: list[dict] = []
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
            "spec": "",
            "unit": unit.strip(),
            "qty": parse_vn_number(qty),
            "price": parse_vn_number(price),
            "amount": parse_vn_number(amount),
        })

    def _flush_pending_to_prev(pending_lines: list[str]):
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
        pending_lines: list[str] = []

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

    return _build_invoice_dict(
        source_name=source_name,
        source_type="pdf",
        inv_date=inv_date,
        invoice_no=invoice_no,
        serial=serial,
        seller={
            "name": seller_name,
            "tax": seller_tax,
            "address": seller_address,
            "tel": seller_tel,
            "email": seller_email,
            "account": seller_acc,
            "bank": seller_bank,
            "rep": "",
        },
        buyer_name=buyer_name,
        buyer_tax=buyer_tax,
        buyer_address=buyer_address,
        buyer_contact=buyer_contact,
        items=items,
        vat_rate=vat_rate,
        subtotal=subtotal,
        vat_amount=vat_amount,
        total_payment=total_payment,
        amount_words=amount_words,
    )


def extract_invoice(source, filename: str = "") -> dict:
    """Đọc hóa đơn tự động nhận diện theo đuôi file (.xml ưu tiên, hoặc .pdf)."""
    name = filename or (
        str(source) if isinstance(source, (str, os.PathLike)) else getattr(source, "name", "")
    )
    if name.lower().endswith(".xml"):
        return extract_invoice_xml(source)
    return extract_invoice_pdf(source)


# ============================================================================
# 3. RE-EXPORT HÀM TẠO CHỨNG TỪ (Excel / Word / PDF dựng mới 100%)
# ============================================================================
from doc_excel import (  # noqa: E402
    generate_delivery_excel,
    generate_quote_excel,
)
from doc_docx import generate_dntt_docx  # noqa: E402
from doc_pdf import (  # noqa: E402
    generate_delivery_pdf,
    generate_dntt_pdf,
    generate_quote_pdf,
)

__all__ = [
    "BASE_DIR",
    "CONFIG_FILE",
    "FONTS_DIR",
    "make_short_code",
    "is_household_business",
    "should_apply_vat",
    "load_sellers_config",
    "save_sellers_config",
    "recompute_totals",
    "extract_invoice",
    "extract_invoice_xml",
    "extract_invoice_pdf",
    "generate_quote_excel",
    "generate_quote_pdf",
    "generate_delivery_excel",
    "generate_delivery_pdf",
    "generate_dntt_docx",
    "generate_dntt_pdf",
]
