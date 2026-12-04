"""Tiện ích định dạng số, ngày tháng và đọc số tiền bằng chữ theo chuẩn Việt Nam."""
from __future__ import annotations

import math
import re
from datetime import date
from decimal import ROUND_HALF_UP, Decimal

_DIGITS = ["không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín"]


def round_half_up(value) -> int:
    """Làm tròn kiểu kế toán (0,5 -> lên), tránh kiểu làm tròn ngân hàng của round()."""
    if value is None:
        return 0
    return int(Decimal(str(value)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def normalize_number(value):
    """Trả về int nếu là số nguyên, float nếu có phần thập phân, 0 nếu rỗng/không hợp lệ."""
    if value is None:
        return 0
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
            return 0
        f = float(value)
        return int(f) if f.is_integer() else round(f, 6)
    try:
        return normalize_number(float(str(value).strip()))
    except ValueError:
        return 0


def parse_vn_number(text: str):
    """'1.241.000' -> 1241000 ; '2,5' -> 2.5 ; '17' -> 17 (định dạng số trên hóa đơn PDF)."""
    s = str(text or "").strip().replace(" ", "")
    if not s:
        return 0
    s = s.replace(".", "").replace(",", ".")
    try:
        return normalize_number(float(s))
    except ValueError:
        return 0


def parse_plain_number(text: str):
    """'1515000.00' -> 1515000 ; '17.5' -> 17.5 (định dạng số trong file XML)."""
    s = str(text or "").strip().replace(" ", "")
    if not s:
        return 0
    if "," in s and "." not in s:
        s = s.replace(",", ".")
    try:
        return normalize_number(float(s))
    except ValueError:
        return parse_vn_number(s)


def format_vn_number(value, max_decimals: int = 3) -> str:
    """25000000 -> '25.000.000' ; 2.5 -> '2,5'."""
    if value is None or value == "":
        return ""
    if isinstance(value, str):
        return value
    v = float(value)
    if v.is_integer():
        return f"{int(v):,}".replace(",", ".")
    s = f"{v:,.{max_decimals}f}".rstrip("0").rstrip(".")
    return s.replace(",", "\x00").replace(".", ",").replace("\x00", ".")


def parse_vat_rate(text) -> float | None:
    """'8%' -> 0.08 ; '10' -> 0.1 ; 'KCT'/'KKKNT'/'' -> None."""
    m = re.search(r"(\d+(?:[.,]\d+)?)", str(text or ""))
    if not m:
        return None
    return float(m.group(1).replace(",", ".")) / 100.0


def vat_label(text) -> str:
    rate = parse_vat_rate(text)
    if rate is None:
        return (str(text or "").strip() or "KCT").upper()
    return f"{rate * 100:g}%"


# ----------------------------------------------------------------------------
# Đọc số thành chữ
# ----------------------------------------------------------------------------
def _read_triple(n: int, full: bool) -> list[str]:
    tram, chuc, dv = n // 100, (n // 10) % 10, n % 10
    words: list[str] = []
    if full or tram:
        words += [_DIGITS[tram], "trăm"]
    if chuc == 0:
        if dv and (full or tram):
            words.append("linh")
    elif chuc == 1:
        words.append("mười")
    else:
        words += [_DIGITS[chuc], "mươi"]
    if dv:
        if dv == 1 and chuc >= 2:
            words.append("mốt")
        elif dv == 5 and chuc >= 1:
            words.append("lăm")
        else:
            words.append(_DIGITS[dv])
    return words


def _read_below_billion(n: int, full: bool) -> list[str]:
    words: list[str] = []
    started = full
    for group, unit in (((n // 1_000_000) % 1000, "triệu"), ((n // 1000) % 1000, "nghìn"), (n % 1000, "")):
        if group == 0:
            continue
        words += _read_triple(group, started)
        if unit:
            words.append(unit)
        started = True
    return words


def _read_number(n: int, full: bool = False) -> list[str]:
    if n >= 1_000_000_000:
        high, low = divmod(n, 1_000_000_000)
        words = _read_number(high, full) + ["tỷ"]
        if low:
            words += _read_below_billion(low, True)
        return words
    return _read_below_billion(n, full)


def number_to_vietnamese_words(amount, currency: str = "đồng") -> str:
    """1636200 -> 'Một triệu sáu trăm ba mươi sáu nghìn hai trăm đồng'."""
    n = round_half_up(amount)
    if n == 0:
        text = "không"
    else:
        text = " ".join(_read_number(abs(n)))
        if n < 0:
            text = "âm " + text
    text = f"{text} {currency}".strip()
    return text[0].upper() + text[1:]


# ----------------------------------------------------------------------------
# Ngày tháng
# ----------------------------------------------------------------------------
def fmt_date(d: date | None) -> str:
    return d.strftime("%d/%m/%Y") if d else ""


def date_line(city: str, d: date | None) -> str:
    """'Hải Phòng, ngày 03 tháng 12 năm 2026'."""
    if not d:
        return ""
    core = f"ngày {d.day:02d} tháng {d.month:02d} năm {d.year}"
    city = (city or "").strip()
    return f"{city}, {core}" if city else core[0].upper() + core[1:]


def guess_city(address: str, default: str = "Hải Phòng") -> str:
    """Đoán địa danh (tỉnh/thành phố) từ địa chỉ người bán."""
    matches = re.findall(r"(?:Thành phố|Thành Phố|TP\.?|Tỉnh)\s+([^,;\n]+)", address or "", flags=re.IGNORECASE)
    if matches:
        city = matches[-1].strip().rstrip(".")
        if city:
            return city
    return default
