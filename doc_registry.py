"""Kiến trúc registry các bộ sinh chứng từ độc lập, dễ mở rộng và tiết kiệm tài nguyên.

Mỗi loại chứng từ được đóng gói thành một hàm builder độc lập (`build_bao_gia`, `build_bbbg`, `build_dntt`, ...)
và đăng ký vào `DOCUMENT_REGISTRY`. Khi cần thêm chứng từ mới (Phiếu xuất kho riêng, Biên bản nghiệm thu,
Bảng kê hàng hóa...), chỉ cần viết thêm hàm builder và thêm 1 mục vào `DOCUMENT_REGISTRY`.
"""
from __future__ import annotations

import os
from dataclasses import dataclass
from typing import Callable

from invoice_core import (
    generate_delivery_excel,
    generate_delivery_pdf,
    generate_dntt_docx,
    generate_dntt_pdf,
    generate_quote_excel,
    generate_quote_pdf,
    make_short_code,
)

MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MIME_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
MIME_PDF = "application/pdf"


@dataclass(frozen=True)
class GeneratedDoc:
    filename: str
    data: bytes
    mime: str


@dataclass(frozen=True)
class DocSpec:
    key: str
    title: str
    variants: tuple[tuple[str, str], ...]  # (variant_id, label)
    formats: tuple[str, ...]               # ("Excel (.xlsx)", "PDF (.pdf)", "Cả hai") hoặc ("Word (.docx)", ...)
    builder: Callable[[dict, str, dict], list[GeneratedDoc]]
    default_enabled: bool = True


def _safe_part(text: str, fallback: str = "KH") -> str:
    cleaned = "".join(ch for ch in (text or "").strip() if ch not in r'\/:*?"<>|')
    return cleaned or fallback


def _read_bytes_and_remove(path: str) -> bytes:
    """Đọc bytes từ file tạm và xóa file tạm ngay để giải phóng disk."""
    with open(path, "rb") as f:
        data = f.read()
    try:
        os.remove(path)
    except OSError:
        pass
    return data


def _inv_tokens(inv: dict) -> tuple[str, str]:
    code = _safe_part(inv.get("customer_code") or make_short_code(inv.get("buyer_name", "")))
    inv_no = _safe_part(inv.get("invoice_no", ""), fallback="NO_NUM")
    return code, inv_no


# ----------------------------------------------------------------------------
# Các hàm sinh chứng từ độc lập
# ----------------------------------------------------------------------------
def build_bao_gia(inv: dict, tmp_dir: str, opts: dict) -> list[GeneratedDoc]:
    """Sinh Báo giá (Hàng hóa hoặc Dịch vụ) dạng .xlsx / .pdf."""
    code, inv_no = _inv_tokens(inv)
    variant = opts.get("variant", "goods")
    fmt = opts.get("format", "Excel (.xlsx)")
    include_spec = bool(opts.get("include_spec", True))
    prefix = "Bao_Gia_Dich_Vu" if variant == "service" else "Bao_Gia"

    out: list[GeneratedDoc] = []
    if fmt in ("Excel (.xlsx)", "Cả hai"):
        fname = f"{prefix}_{code}_HD_{inv_no}.xlsx"
        fpath = os.path.join(tmp_dir, fname)
        generate_quote_excel(inv, fpath, variant=variant, include_spec=include_spec)
        out.append(GeneratedDoc(fname, _read_bytes_and_remove(fpath), MIME_XLSX))
    if fmt in ("PDF (.pdf)", "Cả hai"):
        fname = f"{prefix}_{code}_HD_{inv_no}.pdf"
        fpath = os.path.join(tmp_dir, fname)
        generate_quote_pdf(inv, fpath, variant=variant, include_spec=include_spec)
        out.append(GeneratedDoc(fname, _read_bytes_and_remove(fpath), MIME_PDF))
    return out


def build_bbbg(inv: dict, tmp_dir: str, opts: dict) -> list[GeneratedDoc]:
    """Sinh Biên bản bàn giao (Cơ bản hoặc Kiêm phiếu xuất kho) dạng .xlsx / .pdf."""
    code, inv_no = _inv_tokens(inv)
    variant = opts.get("variant", "basic")
    fmt = opts.get("format", "Excel (.xlsx)")
    show_prices = bool(opts.get("show_prices", True))
    prefix = "BBGN_PXK" if variant == "pxk" else "BBBG"

    out: list[GeneratedDoc] = []
    if fmt in ("Excel (.xlsx)", "Cả hai"):
        fname = f"{prefix}_{code}_HD_{inv_no}.xlsx"
        fpath = os.path.join(tmp_dir, fname)
        generate_delivery_excel(inv, fpath, variant=variant, show_prices=show_prices)
        out.append(GeneratedDoc(fname, _read_bytes_and_remove(fpath), MIME_XLSX))
    if fmt in ("PDF (.pdf)", "Cả hai"):
        fname = f"{prefix}_{code}_HD_{inv_no}.pdf"
        fpath = os.path.join(tmp_dir, fname)
        generate_delivery_pdf(inv, fpath, variant=variant, show_prices=show_prices)
        out.append(GeneratedDoc(fname, _read_bytes_and_remove(fpath), MIME_PDF))
    return out


def build_dntt(inv: dict, tmp_dir: str, opts: dict) -> list[GeneratedDoc]:
    """Sinh Giấy đề nghị thanh toán dạng .docx / .pdf."""
    code, inv_no = _inv_tokens(inv)
    fmt = opts.get("format", "Word (.docx)")
    include_customer_sign = bool(opts.get("include_customer_sign", False))

    out: list[GeneratedDoc] = []
    if fmt in ("Word (.docx)", "Cả hai"):
        fname = f"De_nghi_thanh_toan_{code}_HD_{inv_no}.docx"
        fpath = os.path.join(tmp_dir, fname)
        generate_dntt_docx(inv, fpath, include_customer_sign=include_customer_sign)
        out.append(GeneratedDoc(fname, _read_bytes_and_remove(fpath), MIME_DOCX))
    if fmt in ("PDF (.pdf)", "Cả hai"):
        fname = f"De_nghi_thanh_toan_{code}_HD_{inv_no}.pdf"
        fpath = os.path.join(tmp_dir, fname)
        generate_dntt_pdf(inv, fpath, include_customer_sign=include_customer_sign)
        out.append(GeneratedDoc(fname, _read_bytes_and_remove(fpath), MIME_PDF))
    return out


# Registry trung tâm — thêm chứng từ mới (Phiếu xuất kho, Biên bản nghiệm thu, Bảng kê...) tại đây
DOCUMENT_REGISTRY: dict[str, DocSpec] = {
    "bao_gia": DocSpec(
        key="bao_gia",
        title="A. Báo giá",
        variants=(("goods", "Báo giá hàng hóa"), ("service", "Báo giá dịch vụ")),
        formats=("Excel (.xlsx)", "PDF (.pdf)", "Cả hai"),
        builder=build_bao_gia,
    ),
    "bbbg": DocSpec(
        key="bbbg",
        title="B. Biên bản bàn giao",
        variants=(
            ("basic", "Biên bản bàn giao cơ bản"),
            ("pxk", "Biên bản giao nhận kiêm phiếu xuất kho"),
        ),
        formats=("Excel (.xlsx)", "PDF (.pdf)", "Cả hai"),
        builder=build_bbbg,
    ),
    "dntt": DocSpec(
        key="dntt",
        title="C. Đề nghị thanh toán",
        variants=(("standard", "Đề nghị thanh toán chuẩn"),),
        formats=("Word (.docx)", "PDF (.pdf)", "Cả hai"),
        builder=build_dntt,
    ),
}
