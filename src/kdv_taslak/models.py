from __future__ import annotations

import calendar
import datetime as dt
import re
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation


def tr_lower(text: str) -> str:
    return text.replace("İ", "i").replace("I", "ı").lower()


_TR_ALPHABET = "abcçdefgğhıijklmnoöpqrsştuüvwxyz"
_TR_RANK = {ch: idx for idx, ch in enumerate(_TR_ALPHABET)}


def tr_sort_key(text: str) -> tuple[tuple[int, int], ...]:
    s = tr_lower(text or "").strip()
    out: list[tuple[int, int]] = []
    for ch in s:
        if ch in _TR_RANK:
            out.append((1, _TR_RANK[ch]))
        elif ch.isdigit() or ch.isspace():
            out.append((0, ord(ch)))
        else:
            out.append((2, ord(ch)))
    return tuple(out)


def kdv2_satici_sort_key(inv: InvoiceItem) -> tuple:
    code = (inv.withholding_code or "").strip()
    return (
        not code,
        code,
        -inv.tax_exclusive_try,
        tr_sort_key(inv.supplier_name),
        inv.issue_date,
        inv.invoice_id,
    )


def parse_xml_decimal(raw: str | None, context: str = "") -> Decimal:
    if raw is None or not str(raw).strip():
        return Decimal("0.00")
    s = str(raw).strip()
    if "," in s and "." in s:
        raise ValueError(f"XML sayı formatı bozuk ({context}): '{s}'")
    if "," in s:
        s = s.replace(",", ".")
    try:
        return Decimal(s)
    except InvalidOperation as e:
        raise ValueError(f"XML sayı ayrıştırılamadı ({context}): '{s}'") from e


def _normalize_numeric_str(s: str, raw_val, context: str) -> str:
    if "," in s and "." in s:
        return s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    if "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) == 3 and parts[0].isdigit() and len(parts[0]) >= 1:
            raise ValueError(f"Belirsiz binlik/ondalık ayıracı ({context}): '{raw_val}'")
        return s.replace(",", ".")
    if "." in s:
        parts = s.split(".")
        if len(parts) > 2:
            return "".join(parts)
        if len(parts) == 2 and len(parts[1]) == 3 and len(parts[0]) >= 1:
            raise ValueError(f"Belirsiz nokta ayıracı ({context}): '{raw_val}'")
    return s


def d(val, context: str = "", rounding: str | None = None) -> Decimal:
    q_kwargs = {"rounding": rounding} if rounding is not None else {}
    if val is None:
        return Decimal("0.00")
    if isinstance(val, Decimal):
        return val.quantize(Decimal("0.01"), **q_kwargs)
    if isinstance(val, (int, float)):
        return Decimal(str(val)).quantize(Decimal("0.01"), **q_kwargs)
    s = str(val).strip()
    if not s or s in ("-", "—"):
        return Decimal("0.00")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1].strip()
    s = s.replace("TL", "").replace("₺", "").replace(" ", "").strip()
    if s.startswith("-"):
        neg = True
        s = s[1:].strip()

    s = _normalize_numeric_str(s, val, context)
    try:
        res = Decimal(s)
        return (-res if neg else res).quantize(Decimal("0.01"), **q_kwargs)
    except InvalidOperation as e:
        raise ValueError(f"Sayısal değer ayrıştırılamadı ({context}): '{val}'") from e


def fmt_tr(val: Decimal) -> str:
    q = val.quantize(Decimal("0.01"))
    sign = "-" if q < 0 else ""
    q = abs(q)
    whole, frac = f"{q:.2f}".split(".")
    whole_fmt = f"{int(whole):,}".replace(",", ".")
    return f"{sign}{whole_fmt},{frac}"


def slugify_name(name: str, vkn: str = "", max_len: int = 10) -> str:
    tr_map = str.maketrans("çğıöşüÇĞİÖŞÜ", "cgiosuCGIOSU")
    s = (name or "").translate(tr_map)
    s = re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_")
    base = s[:max_len].strip("_") if s else "SIRKET"
    vkn_digits = re.sub(r"\D+", "", vkn or "")
    if vkn_digits:
        return f"{base}_{vkn_digits[-4:]}"
    return base


def format_company_with_vkn(sirket: str, vkn: str = "") -> str:
    clean_name = (sirket or "").strip()
    clean_vkn = (vkn or "").strip()
    if not clean_vkn:
        return clean_name
    if not clean_name:
        return f"({clean_vkn})"
    if clean_vkn in clean_name:
        return clean_name
    return f"{clean_name} ({clean_vkn})"


def prev_period_str(period: str) -> str:
    y, m = map(int, period.split("-"))
    return f"{y - 1}-12" if m == 1 else f"{y}-{m - 1:02d}"


def month_end_date_tr(period: str) -> str:
    y, m = map(int, period.split("-"))
    last_day = calendar.monthrange(y, m)[1]
    return f"{last_day:02d}.{m:02d}.{y}"


def parse_excel_date(cell_val) -> str:
    if isinstance(cell_val, (dt.datetime, dt.date)):
        return cell_val.strftime("%Y-%m-%d")
    if isinstance(cell_val, str):
        s = cell_val.strip()
        m_dmy = re.fullmatch(r"(\d{2})[\./-](\d{2})[\./-](20\d{2})(?:\s+\d{2}:\d{2}(?::\d{2})?)?", s)
        if m_dmy:
            return f"{m_dmy.group(3)}-{m_dmy.group(2)}-{m_dmy.group(1)}"
        m_ymd = re.fullmatch(r"(20\d{2})[\./-](\d{2})[\./-](\d{2})(?:\s+\d{2}:\d{2}(?::\d{2})?)?", s)
        if m_ymd:
            return f"{m_ymd.group(1)}-{m_ymd.group(2)}-{m_ymd.group(3)}"
    return ""


@dataclass
class TaxLine:
    rate: Decimal
    taxable_amount_try: Decimal
    tax_amount_try: Decimal
    exemption_code: str = ""


@dataclass
class InvoiceItem:
    direction: str
    root_tag: str
    invoice_id: str
    uuid: str
    issue_date: str
    invoice_type: str
    currency: str
    exchange_rate: Decimal
    supplier_vkn: str
    supplier_name: str
    customer_vkn: str
    customer_name: str
    tax_exclusive_try: Decimal
    kdv_total_try: Decimal
    withholding_code: str
    withholding_rate: Decimal
    withholding_amount_try: Decimal
    item_names: str = ""
    kdv_lines: list[TaxLine] = field(default_factory=list)
    issue_time: str = ""
    signing_time: str = ""
    profile_id: str = ""


@dataclass
class MizanRow:
    code: str
    name: str
    borc: Decimal
    alacak: Decimal
    borc_bakiye: Decimal
    alacak_bakiye: Decimal


@dataclass
class MuavinRow:
    account_code: str
    doc_no: str
    amount: Decimal
    is_non_xml_doc: bool
    desc: str
    account_name: str = ""
    doc_type: str = ""
