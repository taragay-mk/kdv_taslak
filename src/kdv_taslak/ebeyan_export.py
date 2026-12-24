from __future__ import annotations

import datetime as dt
import re
import warnings
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path
from typing import Any

import openpyxl

from .models import InvoiceItem, parse_excel_date

TEMPLATE_FILENAMES: dict[str, str] = {
    "TAM_ISTISNA": "TAM_ISTISNA-sablon.xlsx",
    "KISMI_ISTISNA": "KISMI_ISTISNA-sablon.xlsx",
    "MATRAH_OZEL_MATRAH_SEKLI_TESPIT_EDILEN_ISLEMLER": ("MATRAH_OZEL_MATRAH_SEKLI_TESPIT_EDILEN_ISLEMLER-sablon.xlsx"),
    "KDV_DAGILIMI": "KDV_DAGILIMI-sablon.xlsx",
    "DIGER_INDIRIMLER": "DIGER_INDIRIMLER-sablon.xlsx",
    "EK_KISMI_TEVKIFAT": "EK_KISMI_TEVKIFAT-sablon.xlsx",
}

# 109 (Sorumlu Sıfatıyla Beyan Edilerek Ödenen KDV) GİB e-Beyan'da DIGER_INDIRIMLER
# şablonundan kabul edilmez; ilgili tablo üzerinden ayrıca girilir.
_DIGER_INDIRIM_CODES = ("103", "104", "106", "107", "108", "110", "111")
_ZERO = Decimal("0.00")


@dataclass
class OzelMatrahRow:
    bildirim_turu: str
    islem_turu: str
    islem_bedeli: Decimal
    dusulecek_tutar: Decimal
    kdv_orani: Decimal
    matraha_dahil_olmayan: Decimal = _ZERO


@dataclass
class EbeyanExportResult:
    output_dir: Path
    generated: list[tuple[str, Path, int]] = field(default_factory=list)
    skipped: list[tuple[str, str]] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


def resolve_template_dir() -> Path:
    candidates = (
        Path(__file__).resolve().parent / "templates" / "ebeyan",
        Path(__file__).resolve().parents[2] / "templates" / "ebeyan",
    )
    for path in candidates:
        if path.is_dir():
            return path
    searched = ", ".join(str(p) for p in candidates)
    raise FileNotFoundError(f"GİB e-Beyan şablon klasörü bulunamadı (aranan: {searched})")


def _load_template(template_dir: Path, key: str) -> openpyxl.Workbook:
    path = template_dir / TEMPLATE_FILENAMES[key]
    if not path.is_file():
        raise FileNotFoundError(f"e-Beyan şablon dosyası bulunamadı: {path}")
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return openpyxl.load_workbook(path, data_only=False)


def _dv_sheet_for_col(ws: openpyxl.worksheet.worksheet.Worksheet, col_letter: str) -> str | None:
    col_pat = re.compile(rf"^{re.escape(col_letter)}2(?::{re.escape(col_letter)}\d+)?$")
    for dv in ws.data_validations.dataValidation:
        if dv.type != "list" or not dv.formula1:
            continue
        sqref = str(dv.sqref)
        if not any(col_pat.fullmatch(part) for part in sqref.split()):
            continue
        match = re.match(r"^'?([^'!]+)'?!", str(dv.formula1).strip())
        if match:
            return match.group(1)
    return None


def _load_enum_map(
    wb: openpyxl.Workbook,
    prefix: str,
    col_letter: str | None = None,
) -> dict[str, str]:
    sheet_name: str | None = None
    if col_letter and "Veri" in wb.sheetnames:
        cand = _dv_sheet_for_col(wb["Veri"], col_letter)
        if cand and cand in wb.sheetnames:
            sheet_name = cand
    if sheet_name is None:
        sheet_name = next((name for name in wb.sheetnames if name.startswith(prefix)), None)
    if sheet_name is None:
        raise ValueError(f"Şablonda '{prefix}*' enum sekmesi bulunamadı.")

    ws = wb[sheet_name]
    mapping: dict[str, str] = {}
    for row in ws.iter_rows(min_col=1, max_col=2, values_only=True):
        raw_code, raw_label = row
        if raw_code is None or raw_label is None:
            continue
        code = str(raw_code).strip()
        label = str(raw_label).strip()
        if code and label:
            mapping[code] = label
    return mapping


def _lookup_enum(enum_map: dict[str, str], code: str, field_label: str) -> str:
    clean = str(code).strip()
    if clean in enum_map:
        return enum_map[clean]
    prefixed = clean if clean.startswith("KDV1_") else f"KDV1_{clean}"
    if prefixed in enum_map:
        return enum_map[prefixed]
    raise ValueError(f"Geçersiz {field_label} enum kodu: '{code}'")


def _normalize_ratio(raw_val: Decimal | int | float | str) -> Decimal:
    if isinstance(raw_val, str):
        s = raw_val.strip()
        if "/" in s:
            num, den = s.split("/", 1)
            return Decimal(num.strip()) / Decimal(den.strip())
        if s.startswith("%"):
            return Decimal(s[1:].strip()) / Decimal("100")
        val = Decimal(s)
    else:
        val = Decimal(str(raw_val))
    return val / Decimal("100") if val >= Decimal("1") else val


def _lookup_ratio_enum(
    enum_map: dict[str, str],
    raw_val: Decimal | int | float | str,
    field_label: str,
) -> str:
    target = _normalize_ratio(raw_val)
    for key, label in enum_map.items():
        try:
            if Decimal(key) == target:
                return label
        except Exception:
            continue
    raise ValueError(f"Şablon {field_label} listesinde eşleşen oran bulunamadı: '{raw_val}'")


def _to_decimal(val: Any) -> Decimal:
    if val is None or val == "":
        return _ZERO
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _to_amount(val: Any) -> float:
    return float(_to_decimal(val))


def _write_row(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    row_idx: int,
    values: tuple[Any, ...],
    *,
    num_cols: tuple[int, ...] = (),
    date_cols: tuple[int, ...] = (),
    text_cols: tuple[int, ...] = (),
) -> None:
    for col_idx, val in enumerate(values, start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=val)
        if col_idx in num_cols:
            cell.value = _to_amount(val)
            cell.number_format = "0.00"
        elif col_idx in date_cols:
            cell.number_format = "dd.mm.yyyy"
        elif col_idx in text_cols:
            if val is not None:
                cell.value = str(val)
            cell.number_format = "@"


def _save_sheet_rows(
    wb: openpyxl.Workbook,
    out_path: Path,
    rows: list[tuple[Any, ...]],
    *,
    num_cols: tuple[int, ...] = (),
    date_cols: tuple[int, ...] = (),
    text_cols: tuple[int, ...] = (),
) -> None:
    ws = wb["Veri"]
    for idx, row_vals in enumerate(rows, start=2):
        _write_row(ws, idx, row_vals, num_cols=num_cols, date_cols=date_cols, text_cols=text_cols)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _parse_istisna_entry(val: Any) -> tuple[Decimal, Decimal, Decimal]:
    if isinstance(val, dict):
        return (
            _to_decimal(val.get("tutar")),
            _to_decimal(val.get("kdv_siz_mal")),
            _to_decimal(val.get("yuklenilen_kdv")),
        )
    return _to_decimal(val), _ZERO, _ZERO


def _build_istisna_rows(
    data: dict[str, Any],
    tam_enum: dict[str, str],
    kismi_enum: dict[str, str],
    warn_list: list[str],
) -> tuple[list[tuple[Any, ...]], list[tuple[Any, ...]]]:
    tam_rows: list[tuple[Any, ...]] = []
    kismi_rows: list[tuple[Any, ...]] = []
    for raw_code, raw_val in sorted(data.get("istisna_gruplari", {}).items()):
        tutar, kdv_siz, yuklenilen = _parse_istisna_entry(raw_val)
        if tutar == _ZERO:
            continue
        code = str(raw_code).strip()
        key = code if code.startswith("KDV1_") else f"KDV1_{code}"
        if key in tam_enum:
            tam_rows.append((tam_enum[key], tutar, kdv_siz, yuklenilen))
        elif key in kismi_enum:
            kismi_rows.append((kismi_enum[key], tutar, yuklenilen))
        else:
            warn_list.append(f"e-Beyan istisna şablonlarında bulunmayan kod atlandı: {code}")
    return tam_rows, kismi_rows


def _normalize_ozel_matrah_item(item: OzelMatrahRow | dict[str, Any]) -> OzelMatrahRow:
    if isinstance(item, OzelMatrahRow):
        return item
    return OzelMatrahRow(
        bildirim_turu=str(item["bildirim_turu"]),
        islem_turu=str(item["islem_turu"]),
        islem_bedeli=_to_decimal(item["islem_bedeli"]),
        dusulecek_tutar=_to_decimal(item.get("dusulecek_tutar", _ZERO)),
        kdv_orani=item["kdv_orani"],
        matraha_dahil_olmayan=_to_decimal(item.get("matraha_dahil_olmayan", _ZERO)),
    )


def _rows_from_ozel_matrah_invoices(
    invoices: list[InvoiceItem],
    islem_enum: dict[str, str],
    warn_list: list[str],
) -> list[OzelMatrahRow]:
    rows: list[OzelMatrahRow] = []
    for inv in invoices:
        bildirim = "KDV_HESAPLAYARAK" if inv.kdv_total_try > _ZERO else "KDV_HESAPLAMAKSIZIN"
        matched = False
        for kl in inv.kdv_lines:
            code = (kl.exemption_code or "").strip()
            key = code if code.startswith("KDV1_") else f"KDV1_{code}"
            if code and key in islem_enum:
                rows.append(
                    OzelMatrahRow(
                        bildirim_turu=bildirim,
                        islem_turu=key,
                        islem_bedeli=kl.taxable_amount_try,
                        dusulecek_tutar=_ZERO,
                        kdv_orani=kl.rate,
                        matraha_dahil_olmayan=_ZERO,
                    )
                )
                matched = True
        if not matched:
            warn_list.append(
                f"e-Beyan OZELMATRAH faturası otomatik eşleştirilemedi ({inv.invoice_id}): "
                "1001–1013 işlem kodu ve düşülecek tutar bilgisi manuel girilmelidir."
            )
    return rows


def _export_ozel_matrah(
    data: dict[str, Any],
    template_dir: Path,
    output_dir: Path,
    result: EbeyanExportResult,
) -> None:
    key = "MATRAH_OZEL_MATRAH_SEKLI_TESPIT_EDILEN_ISLEMLER"
    explicit_items = data.get("ozel_matrah_satirlari") or []
    invoices = data.get("ozel_matrah_faturalar") or []
    if not explicit_items and not invoices:
        result.skipped.append((key, "Özel matrah işlemi yok"))
        return

    wb = _load_template(template_dir, key)
    bildirim_enum = _load_enum_map(wb, "_enum_bildirimTuru_", col_letter="A")
    islem_enum = _load_enum_map(wb, "_enum_islemTuru_", col_letter="B")
    kdv_enum = _load_enum_map(wb, "_enum_kdvOrani_", col_letter="E")

    items = [_normalize_ozel_matrah_item(it) for it in explicit_items]
    if invoices:
        items.extend(_rows_from_ozel_matrah_invoices(invoices, islem_enum, result.warnings))

    if not items:
        result.skipped.append((key, "Otomatik eşleşen özel matrah satırı yok (manuel kontrol gerekli)"))
        return

    rows = [
        (
            _lookup_enum(bildirim_enum, it.bildirim_turu, "bildirim türü"),
            _lookup_enum(islem_enum, it.islem_turu, "özel matrah işlem türü"),
            it.islem_bedeli,
            it.dusulecek_tutar,
            _lookup_ratio_enum(kdv_enum, it.kdv_orani, "KDV oranı"),
            it.matraha_dahil_olmayan,
        )
        for it in items
    ]
    out_path = output_dir / f"{key}.xlsx"
    _save_sheet_rows(wb, out_path, rows, num_cols=(3, 4, 6))
    result.generated.append((key, out_path, len(rows)))


def _export_kdv_dagilimi(
    data: dict[str, Any],
    template_dir: Path,
    output_dir: Path,
    result: EbeyanExportResult,
) -> None:
    key = "KDV_DAGILIMI"
    sources = (
        ("KDV1_108", data.get("ind_oran_dagilimi") or {}),
        ("KDV1_110", data.get("ind_110_oran_dagilimi") or {}),
    )
    wb = _load_template(template_dir, key)
    ind_enum = _load_enum_map(wb, "_enum_indirimTuru_", col_letter="A")
    kdv_enum = _load_enum_map(wb, "_enum_kdvOrani_", col_letter="B")

    rows: list[tuple[Any, ...]] = []
    for ind_code, rate_map in sources:
        for rate, vals in sorted(rate_map.items(), key=lambda kv: Decimal(str(kv[0]))):
            raw_kdv = vals["kdv"] if isinstance(vals, dict) else vals
            kdv_amt = _to_decimal(raw_kdv)
            if kdv_amt <= _ZERO:
                continue
            rows.append(
                (
                    _lookup_enum(ind_enum, ind_code, "indirim türü"),
                    _lookup_ratio_enum(kdv_enum, rate, "KDV oranı"),
                    kdv_amt,
                )
            )
    if not rows:
        result.skipped.append((key, "Oran bazlı indirilecek KDV tutarı yok"))
        return

    out_path = output_dir / f"{key}.xlsx"
    _save_sheet_rows(wb, out_path, rows, num_cols=(3,))
    result.generated.append((key, out_path, len(rows)))


def _export_diger_indirimler(
    data: dict[str, Any],
    template_dir: Path,
    output_dir: Path,
    result: EbeyanExportResult,
) -> None:
    key = "DIGER_INDIRIMLER"
    wb = _load_template(template_dir, key)
    ind_enum = _load_enum_map(wb, "_enum_indirimTuru_", col_letter="A")

    rows: list[tuple[Any, ...]] = []
    for code in _DIGER_INDIRIM_CODES:
        amt = _to_decimal(data.get(f"ind_{code}", _ZERO))
        if amt <= _ZERO:
            continue
        rows.append((_lookup_enum(ind_enum, f"KDV1_{code}", "indirim türü"), amt))

    if not rows:
        result.skipped.append((key, "Dönem içi indirim satırı yok"))
        return

    out_path = output_dir / f"{key}.xlsx"
    _save_sheet_rows(wb, out_path, rows, num_cols=(2,))
    result.generated.append((key, out_path, len(rows)))


def _split_tckn_vkn(raw_id: str) -> tuple[str | None, str | None]:
    digits = re.sub(r"\D+", "", raw_id or "")
    if len(digits) == 11:
        return digits, None
    if digits:
        return None, digits
    return None, None


def _parse_invoice_date(raw_date: str) -> dt.date:
    iso = parse_excel_date(raw_date) or (raw_date or "").strip()[:10]
    if not iso:
        raise ValueError(f"Geçersiz fatura tarihi: '{raw_date}'")
    return dt.date.fromisoformat(iso)


def _invoice_doc_type_code(inv: InvoiceItem) -> str:
    profile = (getattr(inv, "profile_id", "") or "").strip().upper()
    if profile == "EARSIVFATURA":
        return "KDV1_2"
    return "KDV1_1"


def _tevkifat_rate_entries(inv: InvoiceItem) -> list[tuple[Decimal, Decimal]]:
    non_exempt = [kl for kl in inv.kdv_lines if not kl.exemption_code and kl.rate > _ZERO]
    distinct_rates = {kl.rate for kl in non_exempt}
    if len(distinct_rates) > 1:
        return [(kl.taxable_amount_try, kl.rate) for kl in non_exempt]
    rate = non_exempt[0].rate if non_exempt else Decimal("20.00")
    return [(inv.tax_exclusive_try, rate)]


def _export_ek_kismi_tevkifat(
    data: dict[str, Any],
    template_dir: Path,
    output_dir: Path,
    result: EbeyanExportResult,
) -> None:
    key = "EK_KISMI_TEVKIFAT"
    invoices: list[InvoiceItem] = list(data.get("kdv1_tevk_faturalar") or [])
    if not invoices:
        result.skipped.append((key, "Kısmi tevkifatlı satış faturası yok"))
        return

    wb = _load_template(template_dir, key)
    doc_enum = _load_enum_map(wb, "_enum_faturaVeBenzeriB_", col_letter="D")
    islem_enum = _load_enum_map(wb, "_enum_islemTuru_", col_letter="G")
    kdv_enum = _load_enum_map(wb, "_enum_kdvOrani_", col_letter="I")
    tevk_enum = _load_enum_map(wb, "_enum_tevkifatOrani_", col_letter="J")

    rows: list[tuple[Any, ...]] = []
    for inv in sorted(invoices, key=lambda x: (x.issue_date, x.invoice_id)):
        tckn, vkn = _split_tckn_vkn(inv.customer_vkn)
        fatura_turu = _lookup_enum(doc_enum, _invoice_doc_type_code(inv), "fatura türü")
        fatura_tarihi = _parse_invoice_date(inv.issue_date)
        islem_turu = _lookup_enum(islem_enum, inv.withholding_code, "tevkifat işlem türü")
        tevk_orani = _lookup_ratio_enum(tevk_enum, inv.withholding_rate, "tevkifat oranı")
        for matrah, kdv_rate in _tevkifat_rate_entries(inv):
            rows.append(
                (
                    tckn,
                    vkn,
                    inv.customer_name,
                    fatura_turu,
                    fatura_tarihi,
                    str(inv.invoice_id),
                    islem_turu,
                    matrah,
                    _lookup_ratio_enum(kdv_enum, kdv_rate, "KDV oranı"),
                    tevk_orani,
                )
            )

    out_path = output_dir / f"{key}.xlsx"
    _save_sheet_rows(wb, out_path, rows, num_cols=(8,), date_cols=(5,), text_cols=(1, 2, 3, 6))
    result.generated.append((key, out_path, len(rows)))


def _export_istisnalar(
    data: dict[str, Any],
    template_dir: Path,
    output_dir: Path,
    result: EbeyanExportResult,
) -> None:
    if not data.get("istisna_gruplari"):
        result.skipped.append(("TAM_ISTISNA", "Tam istisna satırı yok"))
        result.skipped.append(("KISMI_ISTISNA", "Kısmi istisna satırı yok"))
        return

    tam_wb = _load_template(template_dir, "TAM_ISTISNA")
    kismi_wb = _load_template(template_dir, "KISMI_ISTISNA")
    tam_enum = _load_enum_map(tam_wb, "_enum_istisnaTuru_", col_letter="A")
    kismi_enum = _load_enum_map(kismi_wb, "_enum_istisnaTuru_", col_letter="A")

    tam_rows, kismi_rows = _build_istisna_rows(data, tam_enum, kismi_enum, result.warnings)

    if tam_rows:
        out_path = output_dir / "TAM_ISTISNA.xlsx"
        _save_sheet_rows(tam_wb, out_path, tam_rows, num_cols=(2, 3, 4))
        result.generated.append(("TAM_ISTISNA", out_path, len(tam_rows)))
    else:
        result.skipped.append(("TAM_ISTISNA", "Tam istisna satırı yok"))

    if kismi_rows:
        out_path = output_dir / "KISMI_ISTISNA.xlsx"
        _save_sheet_rows(kismi_wb, out_path, kismi_rows, num_cols=(2, 3))
        result.generated.append(("KISMI_ISTISNA", out_path, len(kismi_rows)))
    else:
        result.skipped.append(("KISMI_ISTISNA", "Kısmi istisna satırı yok"))


def export_ebeyan_templates(
    data: dict[str, Any],
    output_dir: Path,
    *,
    template_dir: Path | None = None,
) -> EbeyanExportResult:
    """KDV-1 hesaplama sonucundan verisi olan GİB e-Beyan şablon XLSX dosyalarını üretir."""
    tpl_dir = template_dir or resolve_template_dir()
    result = EbeyanExportResult(output_dir=output_dir)

    _export_istisnalar(data, tpl_dir, output_dir, result)
    _export_ozel_matrah(data, tpl_dir, output_dir, result)
    _export_kdv_dagilimi(data, tpl_dir, output_dir, result)
    _export_diger_indirimler(data, tpl_dir, output_dir, result)
    _export_ek_kismi_tevkifat(data, tpl_dir, output_dir, result)
    return result
