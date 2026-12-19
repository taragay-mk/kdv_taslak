"""luca-muavin kütüphanesi ile XML ↔ Luca Defter (Muavin / Yevmiye) & Mizan mutabakat modülü."""

from __future__ import annotations

import re
import zlib
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path

from luca_muavin import analyze_kdv, build_vouchers, parse_ledger, parse_mizan
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .models import InvoiceItem, d

_TOLERANCE = Decimal("0.05")
_HDR_FILL = PatternFill("solid", fgColor="1F4E78")
_SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
_TOT_FILL = PatternFill("solid", fgColor="E9EDF4")
_OK_FILL = PatternFill("solid", fgColor="C6EFCE")
_WARN_FILL = PatternFill("solid", fgColor="FFEB9C")
_ERR_FILL = PatternFill("solid", fgColor="FFC7CE")
_PS_UTTS_FILL = PatternFill("solid", fgColor="BDD7EE")
_MF_OKC_FILL = PatternFill("solid", fgColor="F8CBAD")
_OTHER_BUCKET_FILLS = (
    PatternFill("solid", fgColor="C6E0B4"),  # belirgin yeşil
    PatternFill("solid", fgColor="D9C2E9"),  # belirgin mor
    PatternFill("solid", fgColor="B7E1CD"),  # belirgin nane
    PatternFill("solid", fgColor="F4CCCC"),  # belirgin gül
    PatternFill("solid", fgColor="D9D9D9"),  # belirgin gri
)
_HDR_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
_SEC_FONT = Font(name="Calibri", size=11, bold=True, color="1F4E78")
_BOLD_FONT = Font(name="Calibri", size=10, bold=True)
_REG_FONT = Font(name="Calibri", size=10)
_NUM_FMT = "#,##0.00"


def _norm_doc_no(raw: str) -> str:
    return re.sub(r"\s+", "", (raw or "")).upper()


@dataclass
class MatchItem:
    status: str  # ESLESEN_OK | TUTAR_FARKI | XMLDE_VAR_LUCADA_YOK | LUCADA_VAR_XMLDE_YOK
    grup: str  # 191 | 391
    doc_type: str  # EF | EA
    doc_no: str
    xml_kdv: Decimal
    luca_kdv: Decimal
    diff: Decimal
    party_or_desc: str = ""
    fis_no: str = ""


@dataclass
class BucketRow:
    bucket: str  # PS/UTTS | MF/OKC
    grup: str  # 191 | 391
    doc_type: str
    doc_no: str
    fis_no: str
    date_str: str
    account_code: str
    desc: str
    amount: Decimal
    has_kkeg: bool = False


@dataclass
class LucaReconcileResult:
    selected_month: str
    source_is_yevmiye: bool
    matches: list[MatchItem] = field(default_factory=list)
    ps_utts_rows: list[BucketRow] = field(default_factory=list)
    manual_rows: list[BucketRow] = field(default_factory=list)
    xml_191: Decimal = Decimal("0.00")
    ps_191: Decimal = Decimal("0.00")
    mf_191: Decimal = Decimal("0.00")
    luca_191: Decimal = Decimal("0.00")
    xml_391: Decimal = Decimal("0.00")
    ps_391: Decimal = Decimal("0.00")
    mf_391: Decimal = Decimal("0.00")
    luca_391: Decimal = Decimal("0.00")
    xml_kdv2: Decimal = Decimal("0.00")
    luca_kdv2: Decimal = Decimal("0.00")
    devir_190: Decimal = Decimal("0.00")
    devir_190_source: str = ""
    k5_status: str = ""
    k6_status: str = ""
    k6_max_diff: Decimal = Decimal("0.00")
    k6_detail: str = ""

    @property
    def counts(self) -> dict[str, int]:
        out = {
            "ESLESEN_OK": 0,
            "TUTAR_FARKI": 0,
            "XMLDE_VAR_LUCADA_YOK": 0,
            "LUCADA_VAR_XMLDE_YOK": 0,
        }
        for m in self.matches:
            out[m.status] = out.get(m.status, 0) + 1
        return out


def _build_xml_index(
    invoices: list[InvoiceItem],
) -> tuple[dict[tuple[str, str], tuple[Decimal, str]], Decimal, Decimal, Decimal]:
    xml_map: dict[tuple[str, str], list[object]] = {}
    xml_191 = Decimal("0.00")
    xml_391 = Decimal("0.00")
    xml_kdv2 = Decimal("0.00")

    for inv in invoices:
        norm_id = _norm_doc_no(inv.invoice_id)
        if not norm_id:
            continue
        wh = d(inv.withholding_amount_try) if inv.withholding_amount_try else Decimal("0.00")
        if inv.direction == "GELEN" and wh > 0:
            xml_kdv2 += wh

        # ISTISNA faturalar 191/391'e girmez; yanlis alarm uretmesin
        inv_type = (inv.invoice_type or "").strip().upper()
        if inv_type == "ISTISNA":
            continue

        if inv.direction == "GELEN":
            grp = "191"
            party = inv.supplier_name
            # Alicida 191.108 + 191.109 = toplam KDV
            eff_kdv = d(inv.kdv_total_try)
            if eff_kdv <= Decimal("0.00"):
                continue
            xml_191 += eff_kdv
        elif inv.direction == "GIDEN":
            grp = "391"
            party = inv.customer_name
            # Saticida 391 = toplam KDV - tevkifat (odenecek net KDV)
            eff_kdv = d(inv.kdv_total_try) - wh
            if eff_kdv <= Decimal("0.00"):
                continue
            xml_391 += eff_kdv
        else:
            continue

        key = (grp, norm_id)
        if key not in xml_map:
            xml_map[key] = [Decimal("0.00"), party]
        xml_map[key][0] = d(xml_map[key][0]) + eff_kdv

    final_map = {k: (d(v[0]), str(v[1])) for k, v in xml_map.items()}
    return final_map, d(xml_191), d(xml_391), d(xml_kdv2)


def _match_ef_ea(
    xml_map: dict[tuple[str, str], tuple[Decimal, str]],
    luca_ef_ea: dict[tuple[str, str], tuple[Decimal, str, str, str, bool]],
) -> list[MatchItem]:
    matches: list[MatchItem] = []
    all_keys = sorted(set(xml_map) | set(luca_ef_ea))
    for key in all_keys:
        grp, norm_id = key
        in_xml = key in xml_map
        in_luca = key in luca_ef_ea
        if in_xml and in_luca:
            xk, party = xml_map[key]
            lk, dtype, fis_no, _desc, has_kkeg = luca_ef_ea[key]
            diff = d(xk - lk)
            is_kkeg_70 = has_kkeg and abs(lk - d(xk * Decimal("0.70"))) <= Decimal("0.05")
            status = "ESLESEN_OK" if (abs(diff) <= _TOLERANCE or is_kkeg_70) else "TUTAR_FARKI"
            matches.append(MatchItem(status, grp, dtype, norm_id, xk, lk, diff, party, fis_no))
        elif in_xml:
            xk, party = xml_map[key]
            matches.append(MatchItem("XMLDE_VAR_LUCADA_YOK", grp, "", norm_id, xk, Decimal("0.00"), xk, party))
        else:
            lk, dtype, fis_no, desc, _has_kkeg = luca_ef_ea[key]
            matches.append(
                MatchItem("LUCADA_VAR_XMLDE_YOK", grp, dtype, norm_id, Decimal("0.00"), lk, -lk, desc, fis_no)
            )
    return matches


def _bucket_luca_rows(
    kdv_rows: list,
    kkeg_vouchers: set[tuple[str, str]],
) -> tuple[
    dict[tuple[str, str], tuple[Decimal, str, str, str, bool]], list[BucketRow], list[BucketRow], Decimal, Decimal
]:
    ef_ea_acc: dict[tuple[str, str], list[object]] = {}
    ps_rows: list[BucketRow] = []
    mf_rows: list[BucketRow] = []
    luca_191 = Decimal("0.00")
    luca_391 = Decimal("0.00")

    for r in kdv_rows:
        if r.grup not in ("191", "391") or "TAHAKKUK/MAHSUP" in r.flag:
            continue
        signed = d(r.borc - r.alacak) if r.grup == "191" else d(r.alacak - r.borc)
        if r.grup == "191":
            luca_191 += signed
        else:
            luca_391 += signed

        dtype = (r.doc_type or "").strip().upper()
        norm_no = _norm_doc_no(r.doc_no)
        vk = (r.date.isoformat() if r.date else "", r.fis_no)
        date_str = r.date.isoformat() if r.date else ""

        if dtype in ("EF", "EA") and norm_no:
            key = (r.grup, norm_no)
            if key not in ef_ea_acc:
                ef_ea_acc[key] = [Decimal("0.00"), dtype, r.fis_no, r.desc, False]
            ef_ea_acc[key][0] = d(ef_ea_acc[key][0]) + signed
            if vk in kkeg_vouchers:
                ef_ea_acc[key][4] = True
        elif dtype == "PS":
            ps_rows.append(
                BucketRow(
                    "PS/UTTS", r.grup, dtype, norm_no, r.fis_no, date_str, r.code, r.desc, signed, vk in kkeg_vouchers
                )
            )
        else:
            mf_rows.append(
                BucketRow(
                    "MF/OKC",
                    r.grup,
                    dtype or "MF",
                    norm_no,
                    r.fis_no,
                    date_str,
                    r.code,
                    r.desc,
                    signed,
                    vk in kkeg_vouchers,
                )
            )

    luca_ef_ea = {k: (d(v[0]), str(v[1]), str(v[2]), str(v[3]), bool(v[4])) for k, v in ef_ea_acc.items()}
    return luca_ef_ea, ps_rows, mf_rows, d(luca_191), d(luca_391)


def reconcile_with_luca(
    invoices: list[InvoiceItem],
    luca_defter_path: str | Path,
    *,
    luca_mizan_path: str | Path | None = None,
    month: str | None = None,
) -> LucaReconcileResult:
    """XML fatura listesini Luca Defter (Full Muavin / Yevmiye) ve opsiyonel Mizan ile mutabakat yapar."""
    doc = parse_ledger(luca_defter_path)
    mizan = parse_mizan(luca_mizan_path) if luca_mizan_path is not None else None
    analysis = analyze_kdv(doc, month=month, mizan=mizan)
    vouchers = build_vouchers(doc.rows, month=analysis.selected_month)
    kkeg_vouchers = {(v.date.isoformat(), v.fis_no) for v in vouchers if v.has_kkeg}

    xml_map, xml_191, xml_391, xml_kdv2 = _build_xml_index(invoices)
    luca_ef_ea, ps_rows, mf_rows, luca_191, luca_391 = _bucket_luca_rows(analysis.kdv_rows, kkeg_vouchers)
    matches = _match_ef_ea(xml_map, luca_ef_ea)

    ps_191 = sum((x.amount for x in ps_rows if x.grup == "191"), Decimal("0.00"))
    ps_391 = sum((x.amount for x in ps_rows if x.grup == "391"), Decimal("0.00"))
    mf_191 = sum((x.amount for x in mf_rows if x.grup == "191"), Decimal("0.00"))
    mf_391 = sum((x.amount for x in mf_rows if x.grup == "391"), Decimal("0.00"))
    luca_kdv2 = d(max(analysis.kdv2_191_borc, analysis.kdv2_360_alacak))

    return LucaReconcileResult(
        selected_month=analysis.selected_month,
        source_is_yevmiye=not bool(doc.nakli_map),
        matches=matches,
        ps_utts_rows=ps_rows,
        manual_rows=mf_rows,
        xml_191=xml_191,
        ps_191=d(ps_191),
        mf_191=d(mf_191),
        luca_191=luca_191,
        xml_391=xml_391,
        ps_391=d(ps_391),
        mf_391=d(mf_391),
        luca_391=luca_391,
        xml_kdv2=xml_kdv2,
        luca_kdv2=luca_kdv2,
        devir_190=d(analysis.devir_190),
        devir_190_source=analysis.devir_190_source,
        k5_status=analysis.k5_status,
        k6_status=analysis.k6_status,
        k6_max_diff=d(analysis.k6_max_diff),
        k6_detail=analysis.k6_detail,
    )


def _write_summary_section(ws: Worksheet, res: LucaReconcileResult) -> int:
    counts = res.counts
    ws.merge_cells("A1:F1")
    ws["A1"] = f"LUCA DEFTER ↔ XML MUTABAKAT ÖZETİ ({res.selected_month})"
    ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    ws["A1"].fill = _HDR_FILL
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    headers = ["Kalem", "XML / Kaynak (TL)", "PS/UTTS (TL)", "MF/ÖKC (TL)", "Luca Net (TL)", "Fark / Not"]
    for ci, h in enumerate(headers, 1):
        c = ws.cell(3, ci, h)
        c.font = _HDR_FONT
        c.fill = _HDR_FILL
        c.alignment = Alignment(horizontal="center")

    rows = [
        ("190 Önceki Dönem Devir", 0.0, 0.0, 0.0, float(res.devir_190), f"{res.devir_190_source} ({res.k5_status})"),
        (
            "191 İndirilecek KDV",
            float(res.xml_191),
            float(res.ps_191),
            float(res.mf_191),
            float(res.luca_191),
            float(res.xml_191 + res.ps_191 + res.mf_191 - res.luca_191),
        ),
        (
            "391 Hesaplanan KDV",
            float(res.xml_391),
            float(res.ps_391),
            float(res.mf_391),
            float(res.luca_391),
            float(res.xml_391 + res.ps_391 + res.mf_391 - res.luca_391),
        ),
        (
            "KDV-2 (Tevkifatlı 191.109 / 360.02)",
            float(res.xml_kdv2),
            0.0,
            0.0,
            float(res.luca_kdv2),
            float(res.xml_kdv2 - res.luca_kdv2),
        ),
        (
            "EF/EA Eşleşme Sayıları",
            counts["ESLESEN_OK"],
            counts["TUTAR_FARKI"],
            counts["XMLDE_VAR_LUCADA_YOK"],
            counts["LUCADA_VAR_XMLDE_YOK"],
            "OK / Fark / XML-Eksik / Luca-Fazla",
        ),
        (
            "K6 Mizan ↔ Muavin",
            0.0,
            0.0,
            0.0,
            float(res.k6_max_diff),
            f"{res.k6_status}: {res.k6_detail}" if res.k6_status else "Mizan verilmedi",
        ),
    ]
    for offset, row_vals in enumerate(rows):
        rr = 4 + offset
        for ci, val in enumerate(row_vals, 1):
            cell = ws.cell(rr, ci, val)
            cell.font = _BOLD_FONT if ci == 1 else _REG_FONT
            if ci in (2, 3, 4, 5, 6) and isinstance(val, float):
                cell.number_format = _NUM_FMT
                cell.alignment = Alignment(horizontal="right")
    return 11


def _collect_detail_rows(res: LucaReconcileResult) -> list[list[object]]:
    detail_rows: list[list[object]] = []
    for m in res.matches:
        if m.status == "ESLESEN_OK":
            continue
        detail_rows.append(
            [
                m.status,
                m.grup,
                m.doc_type,
                m.doc_no,
                m.fis_no,
                m.party_or_desc,
                float(m.xml_kdv),
                float(m.luca_kdv),
                float(m.diff),
            ]
        )
    for b in [*res.ps_utts_rows, *res.manual_rows]:
        kkeg_tag = " [KKEG]" if b.has_kkeg else ""
        detail_rows.append(
            [
                b.bucket + kkeg_tag,
                b.grup,
                b.doc_type,
                b.doc_no,
                b.fis_no,
                b.desc,
                "-",
                float(b.amount),
                0.0,
            ]
        )
    return detail_rows


def _status_fill(status_text: str) -> PatternFill:
    upper = status_text.upper()
    if "TUTAR_FARKI" in upper or "XMLDE_VAR" in upper:
        return _ERR_FILL
    if "LUCADA_VAR" in upper or "KKEG" in upper:
        return _WARN_FILL
    if "PS/UTTS" in upper:
        return _PS_UTTS_FILL
    if "MF/OKC" in upper or "MF/ÖKC" in upper:
        return _MF_OKC_FILL
    idx = zlib.crc32(upper.encode("utf-8")) % len(_OTHER_BUCKET_FILLS)
    return _OTHER_BUCKET_FILLS[idx]


def write_luca_reconcile_sheet(wb, res: LucaReconcileResult | None) -> None:
    """LucaReconcileResult varsa çalışma kitabına Luca_Mutabakat sekmesi ekler."""
    if res is None:
        return
    ws = wb.create_sheet("Luca_Mutabakat")
    start_row = _write_summary_section(ws, res)

    ws.merge_cells(f"A{start_row}:I{start_row}")
    ws[f"A{start_row}"] = "DETAY LİSTESİ (Farklı / Eşleşmeyen EF-EA + PS/UTTS + MF/ÖKC)"
    ws[f"A{start_row}"].font = _SEC_FONT
    ws[f"A{start_row}"].fill = _SUB_FILL

    sub_row = start_row + 1
    hdr_row = sub_row + 1
    data_start = hdr_row + 1
    detail_rows = _collect_detail_rows(res)
    data_end = max(data_start, data_start + len(detail_rows) - 1)

    ws.merge_cells(f"A{sub_row}:F{sub_row}")
    ws.cell(sub_row, 1, "FİLTRELİ TOPLAM (SUBTOTAL)").alignment = Alignment(horizontal="right")
    for ci, cl in [(7, "G"), (8, "H"), (9, "I")]:
        c = ws.cell(sub_row, ci, f"=SUBTOTAL(9,{cl}{data_start}:{cl}{data_end})" if detail_rows else 0.0)
        c.number_format = _NUM_FMT
    for c in range(1, 10):
        ws.cell(sub_row, c).font = _BOLD_FONT
        ws.cell(sub_row, c).fill = _TOT_FILL

    det_headers = [
        "Durum / Kova",
        "Grup",
        "Belge Türü",
        "Belge No",
        "Fiş No",
        "Cari / Açıklama",
        "XML KDV",
        "Luca KDV",
        "Fark",
    ]
    for ci, h in enumerate(det_headers, 1):
        c = ws.cell(hdr_row, ci, h)
        c.font = _HDR_FONT
        c.fill = _HDR_FILL
        c.alignment = Alignment(horizontal="center")

    for idx, vals in enumerate(detail_rows):
        rr = data_start + idx
        for ci, val in enumerate(vals, 1):
            cell = ws.cell(rr, ci, val)
            cell.font = _REG_FONT
            if ci in (7, 8, 9):
                cell.number_format = _NUM_FMT
        ws.cell(rr, 1).fill = _status_fill(str(vals[0]))

    if detail_rows:
        ws.auto_filter.ref = f"A{hdr_row}:I{data_end}"

    for idx, w in enumerate([26, 8, 12, 22, 12, 42, 15, 15, 15], 1):
        ws.column_dimensions[get_column_letter(idx)].width = w
