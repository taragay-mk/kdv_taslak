from __future__ import annotations

import re
import zipfile
from collections import defaultdict
from decimal import ROUND_HALF_UP, Decimal
from io import BytesIO
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .date_audit import build_date_audit_rows, write_date_audit_sheet
from .models import d, format_company_with_vkn
from .parsers import parse_raw_xml

ZERO = Decimal("0.00")
TOLERANCE = Decimal("0.05")
NUM_FMT = "#,##0.00"


def _norm_header(val: Any) -> str:
    return re.sub(r"\s+", " ", str(val or "").strip().lower())


def _to_decimal(val: Any) -> Decimal:
    if val is None or val == "":
        return ZERO
    if isinstance(val, Decimal):
        return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if isinstance(val, (int, float)):
        return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return d(str(val), "sap_amount").quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def normalize_sap_ref(ref: str) -> str:
    """SAP Reference değerini temizler; 17 haneli I-önekli GİB numaralarından baştaki I'yı soyar."""
    s = re.sub(r"\s+", "", str(ref or "").strip().upper())
    if len(s) == 17 and s.startswith("I") and s[4:8].isdigit():
        return s[1:]
    return s


def detect_sap_fbl3n(work_dir: Path) -> Path | None:
    """Klasörde SAP FBL3N formatında bir .xlsx dosyası varsa yolunu döndürür."""
    for p in sorted(work_dir.glob("*.xlsx")):
        if p.name.startswith("~$") or "Taslak" in p.name:
            continue
        try:
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
            ws = wb.active
            for row in ws.iter_rows(min_row=1, max_row=6, values_only=True):
                headers = {_norm_header(c) for c in row if c is not None}
                if "alternative account no." in headers and "amount in local currency" in headers:
                    wb.close()
                    return p
            wb.close()
        except Exception:
            continue
    return None


def _detect_kdv2_account(rows: list[dict[str, Any]], explicit_account: str = "") -> str:
    """FBL3N içindeki KDV-2 (Tevkifat) hesabını otomatik belirler."""
    if explicit_account.strip():
        return explicit_account.strip()
    for r in rows:
        txt = (r["text"] or "").upper()
        if ("4017" in txt or "TEVKIFAT" in txt or "TEVKİFAT" in txt) and r["alt_account"]:
            return r["alt_account"]
    counts: dict[str, int] = defaultdict(int)
    for r in rows:
        if r["alt_account"].startswith("360"):
            counts[r["alt_account"]] += 1
    return max(counts, key=lambda k: counts[k]) if counts else ""


def _find_fbl3n_header(ws) -> tuple[int, dict[str, int]]:
    for idx, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
        normed = [_norm_header(c) for c in row]
        if "alternative account no." in normed and "amount in local currency" in normed:
            return idx, {name: i for i, name in enumerate(normed) if name}
    return 0, {}


def _extract_fbl3n_rows(ws, header_row_idx: int, header_map: dict[str, int]) -> tuple[list[dict[str, Any]], str]:
    def _get(row: tuple, key: str) -> Any:
        idx = header_map.get(key)
        return row[idx] if idx is not None and idx < len(row) else None

    all_rows: list[dict[str, Any]] = []
    periods: dict[str, int] = defaultdict(int)

    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        doc_no = str(_get(row, "document number") or "").strip()
        if not doc_no:
            continue
        raw_ref = str(_get(row, "reference") or "").strip()
        ym = str(_get(row, "year/month") or "").strip()
        if ym and re.match(r"^\d{4}/\d{2}$", ym):
            periods[ym.replace("/", "-")] += 1
        amt_try = _to_decimal(_get(row, "amount in local currency"))
        all_rows.append(
            {
                "doc_no": doc_no,
                "alt_account": str(_get(row, "alternative account no.") or "").strip(),
                "raw_ref": raw_ref,
                "norm_ref": normalize_sap_ref(raw_ref),
                "doc_type": str(_get(row, "document type") or "").strip().upper(),
                "doc_date": str(_get(row, "document date") or "").strip(),
                "amount_try": amt_try,
                "kdv2_liability_try": (-amt_try).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
                "amount_doc": _to_decimal(_get(row, "amount in doc. curr.")),
                "doc_currency": str(_get(row, "document currency") or "TRY").strip().upper(),
                "offset_account": str(_get(row, "offsetting acct no.") or "").strip(),
                "text": str(_get(row, "text") or "").strip(),
            }
        )

    detected_period = max(periods, key=lambda k: periods[k]) if periods else ""
    return all_rows, detected_period


def _net_sap_entries(raw_entries: list[dict[str, Any]]) -> tuple[dict[str, dict[str, Any]], list[str]]:
    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for r in raw_entries:
        grouped[r["norm_ref"] or f"DOC:{r['doc_no']}"].append(r)

    net_entries: dict[str, dict[str, Any]] = {}
    reversed_refs: list[str] = []
    for ref_key, items in grouped.items():
        net_liability = sum((i["kdv2_liability_try"] for i in items), ZERO).quantize(
            Decimal("0.01"), rounding=ROUND_HALF_UP
        )
        if net_liability == ZERO:
            reversed_refs.append(ref_key)
            continue
        rep = items[0]
        net_entries[ref_key] = {
            "norm_ref": ref_key,
            "raw_refs": sorted({i["raw_ref"] for i in items if i["raw_ref"]}),
            "doc_nos": [i["doc_no"] for i in items],
            "doc_type": rep["doc_type"],
            "doc_date": rep["doc_date"],
            "kdv2_try": net_liability,
            "amount_doc": sum((i["amount_doc"] for i in items), ZERO),
            "doc_currency": rep["doc_currency"],
            "offset_account": rep["offset_account"],
            "text": " | ".join(sorted({i["text"] for i in items if i["text"]})),
            "row_count": len(items),
        }
    return net_entries, reversed_refs


def parse_sap_fbl3n(xlsx_path: Path, explicit_account: str = "") -> dict[str, Any]:
    """SAP FBL3N Excel dosyasını okur; ara toplamları atlar, KDV-2 hesabını ve ödemeleri ayırır."""
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb.active
    header_row_idx, header_map = _find_fbl3n_header(ws)
    if not header_row_idx:
        wb.close()
        raise RuntimeError(f"SAP FBL3N başlık satırı bulunamadı: {xlsx_path.name}")

    all_rows, detected_period = _extract_fbl3n_rows(ws, header_row_idx, header_map)
    wb.close()

    target_account = _detect_kdv2_account(all_rows, explicit_account)
    kdv2_rows = [r for r in all_rows if not target_account or r["alt_account"] == target_account]
    payments = [r for r in kdv2_rows if r["doc_type"] == "B1" or r["raw_ref"].upper() == "BANKA"]
    raw_entries = [r for r in kdv2_rows if r not in payments]
    net_entries, reversed_refs = _net_sap_entries(raw_entries)

    return {
        "source_file": xlsx_path.name,
        "target_account": target_account,
        "period": detected_period,
        "payments": payments,
        "payment_total": sum((p["amount_try"] for p in payments), ZERO),
        "entries_by_ref": net_entries,
        "reversed_refs": reversed_refs,
    }


def _walk_zip_xmls(zf: zipfile.ZipFile, raw_docs: list[dict[str, Any]], warnings: list[str]) -> None:
    for info in zf.infolist():
        if info.is_dir() or "__MACOSX" in info.filename or Path(info.filename).name.startswith("._"):
            continue
        low = info.filename.lower()
        if low.endswith(".xml"):
            inv, err = parse_raw_xml(zf.read(info.filename), info.filename)
            if err:
                warnings.append(err)
            elif inv:
                raw_docs.append(inv)
        elif low.endswith(".zip"):
            with zipfile.ZipFile(BytesIO(zf.read(info.filename))) as inner:
                _walk_zip_xmls(inner, raw_docs, warnings)


def _read_all_xml_docs(work_dir: Path) -> tuple[list[dict[str, Any]], list[str]]:
    raw_docs: list[dict[str, Any]] = []
    warnings: list[str] = []
    for p in sorted(work_dir.glob("*.xml")):
        inv, err = parse_raw_xml(p.read_bytes(), p.name)
        if err:
            warnings.append(err)
        elif inv:
            raw_docs.append(inv)

    for zp in sorted(work_dir.glob("*.zip")):
        try:
            with zipfile.ZipFile(zp) as zf:
                _walk_zip_xmls(zf, raw_docs, warnings)
        except Exception as exc:
            warnings.append(f"ZIP okunamadı ({zp.name}): {exc}")
    return raw_docs, warnings


def _filter_tevkifat_invs(raw_docs: list[dict[str, Any]], donem: str) -> tuple[list[dict[str, Any]], str, str]:
    seen: set[str] = set()
    tevkifat_invs: list[dict[str, Any]] = []
    customer_names: dict[str, int] = defaultdict(int)
    customer_vkns: dict[str, int] = defaultdict(int)

    for inv in raw_docs:
        w_amt = inv.get("withholding_amount_try", ZERO)
        if not w_amt or w_amt <= ZERO:
            continue
        if donem and inv.get("issue_date") and not inv["issue_date"].startswith(donem):
            continue
        dedup_key = inv.get("uuid") or inv.get("invoice_id")
        if dedup_key in seen:
            continue
        seen.add(dedup_key)
        tevkifat_invs.append(inv)
        if inv.get("customer_name"):
            customer_names[inv["customer_name"]] += 1
        if inv.get("customer_vkn"):
            customer_vkns[inv["customer_vkn"]] += 1

    detected_company = max(customer_names, key=lambda k: customer_names[k]) if customer_names else ""
    detected_vkn = max(customer_vkns, key=lambda k: customer_vkns[k]) if customer_vkns else ""
    tevkifat_invs.sort(key=lambda x: (x.get("issue_date", ""), x.get("invoice_id", "")))
    return tevkifat_invs, detected_company, detected_vkn


def collect_kdv2_xmls(work_dir: Path, donem: str = "") -> tuple[list[dict[str, Any]], str, str, list[str]]:
    """Klasördeki tüm .xml ve .zip dosyalarından tevkifatlı (KDV-2) alış XML'lerini toplar."""
    raw_docs, warnings = _read_all_xml_docs(work_dir)
    tevkifat_invs, detected_company, detected_vkn = _filter_tevkifat_invs(raw_docs, donem)
    return tevkifat_invs, detected_company, detected_vkn, warnings


def reconcile_sap_kdv2(
    sirket: str,
    donem: str,
    xml_invoices: list[dict[str, Any]],
    sap_data: dict[str, Any],
    base_warnings: list[str] | None = None,
    use_utc: bool = False,
    vkn: str = "",
) -> dict[str, Any]:
    """GİB XML'i altın kaynak kabul ederek SAP FBL3N ile satır bazlı KDV-2 mutabakatı yapar."""
    sap_entries = sap_data["entries_by_ref"]
    matched_sap_keys: set[str] = set()

    xml_rows: list[dict[str, Any]] = []
    missing_in_sap: list[dict[str, Any]] = []
    amount_diffs: list[dict[str, Any]] = []
    code_summary: dict[str, dict[str, Decimal | int]] = defaultdict(
        lambda: {"adet": 0, "matrah": ZERO, "kdv": ZERO, "tevkifat": ZERO}
    )

    for inv in xml_invoices:
        fid = inv["invoice_id"].strip().upper()
        xml_amt = inv["withholding_amount_try"]
        sap_rec = sap_entries.get(fid)

        if sap_rec is None:
            durum, sap_amt, fark = "SAP'TA YOK (UNUTULMUŞ)", ZERO, xml_amt
            missing_in_sap.append({**inv, "sap_tutar": sap_amt, "fark": fark, "durum": durum})
        else:
            matched_sap_keys.add(fid)
            sap_amt = sap_rec["kdv2_try"]
            fark = (xml_amt - sap_amt).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            if abs(fark) <= TOLERANCE:
                durum = "EŞLEŞTİ"
            else:
                durum = "TUTAR FARKI"
                amount_diffs.append({**inv, "sap_tutar": sap_amt, "fark": fark, "durum": durum})

        xml_rows.append({**inv, "sap_tutar": sap_amt, "fark": fark, "durum": durum})
        code = inv.get("withholding_code") or "KODSUZ"
        code_summary[code]["adet"] = int(code_summary[code]["adet"]) + 1
        code_summary[code]["matrah"] = Decimal(code_summary[code]["matrah"]) + inv["tax_exclusive_try"]
        code_summary[code]["kdv"] = Decimal(code_summary[code]["kdv"]) + inv["kdv_total_try"]
        code_summary[code]["tevkifat"] = Decimal(code_summary[code]["tevkifat"]) + xml_amt

    sap_only = [rec for key, rec in sorted(sap_entries.items()) if key not in matched_sap_keys]
    xml_kismi_toplam = sum((r["withholding_amount_try"] for r in xml_rows), ZERO)
    sap_xml_disi_toplam = sum((r["kdv2_try"] for r in sap_only), ZERO)
    beyan_toplam = (xml_kismi_toplam + sap_xml_disi_toplam).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    sap_net_toplam = sum((r["kdv2_try"] for r in sap_entries.values()), ZERO)

    warnings = list(base_warnings or [])
    if missing_in_sap:
        missing_sum = sum((x["withholding_amount_try"] for x in missing_in_sap), ZERO)
        warnings.append(
            f"UYARI: {len(missing_in_sap)} adet XML tevkifatlı fatura SAP FBL3N'de YOK "
            f"(Toplam {missing_sum:,.2f} TL). Müşteriye bildirin."
        )
    if amount_diffs:
        warnings.append(f"UYARI: {len(amount_diffs)} adet faturada XML–SAP tevkifat tutarı farklı.")
    if sap_data["reversed_refs"]:
        warnings.append(f"BİLGİ: SAP'ta sıfırlanan ters kayıtlar elendi: {', '.join(sap_data['reversed_refs'])}")

    return {
        "sirket": sirket,
        "vkn": vkn,
        "sirket_unvan_vkn": format_company_with_vkn(sirket, vkn),
        "donem": donem,
        "sap_file": sap_data["source_file"],
        "sap_account": sap_data["target_account"],
        "xml_rows": xml_rows,
        "code_summary": dict(sorted(code_summary.items())),
        "sap_only": sap_only,
        "missing_in_sap": missing_in_sap,
        "amount_diffs": amount_diffs,
        "payments": sap_data["payments"],
        "payment_total": sap_data["payment_total"],
        "xml_kismi_toplam": xml_kismi_toplam,
        "sap_xml_disi_toplam": sap_xml_disi_toplam,
        "beyan_toplam": beyan_toplam,
        "sap_net_toplam": sap_net_toplam,
        "net_fark": (beyan_toplam - sap_net_toplam).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
        "warnings": warnings,
        "fatura_tarih_kontrol": build_date_audit_rows(xml_invoices, use_utc=use_utc, default_direction="GELEN"),
    }


def _style_header(ws, headers: list[str], styles: dict[str, Any]) -> None:
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=col_idx)
        c.fill = styles["hdr_fill"]
        c.font = styles["hdr_font"]
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"


def _autofit(ws) -> None:
    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 48)


def _write_ozet_sheet(wb: openpyxl.Workbook, res: dict[str, Any], styles: dict[str, Any]) -> None:
    ws = wb.active
    ws.title = "1_KDV2_Ozet"
    _style_header(ws, ["Kalem", "Tutar (TL)", "Açıklama"], styles)
    ozet_rows = [
        (
            "Şirket / Dönem",
            f"{res.get('sirket_unvan_vkn') or res['sirket']} — {res['donem']}",
            f"SAP Dosya: {res['sap_file']} ({res['sap_account']})",
        ),
        (
            "Kısmi Tevkifat (GİB XML — Altın Kaynak)",
            float(res["xml_kismi_toplam"]),
            f"{len(res['xml_rows'])} adet fatura",
        ),
        (
            "Tam Tevkifat / Yurtdışı / XML-Dışı (SAP)",
            float(res["sap_xml_disi_toplam"]),
            f"{len(res['sap_only'])} adet kayıt",
        ),
        ("TOPLAM BEYAN EDİLECEK KDV-2", float(res["beyan_toplam"]), "XML Kısmi + SAP XML-Dışı"),
        ("SAP FBL3N Net Bakiye (B1 Ödeme Hariç)", float(res["sap_net_toplam"]), "Müşteri SAP kaydı"),
        ("BEYAN – SAP FARKI", float(res["net_fark"]), "SAP'ta unutulan veya tutar farklı kayıtların neti"),
        ("Önceki Dönem KDV-2 Ödemesi (B1 / BANKA)", float(res["payment_total"]), "7491 tahakkuk ödemesi"),
    ]
    for r in ozet_rows:
        ws.append(list(r))
    for row_idx in range(3, 9):
        ws.cell(row=row_idx, column=2).number_format = NUM_FMT
    ws.cell(row=5, column=1).font = styles["bold_font"]
    ws.cell(row=5, column=2).font = styles["bold_font"]
    if res["net_fark"] != ZERO:
        ws.cell(row=7, column=2).fill = styles["err_fill"]

    ws.append([])
    ws.append(["Tevkifat Kodu", "Adet", "Matrah (TL)", "Hesaplanan KDV (TL)", "Tevkifat (KDV-2) TL"])
    for col_idx in range(1, 6):
        c = ws.cell(row=ws.max_row, column=col_idx)
        c.fill = styles["hdr_fill"]
        c.font = styles["hdr_font"]
    for code, vals in res["code_summary"].items():
        ws.append([code, vals["adet"], float(vals["matrah"]), float(vals["kdv"]), float(vals["tevkifat"])])
        for col_idx in (3, 4, 5):
            ws.cell(row=ws.max_row, column=col_idx).number_format = NUM_FMT
    _autofit(ws)


def _write_xml_sheet(wb: openpyxl.Workbook, res: dict[str, Any], styles: dict[str, Any]) -> None:
    ws = wb.create_sheet("2_KDV2_XML_Altin_Kaynak")
    headers = [
        "Tarih",
        "Fatura No",
        "Satıcı VKN/TCKN",
        "Satıcı Unvan",
        "Tevkifat Kodu",
        "Tevkifat %",
        "Matrah (TL)",
        "KDV (TL)",
        "XML Tevkifat (TL)",
        "SAP Tutar (TL)",
        "Fark (TL)",
        "SAP Durumu",
    ]
    _style_header(ws, headers, styles)
    for r in res["xml_rows"]:
        ws.append(
            [
                r["issue_date"],
                r["invoice_id"],
                r["supplier_vkn"],
                r["supplier_name"],
                r["withholding_code"],
                float(r["withholding_rate"]),
                float(r["tax_exclusive_try"]),
                float(r["kdv_total_try"]),
                float(r["withholding_amount_try"]),
                float(r["sap_tutar"]),
                float(r["fark"]),
                r["durum"],
            ]
        )
        for col_idx in (7, 8, 9, 10, 11):
            ws.cell(row=ws.max_row, column=col_idx).number_format = NUM_FMT
        if r["durum"].startswith("SAP'TA YOK"):
            ws.cell(row=ws.max_row, column=12).fill = styles["err_fill"]
        elif r["durum"] == "TUTAR FARKI":
            ws.cell(row=ws.max_row, column=12).fill = styles["warn_fill"]
    _autofit(ws)


def _write_sap_only_sheet(wb: openpyxl.Workbook, res: dict[str, Any], styles: dict[str, Any]) -> None:
    ws = wb.create_sheet("3_SAP_Yurtdisi_XML_Disi")
    headers = [
        "Referans",
        "Belge Tipi",
        "Belge Tarihi",
        "SAP Belge No",
        "Karşı Hesap",
        "Açıklama",
        "KDV-2 (TL)",
        "Döviz Tutar",
        "Para Birimi",
    ]
    _style_header(ws, headers, styles)
    for r in res["sap_only"]:
        ws.append(
            [
                r["norm_ref"],
                r["doc_type"],
                r["doc_date"],
                ", ".join(r["doc_nos"]),
                r["offset_account"],
                r["text"],
                float(r["kdv2_try"]),
                float(r["amount_doc"]),
                r["doc_currency"],
            ]
        )
        ws.cell(row=ws.max_row, column=7).number_format = NUM_FMT
        ws.cell(row=ws.max_row, column=8).number_format = NUM_FMT
    _autofit(ws)


def _write_mutabakat_sheet(wb: openpyxl.Workbook, res: dict[str, Any], styles: dict[str, Any]) -> None:
    ws = wb.create_sheet("4_Mutabakat_ve_Eksikler")
    headers = [
        "Durum",
        "Tarih",
        "Fatura No",
        "Satıcı VKN/TCKN",
        "Satıcı Unvan",
        "XML Tevkifat (TL)",
        "SAP Tutar (TL)",
        "Fark (TL)",
    ]
    _style_header(ws, headers, styles)
    for r in [*res["missing_in_sap"], *res["amount_diffs"]]:
        ws.append(
            [
                r["durum"],
                r["issue_date"],
                r["invoice_id"],
                r["supplier_vkn"],
                r["supplier_name"],
                float(r["withholding_amount_try"]),
                float(r["sap_tutar"]),
                float(r["fark"]),
            ]
        )
        for col_idx in (6, 7, 8):
            ws.cell(row=ws.max_row, column=col_idx).number_format = NUM_FMT
        fill = styles["err_fill"] if r["durum"].startswith("SAP'TA YOK") else styles["warn_fill"]
        ws.cell(row=ws.max_row, column=1).fill = fill
    _autofit(ws)


def build_sap_kdv2_excel(res: dict[str, Any], out_path: Path) -> None:
    """4 sekmeli SAP + XML KDV-2 taslak ve mutabakat Excel raporunu üretir."""
    wb = openpyxl.Workbook()
    styles = {
        "hdr_fill": PatternFill("solid", fgColor="1F4E78"),
        "hdr_font": Font(bold=True, color="FFFFFF"),
        "warn_fill": PatternFill("solid", fgColor="FFF2CC"),
        "err_fill": PatternFill("solid", fgColor="FCE4D6"),
        "bold_font": Font(bold=True),
    }
    _write_ozet_sheet(wb, res, styles)
    _write_xml_sheet(wb, res, styles)
    _write_sap_only_sheet(wb, res, styles)
    _write_mutabakat_sheet(wb, res, styles)
    write_date_audit_sheet(wb, res.get("fatura_tarih_kontrol", []))
    wb.save(out_path)
