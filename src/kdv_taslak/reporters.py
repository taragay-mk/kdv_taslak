from __future__ import annotations

import os
from decimal import Decimal
from itertools import groupby
from pathlib import Path
from xml.sax.saxutils import escape as xml_escape

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.pdfmetrics import registerFontFamily
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from .date_audit import write_date_audit_sheet
from .luca_reconcile import write_luca_reconcile_sheet
from .models import fmt_tr, kdv2_satici_sort_key

_HDR_FILL = PatternFill("solid", fgColor="1F4E78")
_HDR_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
_BOLD_FONT = Font(name="Calibri", size=10, bold=True)
_REG_FONT = Font(name="Calibri", size=10)
_THIN = Side(border_style="thin", color="BFBFBF")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_NUM_FMT = "#,##0.00"


def _style_sheet(ws, money_cols: list[int], total_rows: list[int] | None = None, max_col_width: int = 85) -> None:
    total_rows = total_rows or []
    for r_idx, row in enumerate(ws.iter_rows(), start=1):
        for c_idx, cell in enumerate(row, start=1):
            cell.border = _BORDER
            if r_idx == 1:
                cell.fill = _HDR_FILL
                cell.font = _HDR_FONT
                cell.alignment = Alignment(horizontal="center", vertical="center")
                continue
            cell.font = _BOLD_FONT if r_idx in total_rows else _REG_FONT
            if r_idx in total_rows:
                cell.fill = _SUB_FILL
            if c_idx in money_cols and isinstance(cell.value, (int, float, Decimal)):
                cell.value = float(cell.value)
                cell.number_format = _NUM_FMT
                cell.alignment = Alignment(horizontal="right")

    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or "")
            if val_str.startswith("="):
                val_str = "123.456.789,00"
            elif cell.number_format == _NUM_FMT and isinstance(cell.value, (int, float)):
                val_str = f"{cell.value:,.2f}"
            max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = min(max(max_len + 5, 13), max_col_width)


def _sorted_kdv2_saticilar(data: dict) -> list:
    return sorted(data["kdv2_saticilar"], key=kdv2_satici_sort_key)


def _write_kdv2_sheets(wb: openpyxl.Workbook, data: dict) -> None:
    ws1 = wb.create_sheet("1_KDV2_Beyanname")
    ws1.append(["e-Beyan Sekmesi", "Satır / Kod", "Açıklama", "Matrah (TL)", "Vergi (TL)"])
    ws1.append(
        [
            "Matrah ve Vergi Bildirimi",
            "Sorumlu Sıfatı",
            "KDV-2 Kesinti Yapılan İşlemler ve Ödenecek Vergi",
            data["kdv2_matrah"],
            data["kdv2_odenecek"],
        ]
    )
    _style_sheet(ws1, [4, 5], total_rows=[2])

    ws2 = wb.create_sheet("2_KDV2_Satici_Listesi")
    ws2.append(
        [
            "VKN / TCKN",
            "Satıcı Unvanı",
            "Fatura Tarihi",
            "Seri / Sıra No",
            "Tevkifat Kodu",
            "Matrah (TL)",
            "Hesaplanan KDV (TL)",
            "Tevkif Edilen KDV (TL)",
        ]
    )
    for inv in _sorted_kdv2_saticilar(data):
        ws2.append(
            [
                inv.supplier_vkn,
                inv.supplier_name,
                inv.issue_date,
                inv.invoice_id,
                inv.withholding_code,
                inv.tax_exclusive_try,
                inv.kdv_total_try,
                inv.withholding_amount_try,
            ]
        )
    last_r2 = ws2.max_row
    tot_r2 = []
    if last_r2 >= 2:
        ws2.append(["", "TOPLAM", "", "", "", f"=SUM(F2:F{last_r2})", f"=SUM(G2:G{last_r2})", f"=SUM(H2:H{last_r2})"])
        tot_r2 = [last_r2 + 1]
    _style_sheet(ws2, [6, 7, 8], total_rows=tot_r2)


def _write_kdv1_sheet(wb: openpyxl.Workbook, data: dict) -> None:
    ws3 = wb.create_sheet("3_KDV1_Beyanname")
    ws3.append(["e-Beyan Sekmesi", "Kod", "Satır Açıklaması", "Matrah (TL)", "KDV Tutarı (TL)"])
    ind_o = data["ind_oran_dagilimi"]
    diger_rows = (
        [
            ("Matrah - Diğer İşlemler", k5, f"Diğer İşlemler (Kod {k5})", v5["matrah"], v5["kdv"])
            for k5, v5 in sorted(data["diger_500_gruplari"].items())
        ]
        if data.get("diger_500_gruplari")
        else [("Matrah - Diğer İşlemler", "511", "Vergiye Tabi Olmayan İşlemler", Decimal("0.00"), Decimal("0.00"))]
    )
    rows_kdv1 = [
        ("Matrah - Tevkifat Uygulanmayan", "1100", "%1 Oranlı Teslim ve Hizmetler", data["matrah_01"], data["kdv_01"]),
        ("Matrah - Tevkifat Uygulanmayan", "1100", "%10 Oranlı Teslim ve Hizmetler", data["matrah_10"], data["kdv_10"]),
        ("Matrah - Tevkifat Uygulanmayan", "1100", "%20 Oranlı Teslim ve Hizmetler", data["matrah_20"], data["kdv_20"]),
        *[
            (
                "Matrah - Kısmi Tevkifat",
                tkod,
                f"Kısmi Tevkifat Uygulanan İşlemler ({tkod} - Satıcı Payı)",
                v["matrah"],
                v["satici_kdv"],
            )
            for tkod, v in sorted(data["tevkifat_gruplari"].items())
        ],
        *diger_rows,
        (
            "Matrah Toplam",
            "TOPLAM",
            "Toplam Matrah ve Hesaplanan KDV",
            data["toplam_matrah_1100"],
            data["toplam_hesaplanan_kdv"],
        ),
        ("İndirimler", "101", "Önceki Dönemden Devreden İndirilecek KDV (PDF)", Decimal("0.00"), data["prev_devir"]),
        ("İndirimler", "108", "Yurtiçi Alımlara İlişkin İndirilecek KDV (Toplam)", Decimal("0.00"), data["ind_108"]),
        (
            "İndirim Oran Dağılımı",
            "108-%1",
            "%1 Oranına Tabi Yurtiçi Alımlar",
            ind_o[Decimal("1.00")]["matrah"],
            ind_o[Decimal("1.00")]["kdv"],
        ),
        (
            "İndirim Oran Dağılımı",
            "108-%10",
            "%10 Oranına Tabi Yurtiçi Alımlar",
            ind_o[Decimal("10.00")]["matrah"],
            ind_o[Decimal("10.00")]["kdv"],
        ),
        (
            "İndirim Oran Dağılımı",
            "108-%20",
            "%20 Oranına Tabi Yurtiçi Alımlar",
            ind_o[Decimal("20.00")]["matrah"],
            ind_o[Decimal("20.00")]["kdv"],
        ),
        ("İndirimler", "109", "Sorumlu Sıfatıyla Beyan Edilen KDV (7491 SK)", Decimal("0.00"), data["ind_109"]),
        ("İndirimler", "103", "Satıştan İade Edilen İşlemlere İlişkin KDV", Decimal("0.00"), data["ind_103"]),
        ("İndirimler Toplam", "TOPLAM", "İndirimler Toplamı", Decimal("0.00"), data["toplam_indirimler"]),
    ]
    for kod, ist_m in sorted(data["istisna_gruplari"].items()):
        rows_kdv1.append(
            ("İstisnalar - Tam İstisna", kod, f"İstisna Kodu {kod} Teslim ve Hizmetler", ist_m, Decimal("0.00"))
        )
    rows_kdv1.extend(
        [
            (
                "Sonuç Hesapları",
                "ÖDENECEK",
                "Ödenmesi Gereken Katma Değer Vergisi",
                Decimal("0.00"),
                data["odenecek_kdv"],
            ),
            (
                "Sonuç Hesapları",
                "DEVİR",
                "Sonraki Döneme Devreden Katma Değer Vergisi",
                Decimal("0.00"),
                data["sonraki_devreden_kdv"],
            ),
            (
                "Diğer Bilgiler",
                "AYLIK",
                "Teslim ve Hizmetlerin Karşılığını Teşkil Eden Bedel (Aylık)",
                data["aylik_teslim_bedeli"],
                Decimal("0.00"),
            ),
            (
                "Diğer Bilgiler",
                "POS",
                "Kredi Kartı ile Tahsil Edilen Teslim ve Hizmetler",
                data["pos_tutar"],
                Decimal("0.00"),
            ),
        ]
    )
    tot_r3 = []
    for idx, r in enumerate(rows_kdv1, start=2):
        ws3.append(list(r))
        if r[1] in ("TOPLAM", "ÖDENECEK", "DEVİR"):
            tot_r3.append(idx)
    _style_sheet(ws3, [4, 5], total_rows=tot_r3)


def _write_tevkifat_sheet(wb: openpyxl.Workbook, data: dict) -> None:
    ws4 = wb.create_sheet("4_KDV1_Tevkifat_Ek_Listesi")
    ws4.append(
        [
            "Alıcı VKN/TCKN",
            "Alıcı Unvanı",
            "Fatura Tarihi",
            "Fatura No",
            "Tevkifat Kodu",
            "KDV Oranı (%)",
            "Tevkifat Oranı (%)",
            "Matrah (TL)",
            "Hesaplanan KDV (TL)",
            "Alıcı Tevkif KDV (TL)",
            "Satıcı Beyan KDV (TL)",
        ]
    )
    sorted_tevk = sorted(
        data["kdv1_tevk_faturalar"],
        key=lambda x: (
            x.kdv_lines[0].rate if x.kdv_lines else Decimal("0.00"),
            x.withholding_rate,
            x.withholding_code,
            x.issue_date,
            x.invoice_id,
        ),
    )
    tot_r4: list[int] = []
    sub_rows: list[int] = []

    def grp_key(x):
        return (
            x.kdv_lines[0].rate if x.kdv_lines else Decimal("0.00"),
            x.withholding_rate,
            x.withholding_code,
        )

    for (k_rate, w_rate, t_code), grp_iter in groupby(sorted_tevk, key=grp_key):
        grp_list = list(grp_iter)
        start_r = ws4.max_row + 1
        for inv in grp_list:
            ws4.append(
                [
                    inv.customer_vkn,
                    inv.customer_name,
                    inv.issue_date,
                    inv.invoice_id,
                    t_code,
                    k_rate,
                    w_rate,
                    inv.tax_exclusive_try,
                    inv.kdv_total_try,
                    inv.withholding_amount_try,
                    inv.kdv_total_try - inv.withholding_amount_try,
                ]
            )
        end_r = ws4.max_row
        sub_r = end_r + 1
        ws4.append(
            [
                "",
                f"ARA TOPLAM (%{k_rate:g} KDV | %{w_rate:g} Tevkifat | Kod: {t_code})",
                "",
                f"{len(grp_list)} Adet",
                t_code,
                k_rate,
                w_rate,
                f"=SUM(H{start_r}:H{end_r})",
                f"=SUM(I{start_r}:I{end_r})",
                f"=SUM(J{start_r}:J{end_r})",
                f"=SUM(K{start_r}:K{end_r})",
            ]
        )
        tot_r4.append(sub_r)
        sub_rows.append(sub_r)

    if sub_rows:
        dip_r = ws4.max_row + 1
        ws4.append(
            [
                "",
                "GENEL DİP TOPLAM",
                "",
                f"{len(sorted_tevk)} Adet",
                "",
                None,
                None,
                "=" + "+".join(f"H{r}" for r in sub_rows),
                "=" + "+".join(f"I{r}" for r in sub_rows),
                "=" + "+".join(f"J{r}" for r in sub_rows),
                "=" + "+".join(f"K{r}" for r in sub_rows),
            ]
        )
        tot_r4.append(dip_r)
    _style_sheet(ws4, [6, 7, 8, 9, 10, 11], total_rows=tot_r4)


def _write_fis_sheet(wb: openpyxl.Workbook, data: dict) -> None:
    ws5 = wb.create_sheet("5_Luca_KDV_Tahakkuk_Fisi")
    ws5.append(
        ["Belge Türü", "Evrak No", "Evrak Tarihi", "Hesap Kodu", "Hesap Adı", "Açıklama", "Borç (TL)", "Alacak (TL)"]
    )
    for fs in data["fis_satirlari"]:
        ws5.append(list(fs))
    last_r5 = ws5.max_row
    tot_r5 = []
    if last_r5 >= 2:
        ws5.append(["", "", "", "", "FİŞ TOPLAMI", "", f"=SUM(G2:G{last_r5})", f"=SUM(H2:H{last_r5})"])
        tot_r5 = [last_r5 + 1]
    _style_sheet(ws5, [7, 8], total_rows=tot_r5)


def _append_fark_detay_and_subtotals(
    ws6: openpyxl.worksheet.worksheet.Worksheet, data: dict, tot_r6: list[int]
) -> None:
    from collections import Counter

    ps_counts: Counter[tuple[str, float]] = Counter()
    rec_res = data.get("luca_reconcile")
    for b in getattr(rec_res, "ps_utts_rows", ()):
        if getattr(b, "grup", "") == "191":
            ps_counts[(str(b.account_code).strip(), round(float(b.amount), 2))] += 1

    subtotal_cats = (
        "391 XML DIŞI (Z Raporu / Kantar / Fiş)",
        "391 XML DIŞI (Ters / Virman / Kapanış)",
        "191 UTTS (PS)",
        "191 XML DIŞI (Fiş / Masraf / Gümrük / Dekont)",
        "191 XML DIŞI (Ters / Mahsup / İptal)",
    )
    cat_totals: dict[str, list] = {c: [0, Decimal("0.00"), Decimal("0.00")] for c in subtotal_cats}

    for f_tur, f_tar, f_no, f_unvan, f_mat, f_kdv in data["fark_faturalar"]:
        if f_tur == "191 XML DIŞI (Fiş / Masraf / Gümrük / Dekont)":
            key = (str(f_tar).strip(), round(float(f_kdv), 2))
            if ps_counts[key] > 0:
                ps_counts[key] -= 1
                f_tur = "191 UTTS (PS)"
                f_no = "UTTS (PS)"
        if f_tur in cat_totals:
            cat_totals[f_tur][0] += 1
            cat_totals[f_tur][1] += Decimal(str(f_mat))
            cat_totals[f_tur][2] += Decimal(str(f_kdv))
        ws6.append([f_tur, f_mat, f_kdv, None, f"{f_tar} | {f_no} | {f_unvan}"])

    end_row = ws6.max_row
    start_row = end_row - len(data["fark_faturalar"]) + 1
    active_cats = [c for c in subtotal_cats if cat_totals[c][0] > 0]
    if active_cats and end_row >= start_row:
        ws6.append(["", None, None, None, ""])
        sub_hdr_row = ws6.max_row + 1
        ws6.append(["KATEGORİ ALT TOPLAMLARI", "Matrah (TL)", "KDV (TL)", None, "Kayıt Adedi"])
        tot_r6.append(sub_hdr_row)
        sub_start_row = sub_hdr_row + 1
        for c in active_cats:
            mat_formula = f'=SUMIF($A${start_row}:$A${end_row},"{c}",$B${start_row}:$B${end_row})'
            kdv_formula = f'=SUMIF($A${start_row}:$A${end_row},"{c}",$C${start_row}:$C${end_row})'
            cnt_formula = f'=COUNTIF($A${start_row}:$A${end_row},"{c}")'
            ws6.append([f"ALT TOPLAM — {c}", mat_formula, kdv_formula, None, cnt_formula])
            tot_r6.append(ws6.max_row)
        sub_end_row = ws6.max_row
        ws6.append(
            [
                "GENEL TOPLAM",
                f"=SUM(B{sub_start_row}:B{sub_end_row})",
                f"=SUM(C{sub_start_row}:C{sub_end_row})",
                None,
                f"=SUM(E{sub_start_row}:E{sub_end_row})",
            ]
        )
        tot_r6.append(ws6.max_row)


def _write_mutabakat_sheet(wb: openpyxl.Workbook, data: dict) -> None:
    ws6 = wb.create_sheet("6_Mutabakat_ve_Denetim")
    ws6.append(["Denetim Kontrolü", "Kaynak 1 (TL)", "Kaynak 2 (TL)", "Fark (TL)", "Durum / Açıklama"])
    sirket_label = data.get("sirket_unvan_vkn") or data["sirket"]
    ws6.append(["Mükellef / Dönem", None, None, None, f"{sirket_label} — Dönem: {data['donem']}"])
    ws6.append(
        [
            "NİHAİ DENETİM KARARI (XML vs XML DIŞI)",
            data["xml_kaynakli_391_fark"],
            data["xml_kaynakli_191_fark"],
            data["xml_kaynakli_391_fark"] + data["xml_kaynakli_191_fark"],
            data["denetim_hukmu"],
        ]
    )
    beyan_matrah = data["toplam_matrah_1100"] + data["toplam_istisna_matrah"]
    ws6.append(
        [
            "Brüt Satışlar (600-602) vs Beyanname Matrahı",
            data["net_satis_mizan"],
            beyan_matrah,
            data["net_satis_mizan"] - beyan_matrah,
            "600+601+602 - (611+612) mutabakatı",
        ]
    )
    giden_top = data["xml_giden_kdv"] + data["z_raporu_391_kdv"]
    ws6.append(
        [
            "Giden XML + Z Raporu KDV vs Mizan 391",
            giden_top,
            data["toplam_391_mizan"],
            giden_top - data["toplam_391_mizan"],
            "Hesaplanan KDV çapraz kontrolü",
        ]
    )
    ws6.append(
        [
            "Gelen XML KDV vs Mizan 191 (109 hariç)",
            data["xml_gelen_kdv"],
            data["mizan_191_haric_109"],
            data["xml_gelen_kdv"] - data["mizan_191_haric_109"],
            "İndirilecek KDV genel çapraz kontrolü",
        ]
    )
    for rv, lbl in [(Decimal("1.00"), "%1"), (Decimal("10.00"), "%10"), (Decimal("20.00"), "%20")]:
        ws6.append(
            [
                f"191.108 {lbl} İndirilecek KDV (XML vs Mizan)",
                data["xml_ind_oran"][rv]["kdv"],
                data["ind_oran_dagilimi"][rv]["kdv"],
                data["xml_ind_oran"][rv]["kdv"] - data["ind_oran_dagilimi"][rv]["kdv"],
                f"{lbl} oran bazlı gelen XML vs 191.108 mutabakatı",
            ]
        )
    ws6.append(
        [
            "Önceki Beyanname PDF vs Mizan 190",
            data["prev_devir"],
            data["mizan_190"],
            data["prev_devir"] - data["mizan_190"],
            "Devreden KDV mutabakatı",
        ]
    )
    ws6.append(["", None, None, None, ""])
    warn_hdr_row = ws6.max_row + 1
    ws6.append(["DENETİM UYARILARI VE NOTLAR", None, None, None, ""])
    tot_r6 = [warn_hdr_row]
    if not data["audit_warnings"]:
        ws6.append(["OK", None, None, None, "Tüm çapraz mutabakat kontrolleri hatasız tamamlandı."])
    else:
        for w in data["audit_warnings"]:
            ws6.append(["BİLGİ" if w.startswith("BİLGİ") else "UYARI", None, None, None, w])

    if data["fark_faturalar"]:
        ws6.append(["", None, None, None, ""])
        det_hdr_row = ws6.max_row + 1
        ws6.append(
            [
                "FATURA BAZLI FARK DEDEKTİFİ (XML vs MUAVİN)",
                "Matrah (TL)",
                "KDV (TL)",
                None,
                "Fatura No / Tarih / Karşı Taraf",
            ]
        )
        tot_r6.append(det_hdr_row)
        _append_fark_detay_and_subtotals(ws6, data, tot_r6)

    _style_sheet(ws6, [2, 3, 4], total_rows=tot_r6, max_col_width=95)


def _write_istisna_sheet(wb: openpyxl.Workbook, data: dict) -> None:
    if not data.get("istisna_faturalar"):
        return
    ws7 = wb.create_sheet("7_Tam_Istisna_Fatura_Listesi")
    ws7.append(
        [
            "İstisna Kodu",
            "Alıcı VKN/TCKN",
            "Alıcı Unvanı",
            "Fatura Tarihi",
            "Fatura No",
            "Döviz",
            "Kur",
            "Matrah (TL)",
        ]
    )
    sorted_ist = sorted(data["istisna_faturalar"], key=lambda x: (x[0], x[3], x[4]))
    tot_r7: list[int] = []
    sub_r7: list[int] = []
    for kod, grp_iter in groupby(sorted_ist, key=lambda x: x[0]):
        grp_list = list(grp_iter)
        s_r = ws7.max_row + 1
        for row_i in grp_list:
            ws7.append(list(row_i))
        e_r = ws7.max_row
        sub_idx = e_r + 1
        ws7.append(
            [
                kod,
                "",
                f"ARA TOPLAM (İstisna Kodu: {kod})",
                f"{len(grp_list)} Adet",
                "",
                "",
                None,
                f"=SUM(H{s_r}:H{e_r})",
            ]
        )
        tot_r7.append(sub_idx)
        sub_r7.append(sub_idx)
    if sub_r7:
        dip_idx = ws7.max_row + 1
        h_sum = "+".join(f"H{r}" for r in sub_r7)
        ws7.append(["", "", "GENEL İSTİSNA DİP TOPLAMI", f"{len(sorted_ist)} Adet", "", "", None, f"={h_sum}"])
        tot_r7.append(dip_idx)
    _style_sheet(ws7, [7, 8], total_rows=tot_r7)


def _autofit_workbook(wb, min_width: int = 10, max_width: int = 55) -> None:
    """Tüm sekmelerde sütun genişliklerini hücre içeriğine göre otomatik ayarlar."""
    from openpyxl.utils import get_column_letter

    for ws in wb.worksheets:
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for row in ws.iter_rows(min_col=col_idx, max_col=col_idx, values_only=True):
                val = row[0]
                if val is None:
                    continue
                s = str(val)
                if s.startswith("="):
                    continue
                line_len = max((len(part) for part in s.splitlines()), default=0)
                if line_len > max_len:
                    max_len = line_len
            if max_len > 0:
                ws.column_dimensions[col_letter].width = max(min_width, min(max_len + 3, max_width))


def build_excel(data: dict, out_path: Path) -> None:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    _write_kdv2_sheets(wb, data)
    _write_kdv1_sheet(wb, data)
    _write_tevkifat_sheet(wb, data)
    _write_fis_sheet(wb, data)
    _write_mutabakat_sheet(wb, data)
    _write_istisna_sheet(wb, data)
    write_date_audit_sheet(wb, data.get("fatura_tarih_kontrol", []))
    write_luca_reconcile_sheet(wb, data.get("luca_reconcile"))
    _autofit_workbook(wb)
    wb.save(out_path)


def register_tr_font() -> tuple[str, str]:
    reg_candidates = [
        "/usr/share/fonts/TTF/DejaVuSans.ttf",
        "/usr/share/fonts/noto/NotoSans-Regular.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "C:\\Windows\\Fonts\\arial.ttf",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
    ]
    bold_candidates = [
        "/usr/share/fonts/TTF/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/noto/NotoSans-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "C:\\Windows\\Fonts\\arialbd.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
    ]
    reg = next((p for p in reg_candidates if os.path.exists(p)), None)
    bld = next((p for p in bold_candidates if os.path.exists(p)), None)
    if not reg:
        raise RuntimeError("Sistemde Türkçe karakter destekli TTF font (DejaVuSans/NotoSans/Arial) bulunamadı.")

    pdfmetrics.registerFont(TTFont("TRFont", reg))
    if bld:
        pdfmetrics.registerFont(TTFont("TRFont-Bold", bld))
        registerFontFamily("TRFont", normal="TRFont", bold="TRFont-Bold")
        return "TRFont", "TRFont-Bold"
    registerFontFamily("TRFont", normal="TRFont", bold="TRFont")
    return "TRFont", "TRFont"


def _calc_optimal_font(
    rows: list, col_widths: list, font_name: str, bold_name: str, max_pt: float = 7.3, min_pt: float = 4.2
) -> float:
    opt = max_pt
    for r_idx, row in enumerate(rows):
        is_bold = r_idx == 0 or (row and ("TOPLAM" in str(row[0]) or "TOPLAM" in str(row[1])))
        f_used = bold_name if is_bold else font_name
        for c_idx, val in enumerate(row):
            if c_idx >= len(col_widths):
                continue
            s = str(val or "")
            if len(s) > 26 and c_idx in (1, 2):
                continue
            avail_w = col_widths[c_idx] - 4.0
            if avail_w <= 2:
                continue
            w_at_10 = pdfmetrics.stringWidth(s, f_used, 10.0)
            if w_at_10 > 0:
                opt = min(opt, (avail_w / w_at_10) * 10.0)
    return max(min_pt, round(opt, 2))


def _make_pdf_table(
    rows: list,
    col_widths: list,
    font_name: str,
    bold_name: str,
    max_pt: float = 7.3,
    min_pt: float = 4.2,
    wrap_cols: tuple[int, ...] = (),
) -> Table:
    fsize = _calc_optimal_font(rows, col_widths, font_name, bold_name, max_pt=max_pt, min_pt=min_pt)
    cell_style = ParagraphStyle("TblCell", fontName=font_name, fontSize=fsize, leading=fsize * 1.18)
    bold_cell_style = ParagraphStyle("TblCellB", fontName=bold_name, fontSize=fsize, leading=fsize * 1.18)

    formatted_rows = []
    bold_row_indices = [0]
    for r_idx, row in enumerate(rows):
        is_tot = r_idx > 0 and any(k in str(cell) for cell in row[:3] for k in ("TOPLAM", "GENEL DİP"))
        if is_tot:
            bold_row_indices.append(r_idx)
        new_r = [
            Paragraph(val, bold_cell_style if is_tot else cell_style)
            if (r_idx > 0 and c_idx in wrap_cols and isinstance(val, str) and val not in ("-", ""))
            else val
            for c_idx, val in enumerate(row)
        ]
        formatted_rows.append(new_r)

    t = Table(formatted_rows, colWidths=col_widths, repeatRows=1)
    style_cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), bold_name),
        ("FONTNAME", (0, 1), (-1, -1), font_name),
        ("FONTSIZE", (0, 0), (-1, -1), fsize),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
        ("ALIGN", (2, 1), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7F9FC")]),
    ]
    for br in bold_row_indices:
        if br > 0:
            style_cmds.append(("FONTNAME", (0, br), (-1, br), bold_name))
            style_cmds.append(("BACKGROUND", (0, br), (-1, br), colors.HexColor("#D9E1F2")))
    t.setStyle(TableStyle(style_cmds))
    return t


def _append_pdf_kdv1(story: list, data: dict, sec_style: ParagraphStyle, font_name: str, bold_name: str) -> None:
    diger_rows = (
        [
            [k5, f"Diğer İşlemler (Kod {k5})", fmt_tr(v5["matrah"]), fmt_tr(v5["kdv"])]
            for k5, v5 in sorted(data["diger_500_gruplari"].items())
        ]
        if data.get("diger_500_gruplari")
        else [["511", "Vergiye Tabi Olmayan İşlemler", "0,00", "0,00"]]
    )
    story.append(Paragraph("1. Matrah ve Hesaplanan KDV", sec_style))
    t_matrah = [
        ["Kod", "İşlem Türü", "Matrah (TL)", "Vergi (TL)"],
        ["1100", "%1 Oranlı Teslim ve Hizmetler", fmt_tr(data["matrah_01"]), fmt_tr(data["kdv_01"])],
        ["1100", "%10 Oranlı Teslim ve Hizmetler", fmt_tr(data["matrah_10"]), fmt_tr(data["kdv_10"])],
        ["1100", "%20 Oranlı Teslim ve Hizmetler", fmt_tr(data["matrah_20"]), fmt_tr(data["kdv_20"])],
        *[
            [tkod, f"Kısmi Tevkifat Uygulanan İşlemler ({tkod})", fmt_tr(v["matrah"]), fmt_tr(v["satici_kdv"])]
            for tkod, v in sorted(data["tevkifat_gruplari"].items())
        ],
        *diger_rows,
        [
            "TOPLAM",
            "Toplam Matrah / Hesaplanan KDV",
            fmt_tr(data["toplam_matrah_1100"]),
            fmt_tr(data["toplam_hesaplanan_kdv"]),
        ],
    ]
    story.append(_make_pdf_table(t_matrah, [22 * mm, 94 * mm, 35 * mm, 35 * mm], font_name, bold_name))

    story.append(Paragraph("2. İndirimler ve İstisnalar", sec_style))
    t_ind = [
        ["Kod", "İndirim / İstisna Açıklaması", "Matrah (TL)", "KDV Tutarı (TL)"],
        ["101", "Önceki Dönemden Devreden İndirilecek KDV", "-", fmt_tr(data["prev_devir"])],
        ["108", "Yurtiçi Alımlara İlişkin İndirilecek KDV", "-", fmt_tr(data["ind_108"])],
        ["109", "Sorumlu Sıfatıyla Beyan Edilen KDV (7491 SK)", "-", fmt_tr(data["ind_109"])],
        ["103", "Satıştan İade Edilen İşlemlere İlişkin KDV", "-", fmt_tr(data["ind_103"])],
        *[
            [kod, f"Tam İstisna Kapsamındaki İşlemler ({kod})", fmt_tr(ist_m), "0,00"]
            for kod, ist_m in sorted(data["istisna_gruplari"].items())
        ],
        ["TOPLAM", "İndirimler Toplamı", "-", fmt_tr(data["toplam_indirimler"])],
    ]
    story.append(_make_pdf_table(t_ind, [22 * mm, 94 * mm, 35 * mm, 35 * mm], font_name, bold_name))

    ind_o = data["ind_oran_dagilimi"]
    story.append(Paragraph("2B. İndirilecek KDV Oranlara Göre Dağılımı (108 Detayı)", sec_style))
    t_ind_oran = [
        ["Oran", "Açıklama", "Matrah (TL)", "İndirilecek KDV (TL)"],
        [
            "%1",
            "%1 Oranına Tabi Yurtiçi Alımlar",
            fmt_tr(ind_o[Decimal("1.00")]["matrah"]),
            fmt_tr(ind_o[Decimal("1.00")]["kdv"]),
        ],
        [
            "%10",
            "%10 Oranına Tabi Yurtiçi Alımlar",
            fmt_tr(ind_o[Decimal("10.00")]["matrah"]),
            fmt_tr(ind_o[Decimal("10.00")]["kdv"]),
        ],
        [
            "%20",
            "%20 Oranına Tabi Yurtiçi Alımlar",
            fmt_tr(ind_o[Decimal("20.00")]["matrah"]),
            fmt_tr(ind_o[Decimal("20.00")]["kdv"]),
        ],
        [
            "TOPLAM",
            "Oranlara Göre İndirimler Toplamı",
            fmt_tr(sum(v["matrah"] for v in ind_o.values())),
            fmt_tr(data["ind_108"]),
        ],
    ]
    story.append(_make_pdf_table(t_ind_oran, [22 * mm, 94 * mm, 35 * mm, 35 * mm], font_name, bold_name))

    story.append(Paragraph("3. Sonuç Hesapları ve Diğer Bilgiler", sec_style))
    t_sonuc = [
        ["Alan", "Açıklama", "Tutar (TL)"],
        ["ÖDENECEK", "Ödenmesi Gereken Katma Değer Vergisi", fmt_tr(data["odenecek_kdv"])],
        ["DEVİR", "Sonraki Döneme Devreden Katma Değer Vergisi", fmt_tr(data["sonraki_devreden_kdv"])],
        [
            "AYLIK TESLİM",
            "Teslim ve Hizmetlerin Karşılığını Teşkil Eden Bedel (Aylık)",
            fmt_tr(data["aylik_teslim_bedeli"]),
        ],
        ["KREDİ KARTI", "Kredi Kartı ile Tahsil Edilen Teslim ve Hizmetler (POS)", fmt_tr(data["pos_tutar"])],
    ]
    story.append(_make_pdf_table(t_sonuc, [32 * mm, 119 * mm, 35 * mm], font_name, bold_name))


def _append_pdf_tevkifat(story: list, data: dict, sec_style: ParagraphStyle, font_name: str, bold_name: str) -> None:
    story.append(Paragraph("A. KDV-1 Kısmi Tevkifat Uygulanan Satışlar Ek Listesi", sec_style))
    t_kdv1_ek = [
        [
            "Alıcı VKN",
            "Alıcı Unvanı",
            "Tarih / Fatura No",
            "Oran / Kod",
            "Matrah",
            "Top. KDV",
            "Alıcı Tevk.",
            "Satıcı KDV",
        ]
    ]
    sorted_tevk = sorted(
        data["kdv1_tevk_faturalar"],
        key=lambda x: (
            x.kdv_lines[0].rate if x.kdv_lines else Decimal("0.00"),
            x.withholding_rate,
            x.withholding_code,
            x.issue_date,
            x.invoice_id,
        ),
    )
    if not sorted_tevk:
        t_kdv1_ek.append(
            ["-", "Kısmi tevkifatlı satış faturası bulunmamaktadır.", "-", "-", "0,00", "0,00", "0,00", "0,00"]
        )
    else:

        def grp_key(x):
            return (
                x.kdv_lines[0].rate if x.kdv_lines else Decimal("0.00"),
                x.withholding_rate,
                x.withholding_code,
            )

        for (k_rate, w_rate, t_code), grp_iter in groupby(sorted_tevk, key=grp_key):
            grp_list = list(grp_iter)
            for inv in grp_list:
                t_kdv1_ek.append(
                    [
                        inv.customer_vkn,
                        xml_escape(inv.customer_name[:22]),
                        f"{inv.issue_date} {inv.invoice_id}",
                        f"%{k_rate:g} | %{w_rate:g} ({t_code})",
                        fmt_tr(inv.tax_exclusive_try),
                        fmt_tr(inv.kdv_total_try),
                        fmt_tr(inv.withholding_amount_try),
                        fmt_tr(inv.kdv_total_try - inv.withholding_amount_try),
                    ]
                )
            g_mat = sum((i.tax_exclusive_try for i in grp_list), Decimal("0.00"))
            g_kdv = sum((i.kdv_total_try for i in grp_list), Decimal("0.00"))
            g_tev = sum((i.withholding_amount_try for i in grp_list), Decimal("0.00"))
            t_kdv1_ek.append(
                [
                    "",
                    f"ARA TOPLAM (%{k_rate:g} KDV / %{w_rate:g} Tevk.)",
                    f"{len(grp_list)} Fatura",
                    t_code,
                    fmt_tr(g_mat),
                    fmt_tr(g_kdv),
                    fmt_tr(g_tev),
                    fmt_tr(g_kdv - g_tev),
                ]
            )
        d_mat = sum((i.tax_exclusive_try for i in sorted_tevk), Decimal("0.00"))
        d_kdv = sum((i.kdv_total_try for i in sorted_tevk), Decimal("0.00"))
        d_tev = sum((i.withholding_amount_try for i in sorted_tevk), Decimal("0.00"))
        t_kdv1_ek.append(
            [
                "",
                "GENEL DİP TOPLAM",
                f"{len(sorted_tevk)} Fatura",
                "-",
                fmt_tr(d_mat),
                fmt_tr(d_kdv),
                fmt_tr(d_tev),
                fmt_tr(d_kdv - d_tev),
            ]
        )
    widths = [19 * mm, 41 * mm, 30 * mm, 20 * mm, 19 * mm, 19 * mm, 19 * mm, 19 * mm]
    story.append(_make_pdf_table(t_kdv1_ek, widths, font_name, bold_name, max_pt=6.4, min_pt=4.2, wrap_cols=(1, 2)))


def _append_pdf_kdv2(story: list, data: dict, sec_style: ParagraphStyle, font_name: str, bold_name: str) -> None:
    story.append(Spacer(1, 5 * mm))
    story.append(Paragraph("B. KDV-2 Beyannamesi ve Kesinti Yapılan Satıcılar Bildirimi", sec_style))
    saticilar = _sorted_kdv2_saticilar(data)
    kdv2_hesaplanan_kdv = sum((inv.kdv_total_try for inv in saticilar), Decimal("0.00"))
    t_kdv2 = [
        [
            "VKN / TCKN",
            "Satıcı Unvanı",
            "Fatura Tarihi",
            "Seri / Sıra No",
            "Tevkifat Kodu",
            "Matrah (TL)",
            "Hesap. KDV",
            "Tevkif KDV",
        ]
    ]
    for inv in saticilar:
        t_kdv2.append(
            [
                inv.supplier_vkn,
                xml_escape(inv.supplier_name),
                inv.issue_date,
                xml_escape(inv.invoice_id),
                inv.withholding_code or "-",
                fmt_tr(inv.tax_exclusive_try),
                fmt_tr(inv.kdv_total_try),
                fmt_tr(inv.withholding_amount_try),
            ]
        )
    if len(t_kdv2) == 1:
        t_kdv2.append(["-", "Kesinti yapılan satıcı faturası bulunmamaktadır.", "-", "-", "-", "0,00", "0,00", "0,00"])
    t_kdv2.append(
        [
            "TOPLAM",
            "KDV-2 Ödenecek Vergi Toplamı",
            "-",
            f"{len(saticilar)} Fatura" if saticilar else "-",
            "-",
            fmt_tr(data["kdv2_matrah"]),
            fmt_tr(kdv2_hesaplanan_kdv),
            fmt_tr(data["kdv2_odenecek"]),
        ]
    )
    widths = [19 * mm, 42 * mm, 18 * mm, 25 * mm, 19 * mm, 21 * mm, 21 * mm, 21 * mm]
    tbl = _make_pdf_table(t_kdv2, widths, font_name, bold_name, max_pt=6.6, min_pt=4.4, wrap_cols=(1, 3))
    tbl.setStyle(
        TableStyle(
            [
                ("ALIGN", (2, 1), (2, -1), "CENTER"),
                ("ALIGN", (4, 1), (4, -1), "CENTER"),
            ]
        )
    )
    story.append(tbl)


def _append_pdf_istisna(story: list, data: dict, sec_style: ParagraphStyle, font_name: str, bold_name: str) -> None:
    if not data.get("istisna_faturalar"):
        return
    story.append(Spacer(1, 5 * mm))
    story.append(Paragraph("C. Tam İstisna Kapsamındaki İşlemler Fatura Listesi (201, 242 vb.)", sec_style))
    t_ist = [["Kod", "Alıcı VKN", "Alıcı Unvanı", "Tarih / Fatura No", "Döviz / Kur", "Matrah (TL)"]]
    sorted_ist = sorted(data["istisna_faturalar"], key=lambda x: (x[0], x[3], x[4]))
    for kod, grp_iter in groupby(sorted_ist, key=lambda x: x[0]):
        grp_list = list(grp_iter)
        for _, vkn, unvan, tar, fno, dov, kur, mat_tl in grp_list:
            dov_str = "TRY" if dov == "TRY" else f"{dov} ({kur:g})"
            t_ist.append([kod, vkn, xml_escape((unvan or "-")[:28]), f"{tar} / {fno}", dov_str, fmt_tr(mat_tl)])
        g_tot = sum((x[7] for x in grp_list), Decimal("0.00"))
        t_ist.append([kod, "", f"ARA TOPLAM (Kod {kod} — {len(grp_list)} Adet)", "-", "-", fmt_tr(g_tot)])
    all_ist_tot = sum((x[7] for x in sorted_ist), Decimal("0.00"))
    t_ist.append(["TOPLAM", "", f"GENEL İSTİSNA TOPLAMI ({len(sorted_ist)} Adet)", "-", "-", fmt_tr(all_ist_tot)])
    widths = [14 * mm, 22 * mm, 56 * mm, 42 * mm, 26 * mm, 26 * mm]
    story.append(_make_pdf_table(t_ist, widths, font_name, bold_name, max_pt=6.5, min_pt=4.3, wrap_cols=(2, 3)))


def build_pdf(data: dict, out_path: Path) -> None:
    font_name, bold_name = register_tr_font()
    raw_sirket = (data.get("sirket_unvan_vkn") or data["sirket"] or "").strip()
    raw_donem = (data["donem"] or "").strip()
    safe_sirket = xml_escape(raw_sirket)
    safe_donem = xml_escape(raw_donem)
    title_prefix = " - ".join(p for p in (raw_sirket, raw_donem) if p)
    pdf_title = f"{title_prefix} KDV-1 & KDV-2 Taslağı" if title_prefix else out_path.stem

    doc = SimpleDocTemplate(
        str(out_path),
        pagesize=A4,
        leftMargin=12 * mm,
        rightMargin=12 * mm,
        topMargin=12 * mm,
        bottomMargin=12 * mm,
        title=pdf_title,
        author="kdv-taslak",
        creator="kdv-taslak",
        subject=f"{raw_donem} KDV-1 ve KDV-2 Beyanname Taslağı" if raw_donem else "KDV-1 ve KDV-2 Beyanname Taslağı",
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("TRTitle", parent=styles["Heading1"], fontName=bold_name, fontSize=12, spaceAfter=4)
    sec_style = ParagraphStyle(
        "TRSec", parent=styles["Heading2"], fontName=bold_name, fontSize=9.5, spaceBefore=5, spaceAfter=2.5
    )
    norm_style = ParagraphStyle("TRNorm", parent=styles["Normal"], fontName=font_name, fontSize=8)
    warn_style = ParagraphStyle(
        "TRWarn",
        parent=styles["Normal"],
        fontName=bold_name,
        fontSize=8.5,
        textColor=colors.HexColor("#9C0006"),
        backColor=colors.HexColor("#FFC7CE"),
        borderPadding=4,
    )

    story: list = []
    if data["audit_warnings"]:
        warn_msg = (
            f"DİKKAT: {len(data['audit_warnings'])} ADET DENETİM UYARISI MEVCUT "
            "— ONAYLAMADAN ÖNCE EXCEL 6. SEKMEYİ İNCELEYİN"
        )
        story.append(Paragraph(warn_msg, warn_style))
        story.append(Spacer(1, 2.5 * mm))

    story.append(Paragraph("KDV-1 BEYANNAME TASLAĞI (e-Beyan Denetim Çıktısı)", title_style))
    story.append(
        Paragraph(f"<b>Mükellef:</b> {safe_sirket} &nbsp;&nbsp;|&nbsp;&nbsp; <b>Dönem:</b> {safe_donem}", norm_style)
    )
    story.append(Spacer(1, 3 * mm))

    _append_pdf_kdv1(story, data, sec_style, font_name, bold_name)
    story.append(PageBreak())
    story.append(Paragraph(f"KDV-1 TEVKİFAT EK LİSTESİ & KDV-2 BEYANNAME TASLAĞI ({safe_donem})", title_style))
    story.append(
        Paragraph(f"<b>Mükellef:</b> {safe_sirket} &nbsp;&nbsp;|&nbsp;&nbsp; <b>Dönem:</b> {safe_donem}", norm_style)
    )
    story.append(Spacer(1, 2 * mm))
    _append_pdf_tevkifat(story, data, sec_style, font_name, bold_name)
    _append_pdf_kdv2(story, data, sec_style, font_name, bold_name)
    _append_pdf_istisna(story, data, sec_style, font_name, bold_name)

    # --- DENETİM ÖZETİ & NİHAİ DENETİM KARARI SAYFASI ---
    story.append(PageBreak())
    story.append(Paragraph(f"NİHAİ DENETİM KARARI VE ÖZET MUTABAKAT ({safe_donem})", title_style))
    story.append(
        Paragraph(f"<b>Mükellef:</b> {safe_sirket} &nbsp;&nbsp;|&nbsp;&nbsp; <b>Dönem:</b> {safe_donem}", norm_style)
    )
    story.append(Spacer(1, 3 * mm))

    ozet_rows = [
        ["Kalem", "Tutar (TL)"],
        ["Toplam Hesaplanan KDV (391)", fmt_tr(data["toplam_hesaplanan_kdv"])],
        ["Önceki Dönem Devir (PDF)", fmt_tr(data["prev_devir"])],
        ["Bu Dönem İndirilecek KDV (191)", fmt_tr(data["toplam_indirimler"])],
        ["Ödenecek KDV (KDV-1)", fmt_tr(data["odenecek_kdv"])],
        ["Sonraki Döneme Devreden KDV", fmt_tr(data["sonraki_devreden_kdv"])],
        ["KDV-2 Ödenecek (360.02)", fmt_tr(data["kdv2_odenecek"])],
    ]
    ozet_tbl = Table(ozet_rows, colWidths=[125 * mm, 55 * mm])
    ozet_tbl.setStyle(
        TableStyle(
            [
                ("FONTNAME", (0, 0), (-1, 0), bold_name),
                ("FONTNAME", (0, 1), (-1, -1), font_name),
                ("FONTSIZE", (0, 0), (-1, -1), 8.5),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("ALIGN", (1, 0), (1, -1), "RIGHT"),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#BFBFBF")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F5F9")]),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    story.append(ozet_tbl)
    story.append(Spacer(1, 4 * mm))

    hukum_txt = xml_escape(data.get("denetim_hukmu", ""))
    is_ok = "YOKTUR" in data.get("denetim_hukmu", "")
    hukum_style = ParagraphStyle(
        "TRHukum",
        parent=norm_style,
        fontName=bold_name,
        fontSize=8.5,
        textColor=colors.HexColor("#1B5E20") if is_ok else colors.HexColor("#7F6000"),
        backColor=colors.HexColor("#E8F5E9") if is_ok else colors.HexColor("#FFF2CC"),
        borderPadding=6,
        spaceAfter=6,
    )
    story.append(Paragraph("NİHAİ DENETİM KARARI", sec_style))
    story.append(Paragraph(hukum_txt, hukum_style))
    story.append(Spacer(1, 2 * mm))

    story.append(Paragraph("DENETİM BİLGİ VE UYARI SATIRLARI", sec_style))
    if not data["audit_warnings"]:
        story.append(Paragraph("Denetim uyarısı bulunmamaktadır.", norm_style))
    else:
        for w in data["audit_warnings"]:
            story.append(Paragraph(f"• {xml_escape(str(w))}", norm_style))
            story.append(Spacer(1, 1.2 * mm))

    doc.build(story)
