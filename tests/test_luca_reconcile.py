"""kdv-taslak Faz 3 testleri: luca-muavin entegrasyonu ve Luca_Mutabakat sekmesi."""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import openpyxl

from kdv_taslak.luca_reconcile import reconcile_with_luca, write_luca_reconcile_sheet
from kdv_taslak.models import InvoiceItem


def _make_inv(
    direction: str,
    invoice_id: str,
    kdv: str,
    *,
    withholding: str = "0.00",
    party: str = "Test Cari",
) -> InvoiceItem:
    return InvoiceItem(
        direction=direction,
        root_tag="Invoice",
        invoice_id=invoice_id,
        uuid=f"uuid-{invoice_id}",
        issue_date="2026-11-10",
        invoice_type="SATIS",
        currency="TRY",
        exchange_rate=Decimal("1"),
        supplier_vkn="1111111111",
        supplier_name=party,
        customer_vkn="2222222222",
        customer_name=party,
        tax_exclusive_try=Decimal("1000.00"),
        kdv_total_try=Decimal(kdv),
        withholding_code="601" if Decimal(withholding) > 0 else "",
        withholding_rate=Decimal("0"),
        withholding_amount_try=Decimal(withholding),
    )


def _create_yevmiye_fixture(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "YEVMİYE DEFTERİ"
    ws.append(["YEVMİYE DEFTERİ"])
    ws.append(["Odak Test A.Ş."])
    ws.append(["Dönem :", "01/01/2026-31/12/2026"])
    ws.append(["Tarih Aralığı :", "01/11/2026-30/11/2026"])

    # Fiş 1: EF tam eşleşme (200) + EA tutar farkı (Luca 150 vs XML 155) + PS UTTS (KKEG'li) + MF
    ws.append(["00001-----00101-----MAHSUP-----10/11/2026", None, None, "TL"])
    ws.append(["HESAP KODU", "HESAP ADI", "AÇIKLAMA", "DETAY", "BORÇ", "ALACAK"])
    ws.append(["191", "İND KDV", "   ", "", 480.0, None])
    ws.append(["   191.108.20", "%20 İnd KDV", "EF ABC2026000000001 Alış", 200.0, "", ""])
    ws.append(["   191.108.20", "%20 İnd KDV", "EA ARS2026000000002 E-Arşiv", 150.0, "", ""])
    ws.append(["   191.108.20", "%20 İnd KDV", "PS UTTS-123 Akaryakıt", 80.0, "", ""])
    ws.append(["   191.108.20", "%20 İnd KDV", "MF 999 Manuel", 50.0, "", ""])
    ws.append(["770", "GİDER", "   ", "", 100.0, None])
    ws.append(["   770.01.0001", "Oto Gider", "PS UTTS-123 Binek", 100.0, "", ""])
    ws.append(["689", "KKEG", "   ", "", None, 100.0])
    ws.append(["   689.01.0001", "Binek KKEG", "PS UTTS-123 Binek", 100.0, "", ""])
    ws.append(["320", "SATICILAR", "   ", "", None, 480.0])
    ws.append(["   320.01.0001", "Tedarikçi", "Karma", 480.0, "", ""])
    ws.append(["TOPLAM :", None, None, "", 580.0, 580.0])
    ws.append([None])

    # Fiş 2: KDV-2 + 391 MF (ÖKC) + Luca'da fazla EF satış
    ws.append(["00002-----00102-----MAHSUP-----15/11/2026", None, None, "TL"])
    ws.append(["HESAP KODU", "HESAP ADI", "AÇIKLAMA", "DETAY", "BORÇ", "ALACAK"])
    ws.append(["191", "İND KDV-2", "   ", "", 180.0, None])
    ws.append(["   191.109.20", "Sorumlu KDV-2", "EF TEV2026000000001 Tevkifat", 180.0, "", ""])
    ws.append(["360", "ÖD KDV-2", "   ", "", None, 180.0])
    ws.append(["   360.02.0003", "Sorumlu KDV", "EF TEV2026000000001 Tevkifat", 180.0, "", ""])
    ws.append(["100", "KASA", "   ", "", 500.0, None])
    ws.append(["   100.01.0001", "Kasa", "MF OKC Z-Rapor", 500.0, "", ""])
    ws.append(["391", "HES KDV", "   ", "", None, 500.0])
    ws.append(["   391.01.20", "%20 Hes KDV", "MF OKC-Z1 Z-Rapor", 120.0, "", ""])
    ws.append(["   391.01.20", "%20 Hes KDV", "EF SAT2026000000099 Fazla", 380.0, "", ""])
    ws.append(["TOPLAM :", None, None, "", 680.0, 680.0])

    wb.save(path)
    return path


def _create_mizan_fixture(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "MİZAN"
    ws.append(["MİZAN"])
    ws.append(["Odak Test A.Ş."])
    ws.append(["Dönem :", "01/01/2026-31/12/2026"])
    ws.append(["Tarih Aralığı :", "01/01/2026-30/11/2026"])
    ws.append([None])
    ws.append(["HESAP KODU", "HESAP ADI", "", "BORÇ", "ALACAK", "BORÇ BAKİYESİ", "ALACAK BAKİYESİ"])
    ws.append(["190.01.0001", "Devreden KDV", "TL", 1500.0, 0.0, 1500.0, 0.0])
    wb.save(path)
    return path


def test_reconcile_with_luca_buckets_and_excel(tmp_path: Path) -> None:
    yevmiye = _create_yevmiye_fixture(tmp_path / "yevmiye.xlsx")
    mizan = _create_mizan_fixture(tmp_path / "mizan.xlsx")
    invoices = [
        _make_inv("GELEN", "abc 2026000000001", "200.00"),  # EF exact match (whitespace/case normalized)
        _make_inv("GELEN", "ARS2026000000002", "155.00"),  # EA amount diff (+5.00)
        _make_inv("GELEN", "MISSING202600001", "90.00"),  # XML'de var Luca'da yok
        _make_inv("GELEN", "TEV2026000000001", "180.00", withholding="180.00"),  # KDV-2 exact match
    ]

    res = reconcile_with_luca(invoices, yevmiye, luca_mizan_path=mizan, month="2026-11")
    by_id = {m.doc_no: m for m in res.matches}

    assert by_id["ABC2026000000001"].status == "ESLESEN_OK"
    assert by_id["TEV2026000000001"].status == "ESLESEN_OK"
    assert by_id["ARS2026000000002"].status == "TUTAR_FARKI"
    assert by_id["ARS2026000000002"].diff == Decimal("5.00")
    assert by_id["MISSING202600001"].status == "XMLDE_VAR_LUCADA_YOK"
    assert by_id["SAT2026000000099"].status == "LUCADA_VAR_XMLDE_YOK"

    # PS/UTTS must NOT appear in missing/extra invoice matches
    assert all("UTTS" not in m.doc_no for m in res.matches)
    assert len(res.ps_utts_rows) == 1
    assert res.ps_utts_rows[0].amount == Decimal("80.00")
    assert res.ps_utts_rows[0].has_kkeg is True

    # MF/OKC goes to separate manual bucket (both 191 and 391)
    assert len(res.manual_rows) == 2
    assert res.mf_191 == Decimal("50.00")
    assert res.mf_391 == Decimal("120.00")

    # Summary totals
    assert res.luca_191 == Decimal("660.00")
    assert res.luca_391 == Decimal("500.00")
    assert res.xml_kdv2 == Decimal("180.00")
    assert res.luca_kdv2 == Decimal("180.00")
    assert res.devir_190 == Decimal("1500.00")
    assert res.k6_status == "BİLGİ"

    # Excel sheet generation & formulas
    wb = openpyxl.Workbook()
    write_luca_reconcile_sheet(wb, res)
    assert "Luca_Mutabakat" in wb.sheetnames
    ws = wb["Luca_Mutabakat"]
    assert ws.auto_filter.ref is not None
    assert "=SUBTOTAL(9," in str(ws["G12"].value)


def test_status_fill_returns_distinct_colors_for_buckets() -> None:
    from kdv_taslak.luca_reconcile import _OTHER_BUCKET_FILLS, _status_fill

    def _rgb(label: str) -> str:
        return _status_fill(label).fgColor.rgb[-6:].upper()

    ps_color = _rgb("PS/UTTS")
    mf_tr_color = _rgb("MF/ÖKC")
    mf_ascii_color = _rgb("MF/OKC")
    err_color = _rgb("TUTAR_FARKI")
    warn_color = _rgb("LUCADA_VAR")
    other_color = _rgb("YENI_OZEL_ETIKET")
    other_repeat = _rgb("yeni_ozel_etiket")

    assert ps_color == "D9E1F2"
    assert mf_tr_color == "E4DFEC"
    assert mf_ascii_color == mf_tr_color
    assert err_color == "FFC7CE"
    assert warn_color == "FFEB9C"

    palette = {fill.fgColor.rgb[-6:].upper() for fill in _OTHER_BUCKET_FILLS}
    assert other_color in palette
    assert other_repeat == other_color

    distinct = {ps_color, mf_tr_color, err_color, warn_color, other_color}
    assert len(distinct) == 5
