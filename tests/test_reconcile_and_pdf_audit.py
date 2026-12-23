from decimal import Decimal
from pathlib import Path

import openpyxl

from kdv_taslak import reporters
from kdv_taslak.engine import _compute_kdv2, _reconcile_191_side, _reconcile_391_side
from kdv_taslak.models import InvoiceItem, MuavinRow


def _extract_pdf_text(pdf_path: Path) -> str:
    try:
        from pypdf import PdfReader

        return "\n".join((p.extract_text() or "") for p in PdfReader(str(pdf_path)).pages)
    except ImportError:
        import pdfplumber

        with pdfplumber.open(str(pdf_path)) as pdf:
            return "\n".join((p.extract_text() or "") for p in pdf.pages)


def test_reconcile_391_separates_negative_virman() -> None:
    muavin = [
        MuavinRow(
            account_code="391.01.01",
            doc_no="",
            amount=Decimal("12196.26"),
            is_non_xml_doc=True,
            desc="ÖKC Z Raporu",
        ),
        MuavinRow(
            account_code="391.01.01",
            doc_no="",
            amount=Decimal("-118811.88"),
            is_non_xml_doc=True,
            desc="01/11/2026-1-Güzeller virmanı",
        ),
    ]

    farklar, xml_fark, xml_disi, has_391 = _reconcile_391_side(muavin, [])

    assert has_391 is True
    assert xml_fark == Decimal("0.00")
    assert xml_disi == Decimal("12196.26")

    by_label = {row[0]: row[5] for row in farklar}
    assert by_label["391 XML DIŞI (Z Raporu / Kantar / Fiş)"] == Decimal("12196.26")
    assert by_label["391 XML DIŞI (Ters / Virman / Kapanış)"] == Decimal("-118811.88")


def test_reconcile_191_includes_negative_xml_disi_and_utts() -> None:
    muavin = [
        MuavinRow(
            account_code="191.01.20",
            doc_no="",
            amount=Decimal("1500.00"),
            is_non_xml_doc=True,
            desc="UTTS akaryakıt fişi",
        ),
        MuavinRow(
            account_code="191.01.20",
            doc_no="",
            amount=Decimal("-103530.21"),
            is_non_xml_doc=True,
            desc="Dönem içi mahsup düzeltmesi",
        ),
    ]

    farklar, xml_fark, xml_disi, _kkeg, has_191 = _reconcile_191_side(muavin, [], "191.109")

    assert has_191 is True
    assert xml_fark == Decimal("0.00")
    assert xml_disi == Decimal("-102030.21")

    by_label = {row[0]: row[5] for row in farklar}
    assert by_label["191 UTTS (PS)"] == Decimal("1500.00")
    assert by_label["191 XML DIŞI (Ters / Mahsup / İptal)"] == Decimal("-103530.21")


def test_build_pdf_includes_audit_summary_page(tmp_path: Path, monkeypatch) -> None:
    for fn_name in (
        "_append_pdf_kdv1",
        "_append_pdf_tevkifat",
        "_append_pdf_kdv2",
        "_append_pdf_istisna",
    ):
        monkeypatch.setattr(reporters, fn_name, lambda *args, **kwargs: None)

    data = {
        "sirket": "TEST A.Ş.",
        "sirket_unvan_vkn": "TEST A.Ş. (1234567890)",
        "donem": "2026-11",
        "toplam_hesaplanan_kdv": Decimal("293253.92"),
        "prev_devir": Decimal("1189233.43"),
        "toplam_indirimler": Decimal("228346.57"),
        "odenecek_kdv": Decimal("0.00"),
        "sonraki_devreden_kdv": Decimal("1124326.08"),
        "kdv2_odenecek": Decimal("2340.00"),
        "denetim_hukmu": (
            "SONUÇ HÜKMÜ: XML kaynaklı fatura farkı YOKTUR "
            "(Z Raporu/Kantar: 12.196,26 TL | Fiş/Masraf/Gümrük/Dekont: -102.030,21 TL)."
        ),
        "audit_warnings": [
            (
                "BİLGİ (391 Tam Mutabakat): Giden XML (281.057,66) "
                "+ ÖKC Z Raporu/Kantar (12.196,26) = Mizan 391 (293.253,92)"
            ),
        ],
    }

    pdf_path = tmp_path / "audit_summary.pdf"
    reporters.build_pdf(data, pdf_path)

    from pypdf import PdfReader

    meta = PdfReader(str(pdf_path)).metadata
    assert meta is not None
    assert meta.title == "TEST A.Ş. (1234567890) - 2026-11 KDV-1 & KDV-2 Taslağı"
    assert meta.author == "kdv-taslak"
    assert "anonymous" not in (meta.title or "").lower()
    assert "anonymous" not in (meta.author or "").lower()

    text = _extract_pdf_text(pdf_path)
    assert "NİHAİ DENETİM KARARI" in text
    assert "293.253,92" in text
    assert "1.124.326,08" in text
    assert "12.196,26 TL" in text
    assert "-102.030,21 TL" in text
    assert "BİLGİ (391 Tam Mutabakat)" in text


def _make_kdv2_invoice(
    invoice_id: str,
    issue_date: str,
    code: str,
    supplier_vkn: str,
    supplier_name: str,
    matrah: str,
    kdv: str,
    tevk: str,
) -> InvoiceItem:
    return InvoiceItem(
        direction="GELEN",
        root_tag="Invoice",
        invoice_id=invoice_id,
        uuid=f"uuid-{invoice_id}",
        issue_date=issue_date,
        invoice_type="TEVKIFAT",
        currency="TRY",
        exchange_rate=Decimal("1.00"),
        supplier_vkn=supplier_vkn,
        supplier_name=supplier_name,
        customer_vkn="1234567890",
        customer_name="ALICI A.Ş.",
        tax_exclusive_try=Decimal(matrah),
        kdv_total_try=Decimal(kdv),
        withholding_code=code,
        withholding_rate=Decimal("50.00"),
        withholding_amount_try=Decimal(tevk),
    )


def test_kdv2_sorted_by_withholding_code_and_pdf_has_all_columns(tmp_path: Path, monkeypatch) -> None:
    inv_624 = _make_kdv2_invoice(
        "FAT2026000000001", "2026-11-05", "624", "1111111111", "ZETA LOJİSTİK LTD. ŞTİ.", "1000.00", "200.00", "40.00"
    )
    inv_601_big = _make_kdv2_invoice(
        "FAT2026000000002", "2026-11-10", "601", "3333333333", "BETA MÜHENDİSLİK A.Ş.", "3000.00", "600.00", "240.00"
    )
    inv_601_tie_c = _make_kdv2_invoice(
        "FAT2026000000005", "2026-11-12", "601", "5555555555", "CEM İNŞAAT A.Ş.", "2000.00", "400.00", "160.00"
    )
    inv_601_tie_ch = _make_kdv2_invoice(
        "FAT2026000000006", "2026-11-11", "601", "6666666666", "ÇELİK YAPI A.Ş.", "2000.00", "400.00", "160.00"
    )
    inv_601_tie_a = _make_kdv2_invoice(
        "FAT2026000000003", "2026-11-20", "601", "2222222222", "ALFA YAPI A.Ş.", "2000.00", "400.00", "160.00"
    )
    inv_601_tie_dotless_i = _make_kdv2_invoice(
        "FAT2026000000007", "2026-11-14", "601", "7777777777", "IŞIK TEKNİK A.Ş.", "2000.00", "400.00", "160.00"
    )
    inv_601_tie_dotted_i = _make_kdv2_invoice(
        "FAT2026000000008", "2026-11-13", "601", "8888888888", "İLKER MÜHENDİSLİK A.Ş.", "2000.00", "400.00", "160.00"
    )
    inv_nocode = _make_kdv2_invoice(
        "FAT2026000000004", "2026-11-01", "", "4444444444", "KODSUZ HİZMET & DANIŞMANLIK", "500.00", "100.00", "50.00"
    )

    unsorted_invs = [
        inv_nocode,
        inv_624,
        inv_601_tie_dotted_i,
        inv_601_tie_ch,
        inv_601_tie_c,
        inv_601_tie_a,
        inv_601_tie_dotless_i,
        inv_601_big,
    ]
    expected_ids = [
        "FAT2026000000002",  # 601, 3000.00
        "FAT2026000000003",  # 601, 2000.00, ALFA
        "FAT2026000000005",  # 601, 2000.00, CEM
        "FAT2026000000006",  # 601, 2000.00, ÇELİK
        "FAT2026000000007",  # 601, 2000.00, IŞIK
        "FAT2026000000008",  # 601, 2000.00, İLKER
        "FAT2026000000001",  # 624, 1000.00
        "FAT2026000000004",  # "",  500.00
    ]

    class _DummyLedger:
        def sum_prefix(self, _prefix: str, _side: str) -> Decimal:
            return Decimal("0.00")

    saticilar, matrah, odenecek = _compute_kdv2(
        _DummyLedger(),
        unsorted_invs,
        "2026-11",
        {"odenecek_kdv2": "360.02"},
        [],
    )
    assert [i.invoice_id for i in saticilar] == expected_ids
    assert matrah == Decimal("14500.00")
    assert odenecek == Decimal("1130.00")

    # Pass intentionally unsorted data into reporters to verify sorting inside Excel/PDF too.
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    data = {
        "sirket": "TEST A.Ş.",
        "sirket_unvan_vkn": "TEST A.Ş. (1234567890)",
        "donem": "2026-11",
        "kdv2_saticilar": unsorted_invs,
        "kdv2_matrah": matrah,
        "kdv2_odenecek": odenecek,
        "toplam_hesaplanan_kdv": Decimal("0.00"),
        "prev_devir": Decimal("0.00"),
        "toplam_indirimler": Decimal("0.00"),
        "odenecek_kdv": Decimal("0.00"),
        "sonraki_devreden_kdv": Decimal("0.00"),
        "denetim_hukmu": "SONUÇ HÜKMÜ: XML kaynaklı fatura farkı YOKTUR.",
        "audit_warnings": [],
    }
    reporters._write_kdv2_sheets(wb, data)
    ws = wb["2_KDV2_Satici_Listesi"]
    excel_ids = [ws.cell(r, 4).value for r in range(2, 10)]
    excel_codes = [ws.cell(r, 5).value for r in range(2, 10)]
    assert excel_ids == expected_ids
    assert excel_codes == ["601", "601", "601", "601", "601", "601", "624", ""]

    for fn_name in ("_append_pdf_kdv1", "_append_pdf_tevkifat", "_append_pdf_istisna"):
        monkeypatch.setattr(reporters, fn_name, lambda *args, **kwargs: None)

    pdf_path = tmp_path / "kdv2_sorted.pdf"
    reporters.build_pdf(data, pdf_path)
    text = _extract_pdf_text(pdf_path)

    for hdr in ("VKN / TCKN", "Satıcı Unvanı", "Fatura Tarihi", "Seri / Sıra No", "Tevkifat Kodu"):
        assert hdr in text
    assert "Hesap. KDV" in text
    assert "Tevkif KDV" in text
    assert "2.900,00" in text  # Hesaplanan KDV total in TOPLAM row

    positions = [text.index(fid) for fid in expected_ids]
    assert positions == sorted(positions)
