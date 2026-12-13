from decimal import Decimal
from pathlib import Path

from kdv_taslak.config import load_company_config
from kdv_taslak.engine import compute_declarations
from kdv_taslak.models import InvoiceItem, MizanRow, MuavinRow, TaxLine


def _sample_mizan():
    return {
        "190.01.0001": MizanRow(
            "190.01.0001", "Devreden KDV", Decimal("0.00"), Decimal("9359.98"), Decimal("0.00"), Decimal("9359.98")
        ),
        "191.108.20": MizanRow(
            "191.108.20",
            "%20 İndirilecek KDV",
            Decimal("20000.00"),
            Decimal("0.00"),
            Decimal("20000.00"),
            Decimal("0.00"),
        ),
        "391.01.20": MizanRow(
            "391.01.20",
            "%20 Hesaplanan KDV",
            Decimal("0.00"),
            Decimal("30000.00"),
            Decimal("0.00"),
            Decimal("30000.00"),
        ),
        "600.01.0001": MizanRow(
            "600.01.0001",
            "Yurtiçi Satışlar",
            Decimal("0.00"),
            Decimal("150000.00"),
            Decimal("0.00"),
            Decimal("150000.00"),
        ),
    }


def test_mid_month_negative_190_balanced_voucher():
    mizan = _sample_mizan()
    inv_out = InvoiceItem(
        direction="GIDEN",
        root_tag="Invoice",
        invoice_id="ABC2026000000001",
        uuid="u1",
        issue_date="2026-10-15",
        invoice_type="SATIS",
        currency="TRY",
        exchange_rate=Decimal("1"),
        supplier_vkn="111",
        supplier_name="TEST A.Ş.",
        customer_vkn="222",
        customer_name="ALICI",
        tax_exclusive_try=Decimal("150000.00"),
        kdv_total_try=Decimal("30000.00"),
        withholding_code="",
        withholding_rate=Decimal("0"),
        withholding_amount_try=Decimal("0"),
        kdv_lines=[TaxLine(Decimal("20.00"), Decimal("150000.00"), Decimal("30000.00"))],
    )
    inv_in = InvoiceItem(
        direction="GELEN",
        root_tag="Invoice",
        invoice_id="XYZ2026000000002",
        uuid="u2",
        issue_date="2026-10-18",
        invoice_type="SATIS",
        currency="TRY",
        exchange_rate=Decimal("1"),
        supplier_vkn="333",
        supplier_name="SATICI",
        customer_vkn="111",
        customer_name="TEST A.Ş.",
        tax_exclusive_try=Decimal("100000.00"),
        kdv_total_try=Decimal("20000.00"),
        withholding_code="",
        withholding_rate=Decimal("0"),
        withholding_amount_try=Decimal("0"),
        kdv_lines=[TaxLine(Decimal("20.00"), Decimal("100000.00"), Decimal("20000.00"))],
    )
    muavin = [
        MuavinRow("391.01.20", "ABC2026000000001", Decimal("30000.00"), False, "Satış"),
        MuavinRow("191.108.20", "XYZ2026000000002", Decimal("20000.00"), False, "Alış"),
    ]

    res = compute_declarations(
        sirket="TEST LOJİSTİK A.Ş.",
        donem="2026-10",
        prev_devir=Decimal("50000.00"),
        mizan=mizan,
        muavin=muavin,
        invoices=[inv_out, inv_in],
        kdv2_odenmedi=False,
        pos_override=None,
        base_warnings=[],
    )

    borc = sum((r[6] for r in res["fis_satirlari"]), Decimal("0.00"))
    alacak = sum((r[7] for r in res["fis_satirlari"]), Decimal("0.00"))
    assert borc == alacak
    assert res["sonraki_devreden_kdv"] == Decimal("40000.00")
    assert "XML kaynaklı fatura farkı YOKTUR" in res["denetim_hukmu"]


def _mizan_dict(rows: list[MizanRow]) -> dict[str, MizanRow]:
    return {r.code: r for r in rows}


def test_503_atik_ve_504_alis_iadesi_hesaplama():
    mizan = _mizan_dict(
        [
            MizanRow(
                "391.01.20",
                "%20 Hesaplanan KDV",
                Decimal("0.00"),
                Decimal("2000.00"),
                Decimal("0.00"),
                Decimal("2000.00"),
            ),
            MizanRow(
                "391.503",
                "ATİK Satış KDV (503)",
                Decimal("0.00"),
                Decimal("4000.00"),
                Decimal("0.00"),
                Decimal("4000.00"),
            ),
            MizanRow(
                "391.504",
                "Alış İadesi KDV (504)",
                Decimal("0.00"),
                Decimal("600.00"),
                Decimal("0.00"),
                Decimal("600.00"),
            ),
            MizanRow(
                "600.01", "Yurtiçi Satışlar", Decimal("0.00"), Decimal("10000.00"), Decimal("0.00"), Decimal("10000.00")
            ),
            MizanRow(
                "679.503",
                "ATİK Satış Matrahı",
                Decimal("0.00"),
                Decimal("20000.00"),
                Decimal("0.00"),
                Decimal("20000.00"),
            ),
            MizanRow(
                "600.504", "Alış İade Matrahı", Decimal("0.00"), Decimal("3000.00"), Decimal("0.00"), Decimal("3000.00")
            ),
            MizanRow(
                "191.108.20",
                "%20 İndirilecek KDV",
                Decimal("1000.00"),
                Decimal("0.00"),
                Decimal("1000.00"),
                Decimal("0.00"),
            ),
        ]
    )
    res = compute_declarations(
        sirket="ÖRNEK SANAYİ A.Ş.",
        donem="2026-10",
        prev_devir=Decimal("500.00"),
        mizan=mizan,
        muavin=[],
        invoices=[],
        kdv2_odenmedi=False,
        pos_override=None,
        base_warnings=[],
    )
    assert res["diger_500_gruplari"]["503"]["kdv"] == Decimal("4000.00")
    assert res["diger_500_gruplari"]["503"]["matrah"] == Decimal("20000.00")
    assert res["diger_500_gruplari"]["504"]["kdv"] == Decimal("600.00")
    assert res["diger_500_gruplari"]["504"]["matrah"] == Decimal("3000.00")
    assert res["toplam_hesaplanan_kdv"] == Decimal("6600.00")
    assert res["odenecek_kdv"] == Decimal("5100.00")
    assert res["sonraki_devreden_kdv"] == Decimal("0.00")


def test_kdv2_tevkifat_ve_7491_odenmedi_kurali():
    mizan = _mizan_dict(
        [
            MizanRow(
                "391.01.20",
                "%20 Hesaplanan KDV",
                Decimal("0.00"),
                Decimal("2000.00"),
                Decimal("0.00"),
                Decimal("2000.00"),
            ),
            MizanRow(
                "191.108.20",
                "%20 İndirilecek KDV",
                Decimal("1000.00"),
                Decimal("0.00"),
                Decimal("1000.00"),
                Decimal("0.00"),
            ),
            MizanRow(
                "191.109",
                "Sorumlu Sıfatıyla Ödenen KDV",
                Decimal("900.00"),
                Decimal("0.00"),
                Decimal("900.00"),
                Decimal("0.00"),
            ),
            MizanRow(
                "360.02", "Ödenecek KDV-2", Decimal("0.00"), Decimal("900.00"), Decimal("0.00"), Decimal("900.00")
            ),
        ]
    )
    gelen_tevk = InvoiceItem(
        direction="GELEN",
        root_tag="Invoice",
        invoice_id="ABC2026000000101",
        uuid="11111111-1111-1111-1111-111111111111",
        issue_date="2026-10-15",
        invoice_type="TEVKIFAT",
        currency="TRY",
        exchange_rate=Decimal("1.00"),
        supplier_vkn="1234567890",
        supplier_name="TEDARİKÇİ LTD. ŞTİ.",
        customer_vkn="9876543210",
        customer_name="ÖRNEK SANAYİ A.Ş.",
        tax_exclusive_try=Decimal("5000.00"),
        kdv_total_try=Decimal("1000.00"),
        withholding_code="601",
        withholding_rate=Decimal("90.00"),
        withholding_amount_try=Decimal("900.00"),
        kdv_lines=[TaxLine(Decimal("20.00"), Decimal("5000.00"), Decimal("1000.00"), "")],
    )
    res_odendi = compute_declarations(
        sirket="ÖRNEK SANAYİ A.Ş.",
        donem="2026-10",
        prev_devir=Decimal("0.00"),
        mizan=mizan,
        muavin=[],
        invoices=[gelen_tevk],
        kdv2_odenmedi=False,
        pos_override=None,
        base_warnings=[],
    )
    assert res_odendi["kdv2_odenecek"] == Decimal("900.00")
    assert res_odendi["odenecek_kdv"] == Decimal("100.00")

    res_odenmedi = compute_declarations(
        sirket="ÖRNEK SANAYİ A.Ş.",
        donem="2026-10",
        prev_devir=Decimal("0.00"),
        mizan=mizan,
        muavin=[],
        invoices=[gelen_tevk],
        kdv2_odenmedi=True,
        pos_override=None,
        base_warnings=[],
    )
    assert res_odenmedi["odenecek_kdv"] == Decimal("1000.00")
    assert any("7491 SK" in w for w in res_odenmedi["audit_warnings"])


def test_xml_disi_mutabakat_ve_191_108_oran_capraz():
    mizan = _mizan_dict(
        [
            MizanRow(
                "391.01.01", "%1 Hesaplanan KDV", Decimal("0.00"), Decimal("50.00"), Decimal("0.00"), Decimal("50.00")
            ),
            MizanRow(
                "191.108.01",
                "%1 İndirilecek KDV",
                Decimal("120.00"),
                Decimal("0.00"),
                Decimal("120.00"),
                Decimal("0.00"),
            ),
        ]
    )
    gelen_inv = InvoiceItem(
        direction="GELEN",
        root_tag="Invoice",
        invoice_id="FAT2026000000001",
        uuid="22222222-2222-2222-2222-222222222222",
        issue_date="2026-10-10",
        invoice_type="SATIS",
        currency="TRY",
        exchange_rate=Decimal("1.00"),
        supplier_vkn="1111111111",
        supplier_name="TEDARİKÇİ A.Ş.",
        customer_vkn="9876543210",
        customer_name="ÖRNEK SANAYİ A.Ş.",
        tax_exclusive_try=Decimal("10000.00"),
        kdv_total_try=Decimal("100.00"),
        withholding_code="",
        withholding_rate=Decimal("0.00"),
        withholding_amount_try=Decimal("0.00"),
        kdv_lines=[TaxLine(Decimal("1.00"), Decimal("10000.00"), Decimal("100.00"), "")],
    )
    muavin = [
        MuavinRow("391.01.01", "", Decimal("50.00"), True, "31/10/2026-ÖKC-ZR"),
        MuavinRow("191.108.01", "FAT2026000000001", Decimal("100.00"), False, "Fatura"),
        MuavinRow("191.108.01", "", Decimal("20.00"), True, "Perakende Fiş"),
    ]
    res = compute_declarations(
        sirket="ÖRNEK SANAYİ A.Ş.",
        donem="2026-10",
        prev_devir=Decimal("0.00"),
        mizan=mizan,
        muavin=muavin,
        invoices=[gelen_inv],
        kdv2_odenmedi=False,
        pos_override=None,
        base_warnings=[],
    )
    assert "XML kaynaklı fatura farkı YOKTUR" in res["denetim_hukmu"]
    assert not any("191.108 %1 Çapraz Fark" in w for w in res["audit_warnings"])


def test_kdv_profil_toml_yukleme(tmp_path: Path):
    toml_file = tmp_path / "kdv_profil.toml"
    toml_file.write_text(
        (
            "[chart]\n"
            'kdv_20 = "391.02.20"\n'
            'fis_evrak_no = "KDV-OZEL"\n'
            'fis_odenecek_kdv = ["360.01.01", "Ödenecek KDV Merkez"]\n'
        ),
        encoding="utf-8",
    )
    cfg = load_company_config(vkn="", work_dir=tmp_path)
    assert cfg["kdv_20"] == "391.02.20"
    assert cfg["fis_evrak_no"] == "KDV-OZEL"
    assert cfg["fis_odenecek_kdv"] == ("360.01.01", "Ödenecek KDV Merkez")


def test_xml_muavin_tutar_farki_dedektifi():
    mizan = _mizan_dict(
        [
            MizanRow(
                "391.01.20",
                "%20 Hesaplanan KDV",
                Decimal("0.00"),
                Decimal("2000.00"),
                Decimal("0.00"),
                Decimal("2000.00"),
            ),
            MizanRow(
                "191.108.20",
                "%20 İndirilecek KDV",
                Decimal("700.00"),
                Decimal("0.00"),
                Decimal("700.00"),
                Decimal("0.00"),
            ),
        ]
    )
    gelen_inv = InvoiceItem(
        direction="GELEN",
        root_tag="Invoice",
        invoice_id="FAT2026000000999",
        uuid="33333333-3333-3333-3333-333333333333",
        issue_date="2026-10-20",
        invoice_type="SATIS",
        currency="TRY",
        exchange_rate=Decimal("1.00"),
        supplier_vkn="1111111111",
        supplier_name="OTO SERVİS A.Ş.",
        customer_vkn="9876543210",
        customer_name="ÖRNEK SANAYİ A.Ş.",
        tax_exclusive_try=Decimal("5000.00"),
        kdv_total_try=Decimal("1000.00"),
        withholding_code="",
        withholding_rate=Decimal("0.00"),
        withholding_amount_try=Decimal("0.00"),
        kdv_lines=[TaxLine(Decimal("20.00"), Decimal("5000.00"), Decimal("1000.00"), "")],
    )
    muavin = [
        MuavinRow("191.108.20", "FAT2026000000999", Decimal("700.00"), False, "Binek Araç %70 İndirim"),
    ]
    res = compute_declarations(
        sirket="ÖRNEK SANAYİ A.Ş.",
        donem="2026-10",
        prev_devir=Decimal("0.00"),
        mizan=mizan,
        muavin=muavin,
        invoices=[gelen_inv],
        kdv2_odenmedi=False,
        pos_override=None,
        base_warnings=[],
    )
    assert res["xml_kaynakli_191_fark"] == Decimal("0.00")
    assert any("191 BİNEK ARAÇ %30 KKEG" in row[0] and row[2] == "FAT2026000000999" for row in res["fark_faturalar"])


def test_company_vkn_in_generated_excel_and_pdf(tmp_path: Path):
    import openpyxl
    import pypdf

    from kdv_taslak.reporters import build_excel, build_pdf

    mizan = _mizan_dict(
        [
            MizanRow(
                "391.01.20",
                "%20 Hesaplanan KDV",
                Decimal("0.00"),
                Decimal("2000.00"),
                Decimal("0.00"),
                Decimal("2000.00"),
            )
        ]
    )
    res = compute_declarations(
        sirket="ÖRNEK SANAYİ A.Ş.",
        donem="2026-10",
        prev_devir=Decimal("0.00"),
        mizan=mizan,
        muavin=[],
        invoices=[],
        kdv2_odenmedi=False,
        pos_override=None,
        base_warnings=[],
        vkn="9876543210",
    )
    assert res["sirket_unvan_vkn"] == "ÖRNEK SANAYİ A.Ş. (9876543210)"

    xlsx_path = tmp_path / "taslak.xlsx"
    pdf_path = tmp_path / "taslak.pdf"
    build_excel(res, xlsx_path)
    build_pdf(res, pdf_path)

    wb = openpyxl.load_workbook(xlsx_path)
    ws6 = wb["6_Mutabakat_ve_Denetim"]
    assert "ÖRNEK SANAYİ A.Ş. (9876543210)" in str(ws6["E2"].value)

    reader = pypdf.PdfReader(str(pdf_path))
    pdf_text = "\n".join((page.extract_text() or "") for page in reader.pages)
    assert "ÖRNEK SANAYİ A.Ş. (9876543210)" in pdf_text
