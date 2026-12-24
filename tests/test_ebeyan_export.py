from __future__ import annotations

import datetime as dt
import warnings
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

from kdv_taslak.ebeyan_export import (
    TEMPLATE_FILENAMES,
    OzelMatrahRow,
    export_ebeyan_templates,
    resolve_template_dir,
)
from kdv_taslak.engine import compute_declarations
from kdv_taslak.models import InvoiceItem, MizanRow, TaxLine
from kdv_taslak.parsers import parse_raw_xml


def _load_wb(path: Path) -> openpyxl.Workbook:
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return openpyxl.load_workbook(path, data_only=False)


def _enum_values(wb: openpyxl.Workbook, prefix: str) -> set[str]:
    sheet_name = next(name for name in wb.sheetnames if name.startswith(prefix))
    ws = wb[sheet_name]
    return {str(row[1]).strip() for row in ws.iter_rows(min_col=1, max_col=2, values_only=True) if row[1] is not None}


def _assert_template_integrity(out_path: Path, template_key: str) -> openpyxl.Workbook:
    tpl_wb = _load_wb(resolve_template_dir() / TEMPLATE_FILENAMES[template_key])
    out_wb = _load_wb(out_path)

    assert out_wb.sheetnames == tpl_wb.sheetnames
    assert "Metadata" in out_wb.sheetnames
    assert "_GizliReferanslar" in out_wb.sheetnames
    assert out_wb["_GizliReferanslar"].sheet_state == "hidden"

    enum_sheets = [n for n in tpl_wb.sheetnames if n.startswith("_enum_")]
    assert enum_sheets
    for name in enum_sheets:
        assert out_wb[name].sheet_state == "veryHidden"
        tpl_rows = list(tpl_wb[name].iter_rows(values_only=True))
        out_rows = list(out_wb[name].iter_rows(values_only=True))
        assert out_rows == tpl_rows

    assert list(out_wb["Metadata"].iter_rows(values_only=True)) == list(tpl_wb["Metadata"].iter_rows(values_only=True))

    tpl_dvs = [(str(dv.sqref), dv.type, dv.formula1) for dv in tpl_wb["Veri"].data_validations.dataValidation]
    out_dvs = [(str(dv.sqref), dv.type, dv.formula1) for dv in out_wb["Veri"].data_validations.dataValidation]
    assert out_dvs == tpl_dvs
    return out_wb


def _make_tevk_invoice(
    *,
    invoice_id: str,
    customer_vkn: str,
    customer_name: str,
    issue_date: str,
    profile_id: str,
    withholding_code: str,
    withholding_rate: Decimal,
    kdv_lines: list[TaxLine],
    tax_exclusive_try: Decimal,
    withholding_amount_try: Decimal,
) -> InvoiceItem:
    kdv_total = sum((kl.tax_amount_try for kl in kdv_lines), Decimal("0.00"))
    return InvoiceItem(
        direction="GIDEN",
        root_tag="Invoice",
        invoice_id=invoice_id,
        uuid="00000000-0000-0000-0000-000000000001",
        issue_date=issue_date,
        invoice_type="TEVKIFAT",
        currency="TRY",
        exchange_rate=Decimal("1.00"),
        supplier_vkn="1234567890",
        supplier_name="SATICI A.Ş.",
        customer_vkn=customer_vkn,
        customer_name=customer_name,
        tax_exclusive_try=tax_exclusive_try,
        kdv_total_try=kdv_total,
        withholding_code=withholding_code,
        withholding_rate=withholding_rate,
        withholding_amount_try=withholding_amount_try,
        kdv_lines=kdv_lines,
        profile_id=profile_id,
    )


def test_empty_data_creates_no_files(tmp_path: Path) -> None:
    out_dir = tmp_path / "ebeyan"
    res = export_ebeyan_templates({}, out_dir)
    assert res.generated == []
    assert len(res.skipped) == 6
    assert not out_dir.exists()


def test_tam_ve_kismi_istisna_export(tmp_path: Path) -> None:
    out_dir = tmp_path / "ebeyan"
    data = {
        "istisna_gruplari": {
            "301": Decimal("150000.55"),
            "302": {"tutar": Decimal("25000.00"), "kdv_siz_mal": Decimal("5000.00"), "yuklenilen_kdv": Decimal("4000")},
            "201": Decimal("8000.25"),
            "999": Decimal("100.00"),
        }
    }
    res = export_ebeyan_templates(data, out_dir)
    gen_keys = {k for k, _, _ in res.generated}
    assert gen_keys == {"TAM_ISTISNA", "KISMI_ISTISNA"}
    assert any("999" in w for w in res.warnings)

    tam_wb = _assert_template_integrity(out_dir / "TAM_ISTISNA.xlsx", "TAM_ISTISNA")
    tam_enums = _enum_values(tam_wb, "_enum_istisnaTuru_")
    ws_tam = tam_wb["Veri"]
    assert ws_tam.max_row == 3
    assert ws_tam["A2"].value in tam_enums
    assert ws_tam["A2"].value.startswith("301 -")
    assert ws_tam["B2"].value == 150000.55
    assert ws_tam["C2"].value == 0.0
    assert ws_tam["D2"].value == 0.0
    assert ws_tam["A3"].value in tam_enums
    assert ws_tam["A3"].value.startswith("302 -")
    assert ws_tam["C3"].value == 5000.0
    assert ws_tam["D3"].value == 4000.0

    kismi_wb = _assert_template_integrity(out_dir / "KISMI_ISTISNA.xlsx", "KISMI_ISTISNA")
    kismi_enums = _enum_values(kismi_wb, "_enum_istisnaTuru_")
    ws_kismi = kismi_wb["Veri"]
    assert ws_kismi.max_row == 2
    assert ws_kismi["A2"].value in kismi_enums
    assert ws_kismi["A2"].value.startswith("201 -")
    assert ws_kismi["B2"].value == 8000.25
    assert ws_kismi["C2"].value == 0.0


def test_ozel_matrah_export_and_unmapped_invoice_skip(tmp_path: Path) -> None:
    out_dir = tmp_path / "ebeyan"
    data = {
        "ozel_matrah_satirlari": [
            OzelMatrahRow(
                bildirim_turu="KDV_HESAPLAYARAK",
                islem_turu="KDV1_1004",
                islem_bedeli=Decimal("550000.00"),
                dusulecek_tutar=Decimal("500000.00"),
                kdv_orani=Decimal("20"),
                matraha_dahil_olmayan=Decimal("500000.00"),
            ),
            {
                "bildirim_turu": "KDV_HESAPLAMAKSIZIN",
                "islem_turu": "1005",
                "islem_bedeli": "1000000.50",
                "dusulecek_tutar": "0",
                "kdv_orani": "%10",
                "matraha_dahil_olmayan": "1000000.50",
            },
        ]
    }
    res = export_ebeyan_templates(data, out_dir)
    key = "MATRAH_OZEL_MATRAH_SEKLI_TESPIT_EDILEN_ISLEMLER"
    assert [k for k, _, _ in res.generated] == [key]

    wb = _assert_template_integrity(out_dir / f"{key}.xlsx", key)
    b_enums = _enum_values(wb, "_enum_bildirimTuru_")
    i_enums = _enum_values(wb, "_enum_islemTuru_")
    k_enums = _enum_values(wb, "_enum_kdvOrani_")
    ws = wb["Veri"]
    assert ws.max_row == 3
    assert ws["A2"].value in b_enums
    assert ws["B2"].value in i_enums and ws["B2"].value.startswith("1004 -")
    assert ws["C2"].value == 550000.0
    assert ws["D2"].value == 500000.0
    assert ws["E2"].value in k_enums and ws["E2"].value == "%20"
    assert ws["F2"].value == 500000.0
    assert ws["A3"].value in b_enums
    assert ws["B3"].value in i_enums and ws["B3"].value.startswith("1005 -")
    assert ws["E3"].value == "%10"

    unmapped_dir = tmp_path / "ebeyan_unmapped"
    inv_unmapped = InvoiceItem(
        direction="GIDEN",
        root_tag="Invoice",
        invoice_id="OZM2026000000001",
        uuid="u-ozm",
        issue_date="2026-10-10",
        invoice_type="OZELMATRAH",
        currency="TRY",
        exchange_rate=Decimal("1.00"),
        supplier_vkn="1234567890",
        supplier_name="SATICI",
        customer_vkn="9876543210",
        customer_name="ALICI",
        tax_exclusive_try=Decimal("50000.00"),
        kdv_total_try=Decimal("10000.00"),
        withholding_code="",
        withholding_rate=Decimal("0"),
        withholding_amount_try=Decimal("0"),
        kdv_lines=[TaxLine(Decimal("20"), Decimal("50000.00"), Decimal("10000.00"), "812")],
    )
    res2 = export_ebeyan_templates({"ozel_matrah_faturalar": [inv_unmapped]}, unmapped_dir)
    assert not (unmapped_dir / f"{key}.xlsx").exists()
    assert any("OZM2026000000001" in w for w in res2.warnings)


def test_kdv_dagilimi_ve_diger_indirimler_export(tmp_path: Path) -> None:
    out_dir = tmp_path / "ebeyan"
    data = {
        "ind_oran_dagilimi": {
            Decimal("1.00"): {"matrah": Decimal("1000.00"), "kdv": Decimal("10.00")},
            Decimal("10.00"): {"matrah": Decimal("0.00"), "kdv": Decimal("0.00")},
            Decimal("20.00"): {"matrah": Decimal("5000.00"), "kdv": Decimal("1000.00")},
        },
        "ind_110_oran_dagilimi": {
            Decimal("20.00"): {"matrah": Decimal("2500.00"), "kdv": Decimal("500.00")},
        },
        "ind_103": Decimal("120.50"),
        "ind_108": Decimal("1010.00"),
        "ind_109": Decimal("300.00"),
        "ind_110": Decimal("500.00"),
        "ind_111": Decimal("0.00"),
    }
    res = export_ebeyan_templates(data, out_dir)
    assert {k for k, _, _ in res.generated} == {"KDV_DAGILIMI", "DIGER_INDIRIMLER"}

    dag_wb = _assert_template_integrity(out_dir / "KDV_DAGILIMI.xlsx", "KDV_DAGILIMI")
    dag_ind_enums = _enum_values(dag_wb, "_enum_indirimTuru_")
    dag_kdv_enums = _enum_values(dag_wb, "_enum_kdvOrani_")
    ws_dag = dag_wb["Veri"]
    assert ws_dag.max_row == 4
    assert [ws_dag.cell(r, 2).value for r in (2, 3, 4)] == ["%1", "%20", "%20"]
    assert [ws_dag.cell(r, 3).value for r in (2, 3, 4)] == [10.0, 1000.0, 500.0]
    for r in (2, 3, 4):
        assert ws_dag.cell(r, 1).value in dag_ind_enums
        assert ws_dag.cell(r, 2).value in dag_kdv_enums
    assert ws_dag["A4"].value.startswith("110 -")

    ind_wb = _assert_template_integrity(out_dir / "DIGER_INDIRIMLER.xlsx", "DIGER_INDIRIMLER")
    ind_enums = _enum_values(ind_wb, "_enum_indirimTuru_")
    ws_ind = ind_wb["Veri"]
    assert ws_ind.max_row == 4
    codes = [ws_ind.cell(r, 1).value for r in range(2, 5)]
    assert all(c in ind_enums for c in codes)
    assert [c[:3] for c in codes] == ["103", "108", "110"]
    assert not any(c.startswith("109") for c in codes)
    assert [ws_ind.cell(r, 2).value for r in range(2, 5)] == [120.5, 1010.0, 500.0]


def test_diger_indirimler_only_109_skips_file(tmp_path: Path) -> None:
    out_dir = tmp_path / "ebeyan_only_109"
    res = export_ebeyan_templates({"ind_109": Decimal("300.00")}, out_dir)
    assert not (out_dir / "DIGER_INDIRIMLER.xlsx").exists()
    assert not out_dir.exists()
    assert res.generated == []
    assert any(k == "DIGER_INDIRIMLER" for k, _ in res.skipped)


def test_ek_kismi_tevkifat_export(tmp_path: Path) -> None:
    out_dir = tmp_path / "ebeyan"
    inv_efatura = _make_tevk_invoice(
        invoice_id="ABC2026000000001",
        customer_vkn="0123456789",
        customer_name="ALICI LTD. ŞTİ.",
        issue_date="2026-10-15",
        profile_id="TICARIFATURA",
        withholding_code="601",
        withholding_rate=Decimal("40.00"),
        tax_exclusive_try=Decimal("100000.00"),
        withholding_amount_try=Decimal("8000.00"),
        kdv_lines=[TaxLine(Decimal("20.00"), Decimal("100000.00"), Decimal("20000.00"))],
    )
    inv_earsiv_tckn = _make_tevk_invoice(
        invoice_id="EAR2026000000002",
        customer_vkn="00123456789",
        customer_name="AHMET YILMAZ",
        issue_date="2026-10-20",
        profile_id="EARSIVFATURA",
        withholding_code="602",
        withholding_rate=Decimal("90.00"),
        tax_exclusive_try=Decimal("25000.00"),
        withholding_amount_try=Decimal("3600.00"),
        kdv_lines=[
            TaxLine(Decimal("10.00"), Decimal("10000.00"), Decimal("1000.00")),
            TaxLine(Decimal("20.00"), Decimal("15000.00"), Decimal("3000.00")),
        ],
    )
    res = export_ebeyan_templates({"kdv1_tevk_faturalar": [inv_earsiv_tckn, inv_efatura]}, out_dir)
    assert [k for k, _, _ in res.generated] == ["EK_KISMI_TEVKIFAT"]

    wb = _assert_template_integrity(out_dir / "EK_KISMI_TEVKIFAT.xlsx", "EK_KISMI_TEVKIFAT")
    doc_enums = _enum_values(wb, "_enum_faturaVeBenzeriB_")
    islem_enums = _enum_values(wb, "_enum_islemTuru_")
    kdv_enums = _enum_values(wb, "_enum_kdvOrani_")
    tevk_enums = _enum_values(wb, "_enum_tevkifatOrani_")
    ws = wb["Veri"]
    assert ws.max_row == 4

    assert ws["A2"].value is None
    assert ws["B2"].value == "0123456789"
    assert isinstance(ws["B2"].value, str)
    assert ws["B2"].number_format == "@"
    assert ws["D2"].value == "E-Fatura"
    assert ws["E2"].value == dt.datetime(2026, 10, 15)
    assert ws["F2"].value == "ABC2026000000001"
    assert ws["F2"].number_format == "@"
    assert ws["G2"].value.startswith("601 -")
    assert ws["H2"].value == 100000.0
    assert ws["I2"].value == "%20"
    assert ws["J2"].value == "4/10"

    assert ws["A3"].value == "00123456789"
    assert isinstance(ws["A3"].value, str)
    assert ws["B3"].value is None
    assert ws["D3"].value == "E-Arşiv Fatura"
    assert ws["H3"].value == 10000.0
    assert ws["I3"].value == "%10"
    assert ws["J3"].value == "9/10"
    assert ws["H4"].value == 15000.0
    assert ws["I4"].value == "%20"

    for r in range(2, 5):
        assert ws.cell(r, 4).value in doc_enums
        assert ws.cell(r, 7).value in islem_enums
        assert ws.cell(r, 9).value in kdv_enums
        assert ws.cell(r, 10).value in tevk_enums


def test_parse_raw_xml_extracts_profile_id() -> None:
    xml_bytes = b"""<?xml version="1.0" encoding="UTF-8"?>
    <Invoice xmlns="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2"
             xmlns:cac="urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2"
             xmlns:cbc="urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2">
      <cbc:ProfileID>EARSIVFATURA</cbc:ProfileID>
      <cbc:ID>EAR2026000000123</cbc:ID>
      <cbc:UUID>12345678-1234-1234-1234-123456789012</cbc:UUID>
      <cbc:IssueDate>2026-10-12</cbc:IssueDate>
      <cbc:InvoiceTypeCode>TEVKIFAT</cbc:InvoiceTypeCode>
      <cbc:DocumentCurrencyCode>TRY</cbc:DocumentCurrencyCode>
      <cac:AccountingSupplierParty>
        <cac:Party><cac:PartyIdentification><cbc:ID>1111111111</cbc:ID></cac:PartyIdentification></cac:Party>
      </cac:AccountingSupplierParty>
      <cac:AccountingCustomerParty>
        <cac:Party><cac:PartyIdentification><cbc:ID>2222222222</cbc:ID></cac:PartyIdentification></cac:Party>
      </cac:AccountingCustomerParty>
      <cac:LegalMonetaryTotal>
        <cbc:TaxExclusiveAmount currencyID="TRY">1000.00</cbc:TaxExclusiveAmount>
      </cac:LegalMonetaryTotal>
    </Invoice>"""
    parsed, err = parse_raw_xml(xml_bytes, "earsiv.xml")
    assert err is None
    assert parsed is not None
    assert parsed["profile_id"] == "EARSIVFATURA"


def test_invalid_enum_raises_value_error(tmp_path: Path) -> None:
    inv = _make_tevk_invoice(
        invoice_id="BAD2026000000001",
        customer_vkn="1234567890",
        customer_name="ALICI",
        issue_date="2026-10-01",
        profile_id="TEMELFATURA",
        withholding_code="999",
        withholding_rate=Decimal("40.00"),
        tax_exclusive_try=Decimal("1000.00"),
        withholding_amount_try=Decimal("80.00"),
        kdv_lines=[TaxLine(Decimal("20.00"), Decimal("1000.00"), Decimal("200.00"))],
    )
    with pytest.raises(ValueError, match="tevkifat işlem türü"):
        export_ebeyan_templates({"kdv1_tevk_faturalar": [inv]}, tmp_path / "ebeyan")


def test_compute_declarations_integration(tmp_path: Path) -> None:
    mizan = {
        "391.01.20": MizanRow("391.01.20", "%20 KDV", Decimal("0"), Decimal("2000"), Decimal("0"), Decimal("2000")),
        "391.03": MizanRow("391.03", "Tevkifat KDV", Decimal("0"), Decimal("600"), Decimal("0"), Decimal("600")),
        "191.108.20": MizanRow(
            "191.108.20", "%20 İnd KDV", Decimal("1000"), Decimal("0"), Decimal("1000"), Decimal("0")
        ),
        "191.103": MizanRow("191.103", "İade KDV", Decimal("200"), Decimal("0"), Decimal("200"), Decimal("0")),
    }
    inv_istisna = InvoiceItem(
        direction="GIDEN",
        root_tag="Invoice",
        invoice_id="EXP2026000000001",
        uuid="u-exp",
        issue_date="2026-10-05",
        invoice_type="ISTISNA",
        currency="TRY",
        exchange_rate=Decimal("1"),
        supplier_vkn="1111111111",
        supplier_name="TEST A.Ş.",
        customer_vkn="2222222222",
        customer_name="YURTDIŞI ALICI",
        tax_exclusive_try=Decimal("50000"),
        kdv_total_try=Decimal("0"),
        withholding_code="",
        withholding_rate=Decimal("0"),
        withholding_amount_try=Decimal("0"),
        kdv_lines=[TaxLine(Decimal("0"), Decimal("50000"), Decimal("0"), "301")],
    )
    inv_tevk = _make_tevk_invoice(
        invoice_id="TVK2026000000001",
        customer_vkn="3333333333",
        customer_name="KURUM A.Ş.",
        issue_date="2026-10-06",
        profile_id="TICARIFATURA",
        withholding_code="601",
        withholding_rate=Decimal("40"),
        tax_exclusive_try=Decimal("5000"),
        withholding_amount_try=Decimal("400"),
        kdv_lines=[TaxLine(Decimal("20"), Decimal("5000"), Decimal("1000"))],
    )
    data = compute_declarations(
        sirket="TEST A.Ş.",
        donem="2026-10",
        prev_devir=Decimal("0"),
        mizan=mizan,
        muavin=[],
        invoices=[inv_istisna, inv_tevk],
        kdv2_odenmedi=False,
        pos_override=None,
        base_warnings=[],
        vkn="1111111111",
    )
    out_dir = tmp_path / "TEST_1111_2026-10_ebeyan"
    res = export_ebeyan_templates(data, out_dir)
    assert {k for k, _, _ in res.generated} == {
        "TAM_ISTISNA",
        "KDV_DAGILIMI",
        "DIGER_INDIRIMLER",
        "EK_KISMI_TEVKIFAT",
    }
    assert {k for k, _ in res.skipped} == {
        "KISMI_ISTISNA",
        "MATRAH_OZEL_MATRAH_SEKLI_TESPIT_EDILEN_ISLEMLER",
    }
