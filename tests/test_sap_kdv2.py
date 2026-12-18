from __future__ import annotations

import io
import zipfile
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

import kdv_taslak.parsers as parsers_mod
from kdv_taslak.models import d
from kdv_taslak.parsers import collect_raw_xmls, parse_raw_xml
from kdv_taslak.sap_kdv2 import (
    _to_decimal,
    build_sap_kdv2_excel,
    detect_sap_fbl3n,
    normalize_sap_ref,
    parse_sap_fbl3n,
    reconcile_sap_kdv2,
)


def test_real_person_earsiv_supplier_name():
    xml_bytes = b"""<?xml version='1.0' encoding='utf-8'?>
    <Invoice xmlns="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2"
             xmlns:cac="urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2"
             xmlns:cbc="urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2">
      <cbc:ID>GIB2026000000087</cbc:ID>
      <cbc:UUID>u-1</cbc:UUID>
      <cbc:IssueDate>2026-11-28</cbc:IssueDate>
      <cbc:InvoiceTypeCode>TEVKIFAT</cbc:InvoiceTypeCode>
      <cbc:DocumentCurrencyCode>TRY</cbc:DocumentCurrencyCode>
      <cac:AccountingSupplierParty>
        <cac:Party>
          <cac:PartyIdentification><cbc:ID schemeID="TCKN">20747010360</cbc:ID></cac:PartyIdentification>
          <cac:Person><cbc:FirstName>MUHAMMET</cbc:FirstName><cbc:FamilyName>KURT</cbc:FamilyName></cac:Person>
        </cac:Party>
      </cac:AccountingSupplierParty>
      <cac:AccountingCustomerParty>
        <cac:Party>
          <cac:PartyIdentification><cbc:ID schemeID="VKN">6340432747</cbc:ID></cac:PartyIdentification>
          <cac:PartyName><cbc:Name>ODAK METALURJI</cbc:Name></cac:PartyName>
        </cac:Party>
      </cac:AccountingCustomerParty>
      <cac:TaxTotal>
        <cbc:TaxAmount currencyID="TRY">260</cbc:TaxAmount>
        <cac:TaxSubtotal>
          <cbc:TaxableAmount currencyID="TRY">13000</cbc:TaxableAmount>
          <cbc:TaxAmount currencyID="TRY">2600</cbc:TaxAmount>
          <cbc:Percent>20</cbc:Percent>
          <cac:TaxCategory><cac:TaxScheme><cbc:TaxTypeCode>0015</cbc:TaxTypeCode></cac:TaxScheme></cac:TaxCategory>
        </cac:TaxSubtotal>
      </cac:TaxTotal>
      <cac:WithholdingTaxTotal>
        <cbc:TaxAmount currencyID="TRY">2340</cbc:TaxAmount>
        <cac:TaxSubtotal>
          <cbc:TaxableAmount currencyID="TRY">2600</cbc:TaxableAmount>
          <cbc:TaxAmount currencyID="TRY">2340</cbc:TaxAmount>
          <cbc:Percent>90</cbc:Percent>
          <cac:TaxCategory><cac:TaxScheme><cbc:TaxTypeCode>613</cbc:TaxTypeCode></cac:TaxScheme></cac:TaxCategory>
        </cac:TaxSubtotal>
      </cac:WithholdingTaxTotal>
      <cac:LegalMonetaryTotal>
        <cbc:TaxExclusiveAmount currencyID="TRY">13000</cbc:TaxExclusiveAmount>
      </cac:LegalMonetaryTotal>
    </Invoice>"""
    inv, err = parse_raw_xml(xml_bytes, "test.xml")
    assert err is None
    assert inv is not None
    assert inv["supplier_name"] == "MUHAMMET KURT"
    assert inv["withholding_amount_try"] == Decimal("2340.00")


def test_normalize_sap_ref():
    assert normalize_sap_ref("IFT22026000000001") == "FT22026000000001"
    assert normalize_sap_ref("IGIB2026000000009") == "GIB2026000000009"
    assert normalize_sap_ref("FT22026000000013") == "FT22026000000013"
    assert normalize_sap_ref("59-2026") == "59-2026"


def test_sap_fbl3n_parse_and_reconcile(tmp_path: Path):
    xlsx = tmp_path / "sap_fbl3n.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(
        [
            "Posting Period",
            "Account",
            "Alternative Account No.",
            "Document Number",
            "Reference",
            "Document Type",
            "Document Date",
            "Year/month",
            "Amount in local currency",
            "Amount in doc. curr.",
            "Document currency",
            "Offsetting acct no.",
            "Text",
        ]
    )
    sample_rows = [
        [
            10,
            "176100",
            "3600176100",
            "120011",
            "10.2026 BORDRO",
            "LG",
            "31.10.2026",
            "2026/10",
            -950000,
            -950000,
            "TRY",
            "430000",
            "",
        ],
        [10, "176123", "", "", "", "", "", "", -10000, -10000, "TRY", "", ""],
        [
            10,
            "176123",
            "3600176123",
            "301440",
            "BANKA",
            "B1",
            "23.10.2026",
            "2026/10",
            435469.07,
            435469.07,
            "TRY",
            "114146",
            "VERGI-4017 KDV TEVKIFAT",
        ],
        [
            10,
            "176123",
            "3600176123",
            "1400763",
            "IGIB2026000000009",
            "R2",
            "22.10.2026",
            "2026/10",
            -4860.00,
            -4860.00,
            "TRY",
            "470013",
            "",
        ],
        [
            10,
            "176123",
            "3600176123",
            "1400733",
            "59-2026",
            "R2",
            "01.10.2026",
            "2026/10",
            -111.50,
            -111.50,
            "TRY",
            "176010",
            "Tevkifat Yurtdisi",
        ],
        [
            10,
            "176123",
            "3600176123",
            "1400773",
            "59-2026",
            "R2",
            "01.10.2026",
            "2026/10",
            111.50,
            111.50,
            "TRY",
            "176010",
            "Tevkifat Yurtdisi",
        ],
        [
            10,
            "176123",
            "3600176123",
            "1400772",
            "64-2026",
            "R2",
            "01.10.2026",
            "2026/10",
            -2123.93,
            -38.23,
            "EUR",
            "176010",
            "Tevkifat Yurtdisi",
        ],
    ]
    for row in sample_rows:
        ws.append(row)
    wb.save(xlsx)

    assert detect_sap_fbl3n(tmp_path) == xlsx
    sap = parse_sap_fbl3n(xlsx)
    assert sap["target_account"] == "3600176123"
    assert sap["period"] == "2026-10"
    assert sap["payment_total"] == Decimal("435469.07")
    assert "59-2026" in sap["reversed_refs"]
    assert "GIB2026000000009" in sap["entries_by_ref"]
    assert "64-2026" in sap["entries_by_ref"]

    xml_invs = [
        {
            "issue_date": "2026-10-22",
            "invoice_id": "GIB2026000000009",
            "supplier_vkn": "1111111111",
            "supplier_name": "TEDARIKCI A",
            "withholding_code": "601",
            "withholding_rate": Decimal("90"),
            "tax_exclusive_try": Decimal("27000.00"),
            "kdv_total_try": Decimal("5400.00"),
            "withholding_amount_try": Decimal("4860.00"),
        },
        {
            "issue_date": "2026-10-25",
            "invoice_id": "FT22026000000099",
            "supplier_vkn": "2222222222",
            "supplier_name": "UNUTULAN TEDARIKCI",
            "withholding_code": "613",
            "withholding_rate": Decimal("90"),
            "tax_exclusive_try": Decimal("10000.00"),
            "kdv_total_try": Decimal("2000.00"),
            "withholding_amount_try": Decimal("1800.00"),
        },
    ]

    res = reconcile_sap_kdv2("TEST A.S.", "2026-10", xml_invs, sap, vkn="9876543210")
    assert len(res["missing_in_sap"]) == 1
    assert res["missing_in_sap"][0]["invoice_id"] == "FT22026000000099"
    assert len(res["sap_only"]) == 1
    assert res["sap_only"][0]["norm_ref"] == "64-2026"
    assert res["beyan_toplam"] == Decimal("8783.93")
    assert res["net_fark"] == Decimal("1800.00")

    out_xlsx = tmp_path / "out.xlsx"
    build_sap_kdv2_excel(res, out_xlsx)
    assert out_xlsx.exists()

    wb_out = openpyxl.load_workbook(out_xlsx)
    assert "TEST A.S. (9876543210)" in str(wb_out["1_KDV2_Ozet"]["B2"].value)


def test_to_decimal_half_up_without_double_quantize():
    assert _to_decimal("10.0050") == Decimal("10.01")
    assert _to_decimal("1.234,005") == Decimal("1234.01")
    assert _to_decimal(Decimal("10.005")) == Decimal("10.01")
    # Default models.d() keeps existing ROUND_HALF_EVEN behavior unchanged.
    assert d("10.0050") == Decimal("10.00")
    assert d("1.234,005") == Decimal("1234.00")


def test_collect_raw_xmls_handles_corrupt_nested_zip_and_size_cap(tmp_path: Path, monkeypatch):
    valid_xml = b"""<?xml version='1.0' encoding='utf-8'?>
    <Invoice xmlns="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2"
             xmlns:cac="urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2"
             xmlns:cbc="urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2">
      <cbc:ID>GIB2026000000100</cbc:ID>
      <cbc:IssueDate>2026-10-10</cbc:IssueDate>
      <cac:AccountingSupplierParty><cac:Party>
        <cac:PartyIdentification><cbc:ID schemeID="VKN">1111111111</cbc:ID></cac:PartyIdentification>
        <cac:PartyName><cbc:Name>SUPP</cbc:Name></cac:PartyName>
      </cac:Party></cac:AccountingSupplierParty>
      <cac:AccountingCustomerParty><cac:Party>
        <cac:PartyIdentification><cbc:ID schemeID="VKN">2222222222</cbc:ID></cac:PartyIdentification>
        <cac:PartyName><cbc:Name>CUST</cbc:Name></cac:PartyName>
      </cac:Party></cac:AccountingCustomerParty>
      <cac:LegalMonetaryTotal>
        <cbc:TaxExclusiveAmount currencyID="TRY">100</cbc:TaxExclusiveAmount>
      </cac:LegalMonetaryTotal>
    </Invoice>"""

    outer_zip = tmp_path / "batch.ZIP"
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("bad_inner.zip", b"not-a-valid-zip")
        zf.writestr("ok.xml", valid_xml)
    outer_zip.write_bytes(buf.getvalue())

    docs, errs = collect_raw_xmls(tmp_path, include_loose_xml=True, require_invoice_id=False)
    assert len(docs) == 1
    assert docs[0]["invoice_id"] == "GIB2026000000100"
    assert any("bad_inner.zip" in e for e in errs)

    monkeypatch.setattr(parsers_mod, "MAX_TOTAL_ZIP_BYTES", 10)
    with pytest.raises(RuntimeError, match="250 MB"):
        collect_raw_xmls(tmp_path, include_loose_xml=True, require_invoice_id=False)
