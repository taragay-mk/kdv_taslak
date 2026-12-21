from __future__ import annotations

import io
from decimal import Decimal
from pathlib import Path

import openpyxl
from rich.console import Console

from kdv_taslak.date_audit import (
    DATE_AUDIT_HEADERS,
    DATE_AUDIT_SHEET_NAME,
    NOTE_GELEN_LATE,
    NOTE_GIDEN_LATE,
    NOTE_ON_TIME,
    print_date_audit_tables,
)
from kdv_taslak.engine import compute_declarations
from kdv_taslak.models import InvoiceItem, MizanRow, MuavinRow, TaxLine
from kdv_taslak.parsers import parse_raw_xml
from kdv_taslak.reporters import build_excel


def _make_xml(issue_date: str, issue_time: str, signing_time: str) -> bytes:
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<Invoice xmlns="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2"
         xmlns:cac="urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2"
         xmlns:cbc="urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2"
         xmlns:ext="urn:oasis:names:specification:ubl:schema:xsd:CommonExtensionComponents-2">
  <ext:UBLExtensions>
    <ext:UBLExtension>
      <ext:ExtensionContent>
        <ds:Signature xmlns:ds="http://www.w3.org/2000/09/xmldsig#">
          <ds:Object>
            <xades:QualifyingProperties xmlns:xades="http://uri.etsi.org/01903/v1.3.2#">
              <xades:SignedProperties>
                <xades:SignedSignatureProperties>
                  <xades:SigningTime>{signing_time}</xades:SigningTime>
                </xades:SignedSignatureProperties>
              </xades:SignedProperties>
            </xades:QualifyingProperties>
          </ds:Object>
        </ds:Signature>
      </ext:ExtensionContent>
    </ext:UBLExtension>
  </ext:UBLExtensions>
  <cbc:ID>ABC2026000000011</cbc:ID>
  <cbc:IssueDate>{issue_date}</cbc:IssueDate>
  <cbc:IssueTime>{issue_time}</cbc:IssueTime>
  <cbc:InvoiceTypeCode>SATIS</cbc:InvoiceTypeCode>
  <cbc:DocumentCurrencyCode>TRY</cbc:DocumentCurrencyCode>
  <cac:AccountingSupplierParty>
    <cac:Party>
      <cac:PartyIdentification><cbc:ID schemeID="VKN">1111111111</cbc:ID></cac:PartyIdentification>
      <cac:PartyName><cbc:Name>TEDARIKCI A.S.</cbc:Name></cac:PartyName>
    </cac:Party>
  </cac:AccountingSupplierParty>
  <cac:AccountingCustomerParty>
    <cac:Party>
      <cac:PartyIdentification><cbc:ID schemeID="VKN">2222222222</cbc:ID></cac:PartyIdentification>
      <cac:PartyName><cbc:Name>MUSTERI A.S.</cbc:Name></cac:PartyName>
    </cac:Party>
  </cac:AccountingCustomerParty>
  <cac:TaxTotal>
    <cbc:TaxAmount currencyID="TRY">200.00</cbc:TaxAmount>
    <cac:TaxSubtotal>
      <cbc:TaxableAmount currencyID="TRY">1000.00</cbc:TaxableAmount>
      <cbc:TaxAmount currencyID="TRY">200.00</cbc:TaxAmount>
      <cbc:Percent>20</cbc:Percent>
      <cac:TaxCategory><cac:TaxScheme><cbc:TaxTypeCode>0015</cbc:TaxTypeCode></cac:TaxScheme></cac:TaxCategory>
    </cac:TaxSubtotal>
  </cac:TaxTotal>
  <cac:LegalMonetaryTotal>
    <cbc:TaxExclusiveAmount currencyID="TRY">1000.00</cbc:TaxExclusiveAmount>
  </cac:LegalMonetaryTotal>
</Invoice>""".encode()


def test_parse_raw_xml_extracts_issue_and_signing_time() -> None:
    xml_bytes = _make_xml("2026-10-01", "11:22:33", "2026-10-10T15:00:00Z")
    parsed, err = parse_raw_xml(xml_bytes, "sample.xml")
    assert err is None
    assert parsed is not None
    assert parsed["issue_date"] == "2026-10-01"
    assert parsed["issue_time"] == "11:22:33"
    assert parsed["signing_time"] == "2026-10-10T15:00:00Z"


def test_kdv_engine_date_audit_and_excel_sheet(tmp_path: Path) -> None:
    mizan = {
        "191.108.20": MizanRow(
            "191.108.20", "%20 İndirilecek", Decimal("200.00"), Decimal("0.00"), Decimal("200.00"), Decimal("0.00")
        ),
        "391.01.20": MizanRow(
            "391.01.20", "%20 Hesaplanan", Decimal("0.00"), Decimal("200.00"), Decimal("0.00"), Decimal("200.00")
        ),
        "600.01": MizanRow(
            "600.01", "Satışlar", Decimal("0.00"), Decimal("1000.00"), Decimal("0.00"), Decimal("1000.00")
        ),
    }
    inv_giden_late = InvoiceItem(
        direction="GIDEN",
        root_tag="Invoice",
        invoice_id="GID2026000000001",
        uuid="u1",
        issue_date="2026-10-01",
        issue_time="10:00:00",
        signing_time="2026-10-08T22:00:00Z",  # Istanbul: 2026-10-09 01:00:00 => +8 gün
        invoice_type="SATIS",
        currency="TRY",
        exchange_rate=Decimal("1"),
        supplier_vkn="1111111111",
        supplier_name="BIZIM SIRKET",
        customer_vkn="2222222222",
        customer_name="ALICI",
        tax_exclusive_try=Decimal("1000.00"),
        kdv_total_try=Decimal("200.00"),
        withholding_code="",
        withholding_rate=Decimal("0"),
        withholding_amount_try=Decimal("0"),
        kdv_lines=[TaxLine(Decimal("20.00"), Decimal("1000.00"), Decimal("200.00"))],
    )
    inv_gelen_late = InvoiceItem(
        direction="GELEN",
        root_tag="Invoice",
        invoice_id="GEL2026000000002",
        uuid="u2",
        issue_date="2026-10-01",
        issue_time="08:00:00",
        signing_time="2026-10-12T12:00:00+03:00",  # +11 gün
        invoice_type="SATIS",
        currency="TRY",
        exchange_rate=Decimal("1"),
        supplier_vkn="3333333333",
        supplier_name="SATICI",
        customer_vkn="1111111111",
        customer_name="BIZIM SIRKET",
        tax_exclusive_try=Decimal("1000.00"),
        kdv_total_try=Decimal("200.00"),
        withholding_code="",
        withholding_rate=Decimal("0"),
        withholding_amount_try=Decimal("0"),
        kdv_lines=[TaxLine(Decimal("20.00"), Decimal("1000.00"), Decimal("200.00"))],
    )
    muavin = [
        MuavinRow("391.01.20", "GID2026000000001", Decimal("200.00"), False, "Satış"),
        MuavinRow("191.108.20", "GEL2026000000002", Decimal("200.00"), False, "Alış"),
    ]

    data_tr = compute_declarations(
        sirket="TEST A.Ş.",
        donem="2026-10",
        prev_devir=Decimal("0.00"),
        mizan=mizan,
        muavin=muavin,
        invoices=[inv_giden_late, inv_gelen_late],
        kdv2_odenmedi=False,
        pos_override=None,
        base_warnings=[],
        use_utc=False,
    )

    rows_tr = data_tr["fatura_tarih_kontrol"]
    assert len(rows_tr) == 2
    assert rows_tr[0].yon == "Giden"
    assert rows_tr[0].fark_gun == 8
    assert rows_tr[0].durum_notu == NOTE_GIDEN_LATE
    assert rows_tr[1].yon == "Gelen"
    assert rows_tr[1].fark_gun == 11
    assert rows_tr[1].durum_notu == NOTE_GELEN_LATE

    out_xlsx = tmp_path / "kdv_test.xlsx"
    build_excel(data_tr, out_xlsx)
    wb = openpyxl.load_workbook(out_xlsx)
    assert DATE_AUDIT_SHEET_NAME in wb.sheetnames
    ws = wb[DATE_AUDIT_SHEET_NAME]
    assert [c.value for c in ws[1]] == DATE_AUDIT_HEADERS
    assert ws["A2"].value == "Giden"
    assert ws["E2"].value == 8
    assert ws["F2"].value == NOTE_GIDEN_LATE
    assert ws["A2"].font.bold is True
    assert ws["A2"].font.color.rgb.endswith("9C0006")
    assert ws["A2"].fill.fgColor.rgb.endswith("FFC7CE")
    assert ws["A2"].border.bottom.style == "medium"
    assert ws["F2"].border.bottom.style == "medium"

    assert ws["A3"].value == "Gelen"
    assert ws["E3"].value == 11
    assert ws["F3"].value == NOTE_GELEN_LATE
    assert ws["A3"].font.bold is True
    assert ws["A3"].font.color.rgb.endswith("9C6500")
    assert ws["A3"].fill.fgColor.rgb.endswith("FFEB9C")
    assert ws["A3"].border.bottom.style == "thin"

    # Terminal tables smoke check
    buf = io.StringIO()
    console = Console(file=buf, force_terminal=False, width=140)
    print_date_audit_tables(console, rows_tr, use_utc=False)
    output = buf.getvalue()
    assert "GID2026000000001" in output
    assert "GEL2026000000002" in output
    assert "VUK m. 231/5 — 7 Gün Süre Kontrolü (Giden: 1 Adet)" in output
    assert "VUK m. 231/5 — 7 Gün Süre Kontrolü (Gelen: 1 Adet)" in output
    assert "ALARM (VUK m. 231/5)" not in output
    assert "Geç Düzenleme (>7 Gün) - İnceleme Riski" not in output
    assert ">7 Gün" in output
    assert "2026-10-01 10:00" in output
    assert "2026-10-01 10:00:00" not in output
    assert "2026-10-09 01:00" in output
    assert "2026-10-09 01:00:00" not in output

    # --utc flag shifts Giden 22:00Z back to 2026-10-08 => +7 days (on time)
    data_utc = compute_declarations(
        sirket="TEST A.Ş.",
        donem="2026-10",
        prev_devir=Decimal("0.00"),
        mizan=mizan,
        muavin=muavin,
        invoices=[inv_giden_late],
        kdv2_odenmedi=False,
        pos_override=None,
        base_warnings=[],
        use_utc=True,
    )
    assert data_utc["fatura_tarih_kontrol"][0].fark_gun == 7
    assert data_utc["fatura_tarih_kontrol"][0].durum_notu == NOTE_ON_TIME
