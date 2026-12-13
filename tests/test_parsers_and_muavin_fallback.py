from __future__ import annotations

import datetime as dt
import sys
import zipfile
from decimal import Decimal
from pathlib import Path

import openpyxl
import pypdf

from kdv_taslak import cli
from kdv_taslak.models import MuavinRow, parse_excel_date
from kdv_taslak.parsers import _extract_devir_from_pdf, _parse_muavin_sheet, parse_previous_kdv_pdf


def test_parse_excel_date_supports_string_and_date_cells():
    assert parse_excel_date(dt.datetime(2026, 11, 3)) == "2026-11-03"
    assert parse_excel_date("03/11/2026") == "2026-11-03"
    assert parse_excel_date("04.11.2026 14:30:00") == "2026-11-04"
    assert parse_excel_date("2026-11-05") == "2026-11-05"
    assert parse_excel_date("Nakli Yekün:") == ""


def test_parse_previous_kdv_pdf_extracts_gib_vkn_and_unvan(tmp_path: Path, monkeypatch):
    sample_txt = (
        "Katma Değer Vergisi Beyannamesi\n"
        "MÜKELLEF BİLGİLERİ\n"
        "Vergi Kimlik No 9876543210\n"
        "Adı Soyadı/Ünvanı ÖRNEK TAŞIMACILIK A.Ş.\n"
        "Yıl: 2026 Ay: Ekim Dönem Tipi: AYLIK\n"
        "Sonraki Döneme Devreden\nKatma Değer Vergisi\n12.345,67\n"
    )
    pdf_file = tmp_path / "202610_KDV1.pdf"
    pdf_file.write_bytes(b"%PDF-1.4\n")

    monkeypatch.setattr("kdv_taslak.parsers._select_kdv_pdf", lambda _wd: (pdf_file, sample_txt))
    fname, devir, vkn, unvan, period = parse_previous_kdv_pdf(tmp_path, allow_zero_devir=False)
    assert fname == "202610_KDV1.pdf"
    assert devir == Decimal("12345.67")
    assert vkn == "9876543210"
    assert unvan == "ÖRNEK TAŞIMACILIK A.Ş."
    assert period == "2026-10"
    assert _extract_devir_from_pdf(sample_txt, fname, False) == Decimal("12345.67")


def test_parse_muavin_sheet_stops_bleed_and_preserves_devir_vendor():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["MUAVİN DEFTER"])
    ws.append(["391.01.20 %20 Hesaplanan KDV", None, None, None, "TL"])
    ws.append(["TARİH", "TİP", "FİŞ NO", "AÇIKLAMA", "BORÇ", "ALACAK"])
    ws.append([None, None, "", "Nakli Yekün:", 0.0, 5000.0])
    ws.append(["03/11/2026", "Mahsup", "0001", "03/11/2026-ABC2026000000001-DEVİR PAZARLAMA A.Ş.", None, 200.0])
    ws.append(["05/11/2026", "Mahsup", "0002", "05/11/2026-Z RAPORU", None, 50.0])
    ws.append([dt.datetime(2026, 11, 30), "Mahsup", "0009", "30/11/2026-KDV TAHAKKUK FİŞİ", 250.0, None])
    ws.append(["392.01.0001 İlave Edilecek Kdv", None, None, None, "TL"])
    ws.append(["TARİH", "TİP", "FİŞ NO", "AÇIKLAMA", "BORÇ", "ALACAK"])
    ws.append(["10/11/2026", "Mahsup", "0003", "10/11/2026-İLAVE KDV", None, 999.0])

    rows: list[MuavinRow] = []
    _parse_muavin_sheet(ws, "2026-11", rows)

    assert len(rows) == 2
    assert rows[0].account_code == "391.01.20"
    assert rows[0].account_name == "%20 Hesaplanan KDV"
    assert rows[0].doc_no == "ABC2026000000001"
    assert rows[0].amount == Decimal("200.00")
    assert rows[1].is_non_xml_doc is True
    assert rows[1].amount == Decimal("50.00")


def _write_invoice_zip(
    zip_path: Path, inv_id: str, sup_vkn: str, sup_name: str, cust_vkn: str, cust_name: str, matrah: str, kdv: str
):
    xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<Invoice xmlns="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2"
         xmlns:cac="urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2"
         xmlns:cbc="urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2">
  <cbc:ID>{inv_id}</cbc:ID>
  <cbc:UUID>u-{inv_id}</cbc:UUID>
  <cbc:IssueDate>2026-11-15</cbc:IssueDate>
  <cbc:IssueTime>10:00:00</cbc:IssueTime>
  <cbc:InvoiceTypeCode>SATIS</cbc:InvoiceTypeCode>
  <cbc:DocumentCurrencyCode>TRY</cbc:DocumentCurrencyCode>
  <cac:AccountingSupplierParty><cac:Party>
    <cac:PartyIdentification><cbc:ID schemeID="VKN">{sup_vkn}</cbc:ID></cac:PartyIdentification>
    <cac:PartyName><cbc:Name>{sup_name}</cbc:Name></cac:PartyName>
  </cac:Party></cac:AccountingSupplierParty>
  <cac:AccountingCustomerParty><cac:Party>
    <cac:PartyIdentification><cbc:ID schemeID="VKN">{cust_vkn}</cbc:ID></cac:PartyIdentification>
    <cac:PartyName><cbc:Name>{cust_name}</cbc:Name></cac:PartyName>
  </cac:Party></cac:AccountingCustomerParty>
  <cac:TaxTotal>
    <cbc:TaxAmount currencyID="TRY">{kdv}</cbc:TaxAmount>
    <cac:TaxSubtotal>
      <cbc:TaxableAmount currencyID="TRY">{matrah}</cbc:TaxableAmount>
      <cbc:TaxAmount currencyID="TRY">{kdv}</cbc:TaxAmount>
      <cac:TaxCategory>
        <cbc:Percent>20</cbc:Percent>
        <cac:TaxScheme><cbc:TaxTypeCode>0015</cbc:TaxTypeCode></cac:TaxScheme>
      </cac:TaxCategory>
    </cac:TaxSubtotal>
  </cac:TaxTotal>
  <cac:LegalMonetaryTotal>
    <cbc:TaxExclusiveAmount currencyID="TRY">{matrah}</cbc:TaxExclusiveAmount>
  </cac:LegalMonetaryTotal>
</Invoice>"""
    with zipfile.ZipFile(zip_path, "w") as zf:
        zf.writestr(f"{inv_id}.xml", xml)


def test_cli_end_to_end_vkn_and_6xx_mizan_with_muavin_fallback(tmp_path: Path, monkeypatch):
    # 1) Income-statement-only monthly mizan (no 191/391 rows)
    wb_mz = openpyxl.Workbook()
    ws_mz = wb_mz.active
    ws_mz.title = "MİZAN"
    ws_mz.append(["MİZAN"])
    ws_mz.append(["Örnek Sanayi Lojistik A.Ş."])
    ws_mz.append(["Dönem :", "01/01/2026-31/12/2026"])
    ws_mz.append(["Tarih Aralığı :", "01/11/2026-30/11/2026"])
    ws_mz.append(["HESAP KODU", "HESAP ADI", " ", "BORÇ", "ALACAK", "BORÇ BAKİYESİ", "ALACAK BAKİYESİ"])
    ws_mz.append(["600.01.0001", "Yurtiçi Satışlar", "TL", None, 1000.0, None, 1000.0])
    wb_mz.save(tmp_path / "MTDmizan_ornek.xlsx")

    # 2) Separate 191 + 391 Muavin Excel
    wb_mv = openpyxl.Workbook()
    ws_mv = wb_mv.active
    ws_mv.append(["MUAVİN DEFTER"])
    ws_mv.append(["Örnek Sanayi Lojistik A.Ş."])
    ws_mv.append(["Tarih Aralığı :", "01/11/2026-30/11/2026"])
    ws_mv.append(["391.01.20 %20 Hesaplanan KDV", None, None, None, "TL"])
    ws_mv.append(["TARİH", "TİP", "FİŞ NO", "AÇIKLAMA", "BORÇ", "ALACAK"])
    ws_mv.append([dt.datetime(2026, 11, 15), "Mahsup", "0010", "15/11/2026-ORN2026000000001-ALICI A.Ş.", None, 200.0])
    ws_mv.append(["191.108.20 %20 İndirilecek KDV", None, None, None, "TL"])
    ws_mv.append(["TARİH", "TİP", "FİŞ NO", "AÇIKLAMA", "BORÇ", "ALACAK"])
    ws_mv.append([dt.datetime(2026, 11, 15), "Mahsup", "0011", "15/11/2026-TED2026000000002-SATICI A.Ş.", 100.0, None])
    wb_mv.save(tmp_path / "muavin_ornek.xlsx")

    # 3) GİDEN + GELEN XML ZIPs (own VKN = 9876543210 appears in both, mixed vs uppercase title)
    _write_invoice_zip(
        tmp_path / "giden.zip",
        "ORN2026000000001",
        "9876543210",
        "ÖRNEK SANAYİ LOJİSTİK ANONİM ŞİRKETİ",
        "1111111111",
        "ALICI A.Ş.",
        "1000.00",
        "200.00",
    )
    _write_invoice_zip(
        tmp_path / "gelen.zip",
        "TED2026000000002",
        "2222222222",
        "SATICI A.Ş.",
        "9876543210",
        "ÖRNEK SANAYİ LOJİSTİK ANONİM ŞİRKETİ",
        "500.00",
        "100.00",
    )

    monkeypatch.setattr(sys, "argv", ["kdv-taslak", "--dir", str(tmp_path), "--sifir-devir"])
    cli.main()

    xlsx_files = list(tmp_path.glob("*_KDV1_KDV2_Taslak.xlsx"))
    pdf_files = list(tmp_path.glob("*_KDV1_KDV2_Taslak.pdf"))
    assert len(xlsx_files) == 1
    assert len(pdf_files) == 1

    wb_out = openpyxl.load_workbook(xlsx_files[0], data_only=True)
    ws6 = wb_out["6_Mutabakat_ve_Denetim"]
    mukellef_line = str(ws6["E2"].value)
    assert "(9876543210)" in mukellef_line
    assert "ANONİM ŞİRKETİ (ÖRNEK" not in mukellef_line

    # Verify 391 & 191 populated accurately from Muavin despite 6xx-only Mizan
    ws3 = wb_out["3_KDV1_Beyanname"]
    kdv1_rows = list(ws3.iter_rows(values_only=True))
    assert any(r[1] == "1100" and "20" in str(r[2]) and r[3] == 1000 and r[4] == 200 for r in kdv1_rows)
    assert any(r[1] == "108" and r[4] == 100 for r in kdv1_rows)
    assert any(r[1] == "ÖDENECEK" and r[4] == 100 for r in kdv1_rows)

    pdf_reader = pypdf.PdfReader(str(pdf_files[0]))
    pdf_txt = "\n".join((p.extract_text() or "") for p in pdf_reader.pages)
    assert "ÖRNEK SANAYİ LOJİSTİK ANONİM ŞİRKETİ (9876543210)" in pdf_txt
