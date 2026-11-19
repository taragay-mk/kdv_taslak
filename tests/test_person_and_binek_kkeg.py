import xml.etree.ElementTree as ET
from decimal import Decimal
from types import SimpleNamespace

from kdv_taslak.engine import _audit_mizan_binek_kkeg
from kdv_taslak.parsers import _extract_party_info


class _DummyLedger:
    def __init__(self, rows: list[SimpleNamespace]) -> None:
        self._rows = rows

    def leaves(self, prefix: str) -> list[SimpleNamespace]:
        return [r for r in self._rows if r.code == prefix or r.code.startswith(f"{prefix}.")]


def test_extract_party_info_real_person_supplier() -> None:
    xml_text = """<?xml version="1.0" encoding="UTF-8"?>
    <Invoice xmlns="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2"
             xmlns:cac="urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2"
             xmlns:cbc="urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2">
      <cac:AccountingSupplierParty>
        <cac:Party>
          <cac:PartyIdentification>
            <cbc:ID schemeID="TCKN">12345678901</cbc:ID>
          </cac:PartyIdentification>
          <cac:Person>
            <cbc:FirstName>AHMET</cbc:FirstName>
            <cbc:FamilyName>YILMAZ</cbc:FamilyName>
          </cac:Person>
        </cac:Party>
      </cac:AccountingSupplierParty>
    </Invoice>
    """
    root = ET.fromstring(xml_text)
    vkn, name = _extract_party_info(root, "cac:AccountingSupplierParty", include_person=True)

    assert vkn == "12345678901"
    assert name == "AHMET YILMAZ"


def test_audit_mizan_binek_kkeg_reports_770_and_950() -> None:
    rows = [
        SimpleNamespace(
            code="770.90.0003",
            name="Binek Araç Gider Kısıtlamaları",
            borc=Decimal("14237.27"),
            alacak=Decimal("0.00"),
        ),
        SimpleNamespace(
            code="950.01.0001",
            name="Kvk Md.11 Gereği Kabul Edilmeyen İndirimler",
            borc=Decimal("4467.47"),
            alacak=Decimal("0.00"),
        ),
        SimpleNamespace(
            code="950.01.0003",
            name="Gvk Md.40 Gereği Binek Oto Gider Kısıtlaması",
            borc=Decimal("1687.50"),
            alacak=Decimal("0.00"),
        ),
    ]
    warnings: list[str] = []

    _audit_mizan_binek_kkeg(_DummyLedger(rows), warnings)

    assert len(warnings) == 1
    msg = warnings[0]
    assert "BİLGİ (Mizan Binek/KKEG" in msg
    assert "770.90.0003" in msg
    assert "14.237,27 TL" in msg
    assert "6.154,97 TL" in msg
    assert "950.01.0003: 1.687,50 TL" in msg


def test_audit_mizan_binek_kkeg_silent_when_empty() -> None:
    rows = [
        SimpleNamespace(
            code="770.01.0001",
            name="Genel Yönetim Giderleri",
            borc=Decimal("5000.00"),
            alacak=Decimal("0.00"),
        ),
    ]
    warnings: list[str] = []

    _audit_mizan_binek_kkeg(_DummyLedger(rows), warnings)

    assert warnings == []
