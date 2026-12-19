from decimal import Decimal
from pathlib import Path

from kdv_taslak import reporters
from kdv_taslak.engine import _reconcile_191_side, _reconcile_391_side
from kdv_taslak.models import MuavinRow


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

    text = _extract_pdf_text(pdf_path)
    assert "NİHAİ DENETİM KARARI" in text
    assert "293.253,92" in text
    assert "1.124.326,08" in text
    assert "12.196,26 TL" in text
    assert "-102.030,21 TL" in text
    assert "BİLGİ (391 Tam Mutabakat)" in text
