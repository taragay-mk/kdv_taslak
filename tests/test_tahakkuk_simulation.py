"""KDV tahakkuk fişinin 190/191/391 alt hesaplarını kapatma simülasyonu."""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal

from kdv_taslak.engine import _build_luca_tahakkuk_fis, compute_declarations
from kdv_taslak.models import InvoiceItem, MizanRow, TaxLine


@dataclass
class _Row:
    code: str
    name: str
    borc: Decimal
    alacak: Decimal


class _Ledger:
    def __init__(self, rows: list[_Row]) -> None:
        self._rows = rows

    def leaves(self, prefix: str) -> list[_Row]:
        return [r for r in self._rows if r.code.startswith(prefix)]


_CFG = {
    "fis_belge_turu": "MF",
    "fis_evrak_no": "KDV-2026-11",
    "ind_kdv2": "191.109",
    "fis_odenecek_kdv": ("360.01", "Ödenecek KDV"),
}


def _apply_fis(
    initial_rows: list[_Row],
    fis: list[tuple[str, str, str, str, str, str, Decimal, Decimal]],
) -> dict[str, Decimal]:
    """Başlangıç bakiyelerine tahakkuk fişini işler; net (borç - alacak) döndürür."""
    balances: dict[str, Decimal] = {}
    for r in initial_rows:
        balances[r.code] = balances.get(r.code, Decimal("0.00")) + (r.borc - r.alacak)
    for _, _, _, code, _, _, borc, alacak in fis:
        balances[code] = balances.get(code, Decimal("0.00")) + (borc - alacak)
    return balances


def test_tahakkuk_devreden_kdv_zeros_191_and_391() -> None:
    rows = [
        _Row("190.01.0001", "Devreden KDV", Decimal("5000.00"), Decimal("0.00")),
        _Row("191.01.0010", "İnd. KDV %10", Decimal("1000.00"), Decimal("0.00")),
        _Row("191.01.0020", "İnd. KDV %20", Decimal("2500.00"), Decimal("500.00")),
        _Row("391.01.0020", "Hes. KDV %20", Decimal("0.00"), Decimal("4000.00")),
    ]
    ledger = _Ledger(rows)
    fis = _build_luca_tahakkuk_fis(
        ledger=ledger,
        donem="2026-11",
        all_391_leaves=ledger.leaves("391"),
        mizan_190_leaves=ledger.leaves("190"),
        prev_devir=Decimal("5000.00"),
        is_190_kurus_uyumlu=True,
        kurus_farki_190=Decimal("0.00"),
        kusurat_391_20=Decimal("0.00"),
        sonraki_devreden_kdv=Decimal("4000.00"),
        odenecek_kdv=Decimal("0.00"),
        kdv2_odenmedi=False,
        chart_cfg=_CFG,
    )
    closing = _apply_fis(rows, fis)

    assert closing["191.01.0010"] == Decimal("0.00")
    assert closing["191.01.0020"] == Decimal("0.00")
    assert closing["391.01.0020"] == Decimal("0.00")
    assert closing["190.01.0001"] == Decimal("4000.00")
    assert closing.get("360.01", Decimal("0.00")) == Decimal("0.00")


def test_tahakkuk_odenecek_kdv_zeros_190_191_391() -> None:
    rows = [
        _Row("190.01.0001", "Devreden KDV", Decimal("1000.00"), Decimal("0.00")),
        _Row("191.01.0020", "İnd. KDV %20", Decimal("2000.00"), Decimal("0.00")),
        _Row("391.01.0020", "Hes. KDV %20", Decimal("0.00"), Decimal("7500.00")),
    ]
    ledger = _Ledger(rows)
    fis = _build_luca_tahakkuk_fis(
        ledger=ledger,
        donem="2026-11",
        all_391_leaves=ledger.leaves("391"),
        mizan_190_leaves=ledger.leaves("190"),
        prev_devir=Decimal("1000.00"),
        is_190_kurus_uyumlu=True,
        kurus_farki_190=Decimal("0.00"),
        kusurat_391_20=Decimal("0.00"),
        sonraki_devreden_kdv=Decimal("0.00"),
        odenecek_kdv=Decimal("4500.00"),
        kdv2_odenmedi=False,
        chart_cfg=_CFG,
    )
    closing = _apply_fis(rows, fis)

    assert closing["190.01.0001"] == Decimal("0.00")
    assert closing["191.01.0020"] == Decimal("0.00")
    assert closing["391.01.0020"] == Decimal("0.00")
    assert closing["360.01"] == Decimal("-4500.00")  # 4500.00 Alacak


def test_tahakkuk_kdv2_odenmedi_keeps_191_109_open() -> None:
    rows = [
        _Row("191.01.0020", "İnd. KDV %20", Decimal("3000.00"), Decimal("0.00")),
        _Row("191.109.0001", "KDV-2 İnd. KDV", Decimal("1200.00"), Decimal("0.00")),
        _Row("391.01.0020", "Hes. KDV %20", Decimal("0.00"), Decimal("5000.00")),
    ]
    ledger = _Ledger(rows)
    fis = _build_luca_tahakkuk_fis(
        ledger=ledger,
        donem="2026-11",
        all_391_leaves=ledger.leaves("391"),
        mizan_190_leaves=[],
        prev_devir=Decimal("0.00"),
        is_190_kurus_uyumlu=True,
        kurus_farki_190=Decimal("0.00"),
        kusurat_391_20=Decimal("0.00"),
        sonraki_devreden_kdv=Decimal("0.00"),
        odenecek_kdv=Decimal("2000.00"),
        kdv2_odenmedi=True,
        chart_cfg=_CFG,
    )
    closing = _apply_fis(rows, fis)

    assert closing["191.01.0020"] == Decimal("0.00")
    assert closing["191.109.0001"] == Decimal("1200.00")  # 7491 SK: kapatılmamalı
    assert closing["391.01.0020"] == Decimal("0.00")
    assert closing["360.01"] == Decimal("-2000.00")


def test_tahakkuk_191_alacak_and_391_borc_reversals_zero_out() -> None:
    """Hem 191 alacak (ters kayıt) hem 391 borç (düzeltme/ters kayıt) varken fiş denk ve tüm 191/391 sıfırlanmalı."""
    for prev_devir, expected_190, expected_360 in (
        (Decimal("1000.00"), Decimal("0.00"), Decimal("-1400.00")),
        (Decimal("5000.00"), Decimal("2600.00"), Decimal("0.00")),
    ):
        rows = [
            _Row("190.01.0001", "Devreden KDV", prev_devir, Decimal("0.00")),
            _Row("191.108.10", "%10 İnd. KDV", Decimal("500.00"), Decimal("100.00")),
            _Row("191.108.20", "%20 İnd. KDV", Decimal("2000.00"), Decimal("300.00")),
            _Row("391.01.10", "%10 Hes. KDV (Düzeltme)", Decimal("200.00"), Decimal("50.00")),
            _Row("391.01.20", "%20 Hes. KDV", Decimal("350.00"), Decimal("5000.00")),
        ]
        mizan = {
            r.code: MizanRow(
                code=r.code,
                name=r.name,
                borc=r.borc,
                alacak=r.alacak,
                borc_bakiye=max(Decimal("0.00"), r.borc - r.alacak),
                alacak_bakiye=max(Decimal("0.00"), r.alacak - r.borc),
            )
            for r in rows
        }
        res = compute_declarations(
            sirket="TEST A.Ş.",
            donem="2026-11",
            prev_devir=prev_devir,
            mizan=mizan,
            muavin=[],
            invoices=[],
            kdv2_odenmedi=False,
            pos_override=None,
            base_warnings=[],
        )
        fis = res["fis_satirlari"]
        assert sum((x[6] for x in fis), Decimal("0.00")) == sum((x[7] for x in fis), Decimal("0.00"))

        assert res["toplam_391_mizan"] == Decimal("4500.00")
        assert res["toplam_hesaplanan_kdv"] == Decimal("4500.00")
        assert res["kdv_10"] == Decimal("-150.00")
        assert res["kdv_20"] == Decimal("4650.00")

        closing = _apply_fis(rows, fis)
        for code, bal in closing.items():
            if code.startswith(("191", "391")):
                assert bal == Decimal("0.00"), f"{code} kapanış bakiyesi sıfır değil: {bal}"

        assert closing["190.01.0001"] == expected_190
        assert closing.get("360.01", Decimal("0.00")) == expected_360
        non_zero = {k: v for k, v in closing.items() if v != Decimal("0.00")}
        assert set(non_zero.keys()) == ({"360.01"} if expected_360 != Decimal("0.00") else {"190.01.0001"})


def test_391_reversal_audit_warnings_and_zero_net_diff() -> None:
    """391 borç ters kaydı olduğunda açıklayıcı satır ve Net Fark: 0,00 TL mutabakat bilgisi üretilmeli."""
    rows = [
        _Row("191.108.01", "%1 İnd. KDV", Decimal("200.00"), Decimal("0.00")),
        _Row("391.01.01", "%1 Hes. KDV", Decimal("150.00"), Decimal("1000.00")),
        _Row("600.01", "Yurtiçi Satışlar", Decimal("0.00"), Decimal("100000.00")),
    ]
    mizan = {
        r.code: MizanRow(
            code=r.code,
            name=r.name,
            borc=r.borc,
            alacak=r.alacak,
            borc_bakiye=max(Decimal("0.00"), r.borc - r.alacak),
            alacak_bakiye=max(Decimal("0.00"), r.alacak - r.borc),
        )
        for r in rows
    }
    inv_out = InvoiceItem(
        direction="GIDEN",
        root_tag="Invoice",
        invoice_id="GID2026000000001",
        uuid="44444444-4444-4444-4444-444444444444",
        issue_date="2026-11-15",
        invoice_type="SATIS",
        currency="TRY",
        exchange_rate=Decimal("1.00"),
        supplier_vkn="1111111111",
        supplier_name="TEST A.Ş.",
        customer_vkn="2222222222",
        customer_name="ALICI LTD.",
        tax_exclusive_try=Decimal("100000.00"),
        kdv_total_try=Decimal("1000.00"),
        withholding_code="",
        withholding_rate=Decimal("0.00"),
        withholding_amount_try=Decimal("0.00"),
        kdv_lines=[TaxLine(Decimal("1.00"), Decimal("100000.00"), Decimal("1000.00"))],
    )
    res = compute_declarations(
        sirket="TEST A.Ş.",
        donem="2026-11",
        prev_devir=Decimal("0.00"),
        mizan=mizan,
        muavin=[],
        invoices=[inv_out],
        kdv2_odenmedi=False,
        pos_override=None,
        base_warnings=[],
    )
    warnings = res["audit_warnings"]

    assert any("391 Ters Kayıt/Düzeltme" in w and "150,00 TL" in w and "391.01.01: 150,00 TL" in w for w in warnings), (
        warnings
    )
    assert any(
        "BİLGİ (391 Tam Mutabakat - Ters Kayıt Dahil)" in w
        and "- 391 Ters Kayıt/Düzeltme (150,00)" in w
        and "[Net Fark: 0,00 TL]" in w
        for w in warnings
    ), warnings
    assert not any(w.startswith("391 XML Mutabakat Farkı") for w in warnings), warnings

    assert any(
        "BİLGİ (%1 Matrah Mutabakatı - 391 ters kayıt/düzeltme kaynaklı)" in w and "[Net Fark: 0,00 TL]" in w
        for w in warnings
    ), warnings
    assert not any(w.startswith("%1 Matrah Farkı") for w in warnings), warnings

    assert any(
        "BİLGİ (600-602 Matrah Mutabakatı - 391 ters kayıt/düzeltme kaynaklı)" in w and "15.000,00 TL" in w
        for w in warnings
    ), warnings
    assert not any(w.startswith("Brüt Satış Mutabakat Farkı") for w in warnings), warnings

    closing = _apply_fis(rows[:2], res["fis_satirlari"])
    assert closing["191.108.01"] == Decimal("0.00")
    assert closing["391.01.01"] == Decimal("0.00")
    assert closing["360.01"] == Decimal("-650.00")


def test_391_reversal_partial_diff_keeps_warning_with_explanation() -> None:
    """391 borç ters kaydı farkı tam açıklamıyorsa uyarı korunmalı ve ters kayıt etkisi belirtilmeli."""
    rows = [
        _Row("391.01.01", "%1 Hes. KDV", Decimal("150.00"), Decimal("1000.00")),
        _Row("600.01", "Yurtiçi Satışlar", Decimal("0.00"), Decimal("105000.00")),
    ]
    mizan = {
        r.code: MizanRow(
            code=r.code,
            name=r.name,
            borc=r.borc,
            alacak=r.alacak,
            borc_bakiye=max(Decimal("0.00"), r.borc - r.alacak),
            alacak_bakiye=max(Decimal("0.00"), r.alacak - r.borc),
        )
        for r in rows
    }
    inv_out = InvoiceItem(
        direction="GIDEN",
        root_tag="Invoice",
        invoice_id="GID2026000000002",
        uuid="55555555-5555-5555-5555-555555555555",
        issue_date="2026-11-15",
        invoice_type="SATIS",
        currency="TRY",
        exchange_rate=Decimal("1.00"),
        supplier_vkn="1111111111",
        supplier_name="TEST A.Ş.",
        customer_vkn="2222222222",
        customer_name="ALICI LTD.",
        tax_exclusive_try=Decimal("105000.00"),
        kdv_total_try=Decimal("1050.00"),
        withholding_code="",
        withholding_rate=Decimal("0.00"),
        withholding_amount_try=Decimal("0.00"),
        kdv_lines=[TaxLine(Decimal("1.00"), Decimal("105000.00"), Decimal("1050.00"))],
    )
    res = compute_declarations(
        sirket="TEST A.Ş.",
        donem="2026-11",
        prev_devir=Decimal("0.00"),
        mizan=mizan,
        muavin=[],
        invoices=[inv_out],
        kdv2_odenmedi=False,
        pos_override=None,
        base_warnings=[],
    )
    warnings = res["audit_warnings"]

    assert any(
        w.startswith("391 XML Mutabakat Farkı") and "- 391 Ters Kayıt/Düzeltme (150,00)" in w for w in warnings
    ), warnings
    assert any(w.startswith("%1 Matrah Farkı") and "391 ters kayıt/düzeltme kaynaklı" in w for w in warnings), warnings
    assert any(
        w.startswith("Brüt Satış Mutabakat Farkı") and "391 ters kayıt/düzeltme kaynaklı" in w for w in warnings
    ), warnings
