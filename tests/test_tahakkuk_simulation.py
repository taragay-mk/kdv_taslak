"""KDV tahakkuk fişinin 190/191/391 alt hesaplarını kapatma simülasyonu."""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal

from kdv_taslak.engine import _build_luca_tahakkuk_fis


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
