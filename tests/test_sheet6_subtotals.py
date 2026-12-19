from decimal import Decimal
from pathlib import Path
from types import SimpleNamespace

import openpyxl

from kdv_taslak.reporters import _append_fark_detay_and_subtotals


def test_sheet6_category_subtotals_with_openpyxl(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws6 = wb.active
    ws6.title = "6_Mutabakat_ve_Denetim"

    data = {
        "luca_reconcile": SimpleNamespace(
            ps_utts_rows=(SimpleNamespace(grup="191", account_code="191.01.20", amount=Decimal("1500.00")),)
        ),
        "fark_faturalar": [
            (
                "391 XML DIŞI (Z Raporu / Kantar / Fiş)",
                "391.01.01",
                "XML DIŞI",
                "ÖKC Z",
                Decimal("0.00"),
                Decimal("12000.00"),
            ),
            (
                "391 XML DIŞI (Z Raporu / Kantar / Fiş)",
                "391.01.01",
                "XML DIŞI",
                "Kantar",
                Decimal("0.00"),
                Decimal("196.26"),
            ),
            (
                "391 XML DIŞI (Ters / Virman / Kapanış)",
                "391.01.01",
                "XML DIŞI",
                "Güzeller virmanı",
                Decimal("0.00"),
                Decimal("-118811.88"),
            ),
            (
                "191 XML DIŞI (Fiş / Masraf / Gümrük / Dekont)",
                "191.01.20",
                "XML DIŞI",
                "UTTS fişi",
                Decimal("0.00"),
                Decimal("1500.00"),
            ),
            (
                "191 XML DIŞI (Fiş / Masraf / Gümrük / Dekont)",
                "191.01.20",
                "XML DIŞI",
                "Masraf fişi",
                Decimal("0.00"),
                Decimal("250.00"),
            ),
            (
                "191 XML DIŞI (Ters / Mahsup / İptal)",
                "191.01.20",
                "XML DIŞI",
                "Mahsup iptali",
                Decimal("0.00"),
                Decimal("-103530.21"),
            ),
        ],
    }

    tot_r6: list[int] = []
    _append_fark_detay_and_subtotals(ws6, data, tot_r6)

    out_xlsx = tmp_path / "sheet6_subtotals.xlsx"
    wb.save(out_xlsx)

    loaded = openpyxl.load_workbook(out_xlsx)
    ws = loaded["6_Mutabakat_ve_Denetim"]
    rows = list(ws.iter_rows(values_only=True))

    headers = [r for r in rows if r[0] == "KATEGORİ ALT TOPLAMLARI"]
    assert len(headers) == 1

    subtotals = {
        r[0]: (Decimal(str(r[1])), Decimal(str(r[2])), r[4])
        for r in rows
        if isinstance(r[0], str) and r[0].startswith("ALT TOPLAM — ")
    }

    assert subtotals["ALT TOPLAM — 391 XML DIŞI (Z Raporu / Kantar / Fiş)"] == (
        Decimal("0.00"),
        Decimal("12196.26"),
        "2 kayıt",
    )
    assert subtotals["ALT TOPLAM — 391 XML DIŞI (Ters / Virman / Kapanış)"] == (
        Decimal("0.00"),
        Decimal("-118811.88"),
        "1 kayıt",
    )
    assert subtotals["ALT TOPLAM — 191 UTTS (PS)"] == (
        Decimal("0.00"),
        Decimal("1500.00"),
        "1 kayıt",
    )
    assert subtotals["ALT TOPLAM — 191 XML DIŞI (Fiş / Masraf / Gümrük / Dekont)"] == (
        Decimal("0.00"),
        Decimal("250.00"),
        "1 kayıt",
    )
    assert subtotals["ALT TOPLAM — 191 XML DIŞI (Ters / Mahsup / İptal)"] == (
        Decimal("0.00"),
        Decimal("-103530.21"),
        "1 kayıt",
    )
    assert len(tot_r6) == 6  # 1 başlık + 5 alt toplam satırı


def test_sheet6_subtotals_omits_empty_categories(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws6 = wb.active
    ws6.title = "6_Mutabakat_ve_Denetim"

    data = {
        "luca_reconcile": None,
        "fark_faturalar": [
            (
                "191 XML DIŞI (Fiş / Masraf / Gümrük / Dekont)",
                "191.01.20",
                "XML DIŞI",
                "Dekont",
                Decimal("100.00"),
                Decimal("20.00"),
            ),
        ],
    }

    tot_r6: list[int] = []
    _append_fark_detay_and_subtotals(ws6, data, tot_r6)

    out_xlsx = tmp_path / "sheet6_single.xlsx"
    wb.save(out_xlsx)

    loaded = openpyxl.load_workbook(out_xlsx)
    ws = loaded["6_Mutabakat_ve_Denetim"]
    sub_labels = [
        r[0] for r in ws.iter_rows(values_only=True) if isinstance(r[0], str) and r[0].startswith("ALT TOPLAM — ")
    ]

    assert sub_labels == ["ALT TOPLAM — 191 XML DIŞI (Fiş / Masraf / Gümrük / Dekont)"]
    assert len(tot_r6) == 2  # 1 başlık + 1 alt toplam satırı
