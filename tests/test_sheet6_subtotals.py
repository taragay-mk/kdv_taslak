from decimal import Decimal
from pathlib import Path
from types import SimpleNamespace

import openpyxl

from kdv_taslak.reporters import _append_fark_detay_and_subtotals


def test_sheet6_category_subtotals_use_dynamic_formulas(tmp_path: Path) -> None:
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

    loaded = openpyxl.load_workbook(out_xlsx, data_only=False)
    ws = loaded["6_Mutabakat_ve_Denetim"]
    rows = list(ws.iter_rows(values_only=True))

    headers = [r for r in rows if r[0] == "KATEGORİ ALT TOPLAMLARI"]
    assert len(headers) == 1

    subtotals = {r[0]: (r[1], r[2], r[4]) for r in rows if isinstance(r[0], str) and r[0].startswith("ALT TOPLAM — ")}

    expected_cats = (
        "391 XML DIŞI (Z Raporu / Kantar / Fiş)",
        "391 XML DIŞI (Ters / Virman / Kapanış)",
        "191 UTTS (PS)",
        "191 XML DIŞI (Fiş / Masraf / Gümrük / Dekont)",
        "191 XML DIŞI (Ters / Mahsup / İptal)",
    )
    for c in expected_cats:
        assert subtotals[f"ALT TOPLAM — {c}"] == (
            f'=SUMIF($A$1:$A$6,"{c}",$B$1:$B$6)',
            f'=SUMIF($A$1:$A$6,"{c}",$C$1:$C$6)',
            f'=COUNTIF($A$1:$A$6,"{c}")',
        )
    genel_rows = [r for r in rows if r[0] == "GENEL TOPLAM"]
    assert len(genel_rows) == 1
    assert genel_rows[0][1] == "=SUM(B9:B13)"
    assert genel_rows[0][2] == "=SUM(C9:C13)"
    assert genel_rows[0][4] == "=SUM(E9:E13)"
    assert len(tot_r6) == 7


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

    loaded = openpyxl.load_workbook(out_xlsx, data_only=False)
    ws = loaded["6_Mutabakat_ve_Denetim"]
    sub_rows = [r for r in ws.iter_rows(values_only=True) if isinstance(r[0], str) and r[0].startswith("ALT TOPLAM — ")]

    assert len(sub_rows) == 1
    cat = "191 XML DIŞI (Fiş / Masraf / Gümrük / Dekont)"
    assert sub_rows[0][0] == f"ALT TOPLAM — {cat}"
    assert sub_rows[0][1] == f'=SUMIF($A$1:$A$1,"{cat}",$B$1:$B$1)'
    assert sub_rows[0][2] == f'=SUMIF($A$1:$A$1,"{cat}",$C$1:$C$1)'
    assert sub_rows[0][4] == f'=COUNTIF($A$1:$A$1,"{cat}")'
    genel_rows = [r for r in ws.iter_rows(values_only=True) if r[0] == "GENEL TOPLAM"]
    assert len(genel_rows) == 1
    assert genel_rows[0][1] == "=SUM(B4:B4)"
    assert genel_rows[0][2] == "=SUM(C4:C4)"
    assert genel_rows[0][4] == "=SUM(E4:E4)"
    assert len(tot_r6) == 3
