from __future__ import annotations

from pathlib import Path

import openpyxl

from kdv_taslak.auto_discover import discover_workspace


def _make_xlsx(path: Path, sheet_title: str, a1_text: str) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_title
    ws["A1"] = a1_text
    wb.save(path)


def test_discover_workspace_by_content_ignoring_filenames(tmp_path: Path) -> None:
    _make_xlsx(tmp_path / "a.xlsx", "MİZAN", "MİZAN")
    _make_xlsx(tmp_path / "b.xlsx", "-", "MUAVİN DEFTER")
    _make_xlsx(tmp_path / "c.xlsx", "YEVMİYE DEFTERİ", "YEVMİYE DEFTERİ")
    _make_xlsx(tmp_path / "odak_KDV_Kontrol_2026_11.xlsx", "KDV_Kontrol", "ODAK")
    (tmp_path / "faturalar.zip").write_bytes(b"PK\x05\x06" + b"\x00" * 18)

    ws = discover_workspace(tmp_path)
    assert ws.mizan == tmp_path / "a.xlsx"
    assert ws.muavin == tmp_path / "b.xlsx"
    assert ws.yevmiye == tmp_path / "c.xlsx"
    assert ws.has_xml is True
