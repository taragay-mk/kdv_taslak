from __future__ import annotations

from pathlib import Path

from rich.console import Console

from kdv_taslak.cli import _finalize_luca_kdv_output
from kdv_taslak.models import slugify_name


def test_slugify_name_truncates_to_10_chars_and_appends_vkn_last4() -> None:
    assert slugify_name("ODAK MÜHENDİSLİK A.Ş.", vkn="1234567890") == "ODAK_MUHEN_7890"
    assert slugify_name("AB İNŞAAT LTD. ŞTİ.", vkn="9876543210") == "AB_INSAAT_3210"
    assert slugify_name("A.B.C. TEKNOLOJİ") == "A_B_C_TEKN"
    assert slugify_name("ANADOLU İNŞAAT A.Ş.", vkn="1111110001") != slugify_name(
        "ANADOLU İNŞAAT DIŞ TİC.", vkn="1111110002"
    )
    assert slugify_name("", vkn="1234567890") == "SIRKET_7890"
    assert slugify_name("   ") == "SIRKET"


def test_finalize_luca_kdv_output_renames_with_vkn_slug(tmp_path: Path) -> None:
    old_path = tmp_path / "ORNEK_AS_KDV_Kontrol_2026_11.xlsx"
    old_path.write_bytes(b"dummy")

    _finalize_luca_kdv_output((old_path, "2026_11"), tmp_path, "ORNEK_AS_7890", Console(quiet=True))

    expected = tmp_path / "ORNEK_AS_7890_KDV_Kontrol_2026_11.xlsx"
    assert expected.exists()
    assert not old_path.exists()
