from __future__ import annotations

import warnings
from dataclasses import dataclass
from pathlib import Path

import openpyxl

_SKIP_TOKENS = ("_kdv_", "kdv1", "kdv2", "kdv_kontrol", "taslak", "mutabakat")


@dataclass(slots=True)
class WorkspaceFiles:
    mizan: Path | None = None
    muavin: Path | None = None
    yevmiye: Path | None = None
    has_xml: bool = False


def _classify_xlsx(path: Path) -> str | None:
    """Luca .xlsx dosyasını başlık/sekme içeriğinden sınıflandırır (read_only=False)."""
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb.active
        title = (ws.title or "").upper()
        a1 = str(ws.cell(1, 1).value or "").upper()
        wb.close()
    except Exception:
        return None

    if "KDV_KONTROL" in title or "ÖZET" in title:
        return None
    if "MİZAN" in title or "MIZAN" in title or "MİZAN" in a1 or "MIZAN" in a1:
        return "mizan"
    if "YEVMİYE" in title or "YEVMIYE" in title or "YEVMİYE" in a1 or "YEVMIYE" in a1:
        return "yevmiye"
    if "MUAVİN" in title or "MUAVIN" in title or "MUAVİN" in a1 or "MUAVIN" in a1:
        return "muavin"
    return None


def discover_workspace(directory: Path) -> WorkspaceFiles:
    """Klasördeki Mizan, Muavin, Yevmiye Defteri ve XML/ZIP dosyalarını otomatik tespit eder."""
    found = WorkspaceFiles(
        has_xml=bool(list(directory.glob("*.xml")) or list(directory.glob("*.zip"))),
    )
    for xlsx in sorted(directory.glob("*.xlsx")):
        low = xlsx.name.lower()
        if any(tok in low for tok in _SKIP_TOKENS):
            continue
        kind = _classify_xlsx(xlsx)
        if kind == "mizan" and found.mizan is None:
            found.mizan = xlsx
        elif kind == "yevmiye" and found.yevmiye is None:
            found.yevmiye = xlsx
        elif kind == "muavin" and found.muavin is None:
            found.muavin = xlsx
    return found
