from __future__ import annotations

import os
import tomllib
from pathlib import Path

MAX_XML_BYTES = 10 * 1024 * 1024
MAX_TOTAL_ZIP_BYTES = 250 * 1024 * 1024
UBL_NS = {
    "cac": "urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2",
    "cbc": "urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2",
}

DEFAULT_CHART_CONFIG: dict = {
    "kdv_20": "391.01.20",
    "kdv_10": "391.01.10",
    "kdv_01": "391.01.01",
    "kdv_tevk": "391.03",
    "kdv_511": "391.511",
    "ind_108_01": "191.108.01",
    "ind_108_10": "191.108.10",
    "ind_108_20": "191.108.20",
    "ind_iade": "191.103",
    "ind_kdv2": "191.109",
    "odenecek_kdv2": "360.02",
    "fis_belge_turu": "MF",
    "fis_evrak_no": "KDV-TAH",
    "fis_odenecek_kdv": ("360.01", "Ödenecek KDV"),
    "fis_kusurat_gelir": ("679.01", "Diğer Olağandışı Gelir ve Kârlar (KDV Yuvarlama)"),
    "fis_kusurat_gider": ("689.01", "Diğer Olağandışı Gider ve Zararlar (KDV Yuvarlama)"),
    "matrah_20_accounts": [],
}


def load_company_config(vkn: str = "", work_dir: Path | None = None) -> dict:
    """Varsayılan TDHP ayarlarını yükler; varsa çalışma klasörü veya
    ~/.config/kdv-taslak/<VKN>.toml profiliyle birleştirir.
    """
    cfg = dict(DEFAULT_CHART_CONFIG)
    candidates: list[Path] = []
    if vkn:
        candidates.append(Path(os.path.expanduser(f"~/.config/kdv-taslak/{vkn}.toml")))
    if work_dir:
        candidates.append(work_dir / "kdv_profil.toml")

    for path in candidates:
        if path.is_file():
            with open(path, "rb") as f:
                data = tomllib.load(f)
            chart_override = data.get("chart", data)
            for k, v in chart_override.items():
                if (
                    k in ("fis_odenecek_kdv", "fis_kusurat_gelir", "fis_kusurat_gider")
                    and isinstance(v, list)
                    and len(v) == 2
                ):
                    cfg[k] = (str(v[0]), str(v[1]))
                else:
                    cfg[k] = v
    return cfg
