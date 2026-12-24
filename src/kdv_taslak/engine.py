from __future__ import annotations

import re
from decimal import ROUND_HALF_UP, Decimal

from .config import DEFAULT_CHART_CONFIG
from .date_audit import build_date_audit_rows
from .models import (
    InvoiceItem,
    MizanRow,
    MuavinRow,
    fmt_tr,
    format_company_with_vkn,
    kdv2_satici_sort_key,
    month_end_date_tr,
    tr_lower,
)

_ATIK_KEYWORDS = (
    "araç satış",
    "arac satis",
    "otomobil",
    "çekici",
    "cekici",
    "dorse",
    "forklift",
    "demirbaş",
    "demirbas",
    "sabit kıymet",
    "sabit kiymet",
    "atik",
)
_STD_RATES = (Decimal("1.00"), Decimal("10.00"), Decimal("20.00"))


class MizanLedger:
    """Mizan hesap ağacı üzerinde yaprak hesap ve bakiye sorgulama yardımcısı."""

    def __init__(self, mizan: dict[str, MizanRow]):
        self.mizan = mizan

    def leaves(self, prefix: str) -> list[MizanRow]:
        matching = [k for k in self.mizan if k == prefix or k.startswith(prefix + ".")]
        leaf_codes = [k for k in matching if not any(other.startswith(k + ".") for other in matching)]
        return [self.mizan[k] for k in sorted(leaf_codes)]

    def sum_prefix(self, prefix: str, side: str = "alacak") -> Decimal:
        total = Decimal("0.00")
        for row in self.leaves(prefix):
            if side == "alacak":
                total += row.alacak - row.borc
            elif side == "borc":
                total += row.borc - row.alacak
            elif side == "raw_borc":
                total += row.borc
            elif side == "raw_alacak":
                total += row.alacak
        return total.quantize(Decimal("0.01"))


def _auto_detect_391_prefixes(ledger: MizanLedger, chart_cfg: dict) -> dict[str, list[str]]:
    """Şirket bağımsız TDHP 391 alt hesap keşfi: config kodlarını veya hesap adındaki ipuçlarını kullanır."""
    groups = {
        "kdv_20": [chart_cfg["kdv_20"]],
        "kdv_10": [chart_cfg["kdv_10"]],
        "kdv_01": [chart_cfg["kdv_01"]],
        "kdv_tevk": [chart_cfg["kdv_tevk"]],
        "kdv_511": [chart_cfg["kdv_511"]],
    }
    known_prefixes = tuple(p for lst in groups.values() for p in lst)
    unmapped: list[MizanRow] = []

    for r in ledger.leaves("391"):
        if any(r.code == p or r.code.startswith(p + ".") for p in known_prefixes):
            continue
        if re.match(r"^391\.5\d{2}(?:\.|$)", r.code):
            continue
        if r.alacak == Decimal("0.00") and r.borc == Decimal("0.00"):
            continue

        n_low = tr_lower(r.name)
        if "tevkif" in n_low:
            groups["kdv_tevk"].append(r.code)
        elif re.search(r"%\s*20\b", n_low):
            groups["kdv_20"].append(r.code)
        elif re.search(r"%\s*10\b", n_low):
            groups["kdv_10"].append(r.code)
        elif re.search(r"%\s*0?1\b", n_low):
            groups["kdv_01"].append(r.code)
        else:
            unmapped.append(r)

    if unmapped:
        codes_str = ", ".join(f"{r.code} ({r.name}: {fmt_tr(r.alacak - r.borc)})" for r in unmapped)
        raise RuntimeError(f"Mizanda sınıflandırılamayan 391 alt hesapları tespit edildi: {codes_str}.")
    return groups


def _compute_kdv2(
    ledger: MizanLedger,
    invoices: list[InvoiceItem],
    donem: str,
    chart_cfg: dict,
    audit_warnings: list[str],
) -> tuple[list[InvoiceItem], Decimal, Decimal]:
    saticilar = sorted(
        (
            inv
            for inv in invoices
            if inv.direction == "GELEN"
            and inv.issue_date.startswith(donem)
            and inv.withholding_amount_try > Decimal("0.00")
            and inv.invoice_type not in ("IADE", "TEVKIFATIADE")
            and inv.root_tag != "CreditNote"
        ),
        key=kdv2_satici_sort_key,
    )
    matrah_xml = sum((i.tax_exclusive_try for i in saticilar), Decimal("0.00"))
    vergi_xml = sum((i.withholding_amount_try for i in saticilar), Decimal("0.00"))
    mizan_360 = ledger.sum_prefix(chart_cfg["odenecek_kdv2"], "alacak")

    if mizan_360 > 0 and abs(mizan_360 - vergi_xml) > Decimal("0.05"):
        audit_warnings.append(
            f"KDV-2 Mutabakat Farkı: Cari dönem XML tevkifat ({fmt_tr(vergi_xml)}) "
            f"!= Mizan 360.02 ({fmt_tr(mizan_360)})."
        )
    odenecek = mizan_360 if mizan_360 > 0 else vergi_xml
    return saticilar, matrah_xml, odenecek


def _classify_outgoing_invoices(
    invoices: list[InvoiceItem], audit_warnings: list[str]
) -> tuple[list[InvoiceItem], Decimal, Decimal]:
    giden_iadeler = [
        inv
        for inv in invoices
        if inv.direction == "GIDEN" and (inv.invoice_type in ("IADE", "TEVKIFATIADE") or inv.root_tag == "CreditNote")
    ]
    giden_iade_matrah = sum((i.tax_exclusive_try for i in giden_iadeler), Decimal("0.00"))
    if giden_iadeler:
        giden_iade_kdv = sum((i.kdv_total_try for i in giden_iadeler), Decimal("0.00"))
        audit_warnings.append(
            f"DİKKAT (Olası 504 Alış İadesi): {len(giden_iadeler)} adet giden İADE faturası tespit edildi "
            f"(Matrah: {fmt_tr(giden_iade_matrah)} TL | KDV: {fmt_tr(giden_iade_kdv)} TL) — 504 satırını kontrol edin."
        )

    special_types = [
        inv
        for inv in invoices
        if inv.direction == "GIDEN" and inv.invoice_type in ("IHRACKAYITLI", "OZELMATRAH", "SGK")
    ]
    if special_types:
        types_str = ", ".join(sorted({i.invoice_type for i in special_types}))
        audit_warnings.append(
            f"DİKKAT: {len(special_types)} adet özel tipli fatura ({types_str}) normal satışlardan ayrıldı."
        )

    giden_normal = [
        inv
        for inv in invoices
        if inv.direction == "GIDEN"
        and inv.invoice_type not in ("IADE", "TEVKIFATIADE", "IHRACKAYITLI", "OZELMATRAH", "SGK")
        and inv.root_tag != "CreditNote"
    ]
    atik_matrah = Decimal("0.00")
    for inv in giden_normal:
        item_names = getattr(inv, "item_names", "")
        if any(kw in tr_lower(item_names) for kw in _ATIK_KEYWORDS):
            atik_matrah += inv.tax_exclusive_try
            audit_warnings.append(
                f"DİKKAT (Olası 503 ATİK Satışı): {inv.issue_date} | {inv.invoice_id} | "
                f"Matrah: {fmt_tr(inv.tax_exclusive_try)} TL | KDV: {fmt_tr(inv.kdv_total_try)} TL | "
                f"Kalem: {item_names[:50]}"
            )
    return giden_normal, giden_iade_matrah, atik_matrah


def _compute_tevkifat_groups(
    giden_normal: list[InvoiceItem], kdv_tevk_satici: Decimal, audit_warnings: list[str]
) -> tuple[dict[str, dict[str, Decimal]], list[InvoiceItem], Decimal]:
    tevkifat_gruplari: dict[str, dict[str, Decimal]] = {}
    kdv1_tevk = [inv for inv in giden_normal if inv.withholding_amount_try > Decimal("0.00")]
    if not kdv1_tevk:
        if kdv_tevk_satici > 0:
            raise RuntimeError(
                "Mizanda 391.03 bakiyesi var ancak giden XML faturalarda kısmi tevkifatlı fatura bulunamadı."
            )
        return tevkifat_gruplari, kdv1_tevk, Decimal("0.00")

    for inv in kdv1_tevk:
        if not inv.withholding_code:
            raise RuntimeError(f"Giden tevkifatlı faturada ({inv.invoice_id}) tevkifat kodu boş!")
        grp = tevkifat_gruplari.setdefault(
            inv.withholding_code,
            {"matrah": Decimal("0.00"), "satici_kdv": Decimal("0.00"), "alici_tevk": Decimal("0.00")},
        )
        grp["matrah"] += inv.tax_exclusive_try
        grp["satici_kdv"] += inv.kdv_total_try - inv.withholding_amount_try
        grp["alici_tevk"] += inv.withholding_amount_try

    tevk_matrah = sum((v["matrah"] for v in tevkifat_gruplari.values()), Decimal("0.00"))
    satici_kdv_xml = sum((v["satici_kdv"] for v in tevkifat_gruplari.values()), Decimal("0.00"))
    if kdv_tevk_satici > 0 and abs(kdv_tevk_satici - satici_kdv_xml) > Decimal("1.00"):
        audit_warnings.append(
            f"Tevkifat KDV Farkı: Mizan 391.03 ({fmt_tr(kdv_tevk_satici)}) != XML ({fmt_tr(satici_kdv_xml)})"
        )
    return tevkifat_gruplari, kdv1_tevk, tevk_matrah


def _compute_istisna_groups(giden_normal: list[InvoiceItem]) -> tuple[dict[str, Decimal], list[tuple], Decimal]:
    istisna_gruplari: dict[str, Decimal] = {}
    istisna_faturalar: list[tuple] = []
    for inv in giden_normal:
        if inv.withholding_amount_try > Decimal("0.00"):
            continue
        exempt_lines = [kl for kl in inv.kdv_lines if kl.exemption_code]
        if exempt_lines:
            for kl in exempt_lines:
                istisna_gruplari[kl.exemption_code] = (
                    istisna_gruplari.get(kl.exemption_code, Decimal("0.00")) + kl.taxable_amount_try
                )
                istisna_faturalar.append(
                    (
                        kl.exemption_code,
                        inv.customer_vkn,
                        inv.customer_name,
                        inv.issue_date,
                        inv.invoice_id,
                        inv.currency,
                        inv.exchange_rate,
                        kl.taxable_amount_try,
                    )
                )
        elif inv.invoice_type == "ISTISNA":
            raise RuntimeError(f"ISTISNA tipindeki faturada ({inv.invoice_id}) TaxExemptionReasonCode eksik!")
    return istisna_gruplari, istisna_faturalar, sum(istisna_gruplari.values(), Decimal("0.00"))


def _append_rate_matrah_warning(
    label: str,
    rate_val: Decimal,
    xml_m: Decimal,
    mizan_m: Decimal,
    ters_kdv: Decimal,
    audit_warnings: list[str],
) -> None:
    if abs(xml_m - mizan_m) <= Decimal("1.00"):
        return
    if ters_kdv > Decimal("0.00"):
        ters_m = (ters_kdv / (rate_val / Decimal("100"))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        net_f = (xml_m - ters_m - mizan_m).quantize(Decimal("0.01"))
        if abs(net_f) <= Decimal("1.00"):
            audit_warnings.append(
                f"BİLGİ ({label} Matrah Mutabakatı - 391 ters kayıt/düzeltme kaynaklı): "
                f"Giden XML + Z Raporu ({fmt_tr(xml_m)}) - Ters Kayıt Matrah Karşılığı ({fmt_tr(ters_m)}) "
                f"= 391 Mizan Türetilen ({fmt_tr(mizan_m)}) [Net Fark: {fmt_tr(net_f)} TL]"
            )
            return
        audit_warnings.append(
            f"{label} Matrah Farkı: Giden XML + Z Raporu ({fmt_tr(xml_m)}) "
            f"!= 391 Mizan Türetilen ({fmt_tr(mizan_m)}) "
            f"(391 ters kayıt/düzeltme kaynaklı kısmi etki: -{fmt_tr(ters_m)} TL matrah)"
        )
        return
    audit_warnings.append(
        f"{label} Matrah Farkı: Giden XML + Z Raporu ({fmt_tr(xml_m)}) != 391 Mizan Türetilen ({fmt_tr(mizan_m)})"
    )


def _compute_rate_matrah_and_z_check(
    ledger: MizanLedger,
    muavin: list[MuavinRow],
    giden_normal: list[InvoiceItem],
    kdv_01: Decimal,
    kdv_10: Decimal,
    kdv_20: Decimal,
    chart_cfg: dict,
    audit_warnings: list[str],
    ters_kdv_by_rate: dict[Decimal, Decimal] | None = None,
) -> tuple[Decimal, Decimal, Decimal, Decimal, Decimal, Decimal]:
    matrah_01 = (
        (kdv_01 / Decimal("0.01")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP) if kdv_01 > 0 else Decimal("0.00")
    )
    matrah_10 = (
        (kdv_10 / Decimal("0.10")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP) if kdv_10 > 0 else Decimal("0.00")
    )
    m20_direct = sum(
        (ledger.sum_prefix(ac, "alacak") for ac in chart_cfg.get("matrah_20_accounts", [])), Decimal("0.00")
    ).quantize(Decimal("0.01"))
    if m20_direct > Decimal("0.00"):
        matrah_20 = m20_direct
        kdv_20_final = (matrah_20 * Decimal("0.20")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        kusurat_391_20 = (kdv_20_final - kdv_20).quantize(Decimal("0.01"))
    else:
        matrah_20 = (
            (kdv_20 / Decimal("0.20")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            if kdv_20 > 0
            else Decimal("0.00")
        )
        kdv_20_final = kdv_20
        kusurat_391_20 = Decimal("0.00")

    xml_matrah_by_rate = {r: Decimal("0.00") for r in _STD_RATES}
    for inv in giden_normal:
        if inv.withholding_amount_try > Decimal("0.00"):
            continue
        for kl in inv.kdv_lines:
            if not kl.exemption_code and kl.rate in xml_matrah_by_rate:
                xml_matrah_by_rate[kl.rate] += kl.taxable_amount_try

    z_kdv_by_rate = {r: Decimal("0.00") for r in _STD_RATES}
    for r in muavin:
        if not (r.account_code.startswith("391") and r.is_non_xml_doc) or r.amount <= Decimal("0.00"):
            continue
        if r.account_code.startswith(chart_cfg["kdv_01"]):
            z_kdv_by_rate[Decimal("1.00")] += r.amount
        elif r.account_code.startswith(chart_cfg["kdv_10"]):
            z_kdv_by_rate[Decimal("10.00")] += r.amount
        else:
            z_kdv_by_rate[Decimal("20.00")] += r.amount

    ters_map = ters_kdv_by_rate or {}
    for rate_val, mizan_m, label in (
        (Decimal("1.00"), matrah_01, "%1"),
        (Decimal("10.00"), matrah_10, "%10"),
        (Decimal("20.00"), matrah_20, "%20"),
    ):
        z_kdv = z_kdv_by_rate[rate_val]
        z_m = (
            (z_kdv / (rate_val / Decimal("100"))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            if z_kdv != 0
            else Decimal("0.00")
        )
        xml_m = xml_matrah_by_rate[rate_val] + z_m
        _append_rate_matrah_warning(
            label, rate_val, xml_m, mizan_m, ters_map.get(rate_val, Decimal("0.00")), audit_warnings
        )
    return matrah_01, matrah_10, matrah_20, kdv_20_final, kusurat_391_20, sum(z_kdv_by_rate.values(), Decimal("0.00"))


def _compute_500_groups(ledger: MizanLedger, all_391_leaves: list[MizanRow]) -> dict[str, dict[str, Decimal]]:
    diger_500: dict[str, dict[str, Decimal]] = {}
    for r in all_391_leaves:
        m_500 = re.match(r"^391\.(5\d{2})(?:\.|$)", r.code)
        if not m_500:
            continue
        net_kdv_500 = (r.alacak - r.borc).quantize(Decimal("0.01"))
        if net_kdv_500 == Decimal("0.00"):
            continue
        kod_500 = m_500.group(1)
        grp5 = diger_500.setdefault(
            kod_500,
            {
                "matrah": (
                    ledger.sum_prefix(f"679.{kod_500}", "alacak") + ledger.sum_prefix(f"600.{kod_500}", "alacak")
                ).quantize(Decimal("0.01")),
                "kdv": Decimal("0.00"),
            },
        )
        grp5["kdv"] += net_kdv_500
    return diger_500


def _compute_kdv1_output(
    ledger: MizanLedger,
    muavin: list[MuavinRow],
    invoices: list[InvoiceItem],
    chart_cfg: dict,
    audit_warnings: list[str],
) -> dict:
    groups_391 = _auto_detect_391_prefixes(ledger, chart_cfg)
    all_391_leaves = ledger.leaves("391")

    def sum_391_group(key: str) -> Decimal:
        return sum((ledger.sum_prefix(p, "alacak") for p in dict.fromkeys(groups_391[key])), Decimal("0.00")).quantize(
            Decimal("0.01")
        )

    kdv_20_raw = sum_391_group("kdv_20")
    kdv_10 = sum_391_group("kdv_10")
    kdv_tevk_satici = sum_391_group("kdv_tevk")
    kdv_01 = sum_391_group("kdv_01")
    toplam_391_mizan = ledger.sum_prefix("391", "alacak")

    ters_391_rows = [r for r in all_391_leaves if r.borc > Decimal("0.00")]
    ters_391_borc = sum((r.borc for r in ters_391_rows), Decimal("0.00")).quantize(Decimal("0.01"))
    ters_kdv_by_rate = {
        Decimal("1.00"): sum(
            (ledger.sum_prefix(p, "raw_borc") for p in dict.fromkeys(groups_391["kdv_01"])), Decimal("0.00")
        ).quantize(Decimal("0.01")),
        Decimal("10.00"): sum(
            (ledger.sum_prefix(p, "raw_borc") for p in dict.fromkeys(groups_391["kdv_10"])), Decimal("0.00")
        ).quantize(Decimal("0.01")),
        Decimal("20.00"): sum(
            (ledger.sum_prefix(p, "raw_borc") for p in dict.fromkeys(groups_391["kdv_20"])), Decimal("0.00")
        ).quantize(Decimal("0.01")),
    }
    ters_matrah_toplam = sum(
        (
            (ters_kdv_by_rate[r] / (r / Decimal("100"))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            for r in _STD_RATES
            if ters_kdv_by_rate[r] > Decimal("0.00")
        ),
        Decimal("0.00"),
    ).quantize(Decimal("0.01"))

    giden_normal, giden_iade_matrah, atik_matrah = _classify_outgoing_invoices(invoices, audit_warnings)
    tevkifat_gruplari, kdv1_tevk, tevk_matrah = _compute_tevkifat_groups(giden_normal, kdv_tevk_satici, audit_warnings)
    istisna_gruplari, istisna_faturalar, toplam_istisna_matrah = _compute_istisna_groups(giden_normal)
    matrah_01, matrah_10, matrah_20, kdv_20, kusurat_391_20, z_raporu_391_kdv = _compute_rate_matrah_and_z_check(
        ledger, muavin, giden_normal, kdv_01, kdv_10, kdv_20_raw, chart_cfg, audit_warnings, ters_kdv_by_rate
    )

    net_satis_mizan = (
        ledger.sum_prefix("600", "alacak")
        + ledger.sum_prefix("601", "alacak")
        + ledger.sum_prefix("602", "alacak")
        - ledger.sum_prefix("611", "borc")
        - ledger.sum_prefix("612", "borc")
    )
    toplam_matrah_1100 = matrah_01 + matrah_10 + matrah_20 + tevk_matrah
    hesaplanan_toplam_matrah = toplam_matrah_1100 + toplam_istisna_matrah
    matrah_mizan_farki = (net_satis_mizan - hesaplanan_toplam_matrah).quantize(Decimal("0.01"))
    if abs(matrah_mizan_farki) > Decimal("2.00"):
        aciklanan = atik_matrah + giden_iade_matrah
        if ters_matrah_toplam > Decimal("0.00") and abs(matrah_mizan_farki - ters_matrah_toplam) <= Decimal("2.00"):
            audit_warnings.append(
                f"BİLGİ (600-602 Matrah Mutabakatı - 391 ters kayıt/düzeltme kaynaklı): "
                f"Brüt Satış ({fmt_tr(net_satis_mizan)}) ile Beyanname Matrahı "
                f"({fmt_tr(hesaplanan_toplam_matrah)}) arasındaki {fmt_tr(abs(matrah_mizan_farki))} TL fark "
                f"391 ters kayıt/düzeltme kaynaklıdır."
            )
        elif aciklanan > Decimal("0.00") and abs(abs(matrah_mizan_farki) - aciklanan) <= Decimal("2.00"):
            audit_warnings.append(
                f"BİLGİ (600-602 Matrah Mutabakatı): Brüt Satış ({fmt_tr(net_satis_mizan)}) ile "
                f"Beyanname Matrahı ({fmt_tr(hesaplanan_toplam_matrah)}) arasındaki "
                f"{fmt_tr(abs(matrah_mizan_farki))} TL fark ATİK/Alış İadesi satışlarından kaynaklanmaktadır."
            )
        elif (
            aciklanan > Decimal("0.00")
            and ters_matrah_toplam > Decimal("0.00")
            and abs(abs(matrah_mizan_farki - ters_matrah_toplam) - aciklanan) <= Decimal("2.00")
        ):
            audit_warnings.append(
                f"BİLGİ (600-602 Matrah Mutabakatı - 391 ters kayıt/düzeltme kaynaklı): "
                f"Brüt Satış ({fmt_tr(net_satis_mizan)}) ile Beyanname Matrahı "
                f"({fmt_tr(hesaplanan_toplam_matrah)}) arasındaki {fmt_tr(abs(matrah_mizan_farki))} TL fark "
                f"ATİK/Alış İadesi ve 391 ters kayıt/düzeltme kaynaklıdır."
            )
        else:
            ters_note = (
                f" — 391 ters kayıt/düzeltme kaynaklı kısmi etki: {fmt_tr(ters_matrah_toplam)} TL"
                if ters_matrah_toplam > Decimal("0.00")
                else " — ATİK satışı veya 600 dışı hesapları kontrol edin"
            )
            audit_warnings.append(
                f"Brüt Satış Mutabakat Farkı: Mizan (600-602: {fmt_tr(net_satis_mizan)}) != "
                f"Beyanname Matrah Toplamı ({fmt_tr(hesaplanan_toplam_matrah)}) "
                f"(Fark: {fmt_tr(matrah_mizan_farki)} TL{ters_note})"
            )

    diger_500 = _compute_500_groups(ledger, all_391_leaves)
    toplam_500_kdv = sum((v["kdv"] for v in diger_500.values()), Decimal("0.00"))
    toplam_hesaplanan_kdv = kdv_01 + kdv_10 + kdv_20 + kdv_tevk_satici + toplam_500_kdv

    xml_giden_kdv = sum((i.kdv_total_try - i.withholding_amount_try for i in giden_normal), Decimal("0.00"))
    net_391_fark = (toplam_391_mizan - xml_giden_kdv - z_raporu_391_kdv).quantize(Decimal("0.01"))
    if ters_391_borc > Decimal("0.00"):
        detay_391 = ", ".join(f"{r.code}: {fmt_tr(r.borc)} TL" for r in ters_391_rows)
        audit_warnings.append(
            f"BİLGİ (391 Ters Kayıt/Düzeltme): Bu ay 391 hesaplarında toplam {fmt_tr(ters_391_borc)} TL "
            f"ters kayıt/düzeltme (borç) mevcut ({detay_391})."
        )
        net_391_fark_ters = (toplam_391_mizan - (xml_giden_kdv + z_raporu_391_kdv - ters_391_borc)).quantize(
            Decimal("0.01")
        )
        if abs(net_391_fark_ters) <= Decimal("1.00"):
            audit_warnings.append(
                f"BİLGİ (391 Tam Mutabakat - Ters Kayıt Dahil): Giden XML ({fmt_tr(xml_giden_kdv)}) + "
                f"Z Raporu/Fiş ({fmt_tr(z_raporu_391_kdv)}) - 391 Ters Kayıt/Düzeltme ({fmt_tr(ters_391_borc)}) "
                f"= Mizan 391 ({fmt_tr(toplam_391_mizan)}) [Net Fark: {fmt_tr(net_391_fark_ters)} TL]"
            )
        elif abs(net_391_fark) <= Decimal("1.00"):
            audit_warnings.append(
                f"BİLGİ (391 Tam Mutabakat): Giden XML ({fmt_tr(xml_giden_kdv)}) + ÖKC Z Raporu/Kantar "
                f"({fmt_tr(z_raporu_391_kdv)}) = Mizan 391 ({fmt_tr(toplam_391_mizan)}) "
                f"[Net Fark: {fmt_tr(net_391_fark)} TL]"
            )
        else:
            audit_warnings.append(
                f"391 XML Mutabakat Farkı: Giden XML ({fmt_tr(xml_giden_kdv)}) + Z Raporu/Fiş "
                f"({fmt_tr(z_raporu_391_kdv)}) - 391 Ters Kayıt/Düzeltme ({fmt_tr(ters_391_borc)}) "
                f"!= Mizan 391 ({fmt_tr(toplam_391_mizan)}) | Net Fark: {fmt_tr(net_391_fark_ters)}"
            )
    elif abs(net_391_fark) > Decimal("1.00"):
        audit_warnings.append(
            f"391 XML Mutabakat Farkı: Giden XML ({fmt_tr(xml_giden_kdv)}) + Z Raporu/Fiş "
            f"({fmt_tr(z_raporu_391_kdv)}) != Mizan 391 ({fmt_tr(toplam_391_mizan)}) | Net Fark: {fmt_tr(net_391_fark)}"
        )
    elif z_raporu_391_kdv > Decimal("0.00"):
        audit_warnings.append(
            f"BİLGİ (391 Tam Mutabakat): Giden XML ({fmt_tr(xml_giden_kdv)}) + ÖKC Z Raporu/Kantar "
            f"({fmt_tr(z_raporu_391_kdv)}) = Mizan 391 ({fmt_tr(toplam_391_mizan)}) "
            f"[Net Fark: {fmt_tr(net_391_fark)} TL]"
        )

    return {
        "all_391_leaves": all_391_leaves,
        "giden_normal_ve_istisna": giden_normal,
        "matrah_01": matrah_01,
        "kdv_01": kdv_01,
        "matrah_10": matrah_10,
        "kdv_10": kdv_10,
        "matrah_20": matrah_20,
        "kdv_20": kdv_20,
        "kusurat_391_20": kusurat_391_20,
        "tevk_matrah": tevk_matrah,
        "kdv_tevk_satici": kdv_tevk_satici,
        "tevkifat_gruplari": tevkifat_gruplari,
        "kdv1_tevk_faturalar": kdv1_tevk,
        "istisna_gruplari": istisna_gruplari,
        "istisna_faturalar": istisna_faturalar,
        "toplam_istisna_matrah": toplam_istisna_matrah,
        "toplam_matrah_1100": toplam_matrah_1100,
        "diger_500_gruplari": diger_500,
        "matrah_511": diger_500.get("511", {}).get("matrah", Decimal("0.00")),
        "kdv_511": diger_500.get("511", {}).get("kdv", Decimal("0.00")),
        "toplam_hesaplanan_kdv": toplam_hesaplanan_kdv,
        "net_satis_mizan": net_satis_mizan,
        "hesaplanan_toplam_matrah": hesaplanan_toplam_matrah,
        "matrah_mizan_farki": matrah_mizan_farki,
        "xml_giden_kdv": xml_giden_kdv,
        "z_raporu_391_kdv": z_raporu_391_kdv,
        "toplam_391_mizan": toplam_391_mizan,
    }


def _aggregate_muavin_by_doc(rows: list[MuavinRow]) -> dict[str, Decimal]:
    totals: dict[str, Decimal] = {}
    for r in rows:
        totals[r.doc_no] = totals.get(r.doc_no, Decimal("0.00")) + r.amount
    return totals


def _group_invoices_by_id(invoices: list[InvoiceItem], party_attr: str) -> dict[str, dict]:
    grouped: dict[str, dict] = {}
    for inv in invoices:
        net_kdv = (inv.kdv_total_try - inv.withholding_amount_try).quantize(Decimal("0.01"))
        if net_kdv <= Decimal("0.00"):
            continue
        rate = next(
            (kl.rate for kl in inv.kdv_lines if not kl.exemption_code and kl.rate in _STD_RATES), Decimal("20.00")
        )
        entry = grouped.setdefault(
            inv.invoice_id,
            {
                "date": inv.issue_date,
                "party": getattr(inv, party_attr) or "-",
                "matrah": Decimal("0.00"),
                "kdv": Decimal("0.00"),
                "rate": rate,
            },
        )
        entry["matrah"] += inv.tax_exclusive_try
        entry["kdv"] += net_kdv
    return grouped


def _check_grouped_doc_against_muavin(
    doc_id: str,
    info: dict,
    muavin_by_doc: dict[str, Decimal],
    missing_label: str,
    diff_label: str,
    allow_binek_kkeg: bool,
    farklar: list[tuple],
) -> tuple[Decimal, Decimal]:
    net_kdv = info["kdv"].quantize(Decimal("0.01"))
    if doc_id not in muavin_by_doc:
        farklar.append((missing_label, info["date"], doc_id, info["party"], info["matrah"], net_kdv))
        return net_kdv, Decimal("0.00")

    m_amt = muavin_by_doc[doc_id].quantize(Decimal("0.01"))
    diff = (net_kdv - m_amt).quantize(Decimal("0.01"))
    if abs(diff) <= Decimal("0.05"):
        return Decimal("0.00"), Decimal("0.00")

    if allow_binek_kkeg:
        expected_70 = (net_kdv * Decimal("0.70")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        if abs(m_amt - expected_70) <= Decimal("0.05"):
            detail = f"{info['party']} | XML: {fmt_tr(net_kdv)} -> Muavin %70: {fmt_tr(m_amt)}"
            farklar.append(("191 BİNEK ARAÇ %30 KKEG (Yasal)", info["date"], doc_id, detail, info["matrah"], diff))
            return Decimal("0.00"), diff

    detail = f"{info['party']} | XML: {fmt_tr(net_kdv)} vs Muavin: {fmt_tr(m_amt)}"
    farklar.append((diff_label, info["date"], doc_id, detail, info["matrah"], diff))
    return diff, Decimal("0.00")


def _reconcile_391_side(
    muavin: list[MuavinRow], giden_normal: list[InvoiceItem]
) -> tuple[list[tuple], Decimal, Decimal, bool]:
    rows_391 = [r for r in muavin if r.account_code.startswith("391")]
    faturali = [r for r in rows_391 if r.doc_no]
    muavin_by_doc = _aggregate_muavin_by_doc(faturali)
    grouped_xml = _group_invoices_by_id(giden_normal, "customer_name")
    farklar: list[tuple] = []
    xml_fark = Decimal("0.00")

    if rows_391:
        for doc_id, info in grouped_xml.items():
            d_amt, _ = _check_grouped_doc_against_muavin(
                doc_id,
                info,
                muavin_by_doc,
                "GİDEN XML (391 Muavinde Yok)",
                "391 TUTAR FARKI (XML != Muavin)",
                False,
                farklar,
            )
            xml_fark += d_amt
    for r in faturali:
        if r.doc_no not in grouped_xml and r.amount > Decimal("0.00"):
            xml_fark -= r.amount
            farklar.append(
                ("391 MUAVİN (Giden XML Paketinde Yok)", r.account_code, r.doc_no, r.desc, Decimal("0.00"), r.amount)
            )

    xml_disi = Decimal("0.00")
    for r in rows_391:
        if not r.doc_no:
            if r.amount > Decimal("0.00"):
                xml_disi += r.amount
                farklar.append(
                    (
                        "391 XML DIŞI (Z Raporu / Kantar / Fiş)",
                        r.account_code,
                        "XML DIŞI",
                        r.desc,
                        Decimal("0.00"),
                        r.amount,
                    )
                )
            elif r.amount < Decimal("0.00"):
                farklar.append(
                    (
                        "391 XML DIŞI (Ters / Virman / Kapanış)",
                        r.account_code,
                        "XML DIŞI",
                        r.desc,
                        Decimal("0.00"),
                        r.amount,
                    )
                )
    return farklar, xml_fark, xml_disi, bool(rows_391)


def _reconcile_191_side(
    muavin: list[MuavinRow], gelen_gecerli: list[InvoiceItem], ind_kdv2_prefix: str
) -> tuple[list[tuple], Decimal, Decimal, dict[Decimal, Decimal], bool]:
    rows_191 = [
        r for r in muavin if r.account_code.startswith("191") and not r.account_code.startswith(ind_kdv2_prefix)
    ]
    faturali = [r for r in rows_191 if r.doc_no]
    muavin_by_doc = _aggregate_muavin_by_doc(faturali)
    normal_gelen = [
        inv
        for inv in gelen_gecerli
        if inv.invoice_type not in ("IADE", "TEVKIFATIADE") and inv.root_tag != "CreditNote"
    ]
    all_gelen_ids = {inv.invoice_id for inv in gelen_gecerli}
    grouped_xml = _group_invoices_by_id(normal_gelen, "supplier_name")
    farklar: list[tuple] = []
    xml_fark = Decimal("0.00")
    kkeg_by_rate = {r: Decimal("0.00") for r in _STD_RATES}

    if rows_191:
        for doc_id, info in grouped_xml.items():
            d_amt, k_amt = _check_grouped_doc_against_muavin(
                doc_id,
                info,
                muavin_by_doc,
                "GELEN XML (191 Muavinde Yok)",
                "191 TUTAR FARKI (XML != Muavin)",
                True,
                farklar,
            )
            xml_fark += d_amt
            if k_amt > Decimal("0.00"):
                kkeg_by_rate[info["rate"]] += k_amt
    for r in faturali:
        if r.doc_no not in all_gelen_ids and r.amount > Decimal("0.00"):
            xml_fark -= r.amount
            farklar.append(
                ("191 MUAVİN (Gelen XML Paketinde Yok)", r.account_code, r.doc_no, r.desc, Decimal("0.00"), r.amount)
            )

    xml_disi = Decimal("0.00")
    for r in rows_191:
        if not r.doc_no:
            xml_disi += r.amount
            if r.amount != Decimal("0.00"):
                is_utts = "UTTS" in (r.desc or "").upper()
                etiket = (
                    "191 UTTS (PS)"
                    if is_utts and r.amount > Decimal("0.00")
                    else "191 XML DIŞI (Fiş / Masraf / Gümrük / Dekont)"
                    if r.amount > Decimal("0.00")
                    else "191 XML DIŞI (Ters / Mahsup / İptal)"
                )
                farklar.append(
                    (
                        etiket,
                        r.account_code,
                        "UTTS (PS)" if is_utts and r.amount > Decimal("0.00") else "XML DIŞI",
                        r.desc,
                        Decimal("0.00"),
                        r.amount,
                    )
                )
    return farklar, xml_fark, xml_disi, kkeg_by_rate, bool(rows_191)


def _reconcile_xml_and_muavin(
    muavin: list[MuavinRow],
    giden_normal: list[InvoiceItem],
    gelen_gecerli: list[InvoiceItem],
    chart_cfg: dict,
) -> tuple[list[tuple], Decimal, Decimal, dict[Decimal, Decimal], str]:
    fark_391_rows, xml_fark_391, xml_disi_391, has_391 = _reconcile_391_side(muavin, giden_normal)
    fark_191_rows, xml_fark_191, xml_disi_191, kkeg_by_rate, has_191 = _reconcile_191_side(
        muavin, gelen_gecerli, chart_cfg["ind_kdv2"]
    )
    kkeg_191 = sum(kkeg_by_rate.values(), Decimal("0.00"))
    fark_faturalar = [*fark_391_rows, *fark_191_rows]
    kkeg_note = f" | Binek Araç %30 KKEG: {fmt_tr(kkeg_191)} TL" if kkeg_191 > Decimal("0.00") else ""

    if not has_391 and not has_191:
        hukum = "UYARI: Muavin defterde dönem içi 391/191 hareketi okunamadı; XML vs XML dışı ayrımı yapılamadı."
    elif abs(xml_fark_391) <= Decimal("1.00") and abs(xml_fark_191) <= Decimal("1.00"):
        hukum = (
            f"SONUÇ HÜKMÜ: XML kaynaklı fatura farkı YOKTUR (391 XML Farkı: {fmt_tr(xml_fark_391)} TL, "
            f"191 XML Farkı: {fmt_tr(xml_fark_191)} TL). Mizan ile XML arasındaki tüm farklar yalnızca "
            f"XML dışı belgelerden (Z Raporu/Kantar: {fmt_tr(xml_disi_391)} TL | "
            f"Fiş/Masraf/Gümrük/Dekont: {fmt_tr(xml_disi_191)} TL{kkeg_note}) kaynaklanmaktadır."
        )
    else:
        hukum = (
            f"SONUÇ HÜKMÜ: XML kaynaklı fatura farkı TESPİT EDİLDİ (391 XML Farkı: {fmt_tr(xml_fark_391)} TL, "
            f"191 XML Farkı: {fmt_tr(xml_fark_191)} TL). Ayrıca XML dışı belge toplamları: "
            f"391 ({fmt_tr(xml_disi_391)} TL), 191 ({fmt_tr(xml_disi_191)} TL{kkeg_note})."
        )
    return fark_faturalar, xml_fark_391, xml_fark_191, kkeg_by_rate, hukum


def _append_fis_signed(
    fis: list[tuple],
    meta: tuple[str, str, str],
    code: str,
    name: str,
    desc: str,
    amount: Decimal,
    positive_is_borc: bool,
) -> None:
    if amount == Decimal("0.00"):
        return
    b_turu, evrak_no, evrak_tarihi = meta
    is_borc = (amount > 0) if positive_is_borc else (amount < 0)
    full_desc = desc if amount > 0 else f"{desc} (Ters Bakiye)"
    borc, alacak = (abs(amount), Decimal("0.00")) if is_borc else (Decimal("0.00"), abs(amount))
    fis.append((b_turu, evrak_no, evrak_tarihi, code, name, full_desc, borc, alacak))


def _append_kusurat_line(
    fis: list[tuple], meta: tuple[str, str, str], amount: Decimal, desc: str, chart_cfg: dict, positive_is_gelir: bool
) -> None:
    if amount == Decimal("0.00"):
        return
    b_turu, evrak_no, evrak_tarihi = meta
    is_gelir = (amount > 0) if positive_is_gelir else (amount < 0)
    k_kod, k_ad = chart_cfg["fis_kusurat_gelir"] if is_gelir else chart_cfg["fis_kusurat_gider"]
    borc, alacak = (Decimal("0.00"), abs(amount)) if is_gelir else (abs(amount), Decimal("0.00"))
    fis.append((b_turu, evrak_no, evrak_tarihi, k_kod, k_ad, desc, borc, alacak))


def _build_luca_tahakkuk_fis(
    ledger: MizanLedger,
    donem: str,
    all_391_leaves: list[MizanRow],
    mizan_190_leaves: list[MizanRow],
    prev_devir: Decimal,
    is_190_kurus_uyumlu: bool,
    kurus_farki_190: Decimal,
    kusurat_391_20: Decimal,
    sonraki_devreden_kdv: Decimal,
    odenecek_kdv: Decimal,
    kdv2_odenmedi: bool,
    chart_cfg: dict,
) -> list[tuple[str, str, str, str, str, str, Decimal, Decimal]]:
    meta = (chart_cfg["fis_belge_turu"], chart_cfg["fis_evrak_no"], month_end_date_tr(donem))
    fis: list[tuple[str, str, str, str, str, str, Decimal, Decimal]] = []

    for r in all_391_leaves:
        _append_fis_signed(
            fis, meta, r.code, r.name, f"{donem} KDV Tahakkuku", r.alacak - r.borc, positive_is_borc=True
        )

    target_190_code = mizan_190_leaves[0].code if mizan_190_leaves else "190.01.0001"
    target_190_name = mizan_190_leaves[0].name if mizan_190_leaves else "Devreden KDV"
    if sonraki_devreden_kdv > 0:
        fis.append(
            (
                *meta,
                target_190_code,
                target_190_name,
                f"{donem} Sonraki Döneme Devreden KDV",
                sonraki_devreden_kdv,
                Decimal("0.00"),
            )
        )

    if is_190_kurus_uyumlu:
        for r in mizan_190_leaves:
            _append_fis_signed(
                fis, meta, r.code, r.name, f"{donem} Önceki Devir Mahsubu", r.borc - r.alacak, positive_is_borc=False
            )
        _append_kusurat_line(
            fis, meta, kurus_farki_190, "190 Devreden KDV Beyanname Küsurat Farkı", chart_cfg, positive_is_gelir=True
        )
    elif prev_devir > Decimal("0.00"):
        fis.append(
            (
                *meta,
                target_190_code,
                target_190_name,
                f"{donem} Önceki Devir Mahsubu (PDF)",
                Decimal("0.00"),
                prev_devir,
            )
        )

    for r in ledger.leaves("191"):
        if r.code.startswith(chart_cfg["ind_kdv2"]) and kdv2_odenmedi:
            continue
        _append_fis_signed(fis, meta, r.code, r.name, f"{donem} KDV Mahsubu", r.borc - r.alacak, positive_is_borc=False)

    _append_kusurat_line(
        fis, meta, kusurat_391_20, "391.01.20 Beyanname Matrah Yuvarlama Farkı", chart_cfg, positive_is_gelir=False
    )

    if odenecek_kdv > 0:
        o_kod, o_ad = chart_cfg["fis_odenecek_kdv"]
        fis.append((*meta, o_kod, o_ad, f"{donem} KDV-1 Tahakkuku", Decimal("0.00"), odenecek_kdv))

    borc_top = sum((x[6] for x in fis), Decimal("0.00"))
    alacak_top = sum((x[7] for x in fis), Decimal("0.00"))
    if borc_top != alacak_top:
        raise RuntimeError(
            f"KRİTİK FİŞ DENGE HATASI: Mahsup fişi Borç ({fmt_tr(borc_top)}) != Alacak ({fmt_tr(alacak_top)})!"
        )
    return fis


def _filter_gelen_invoices(
    invoices: list[InvoiceItem], muavin: list[MuavinRow], cfg: dict
) -> tuple[list[InvoiceItem], list[InvoiceItem]]:
    valid_iade_docs = {r.doc_no for r in muavin if r.account_code.startswith(cfg["ind_iade"]) and r.doc_no}
    elenen_iadeler = [
        inv
        for inv in invoices
        if inv.direction == "GELEN"
        and (inv.invoice_type == "IADE" or inv.root_tag == "CreditNote")
        and (
            any(kl.rate not in _STD_RATES for kl in inv.kdv_lines)
            or (valid_iade_docs and inv.invoice_id not in valid_iade_docs)
        )
    ]
    elenen_ids = {inv.invoice_id for inv in elenen_iadeler}
    gelen_gecerli = [inv for inv in invoices if inv.direction == "GELEN" and inv.invoice_id not in elenen_ids]
    return gelen_gecerli, elenen_iadeler


def _compute_kdv1_inputs(
    ledger: MizanLedger,
    muavin: list[MuavinRow],
    gelen_gecerli: list[InvoiceItem],
    elenen_iadeler: list[InvoiceItem],
    kdv2_odenmedi: bool,
    kkeg_by_rate: dict[Decimal, Decimal],
    cfg: dict,
    audit_warnings: list[str],
) -> dict:
    ind_103 = ledger.sum_prefix(cfg["ind_iade"], "borc")
    ind_109_mizan = ledger.sum_prefix(cfg["ind_kdv2"], "borc")
    if ind_109_mizan > 0 and kdv2_odenmedi:
        ind_109 = Decimal("0.00")
        audit_warnings.append(
            f"7491 SK UYARISI: 191.109 hesabındaki {fmt_tr(ind_109_mizan)} TL "
            "(--kdv2-odenmedi belirtildiği için) beyanname indirimlerinden ÇIKARILDI!"
        )
    else:
        ind_109 = ind_109_mizan

    toplam_191_mizan = ledger.sum_prefix("191", "borc")
    ind_108 = max(Decimal("0.00"), toplam_191_mizan - ind_103 - ind_109_mizan)

    xml_ind_oran = {r: {"matrah": Decimal("0.00"), "kdv": Decimal("0.00")} for r in _STD_RATES}
    for inv in gelen_gecerli:
        if inv.invoice_type in ("IADE", "TEVKIFATIADE") or inv.root_tag == "CreditNote":
            continue
        for kl in inv.kdv_lines:
            if not kl.exemption_code and kl.rate in xml_ind_oran:
                net_kdv = (
                    kl.tax_amount_try - inv.withholding_amount_try
                    if inv.withholding_amount_try > 0
                    else kl.tax_amount_try
                )
                xml_ind_oran[kl.rate]["matrah"] += kl.taxable_amount_try
                xml_ind_oran[kl.rate]["kdv"] += max(Decimal("0.00"), net_kdv)

    ind_oran_dagilimi = _compute_108_rate_split(
        ledger, muavin, ind_108, xml_ind_oran, kkeg_by_rate, cfg, audit_warnings
    )

    xml_gelen_kdv = sum((i.kdv_total_try - i.withholding_amount_try for i in gelen_gecerli), Decimal("0.00"))
    xml_disi_191_kdv = sum(
        (
            r.amount
            for r in muavin
            if r.account_code.startswith("191") and not r.account_code.startswith(cfg["ind_kdv2"]) and r.is_non_xml_doc
        ),
        Decimal("0.00"),
    )
    mizan_191_haric_109 = (toplam_191_mizan - ind_109_mizan).quantize(Decimal("0.01"))
    net_191_fark = (mizan_191_haric_109 - xml_gelen_kdv - xml_disi_191_kdv).quantize(Decimal("0.01"))
    kkeg_191 = sum(kkeg_by_rate.values(), Decimal("0.00"))
    diger_191_fark = (net_191_fark + kkeg_191).quantize(Decimal("0.01"))
    if abs(diger_191_fark) > Decimal("1.00"):
        kkeg_str = (
            f" | Binek %30 KKEG: -{fmt_tr(kkeg_191)} | Diğer Fark: {fmt_tr(diger_191_fark)}"
            if kkeg_191 > Decimal("0.00")
            else ""
        )
        audit_warnings.append(
            f"191 XML Mutabakat Farkı: Gelen XML ({fmt_tr(xml_gelen_kdv)}) + XML Dışı/Fiş "
            f"({fmt_tr(xml_disi_191_kdv)}) != Mizan 191 (109 hariç: {fmt_tr(mizan_191_haric_109)}) | "
            f"Net Fark: {fmt_tr(net_191_fark)}{kkeg_str}"
        )
    elif xml_disi_191_kdv != Decimal("0.00") or kkeg_191 > Decimal("0.00"):
        kkeg_part = f" - Binek %30 KKEG ({fmt_tr(kkeg_191)})" if kkeg_191 > Decimal("0.00") else ""
        audit_warnings.append(
            f"BİLGİ (191 Tam Mutabakat): Gelen XML ({fmt_tr(xml_gelen_kdv)}) + XML Dışı/Fiş "
            f"({fmt_tr(xml_disi_191_kdv)}){kkeg_part} = Mizan 191 (109 hariç: {fmt_tr(mizan_191_haric_109)}) "
            f"[Diğer Fark: {fmt_tr(diger_191_fark)} TL]"
        )

    return {
        "ind_103": ind_103,
        "ind_109": ind_109,
        "ind_108": ind_108,
        "elenen_iadeler": elenen_iadeler,
        "gelen_gecerli": gelen_gecerli,
        "xml_ind_oran": xml_ind_oran,
        "ind_oran_dagilimi": ind_oran_dagilimi,
        "xml_gelen_kdv": xml_gelen_kdv,
        "mizan_191_haric_109": mizan_191_haric_109,
    }


def _compute_108_rate_split(
    ledger: MizanLedger,
    muavin: list[MuavinRow],
    ind_108: Decimal,
    xml_ind_oran: dict[Decimal, dict[str, Decimal]],
    kkeg_by_rate: dict[Decimal, Decimal],
    cfg: dict,
    audit_warnings: list[str],
) -> dict[Decimal, dict[str, Decimal]]:
    kdv_108_01 = ledger.sum_prefix(cfg["ind_108_01"], "borc")
    kdv_108_10 = ledger.sum_prefix(cfg["ind_108_10"], "borc")
    kdv_108_20 = ledger.sum_prefix(cfg["ind_108_20"], "borc")

    if (kdv_108_01 + kdv_108_10 + kdv_108_20) <= Decimal("0.00"):
        xml_108_toplam = sum((v["kdv"] for v in xml_ind_oran.values()), Decimal("0.00"))
        fark_108 = (ind_108 - xml_108_toplam).quantize(Decimal("0.01"))
        if fark_108 != Decimal("0.00"):
            xml_ind_oran[Decimal("20.00")]["kdv"] += fark_108
            xml_ind_oran[Decimal("20.00")]["matrah"] += (fark_108 / Decimal("0.20")).quantize(
                Decimal("0.01"), rounding=ROUND_HALF_UP
            )
        return xml_ind_oran

    xml_disi_by_rate = {r: Decimal("0.00") for r in _STD_RATES}
    for r in muavin:
        if not r.is_non_xml_doc:
            continue
        if r.account_code.startswith(cfg["ind_108_01"]):
            xml_disi_by_rate[Decimal("1.00")] += r.amount
        elif r.account_code.startswith(cfg["ind_108_10"]):
            xml_disi_by_rate[Decimal("10.00")] += r.amount
        elif r.account_code.startswith(cfg["ind_108_20"]):
            xml_disi_by_rate[Decimal("20.00")] += r.amount

    ind_oran = {
        Decimal("1.00"): {
            "matrah": (kdv_108_01 / Decimal("0.01")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
            "kdv": kdv_108_01,
        },
        Decimal("10.00"): {
            "matrah": (kdv_108_10 / Decimal("0.10")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
            "kdv": kdv_108_10,
        },
        Decimal("20.00"): {
            "matrah": (kdv_108_20 / Decimal("0.20")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
            "kdv": kdv_108_20,
        },
    }
    for rate_val, lbl in ((Decimal("1.00"), "%1"), (Decimal("10.00"), "%10"), (Decimal("20.00"), "%20")):
        mz_kdv = ind_oran[rate_val]["kdv"]
        xm_kdv = xml_ind_oran[rate_val]["kdv"]
        fis_kdv = xml_disi_by_rate[rate_val]
        kkeg_r = kkeg_by_rate.get(rate_val, Decimal("0.00"))
        net_fark = (mz_kdv - xm_kdv - fis_kdv).quantize(Decimal("0.01"))
        diger_fark = (net_fark + kkeg_r).quantize(Decimal("0.01"))
        if abs(diger_fark) > Decimal("1.00"):
            kkeg_str = (
                f" | Binek %30 KKEG: -{fmt_tr(kkeg_r)} | Diğer Fark: {fmt_tr(diger_fark)}"
                if kkeg_r > Decimal("0.00")
                else ""
            )
            audit_warnings.append(
                f"191.108 {lbl} Çapraz Fark: Mizan ({fmt_tr(mz_kdv)}) != Gelen XML ({fmt_tr(xm_kdv)}) "
                f"+ Fiş ({fmt_tr(fis_kdv)}) (Net Fark: {fmt_tr(net_fark)}{kkeg_str})"
            )
        elif kkeg_r > Decimal("0.00"):
            audit_warnings.append(
                f"BİLGİ (191.108 {lbl} Tam Mutabakat): Mizan ({fmt_tr(mz_kdv)}) = Gelen XML ({fmt_tr(xm_kdv)}) "
                f"+ Fiş ({fmt_tr(fis_kdv)}) - Binek %30 KKEG ({fmt_tr(kkeg_r)}) [Diğer Fark: {fmt_tr(diger_fark)} TL]"
            )
    return ind_oran


def _audit_mizan_binek_kkeg(ledger: MizanLedger, audit_warnings: list[str]) -> None:
    def _norm(s: str) -> str:
        return s.replace("İ", "i").replace("I", "ı").lower()

    binek_gider: list[tuple[str, Decimal]] = []
    for prefix in ("740", "760", "770", "689"):
        for r in ledger.leaves(prefix):
            bal = (r.borc - r.alacak).quantize(Decimal("0.01"))
            if bal == Decimal("0.00"):
                continue
            nm = _norm(r.name)
            if "binek" in nm and ("kısıt" in nm or "kisit" in nm or "kkeg" in nm):
                binek_gider.append((f"{r.code} ({r.name})", bal))

    kkeg_950_rows = [
        r for r in ledger.leaves("950") if (r.borc - r.alacak).quantize(Decimal("0.01")) != Decimal("0.00")
    ]
    kkeg_950_total = sum((r.borc - r.alacak for r in kkeg_950_rows), Decimal("0.00")).quantize(Decimal("0.01"))
    binek_950 = [
        (f"{r.code}", (r.borc - r.alacak).quantize(Decimal("0.01"))) for r in kkeg_950_rows if "binek" in _norm(r.name)
    ]

    if not binek_gider and kkeg_950_total == Decimal("0.00"):
        return

    parts: list[str] = []
    if binek_gider:
        gider_str = ", ".join(f"{lbl}: {fmt_tr(val)} TL" for lbl, val in binek_gider)
        parts.append(f"Gider Kısıtlaması [{gider_str}]")
    if kkeg_950_total != Decimal("0.00"):
        if binek_950:
            b950_str = ", ".join(f"{c}: {fmt_tr(v)} TL" for c, v in binek_950)
            parts.append(f"950 KKEG Toplam: {fmt_tr(kkeg_950_total)} TL (Binek: {b950_str})")
        else:
            parts.append(f"950 KKEG Toplam: {fmt_tr(kkeg_950_total)} TL")

    audit_warnings.append(f"BİLGİ (Mizan Binek/KKEG — UTTS/Fiş Dahil): {' | '.join(parts)}")


def _fill_missing_kdv_from_muavin(
    mizan: dict[str, MizanRow],
    muavin: list[MuavinRow],
    invoices: list[InvoiceItem],
    audit_warnings: list[str],
) -> MizanLedger:
    """Mizanda 191/391 satırı yoksa (ör. 6-8 gelir tablosu mizanı), dönem hareketlerini muavinden türetir."""
    effective_mizan = dict(mizan)
    for prefix, is_credit_normal, default_label, direction_check in (
        ("391", True, "Hesaplanan KDV", "GIDEN"),
        ("191", False, "İndirilecek KDV", "GELEN"),
    ):
        has_in_mizan = any(k == prefix or k.startswith(prefix + ".") for k in effective_mizan)
        if has_in_mizan:
            continue
        acc_totals: dict[str, Decimal] = {}
        acc_names: dict[str, str] = {}
        for r in muavin:
            if not (r.account_code == prefix or r.account_code.startswith(prefix + ".")):
                continue
            acc_totals[r.account_code] = acc_totals.get(r.account_code, Decimal("0.00")) + r.amount
            if r.account_name and r.account_code not in acc_names:
                acc_names[r.account_code] = r.account_name

        added = 0
        for code in sorted(acc_totals):
            amt = acc_totals[code].quantize(Decimal("0.01"))
            if amt == Decimal("0.00"):
                continue
            if is_credit_normal:
                borc = max(Decimal("0.00"), -amt)
                alacak = max(Decimal("0.00"), amt)
            else:
                borc = max(Decimal("0.00"), amt)
                alacak = max(Decimal("0.00"), -amt)
            effective_mizan[code] = MizanRow(
                code=code,
                name=acc_names.get(code) or f"{code} {default_label}",
                borc=borc,
                alacak=alacak,
                borc_bakiye=borc,
                alacak_bakiye=alacak,
            )
            added += 1

        if added:
            audit_warnings.append(
                f"BİLGİ (Muavin Tamamlama - {prefix}): Mizanda {prefix} hesabı bulunmadığından "
                f"{added} alt hesap dönem hareketi muavin defterden türetildi."
            )
        elif any(i.direction == direction_check and i.kdv_total_try > Decimal("0.00") for i in invoices):
            audit_warnings.append(
                f"UYARI ({prefix} Eksik): Ne mizanda ne de muavin defterde {prefix} KDV hesabı bulundu! "
                "Yalnızca 6xx-7xx gelir tablosu mizanı verilmiş olabilir."
            )
    return MizanLedger(effective_mizan)


def compute_declarations(
    sirket: str,
    donem: str,
    prev_devir: Decimal,
    mizan: dict[str, MizanRow],
    muavin: list[MuavinRow],
    invoices: list[InvoiceItem],
    kdv2_odenmedi: bool,
    pos_override: Decimal | None,
    base_warnings: list[str],
    chart_cfg: dict | None = None,
    use_utc: bool = False,
    vkn: str = "",
) -> dict:
    cfg = chart_cfg or DEFAULT_CHART_CONFIG
    audit_warnings: list[str] = list(base_warnings)
    ledger = _fill_missing_kdv_from_muavin(mizan, muavin, invoices, audit_warnings)

    kdv2_saticilar, kdv2_matrah_xml, kdv2_odenecek = _compute_kdv2(ledger, invoices, donem, cfg, audit_warnings)
    out = _compute_kdv1_output(ledger, muavin, invoices, cfg, audit_warnings)
    gelen_gecerli, elenen_iadeler = _filter_gelen_invoices(invoices, muavin, cfg)
    fark_faturalar, xml_fark_391, xml_fark_191, kkeg_by_rate, denetim_hukmu = _reconcile_xml_and_muavin(
        muavin, out["giden_normal_ve_istisna"], gelen_gecerli, cfg
    )
    inp = _compute_kdv1_inputs(
        ledger, muavin, gelen_gecerli, elenen_iadeler, kdv2_odenmedi, kkeg_by_rate, cfg, audit_warnings
    )

    _audit_mizan_binek_kkeg(ledger, audit_warnings)
    fatura_tarih_kontrol = build_date_audit_rows(invoices, use_utc=use_utc)
    giden_gec = sum(1 for r in fatura_tarih_kontrol if r.is_late and r.yon == "Giden")
    gelen_gec = sum(1 for r in fatura_tarih_kontrol if r.is_late and r.yon == "Gelen")
    if giden_gec:
        audit_warnings.append(
            f"VUK m. 231/5 UYARI: {giden_gec} adet GİDEN fatura 7 günlük süreden sonra imzalanmış "
            "(>7 Gün - İnceleme Riski)."
        )
    if gelen_gec:
        audit_warnings.append(
            f"BİLGİ (VUK m. 231/5): {gelen_gec} adet GELEN fatura satıcı tarafından 7 günden geç imzalanmış."
        )

    mizan_190_leaves = [r for r in ledger.leaves("190") if (r.borc - r.alacak) != Decimal("0.00")]
    mizan_190 = sum((r.borc - r.alacak for r in mizan_190_leaves), Decimal("0.00")).quantize(Decimal("0.01"))
    is_190_kurus_uyumlu = mizan_190 > Decimal("0.00") and abs(prev_devir - mizan_190) <= Decimal("1.00")
    kurus_farki_190 = (prev_devir - mizan_190).quantize(Decimal("0.01")) if is_190_kurus_uyumlu else Decimal("0.00")
    if mizan_190 != Decimal("0.00") and not is_190_kurus_uyumlu:
        audit_warnings.append(
            f"BİLGİ (190 Ay İçi Mizan Farkı): Önceki PDF devri ({fmt_tr(prev_devir)}) != "
            f"Mizan 190 ({fmt_tr(mizan_190)}) — Beyanname ve mahsup fişinde PDF devri esas alındı."
        )

    toplam_indirimler = prev_devir + inp["ind_108"] + inp["ind_109"] + inp["ind_103"]
    pos_tutar = pos_override if pos_override is not None else ledger.sum_prefix("108", "raw_borc")

    fark = out["toplam_hesaplanan_kdv"] - toplam_indirimler
    odenecek_kdv = fark if fark > 0 else Decimal("0.00")
    sonraki_devreden_kdv = Decimal("0.00") if fark > 0 else abs(fark)
    aylik_teslim_bedeli = out["toplam_matrah_1100"] + out["toplam_istisna_matrah"]

    fis_satirlari = _build_luca_tahakkuk_fis(
        ledger=ledger,
        donem=donem,
        all_391_leaves=out["all_391_leaves"],
        mizan_190_leaves=mizan_190_leaves,
        prev_devir=prev_devir,
        is_190_kurus_uyumlu=is_190_kurus_uyumlu,
        kurus_farki_190=kurus_farki_190,
        kusurat_391_20=out["kusurat_391_20"],
        sonraki_devreden_kdv=sonraki_devreden_kdv,
        odenecek_kdv=odenecek_kdv,
        kdv2_odenmedi=kdv2_odenmedi,
        chart_cfg=cfg,
    )

    ozel_matrah_faturalar = [inv for inv in invoices if inv.direction == "GIDEN" and inv.invoice_type == "OZELMATRAH"]

    return {
        "sirket": sirket,
        "vkn": vkn,
        "sirket_unvan_vkn": format_company_with_vkn(sirket, vkn),
        "donem": donem,
        "prev_devir": prev_devir,
        "mizan_190": mizan_190,
        "kurus_farki_190": kurus_farki_190,
        "kdv2_saticilar": kdv2_saticilar,
        "kdv2_matrah": kdv2_matrah_xml,
        "kdv2_odenecek": kdv2_odenecek,
        "matrah_01": out["matrah_01"],
        "kdv_01": out["kdv_01"],
        "matrah_10": out["matrah_10"],
        "kdv_10": out["kdv_10"],
        "matrah_20": out["matrah_20"],
        "kdv_20": out["kdv_20"],
        "tevk_matrah": out["tevk_matrah"],
        "kdv_tevk_satici": out["kdv_tevk_satici"],
        "tevkifat_gruplari": out["tevkifat_gruplari"],
        "kdv1_tevk_faturalar": out["kdv1_tevk_faturalar"],
        "ozel_matrah_faturalar": ozel_matrah_faturalar,
        "istisna_gruplari": out["istisna_gruplari"],
        "istisna_faturalar": out["istisna_faturalar"],
        "toplam_istisna_matrah": out["toplam_istisna_matrah"],
        "toplam_matrah_1100": out["toplam_matrah_1100"],
        "diger_500_gruplari": out["diger_500_gruplari"],
        "matrah_511": out["matrah_511"],
        "kdv_511": out["kdv_511"],
        "toplam_hesaplanan_kdv": out["toplam_hesaplanan_kdv"],
        "ind_108": inp["ind_108"],
        "ind_109": inp["ind_109"],
        "ind_103": inp["ind_103"],
        "ind_oran_dagilimi": inp["ind_oran_dagilimi"],
        "xml_ind_oran": inp["xml_ind_oran"],
        "toplam_indirimler": toplam_indirimler,
        "odenecek_kdv": odenecek_kdv,
        "sonraki_devreden_kdv": sonraki_devreden_kdv,
        "aylik_teslim_bedeli": aylik_teslim_bedeli,
        "pos_tutar": pos_tutar,
        "net_satis_mizan": out["net_satis_mizan"],
        "hesaplanan_toplam_matrah": out["hesaplanan_toplam_matrah"],
        "matrah_mizan_farki": out["matrah_mizan_farki"],
        "xml_giden_kdv": out["xml_giden_kdv"],
        "z_raporu_391_kdv": out["z_raporu_391_kdv"],
        "toplam_391_mizan": out["toplam_391_mizan"],
        "xml_gelen_kdv": inp["xml_gelen_kdv"],
        "mizan_191_haric_109": inp["mizan_191_haric_109"],
        "elenen_iadeler": inp["elenen_iadeler"],
        "fark_faturalar": fark_faturalar,
        "denetim_hukmu": denetim_hukmu,
        "xml_kaynakli_391_fark": xml_fark_391,
        "xml_kaynakli_191_fark": xml_fark_191,
        "fis_satirlari": fis_satirlari,
        "audit_warnings": audit_warnings,
        "fatura_tarih_kontrol": fatura_tarih_kontrol,
    }
