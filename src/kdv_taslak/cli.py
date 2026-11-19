from __future__ import annotations

import argparse
import sys
from pathlib import Path

from rich.console import Console
from rich.panel import Panel
from rich.table import Table

from .config import load_company_config
from .engine import compute_declarations
from .models import d, fmt_tr, slugify_name
from .parsers import classify_and_parse_excels, parse_all_zips_auto, parse_previous_kdv_pdf
from .reporters import build_excel, build_pdf


def main():
    parser = argparse.ArgumentParser(description="Çoklu Şirket Otomatik KDV-1 & KDV-2 Denetim ve Tahakkuk Fişi Aracı")
    parser.add_argument("--dir", default=".", help="Çalışma klasörü (varsayılan: mevcut dizin)")
    parser.add_argument("--sirket", default="", help="Şirket ünvanı override")
    parser.add_argument("--donem", default="", help="Beyanname dönemi YYYY-AA override")
    parser.add_argument(
        "--kdv2-odenmedi", action="store_true", help="7491 SK gereği ödenmeyen KDV-2'yi 109 indiriminden çıkar"
    )
    parser.add_argument("--pos", default="", help="POS hasılatı tutarı override")
    parser.add_argument(
        "--sifir-devir", action="store_true", help="Önceki dönem devreden KDV sıfırsa zorunlu onay bayrağı"
    )
    args = parser.parse_args()

    console = Console()
    work_dir = Path(args.dir).resolve()

    try:
        pdf_period, prev_devir, pdf_title, pdf_vkn, pdf_fname = parse_previous_kdv_pdf(work_dir, args.sifir_devir)
        mizan, muavin, excel_title, excel_period, excel_notes = classify_and_parse_excels(work_dir)
        sirket = args.sirket.strip() or pdf_title or excel_title or "ŞİRKET"
        donem = args.donem.strip() or excel_period or pdf_period
        if not donem:
            raise RuntimeError("Beyanname dönemi (YYYY-AA) otomatik belirlenemedi; --donem YYYY-AA belirtin.")

        chart_cfg = load_company_config(vkn=pdf_vkn, work_dir=work_dir)
        invoices, zip_period, xml_vkn, xml_title, zip_notes, _ = parse_all_zips_auto(work_dir, pdf_vkn, donem)
        if not args.sirket.strip() and xml_title and len(xml_title) > len(sirket):
            sirket = xml_title

        pos_override = d(args.pos, "--pos") if args.pos.strip() else None
        base_warnings = [*excel_notes, *zip_notes]
        data = compute_declarations(
            sirket=sirket,
            donem=donem,
            prev_devir=prev_devir,
            mizan=mizan,
            muavin=muavin,
            invoices=invoices,
            kdv2_odenmedi=args.kdv2_odenmedi,
            pos_override=pos_override,
            base_warnings=base_warnings,
            chart_cfg=chart_cfg,
        )

        slug = slugify_name(sirket)
        out_xlsx = work_dir / f"{slug}_{donem}_KDV1_KDV2_Taslak.xlsx"
        out_pdf = work_dir / f"{slug}_{donem}_KDV1_KDV2_Taslak.pdf"
        build_excel(data, out_xlsx)
        build_pdf(data, out_pdf)

        tbl = Table(title=f"KDV DENETİM ÖZETİ — {sirket} ({donem})", show_header=True, header_style="bold cyan")
        tbl.add_column("Kalem", style="bold")
        tbl.add_column("Tutar (TL)", justify="right")
        tbl.add_row("Toplam Hesaplanan KDV (391)", fmt_tr(data["toplam_hesaplanan_kdv"]))
        tbl.add_row("Önceki Dönem Devir (PDF)", fmt_tr(data["prev_devir"]))
        tbl.add_row("Bu Dönem İndirilecek KDV (191)", fmt_tr(data["ind_108"] + data["ind_109"] + data["ind_103"]))
        tbl.add_row("Ödenecek KDV (KDV-1)", fmt_tr(data["odenecek_kdv"]))
        tbl.add_row("Sonraki Döneme Devreden KDV", fmt_tr(data["sonraki_devreden_kdv"]))
        tbl.add_row("KDV-2 Ödenecek (360.02)", fmt_tr(data["kdv2_odenecek"]))
        console.print(tbl)
        console.print(
            Panel(
                data["denetim_hukmu"],
                title="NİHAİ DENETİM KARARI",
                border_style="green" if "YOKTUR" in data["denetim_hukmu"] else "yellow",
            )
        )

        for w in data["audit_warnings"]:
            style = "cyan" if w.startswith("BİLGİ") else "yellow"
            console.print(f"[{style}]• {w}[/{style}]")

        console.print(f"[bold green]✓ Üretildi:[/bold green] {out_xlsx.name} | {out_pdf.name}")
    except Exception as exc:
        console.print(f"[bold red]İŞLEM DURDURULDU:[/bold red] {exc}")
        sys.exit(1)


if __name__ == "__main__":
    main()
